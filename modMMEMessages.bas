Attribute VB_Name = "modMMEMessages"
Option Base 0
Option Explicit

'MME export: builds the Messages table (client-relevant game message lines).
'Spec: PLAN-mme-messages-export.md, "Revision 2" (R2.1-R2.19; later sections override earlier ones), and
'PLAN-mme-item-uses.md (use / on-hit item spells, EndCast chains; Revision 2: one row per spell, with its number).
'Order: items (learnable / item-cast spell lists, item shields), EndCast chains of item spells, rooms (traps, room
'and exit spells), spells, item shield rows, monsters.
'Kinds: Cast, Self, Other. Tokens: {source} {target} {dmg} {attacker} {?}.

Private mFso As Scripting.FileSystemObject
Private mLog As Scripting.TextStream
Private mdictLogged As Scripting.Dictionary
Private msLogPath As String
Private mnWarnings As Long
Private mbLogBroken As Boolean
Private mbFailed As Boolean
Private mbGmud As Boolean
Private mbNoKai As Boolean            '"Disable Kai Auto-Learning": kai spells are learned only where the realm teaches them
Private mbHaveLearnable As Boolean    'dictLearn holds the export's Learnable spells (cross-referenced)

'argument token for an amount the engine passes as text, so a %s prints it (monster hit line 2). A plain {dmg}
'argument is a number, which only a %d prints. Both are written as {dmg}.
Private Const TOK_DMG_TEXT As String = "{dmg:s}"

'hard-coded (never exported) formats, applied to the substituted text
Private mReP1 As Object    'own standard cast line
Private mReP2 As Object    'standard incoming cast line
Private mReP3 As Object    'standard incoming damage lines
Private mReP4 As Object    'third-party damage observation / shield owner line
Private mReP5 As Object    'standard monster hit on me
Private mReP6 As Object    'standard monster hit on someone else
Private mReP7 As Object    'standard own cast line without an amount ("You cast/invoke/sing ...")

'spells cast with the player as caster without the player choosing them (textblocks, cast exits, spell-trap
'exits): the player sees line 1. Value "Trap" for spell-trap exits, "" otherwise.
Private mdictSelfCast As Scripting.Dictionary
'item damage shields: ShockMsg number -> "|" list of the names of the items that carry it
Private mdictItemShield As Scripting.Dictionary
'texts of the trap lines printed when a trap fires on the mover (no value)
Private mdictTrapTrigger As Scripting.Dictionary

'in-memory row store: rows are collected by the passes, then merged and written once by FinalizeRows
Private mRowKind() As String
Private mRowName() As String
Private mRowMsg() As String
Private mRowEnd() As String
Private mRowEff() As String
Private mRowDrop() As Boolean
Private mRowSpell() As Long    'the spell a row belongs to (Messages.Spell); 0 for realm-wide and item-shield rows
Private mRowSrc() As Long      'realm-wide status rows: the one spell that prints the row; 0 none (or blank-named), -1 several
Private mRowSrcName() As String    'the name of that spell
Private mRowCount As Long
Private mdictRows As Scripting.Dictionary    'row key -> row index

'dictLearnable: numbers (as strings) of the spells the export's cross-referencing marked Learnable; Nothing or empty
'when no cross-reference data exists, in which case a spell with a magery type counts as player-castable.
'dictTextblockCast: numbers (as strings) of the spells textblocks cast (cross-referencing, plus Spells "Casted By");
'Nothing when unknown.
Public Function MME_ExportMessages(tabMessages As DAO.Recordset, ByVal sLogPath As String, ByRef bStop As Boolean, _
    Optional ByVal dictLearnable As Scripting.Dictionary, Optional ByVal dictTextblockCast As Scripting.Dictionary) As Long
Dim dictRoomSpells As Scripting.Dictionary, vKey As Variant
Dim dictLearn As Scripting.Dictionary, dictItemCast As Scripting.Dictionary
On Error GoTo error:

MME_ExportMessages = 0
If Not InitState(sLogPath) Then
    Call CleanupState
    MME_ExportMessages = -1
    Exit Function
End If

mbGmud = (frmMME_Export.chkLegit(1).Value = 1)
mbNoKai = (frmMME_Export.chkLegit(2).Value = 1)

Set dictRoomSpells = New Scripting.Dictionary
dictRoomSpells.CompareMode = vbBinaryCompare
Set dictLearn = New Scripting.Dictionary
dictLearn.CompareMode = vbBinaryCompare
Set dictItemCast = New Scripting.Dictionary
dictItemCast.CompareMode = vbBinaryCompare

mbHaveLearnable = False
If Not dictLearnable Is Nothing Then
    If dictLearnable.Count > 0 Then
        mbHaveLearnable = True
        For Each vKey In dictLearnable.Keys
            If Not dictLearn.Exists(CStr(vKey)) Then dictLearn.Add CStr(vKey), True
        Next vKey
    End If
End If

If Not dictTextblockCast Is Nothing Then
    For Each vKey In dictTextblockCast.Keys
        If Not mdictSelfCast.Exists(CStr(vKey)) Then mdictSelfCast.Add CStr(vKey), ""
    Next vKey
End If

tryagain:
If tabMessages.RecordCount <> 0 Then
    tabMessages.MoveFirst
    tabMessages.Delete
    GoTo tryagain:
End If

Call ExportItemScan(dictLearn, dictItemCast, bStop)
If bStop = False And mbFailed = False Then Call ExpandItemChains(dictItemCast)
If bStop = False And mbFailed = False Then Call ExpandItemChains(dictLearn)
If bStop = False And mbFailed = False Then Call ExportRoomMessages(dictRoomSpells, bStop)
If bStop = False And mbFailed = False Then Call ExportSpellMessages(dictRoomSpells, dictLearn, dictItemCast, bStop)
If bStop = False And mbFailed = False Then Call ExportItemShieldRows
If bStop = False And mbFailed = False Then Call ExportMonsterMessages(bStop)
If bStop = False And mbFailed = False Then Call FinalizeRows(tabMessages)

If mbFailed Then
    MME_ExportMessages = -1
Else
    MME_ExportMessages = mnWarnings
End If

Call CleanupState
Set dictRoomSpells = Nothing
Set dictLearn = Nothing
Set dictItemCast = Nothing

Exit Function
error:
Call HandleError("MME_ExportMessages")
Call CleanupState
Set dictRoomSpells = Nothing
Set dictLearn = Nothing
Set dictItemCast = Nothing
MME_ExportMessages = -1
End Function

'---------------------------------------------------------------------------
' State, logging, regex
'---------------------------------------------------------------------------

Private Function InitState(ByVal sLogPath As String) As Boolean
On Error GoTo error:

mbFailed = False
mbLogBroken = False
mbGmud = False
mbNoKai = False
mnWarnings = 0
msLogPath = sLogPath
Set mLog = Nothing

Set mFso = CreateObject("Scripting.FileSystemObject")
If Not sLogPath = "" Then
    If mFso.FileExists(sLogPath) Then mFso.DeleteFile sLogPath, True
End If

Set mdictLogged = New Scripting.Dictionary
mdictLogged.CompareMode = vbBinaryCompare

mRowCount = 0
ReDim mRowKind(255)
ReDim mRowName(255)
ReDim mRowMsg(255)
ReDim mRowEnd(255)
ReDim mRowEff(255)
ReDim mRowDrop(255)
ReDim mRowSpell(255)
ReDim mRowSrc(255)
ReDim mRowSrcName(255)
Set mdictRows = New Scripting.Dictionary
mdictRows.CompareMode = vbBinaryCompare
Set mdictSelfCast = New Scripting.Dictionary
mdictSelfCast.CompareMode = vbBinaryCompare
Set mdictItemShield = New Scripting.Dictionary
mdictItemShield.CompareMode = vbBinaryCompare
Set mdictTrapTrigger = New Scripting.Dictionary
mdictTrapTrigger.CompareMode = vbBinaryCompare

Set mReP1 = NewRegExp("^You cast .+ (on|at|upon) .*\{dmg\} (damage|healing|hit points)!?$")
Set mReP2 = NewRegExp("^\{source\} casts .+ (on|at|upon) you.*\{dmg\} damage!?$")
Set mReP3 = NewRegExp("^You are .* for {dmg} damage!?$|^You take {dmg} damage|you for {dmg} damage")
Set mReP4 = NewRegExp("^{target} .*{dmg}.* damage|^{attacker} .*{dmg}.* damage")
Set mReP5 = NewRegExp("^(The |An? )?\{source\} [a-z-]+ you for \{dmg\} damage!$")
Set mReP6 = NewRegExp("{target} for {dmg} damage")
Set mReP7 = NewRegExp("^You (cast|invoke|sing) ")

InitState = Not mbFailed

Exit Function
error:
Call HandleError("InitState")
mbFailed = True
InitState = False
End Function

Private Sub CleanupState()
'resume next on purpose: every object must be released even if Close fails
On Error Resume Next

If Not mLog Is Nothing Then mLog.Close
Set mLog = Nothing
Set mFso = Nothing
Set mdictLogged = Nothing
Set mReP1 = Nothing
Set mReP2 = Nothing
Set mReP3 = Nothing
Set mReP4 = Nothing
Set mReP5 = Nothing
Set mReP6 = Nothing
Set mReP7 = Nothing

Set mdictRows = Nothing
Set mdictSelfCast = Nothing
Set mdictItemShield = Nothing
Set mdictTrapTrigger = Nothing
Erase mRowKind
Erase mRowName
Erase mRowMsg
Erase mRowEnd
Erase mRowEff
Erase mRowDrop
Erase mRowSpell
Erase mRowSrc
Erase mRowSrcName
mRowCount = 0

Err.clear
End Sub

Private Function NewRegExp(ByVal sPattern As String) As Object
Dim oRe As Object
On Error GoTo error:

Set oRe = CreateObject("VBScript.RegExp")
oRe.Pattern = sPattern
oRe.IgnoreCase = False
oRe.Global = False
Set NewRegExp = oRe
Set oRe = Nothing

Exit Function
error:
Call HandleError("NewRegExp")
Set oRe = Nothing
mbFailed = True
End Function

Private Function IsStandardForm(oRe As Object, ByVal sText As String) As Boolean
On Error GoTo error:

IsStandardForm = oRe.Test(sText)

Exit Function
error:
Call HandleError("IsStandardForm")
mbFailed = True
End Function

Private Sub LogWarning(ByVal sText As String)
On Error GoTo error:

mnWarnings = mnWarnings + 1
If mbLogBroken Then Exit Sub
If mLog Is Nothing Then Set mLog = mFso.CreateTextFile(msLogPath, True)
mLog.WriteLine sText

Exit Sub
error:
Call HandleError("LogWarning")
mbLogBroken = True
End Sub

Private Sub LogUnmatched(ByVal sWhere As String, ByVal sRaw As String)
On Error GoTo error:

Call LogWarning(sWhere & ": unmatched %s -> {?} : " & sRaw)

Exit Sub
error:
Call HandleError("LogUnmatched")
mbFailed = True
End Sub

'a {dmg} in the first or second word of an exported line usually stands where the game prints a name, such as a
'%d the realm put there, and a client reads {dmg} as an amount. Logged once per line text, with the raw line.
Private Sub LogDmgAsName(ByVal sWhere As String, ByVal sText As String, ByVal sRaw As String)
Dim sWords() As String, sKey As String, x As Long, nWords As Long, bHit As Boolean
On Error GoTo error:

If InStr(1, sText, "{dmg}", vbBinaryCompare) = 0 Then Exit Sub

bHit = False
nWords = 0
sWords = Split(sText, " ")
For x = 0 To UBound(sWords)
    If Not sWords(x) = "" Then
        If InStr(1, sWords(x), "{dmg}", vbBinaryCompare) > 0 Then bHit = True
        nWords = nWords + 1
        If bHit Or nWords = 2 Then Exit For
    End If
Next x
If Not bHit Then Exit Sub

sKey = "dmgname|" & sText
If mdictLogged.Exists(sKey) Then Exit Sub
mdictLogged.Add sKey, True
Call LogWarning(sWhere & ": {dmg} as first or second word, where the game usually prints a name : " & sRaw)

Exit Sub
error:
Call HandleError("LogDmgAsName")
mbFailed = True
End Sub

'---------------------------------------------------------------------------
' Message reading and normalization
'---------------------------------------------------------------------------

Private Function ReadMsgLine(ByVal nMsg As Long, ByVal nLine As Integer, ByVal sSrc As String, ByVal sRole As String) As String
Dim sTemp As String, sKey As String, sParts() As String, x As Long, bKept As Boolean, bMore As Boolean
On Error GoTo error:

ReadMsgLine = ""
If nMsg <= 1 Then Exit Function

sTemp = GetMessages(nMsg, nLine)
If sTemp = "MSG NOT IN DATABASE!" Then
    sKey = sSrc & "|" & nMsg
    If Not mdictLogged.Exists(sKey) Then
        mdictLogged.Add sKey, True
        Call LogWarning(sSrc & " " & sRole & ": MSG NOT IN DATABASE! (#" & nMsg & ")")
    End If
    Exit Function
End If
If sTemp = "none" Then Exit Function

'a line break inside the line reaches the client as several lines, so a row with all of them would match none:
'keep the first one that has text (logged once when another one has text too)
sTemp = Replace(Replace(sTemp, vbCrLf, vbLf), vbCr, vbLf)
If InStr(1, sTemp, vbLf, vbBinaryCompare) > 0 Then
    sParts = Split(sTemp, vbLf)
    sTemp = ""
    bKept = False
    bMore = False
    For x = 0 To UBound(sParts)
        If Not Trim$(StripControl(sParts(x))) = "" Then
            If bKept Then
                bMore = True
            Else
                sTemp = sParts(x)
                bKept = True
            End If
        End If
    Next x
    If bMore Then
        sKey = "break|" & nMsg & "|" & nLine
        If Not mdictLogged.Exists(sKey) Then
            mdictLogged.Add sKey, True
            Call LogWarning(sSrc & " " & sRole & ": message #" & nMsg & " line " & nLine & " holds a line break; only its first line is exported")
        End If
    End If
End If

ReadMsgLine = RTrim(StripControl(sTemp))

Exit Function
error:
Call HandleError("ReadMsgLine")
mbFailed = True
End Function

'Removes ANSI escape sequences (ESC [ ... letter) and any other control character. Also used for the Titles table.
Public Function StripControl(ByVal sLine As String) As String
Dim nPos As Long, nLen As Long, sCh As String, sOut As String, bInEsc As Boolean
On Error GoTo error:

nLen = Len(sLine)
nPos = 1
Do While nPos <= nLen
    sCh = Mid$(sLine, nPos, 1)
    If bInEsc Then
        If (sCh >= "A" And sCh <= "Z") Or (sCh >= "a" And sCh <= "z") Then bInEsc = False
    ElseIf sCh = Chr$(27) Then
        If nPos < nLen Then
            If Mid$(sLine, nPos + 1, 1) = "[" Then
                bInEsc = True
                nPos = nPos + 1
            End If
        End If
    ElseIf Asc(sCh) >= 32 And Asc(sCh) <> 127 Then
        sOut = sOut & sCh
    End If
    nPos = nPos + 1
Loop

StripControl = sOut

Exit Function
error:
Call HandleError("StripControl")
mbFailed = True
End Function

Private Function NormalizeLine(ByVal sLine As String, sTokens() As String, ByVal nTokens As Integer, ByRef bFlagged As Boolean) As String
Dim nPos As Long, nLen As Long, nUsed As Integer
Dim sOut As String, sCh As String, sNext As String
On Error GoTo error:

nLen = Len(sLine)
nPos = 1
Do While nPos <= nLen
    sCh = Mid$(sLine, nPos, 1)
    If sCh = "%" And nPos < nLen Then
        sNext = Mid$(sLine, nPos + 1, 1)
        If sNext = "d" Then
            sOut = sOut & "{dmg}"
            If nUsed < nTokens Then
                If sTokens(nUsed) = "{dmg}" Or sTokens(nUsed) = TOK_DMG_TEXT Then nUsed = nUsed + 1
            End If
        ElseIf sNext = "s" Then
            If nUsed < nTokens Then
                If sTokens(nUsed) = "{dmg}" Then
                    'the engine passes this amount as a number: a %s in its place cannot print it (the realm's line
                    'expects a name there), so the text is unknown
                    sOut = sOut & "{?}"
                    bFlagged = True
                ElseIf sTokens(nUsed) = TOK_DMG_TEXT Then
                    sOut = sOut & "{dmg}"
                Else
                    sOut = sOut & sTokens(nUsed)
                End If
                nUsed = nUsed + 1
            Else
                sOut = sOut & "{?}"
                bFlagged = True
            End If
        Else
            sOut = sOut & sCh & sNext
        End If
        nPos = nPos + 2
    Else
        sOut = sOut & sCh
        nPos = nPos + 1
    End If
Loop

NormalizeLine = sOut

Exit Function
error:
Call HandleError("NormalizeLine")
mbFailed = True
End Function

'sList = "|"-separated %s substitutions in order ("" for none); an empty element substitutes nothing.
'The result is RTrimmed (an empty trailing substitution must not leave a space). A line with no text of its own
'(only placeholders, spaces and punctuation, such as "%s %s %d") gives "": there is nothing in it to match.
Private Function NormalizeWith(ByVal sLine As String, ByVal sList As String, ByRef bFlagged As Boolean) As String
Dim sTokens() As String, nTokens As Integer
On Error GoTo error:

NormalizeWith = ""
If Not HasOwnText(sLine) Then Exit Function

If sList = "" Then
    ReDim sTokens(0)
    nTokens = 0
Else
    sTokens = Split(sList, "|")
    nTokens = UBound(sTokens) + 1
End If

NormalizeWith = RTrim(NormalizeLine(sLine, sTokens, nTokens, bFlagged))

Exit Function
error:
Call HandleError("NormalizeWith")
mbFailed = True
End Function

'True when sWord is in sText as a whole word: no letter or digit right before or after it. Case ignored.
Private Function HasWord(ByVal sText As String, ByVal sWord As String) As Boolean
Dim nPos As Long, nEnd As Long, bStart As Boolean
On Error GoTo error:

HasWord = False
If sWord = "" Then Exit Function
nPos = InStr(1, sText, sWord, vbTextCompare)
Do While nPos > 0
    bStart = True
    If nPos > 1 Then
        If Mid$(sText, nPos - 1, 1) Like "[A-Za-z0-9]" Then bStart = False
    End If
    If bStart Then
        nEnd = nPos + Len(sWord)
        If nEnd > Len(sText) Then
            HasWord = True
            Exit Function
        End If
        If Not Mid$(sText, nEnd, 1) Like "[A-Za-z0-9]" Then
            HasWord = True
            Exit Function
        End If
    End If
    nPos = InStr(nPos + 1, sText, sWord, vbTextCompare)
Loop

Exit Function
error:
Call HandleError("HasWord")
mbFailed = True
End Function

'True when the raw line has a letter or digit outside its %s / %d placeholders
Private Function HasOwnText(ByVal sLine As String) As Boolean
Dim nPos As Long, nLen As Long, sCh As String
On Error GoTo error:

HasOwnText = False
nLen = Len(sLine)
nPos = 1
Do While nPos <= nLen
    sCh = Mid$(sLine, nPos, 1)
    If sCh = "%" And nPos < nLen Then
        nPos = nPos + 2
    Else
        If sCh Like "[A-Za-z0-9]" Then
            HasOwnText = True
            Exit Function
        End If
        nPos = nPos + 1
    End If
Loop

Exit Function
error:
Call HandleError("HasOwnText")
mbFailed = True
End Function

'---------------------------------------------------------------------------
' Row store (dedupe + truncation) and finalize
'---------------------------------------------------------------------------

'returns 1 when the line is exportable (stored now or already present), 0 when blank. nSpell: the spell the row
'belongs to (0 for none). nSource / sSourceName: for a realm-wide row, the spell that prints this line (0 for none);
'a row that exactly one spell prints gets its number and name when written (FinalizeRows).
Private Function AddRow(ByVal sName As String, ByVal sKind As String, ByVal sText As String, ByVal sEndText As String, _
    ByVal sEffects As String, Optional ByVal nSpell As Long = 0, Optional ByVal nSource As Long = 0, _
    Optional ByVal sSourceName As String = "") As Long
Dim sKey As String, bTrunc As Boolean, i As Long, nCap As Long, bRealmWide As Boolean
On Error GoTo error:

AddRow = 0
If sText = "" And sEndText = "" Then Exit Function
AddRow = 1

If Len(sText) > 100 Then sText = CutText(sText, 100): bTrunc = True
If Len(sEndText) > 100 Then sEndText = CutText(sEndText, 100): bTrunc = True
If Len(sEffects) > 255 Then sEffects = Left$(sEffects, 255): bTrunc = True

'Rows of one spell (Cast rows; status, incoming and shield rows of a friendly player or item spell) collapse only
'when spell, Msg and EndMsg are all the same (effects merged), so two spells that share a name keep their own rows.
'Other named Cast/Self rows (item damage shields) collapse by name and text. Nameless lines (monster-only sources,
'hostile-spell status text, hits, traps) are realm-wide and collapse by text alone: such a row keeps only the
'effects every source behind it has (CommonEffects), since the line does not say which source printed it.
bRealmWide = False
If nSpell > 0 Then
    sKey = sKind & "#" & nSpell & "|" & sText & "|" & sEndText
ElseIf sKind = "Cast" Or (sKind = "Self" And Not sName = "") Then
    sKey = sKind & "@" & sName & "|" & sText & "|" & sEndText
Else
    sKey = sKind & "|" & sText & "|" & sEndText
    bRealmWide = True
End If

If mdictRows.Exists(sKey) Then
    i = mdictRows.Item(sKey)
    If bRealmWide Then
        mRowEff(i) = CommonEffects(mRowEff(i), sEffects)
        If Not mRowSrc(i) = nSource Then mRowSrc(i) = -1
    Else
        mRowEff(i) = MergeEffects(mRowEff(i), sEffects)
    End If
    If Not mRowName(i) = "" And Not sKind = "Cast" And Not sKind = "Self" Then
        'same death text on differently named monsters: the line is realm-wide, so the row loses its name
        If StrComp(mRowName(i), sName, vbTextCompare) <> 0 Then mRowName(i) = ""
    End If
    Exit Function
End If

If bTrunc Then Call LogWarning("Row truncated: Kind=" & sKind & " Name=" & sName & " Text=" & sText)

If mRowCount > UBound(mRowKind) Then
    nCap = UBound(mRowKind) + 256
    ReDim Preserve mRowKind(nCap)
    ReDim Preserve mRowName(nCap)
    ReDim Preserve mRowMsg(nCap)
    ReDim Preserve mRowEnd(nCap)
    ReDim Preserve mRowEff(nCap)
    ReDim Preserve mRowDrop(nCap)
    ReDim Preserve mRowSpell(nCap)
    ReDim Preserve mRowSrc(nCap)
    ReDim Preserve mRowSrcName(nCap)
End If

i = mRowCount
mRowKind(i) = sKind
mRowName(i) = sName
mRowMsg(i) = sText
mRowEnd(i) = sEndText
mRowEff(i) = sEffects
mRowDrop(i) = False
mRowSpell(i) = nSpell
mRowSrc(i) = nSource
mRowSrcName(i) = sSourceName
mdictRows.Add sKey, i
mRowCount = mRowCount + 1

Exit Function
error:
Call HandleError("AddRow")
mbFailed = True
End Function

'union of two comma lists: order of first appearance, no blanks, no duplicates
Private Function MergeEffects(ByVal sA As String, ByVal sB As String) As String
Dim sParts() As String, sOut As String, sID As String, x As Long
On Error GoTo error:

sOut = ""
sParts = Split(sA & "," & sB, ",")
For x = 0 To UBound(sParts)
    sID = Trim$(sParts(x))
    If Not sID = "" Then
        If InStr(1, "," & sOut & ",", "," & sID & ",", vbBinaryCompare) = 0 Then
            If Not sOut = "" Then sOut = sOut & ","
            sOut = sOut & sID
        End If
    End If
Next x

MergeEffects = sOut

Exit Function
error:
Call HandleError("MergeEffects")
mbFailed = True
End Function

'Effects of a realm-wide row that several sources print: the effects both lists have (in the order of sA), plus
'every marker of either list. A marker says what kind of line it can be, not what it does: Fail, Trap, Disarm,
'Monster, Death. So "You feel unlucky!" (curse; wrathful curse adds Held and Mute) gets no Held.
Private Function CommonEffects(ByVal sA As String, ByVal sB As String) As String
Dim sParts() As String, sOut As String, sID As String, x As Long
On Error GoTo error:

sOut = ""
sParts = Split(sA, ",")
For x = 0 To UBound(sParts)
    sID = Trim$(sParts(x))
    If Not sID = "" Then
        If IsEffectMarker(sID) Or InStr(1, "," & sB & ",", "," & sID & ",", vbBinaryCompare) > 0 Then
            If InStr(1, "," & sOut & ",", "," & sID & ",", vbBinaryCompare) = 0 Then
                If Not sOut = "" Then sOut = sOut & ","
                sOut = sOut & sID
            End If
        End If
    End If
Next x

sParts = Split(sB, ",")
For x = 0 To UBound(sParts)
    sID = Trim$(sParts(x))
    If IsEffectMarker(sID) Then
        If InStr(1, "," & sOut & ",", "," & sID & ",", vbBinaryCompare) = 0 Then
            If Not sOut = "" Then sOut = sOut & ","
            sOut = sOut & sID
        End If
    End If
Next x

'one source makes it too dark to see (Blinded), the other only darkens (Darkness): the line still means it is dark
If InStr(1, "," & sOut & ",", ",Blinded,", vbBinaryCompare) = 0 And InStr(1, "," & sOut & ",", ",Darkness,", vbBinaryCompare) = 0 Then
    If (InStr(1, "," & sA & ",", ",Blinded,", vbBinaryCompare) > 0 And InStr(1, "," & sB & ",", ",Darkness,", vbBinaryCompare) > 0) Or _
        (InStr(1, "," & sA & ",", ",Darkness,", vbBinaryCompare) > 0 And InStr(1, "," & sB & ",", ",Blinded,", vbBinaryCompare) > 0) Then
        If Not sOut = "" Then sOut = sOut & ","
        sOut = sOut & "Darkness"
    End If
End If

CommonEffects = sOut

Exit Function
error:
Call HandleError("CommonEffects")
mbFailed = True
End Function

Private Function IsEffectMarker(ByVal sID As String) As Boolean
On Error GoTo error:

Select Case sID
    Case "Fail", "Trap", "Disarm", "Monster", "Death": IsEffectMarker = True
    Case Else: IsEffectMarker = False
End Select

Exit Function
error:
Call HandleError("IsEffectMarker")
mbFailed = True
End Function

'sText cut to nLen characters without splitting a token: a cut inside "{...}" ends before the "{"
Private Function CutText(ByVal sText As String, ByVal nLen As Long) As String
Dim nOpen As Long
On Error GoTo error:

CutText = sText
If Len(sText) <= nLen Then Exit Function

CutText = Left$(sText, nLen)
nOpen = InStrRev(CutText, "{")
If nOpen > 0 Then
    If InStr(nOpen, CutText, "}", vbBinaryCompare) = 0 Then CutText = Left$(CutText, nOpen - 1)
End If
CutText = RTrim$(CutText)

Exit Function
error:
Call HandleError("CutText")
CutText = Left$(sText, nLen)
End Function

'stores the same row once per name, all for spell nSpell; returns 1 when the line is exportable
Private Function AddRowEach(sNames() As String, ByVal nNames As Long, ByVal nSpell As Long, ByVal sKind As String, _
    ByVal sText As String, ByVal sEndText As String, ByVal sEffects As String) As Long
Dim x As Long
On Error GoTo error:

AddRowEach = 0
For x = 0 To nNames - 1
    If AddRow(sNames(x), sKind, sText, sEndText, sEffects, nSpell) = 1 Then AddRowEach = 1
    If mbFailed Then Exit For
Next x

Exit Function
error:
Call HandleError("AddRowEach")
mbFailed = True
End Function

'Drops each nameless Self row that is a "you"-twin of a {target} row (a client reads {target} as "you"/"your" for the
'player), merging its effects into that row, then writes every surviving row once with IDs 1, 2, 3...
'A row without a name is named by its text.
'Name for a row that has no source name: the line itself, minus the parts that carry no identity
'(leading "The {source}['s] " / "{source}['s] ", trailing " for {dmg} damage!" / " {dmg} damage!" / " {dmg} hit points!",
'and any "{target}'s " / "{target} "). Falls back to the untouched line if nothing would be left.
Private Function CleanName(ByVal sLine As String) As String
Dim s As String
On Error GoTo error:

s = sLine
If Left$(s, 15) = "The {source}'s " Then
    s = Mid$(s, 16)
ElseIf Left$(s, 13) = "The {source} " Then
    s = Mid$(s, 14)
ElseIf Left$(s, 11) = "{source}'s " Then
    s = Mid$(s, 12)
ElseIf Left$(s, 9) = "{source} " Then
    s = Mid$(s, 10)
End If
If Right$(s, 18) = " for {dmg} damage!" Then
    s = Left$(s, Len(s) - 18)
ElseIf Right$(s, 14) = " {dmg} damage!" Then
    s = Left$(s, Len(s) - 14)
ElseIf Right$(s, 18) = " {dmg} hit points!" Then
    s = Left$(s, Len(s) - 18)
End If
s = Replace(s, "{target}'s ", "")
s = Replace(s, "{target} ", "")
s = Trim$(s)
If s = "" Then s = sLine
CleanName = s

Exit Function
error:
Call HandleError("CleanName")
mbFailed = True
CleanName = sLine
End Function

Private Sub FinalizeRows(rs As DAO.Recordset)
Dim dictYou As Scripting.Dictionary, sVariant As String, sName As String, dictSpellStatus As Scripting.Dictionary
Dim i As Long, j As Long, nID As Long
On Error GoTo error:

frmMME_Export.lblPanel(1).Caption = "Messages: writing ..."

Set dictYou = New Scripting.Dictionary
dictYou.CompareMode = vbBinaryCompare

For i = 0 To mRowCount - 1
    If Not mRowKind(i) = "Self" And mRowEnd(i) = "" Then
        If InStr(1, mRowMsg(i), "{target}", vbBinaryCompare) > 0 Then
            sVariant = Replace(Replace(mRowMsg(i), "{target}'s", "your"), "{target}", "you")
            If Not dictYou.Exists(sVariant) Then dictYou.Add sVariant, i
        End If
    End If
Next i

For i = 0 To mRowCount - 1
    If mRowKind(i) = "Self" And mRowEnd(i) = "" And mRowName(i) = "" Then
        If dictYou.Exists(mRowMsg(i)) Then
            j = dictYou.Item(mRowMsg(i))
            mRowEff(j) = MergeEffects(mRowEff(j), mRowEff(i))
            mRowDrop(i) = True
        End If
    End If
Next i

'status lines that a spell's own row (a friendly player or item spell) holds: a realm-wide row with the same
'lines is printed by that spell too, so it is not the row of one spell
Set dictSpellStatus = New Scripting.Dictionary
dictSpellStatus.CompareMode = vbBinaryCompare
For i = 0 To mRowCount - 1
    If mRowSpell(i) > 0 And mRowKind(i) = "Self" And Not mRowEnd(i) = "" Then
        sVariant = mRowMsg(i) & vbTab & mRowEnd(i)
        If Not dictSpellStatus.Exists(sVariant) Then dictSpellStatus.Add sVariant, i
    End If
Next i

nID = 1
For i = 0 To mRowCount - 1
    If Not mRowDrop(i) Then
        'a realm-wide status row (Self, with an EndMsg) that exactly one named spell prints is that spell's row
        If mRowSpell(i) = 0 And mRowSrc(i) > 0 And mRowKind(i) = "Self" And Not mRowEnd(i) = "" _
            And Not dictSpellStatus.Exists(mRowMsg(i) & vbTab & mRowEnd(i)) Then
            mRowSpell(i) = mRowSrc(i)
            mRowName(i) = mRowSrcName(i)
        End If
        sName = mRowName(i)
        If sName = "" Then sName = CleanName(mRowMsg(i))
        If sName = "" Then sName = CleanName(mRowEnd(i))

        rs.AddNew
        rs.Fields("ID") = nID
        rs.Fields("Name") = IIf(sName = "", Chr(0), CutText(sName, 100))
        rs.Fields("Kind") = Left$(mRowKind(i), 100)
        rs.Fields("Msg") = IIf(mRowMsg(i) = "", Chr(0), Left$(mRowMsg(i), 100))
        rs.Fields("EndMsg") = IIf(mRowEnd(i) = "", Chr(0), Left$(mRowEnd(i), 100))
        rs.Fields("Effects") = IIf(mRowEff(i) = "", Chr(0), Left$(mRowEff(i), 255))
        rs.Fields("Spell") = mRowSpell(i)
        rs.Update

        If nID Mod 100 = 0 Then frmMME_Export.lblPanel(1).Caption = "Messages: writing (" & nID & ")"
        nID = nID + 1
        If Not bUseCPU Then DoEvents
    End If
Next i

Set dictYou = Nothing

Exit Sub
error:
Call HandleError("FinalizeRows")
Set dictYou = Nothing
mbFailed = True
End Sub

'---------------------------------------------------------------------------
' Pass 0: items (spells learnable from items, spells cast by items)
'---------------------------------------------------------------------------

'dictItemCast: gets the numbers (as strings) of the spells items cast, when used or on hit
Private Sub ExportItemScan(dictLearn As Scripting.Dictionary, dictItemCast As Scripting.Dictionary, ByRef bStop As Boolean)
Dim nStatus As Integer, nCount As Long, x As Integer
Dim sItem As String, sKey As String, sCur As String
Dim sUse As String, sHit As String, sParts() As String
On Error GoTo error:

frmMME_Export.lblPanel(0).Caption = "w" & strDatCallLetters & "item2.dat"
frmMME_Export.lblPanel(1).Caption = "Messages: items ..."

nStatus = BTRCALL(BGETFIRST, ItemPosBlock, Itemdatabuf, Len(Itemdatabuf), ByVal ItemKeyBuffer, KEY_BUF_LEN, 0)
If nStatus <> 0 And nStatus <> 9 Then Call LogWarning("Items: could not get first record: " & BtrieveErrorCode(nStatus, True))

Do While nStatus = 0 And bStop = False And mbFailed = False
    ItemRowToStruct Itemdatabuf.buf

    nCount = nCount + 1
    If nCount Mod 25 = 0 Then frmMME_Export.lblPanel(1).Caption = "Messages: items (" & nCount & ")"

    sItem = RTrim(ClipNull(Itemrec.Name))
    For x = 0 To 19
        Select Case Itemrec.AbilityA(x)
            Case 42: 'learn spell
                If Itemrec.AbilityB(x) > 0 Then
                    sKey = CStr(Itemrec.AbilityB(x))
                    If Not dictLearn.Exists(sKey) Then dictLearn.Add sKey, True
                End If
            Case 137: 'damage shield message (ShockMsg)
                If Itemrec.AbilityB(x) > 1 And Not sItem = "" Then
                    sKey = CStr(Itemrec.AbilityB(x))
                    If mdictItemShield.Exists(sKey) Then
                        sCur = mdictItemShield.Item(sKey)
                        If InStr(1, "|" & sCur & "|", "|" & sItem & "|", vbBinaryCompare) = 0 Then
                            mdictItemShield.Item(sKey) = sCur & "|" & sItem
                        End If
                    Else
                        mdictItemShield.Add sKey, sItem
                    End If
                End If
        End Select
    Next x

    'spells the item casts when used, and on hit (the "<spell>:<chance>" pairs give the spell before the ":")
    Call ItemSpellLists(sUse, sHit)
    If Not sUse = "" Then
        sParts = Split(sUse, "|")
        For x = 0 To UBound(sParts)
            If Not dictItemCast.Exists(sParts(x)) Then dictItemCast.Add sParts(x), True
        Next x
    End If
    If Not sHit = "" Then
        sParts = Split(sHit, "|")
        For x = 0 To UBound(sParts)
            sKey = Split(sParts(x), ":")(0)
            If Not dictItemCast.Exists(sKey) Then dictItemCast.Add sKey, True
        Next x
    End If

    nStatus = BTRCALL(BGETNEXT, ItemPosBlock, Itemdatabuf, Len(Itemdatabuf), ByVal ItemKeyBuffer, KEY_BUF_LEN, 0)
    If Not bUseCPU Then DoEvents
Loop

Exit Sub
error:
Call HandleError("ExportItemScan")
mbFailed = True
End Sub

'Decodes the current Itemrec's spells. CastsSp (43) is cast when the item is used, unless a %Spell (114) comes before
'it: then it is the spell cast on hit ("the spell cast is specified by the NEXT CastsSp", ability list) and the
'%Spell value is its chance. sUse = "|" list of spell numbers, sHit = "|" list of "<spell>:<chance>", both in slot
'order without repeats; "" when none. Also used by the Items export (an item with a use spell gets a UseCode).
Public Sub ItemSpellLists(ByRef sUse As String, ByRef sHit As String)
Dim x As Integer, bPending As Boolean, nChance As Integer, sEntry As String
On Error GoTo error:

sUse = ""
sHit = ""
bPending = False
For x = 0 To 19
    Select Case Itemrec.AbilityA(x)
        Case 114: '%Spell: the next CastsSp is cast on hit
            bPending = True
            nChance = Itemrec.AbilityB(x)
        Case 43: 'CastsSp
            If bPending Then
                bPending = False
                If Itemrec.AbilityB(x) > 0 Then
                    sEntry = Itemrec.AbilityB(x) & ":" & nChance
                    If InStr(1, "|" & sHit & "|", "|" & sEntry & "|", vbBinaryCompare) = 0 Then
                        If Not sHit = "" Then sHit = sHit & "|"
                        sHit = sHit & sEntry
                    End If
                End If
            ElseIf Itemrec.AbilityB(x) > 0 Then
                sEntry = CStr(Itemrec.AbilityB(x))
                If InStr(1, "|" & sUse & "|", "|" & sEntry & "|", vbBinaryCompare) = 0 Then
                    If Not sUse = "" Then sUse = sUse & "|"
                    sUse = sUse & sEntry
                End If
            End If
    End Select
Next x

Exit Sub
error:
Call HandleError("ItemSpellLists")
sUse = ""
sHit = ""
mbFailed = True
End Sub

'A spell an item casts can chain to more spells through EndCast (spell ability 151; CastOnEnd% only sets the chance of
'the next EndCast). The item's user casts those too, so each chained spell counts as item-cast as well (a client
'follows the same chain through the Spells table). Also run on the learnable spells: a player casts the spells their
'own spell chains to (Paradigm Spell.FireEndCast), so those count as player-castable (R2.21).
Private Sub ExpandItemChains(dictItemCast As Scripting.Dictionary)
Dim vRoots As Variant, i As Long, sChain As String, sSpells() As String, x As Long
On Error GoTo error:

If dictItemCast.Count = 0 Then Exit Sub
frmMME_Export.lblPanel(1).Caption = "Messages: spell chains ..."

vRoots = dictItemCast.Keys
For i = 0 To UBound(vRoots)
    sChain = EndCastChain(CLng(vRoots(i)))
    If mbFailed Then Exit Sub
    If Not sChain = "" Then
        sSpells = Split(sChain, "|")
        For x = 0 To UBound(sSpells)
            If Not dictItemCast.Exists(sSpells(x)) Then dictItemCast.Add sSpells(x), True
        Next x
    End If
Next i

Exit Sub
error:
Call HandleError("ExpandItemChains")
mbFailed = True
End Sub

'numbers of the spells reached from nSpell through EndCast, transitively (at most 10 links deep, each spell once,
'nSpell itself left out), as a "|" list; "" when none. Reads Spellrec.
Private Function EndCastChain(ByVal nSpell As Long) As String
Dim dictSeen As Scripting.Dictionary, sFrontier As String, sNext As String, sParts() As String, sKey As String
Dim nKey As Integer, nStatus As Integer, nDepth As Integer, x As Long, y As Integer
On Error GoTo error:

EndCastChain = ""
Set dictSeen = New Scripting.Dictionary
dictSeen.CompareMode = vbBinaryCompare
dictSeen.Add CStr(nSpell), True
sFrontier = CStr(nSpell)

For nDepth = 1 To 10
    sNext = ""
    sParts = Split(sFrontier, "|")
    For x = 0 To UBound(sParts)
        nKey = CInt(sParts(x))
        nStatus = BTRCALL(BGETEQUAL, SpellPosBlock, Spelldatabuf, Len(Spelldatabuf), nKey, Len(nKey), 0)
        If nStatus = 0 Then
            SpellRowToStruct Spelldatabuf.buf
            For y = 0 To 9
                If Spellrec.AbilityA(y) = 151 And Spellrec.AbilityB(y) > 0 Then
                    sKey = CStr(Spellrec.AbilityB(y))
                    If Not dictSeen.Exists(sKey) Then
                        dictSeen.Add sKey, True
                        If Not EndCastChain = "" Then EndCastChain = EndCastChain & "|"
                        EndCastChain = EndCastChain & sKey
                        If Not sNext = "" Then sNext = sNext & "|"
                        sNext = sNext & sKey
                    End If
                End If
            Next y
        End If
    Next x
    If sNext = "" Then Exit For
    sFrontier = sNext
Next nDepth

Set dictSeen = Nothing

Exit Function
error:
Call HandleError("EndCastChain")
Set dictSeen = Nothing
mbFailed = True
EndCastChain = ""
End Function

'---------------------------------------------------------------------------
' Pass 1: rooms (trap rows + room spell list)
'---------------------------------------------------------------------------

Private Sub ExportRoomMessages(dictRoomSpells As Scripting.Dictionary, ByRef bStop As Boolean)
Dim nStatus As Integer, nCount As Long
On Error GoTo error:

frmMME_Export.lblPanel(0).Caption = "w" & strDatCallLetters & "mp002.dat"
frmMME_Export.lblPanel(1).Caption = "Messages: rooms ..."

nStatus = BTRCALL(BGETFIRST, RoomPosBlock, Roomdatabuf, Len(Roomdatabuf), ByVal RoomKeyBuffer, KEY_BUF_LEN, 0)
If nStatus <> 0 And nStatus <> 9 Then Call LogWarning("Rooms: could not get first record: " & BtrieveErrorCode(nStatus, True))

Do While nStatus = 0 And bStop = False And mbFailed = False
    RoomRowToStruct Roomdatabuf.buf

    nCount = nCount + 1
    If nCount Mod 25 = 0 Then frmMME_Export.lblPanel(1).Caption = "Messages: rooms (" & nCount & ")"

    If Not UCase(Left(Roomrec.Name, 11)) = "BUFFER ROOM" Then
        Call ProcessRoom(dictRoomSpells)
    End If

    nStatus = BTRCALL(BGETNEXT, RoomPosBlock, Roomdatabuf, Len(Roomdatabuf), ByVal RoomKeyBuffer, KEY_BUF_LEN, 0)
    If Not bUseCPU Then DoEvents
Loop

If bStop = False And mbFailed = False Then Call DropTriggerDisarm

Exit Sub
error:
Call HandleError("ExportRoomMessages")
mbFailed = True
End Sub

Private Sub ProcessRoom(dictRoomSpells As Scripting.Dictionary)
Dim x As Integer, sSrc As String, sRole As String
On Error GoTo error:

If Roomrec.Spell > 0 Then
    If Not dictRoomSpells.Exists(CStr(Roomrec.Spell)) Then dictRoomSpells.Add CStr(Roomrec.Spell), True
End If

sSrc = "Room " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber
For x = 0 To 9
    sRole = "exit " & x
    If Not Roomrec.RoomExit(x) = 0 Then
        'Para3 is printed when the trap fires on the mover, Para4 when a disarm fails; on a spell trap the stock
        'engine swaps the two (Paradigm TrapExit / SpellTrapExit: Para3 messages, Para4 failMessages, both types)
        Select Case Roomrec.RoomType(x)
            Case 9:
                Call TrapRow(Roomrec.Para3(x), sSrc, sRole, False)
                Call TrapRow(Roomrec.Para4(x), sSrc, sRole, True)
            Case 24:
                If mbGmud Then
                    Call TrapRow(Roomrec.Para3(x), sSrc, sRole, False)
                    Call TrapRow(Roomrec.Para4(x), sSrc, sRole, True)
                Else
                    Call TrapRow(Roomrec.Para4(x), sSrc, sRole, False)
                    Call TrapRow(Roomrec.Para3(x), sSrc, sRole, True)
                End If
                Call AddSelfCast(Roomrec.Para1(x), "Trap")    'spell trap: cast on the mover
            Case 22:
                Call AddSelfCast(Roomrec.Para1(x), "")        'cast exit: spells before / after the move
                Call AddSelfCast(Roomrec.Para2(x), "")
        End Select
    End If
Next x

Exit Sub
error:
Call HandleError("ProcessRoom")
mbFailed = True
End Sub

'records a spell the player ends up casting on themselves; "Trap" wins over ""
Private Sub AddSelfCast(ByVal nSpell As Long, ByVal sTag As String)
Dim sKey As String
On Error GoTo error:

If nSpell <= 0 Then Exit Sub
sKey = CStr(nSpell)
If mdictSelfCast.Exists(sKey) Then
    If sTag = "Trap" Then mdictSelfCast.Item(sKey) = "Trap"
Else
    mdictSelfCast.Add sKey, sTag
End If

Exit Sub
error:
Call HandleError("AddSelfCast")
mbFailed = True
End Sub

'trap trigger / disarm-fail line 1: Self, nameless, Damage,Trap; the disarm-fail line adds Disarm, unless it is also
'a trigger line (DropTriggerDisarm)
Private Sub TrapRow(ByVal nMsg As Long, ByVal sSrc As String, ByVal sRole As String, ByVal bDisarm As Boolean)
Dim sRaw As String, sText As String, bFlag As Boolean
On Error GoTo error:

If nMsg <= 1 Then Exit Sub
sRaw = ReadMsgLine(nMsg, 1, sSrc, sRole)
If sRaw = "" Then Exit Sub

bFlag = False
sText = NormalizeWith(sRaw, "", bFlag)
If bFlag Then Call LogUnmatched(sSrc & " " & sRole & " line 1", sRaw)
Call LogDmgAsName(sSrc & " " & sRole & " line 1", sText, sRaw)
Call AddRow("", "Self", sText, "", IIf(bDisarm, "Damage,Trap,Disarm", "Damage,Trap"))
If Not bDisarm And Not sText = "" Then
    If Len(sText) > 100 Then sText = CutText(sText, 100)    'as AddRow keys it
    If Not mdictTrapTrigger.Exists(sText) Then mdictTrapTrigger.Add sText, True
End If

Exit Sub
error:
Call HandleError("TrapRow")
mbFailed = True
End Sub

'A failed-disarm line that is also the line some trap prints when it fires on the mover loses Disarm: the row
'alone cannot tell the two apart, and a client that just sent a disarm knows it failed (R2.20).
Private Sub DropTriggerDisarm()
Dim vKey As Variant, sKey As String, i As Long
On Error GoTo error:

For Each vKey In mdictTrapTrigger.Keys
    sKey = "Self|" & CStr(vKey) & "|"
    If mdictRows.Exists(sKey) Then
        i = mdictRows.Item(sKey)
        mRowEff(i) = DropEffect(mRowEff(i), "Disarm")
    End If
Next vKey

Exit Sub
error:
Call HandleError("DropTriggerDisarm")
mbFailed = True
End Sub

'a comma list without one entry
Private Function DropEffect(ByVal sList As String, ByVal sID As String) As String
Dim sParts() As String, sOut As String, x As Long
On Error GoTo error:

sOut = ""
sParts = Split(sList, ",")
For x = 0 To UBound(sParts)
    If Not Trim$(sParts(x)) = "" And Not Trim$(sParts(x)) = sID Then
        If Not sOut = "" Then sOut = sOut & ","
        sOut = sOut & Trim$(sParts(x))
    End If
Next x
DropEffect = sOut

Exit Function
error:
Call HandleError("DropEffect")
mbFailed = True
End Function

'---------------------------------------------------------------------------
' Pass 2: spells
'---------------------------------------------------------------------------

Private Sub ExportSpellMessages(dictRoomSpells As Scripting.Dictionary, dictLearn As Scripting.Dictionary, dictItemCast As Scripting.Dictionary, ByRef bStop As Boolean)
Dim nStatus As Integer, nCount As Long
On Error GoTo error:

frmMME_Export.lblPanel(0).Caption = "w" & strDatCallLetters & "spel2.dat"
frmMME_Export.lblPanel(1).Caption = "Messages: spells ..."

nStatus = BTRCALL(BGETFIRST, SpellPosBlock, Spelldatabuf, Len(Spelldatabuf), ByVal SpellKeyBuffer, KEY_BUF_LEN, 0)
If nStatus <> 0 And nStatus <> 9 Then Call LogWarning("Spells: could not get first record: " & BtrieveErrorCode(nStatus, True))

Do While nStatus = 0 And bStop = False And mbFailed = False
    SpellRowToStruct Spelldatabuf.buf

    nCount = nCount + 1
    If nCount Mod 25 = 0 Then frmMME_Export.lblPanel(1).Caption = "Messages: spells (" & nCount & ")"

    Call ProcessSpell(dictRoomSpells, dictLearn, dictItemCast)

    nStatus = BTRCALL(BGETNEXT, SpellPosBlock, Spelldatabuf, Len(Spelldatabuf), ByVal SpellKeyBuffer, KEY_BUF_LEN, 0)
    If Not bUseCPU Then DoEvents
Loop

Exit Sub
error:
Call HandleError("ExportSpellMessages")
mbFailed = True
End Sub

Private Sub ProcessSpell(dictRoomSpells As Scripting.Dictionary, dictLearn As Scripting.Dictionary, dictItemCast As Scripting.Dictionary)
Dim sName As String, sSrc As String, sEffects As String, sKey As String
Dim sTargetTok As String, sSelfNames() As String, nSelfSpell As Long, bFriendly As Boolean
Dim nDur As Integer, bShort As Boolean, bPlayer As Boolean, bItem As Boolean, bArea As Boolean, nRows As Long, nCast As Long, bStdCast As Boolean
Dim nDesc As Long, nConf As Long, nShock As Long
Dim sDesc3 As String, sConf1 As String, bMergeFail As Boolean
On Error GoTo error:

sName = RTrim(ClipNull(Spellrec.Name))
sKey = CStr(Spellrec.Number)
nDur = Spellrec.duration
If mbGmud Then
    bShort = (Spellrec.MsgStyle = 1)
Else
    bShort = ((Spellrec.MsgStyle And 1) = 1)
End If
sSrc = "Spell " & Spellrec.Number & " (" & sName & ")"

'player-castable: learnable somewhere in the realm (books, trainers, textblocks, items). Without cross-reference
'data a magery type is the best guess, but realms keep monster-only spells with a magery type too.
If mbHaveLearnable Then
    bPlayer = dictLearn.Exists(sKey)
Else
    bPlayer = (Spellrec.MageryA > 0) Or dictLearn.Exists(sKey)
End If
'kai spells with a level are learned without a teacher by the classes that use kai, unless the realm turned that
'off; MME counts them the same way (Magery 5, ReqLevel > 0, Info.DisableKai = 0)
If Not bPlayer And Spellrec.MageryA = 5 And Spellrec.Level > 0 And Not mbNoKai Then bPlayer = True
bItem = dictItemCast.Exists(sKey)

Select Case Spellrec.Target
    Case 3, 9, 10, 11, 12, 13:
        bArea = True
    Case Else:
        bArea = False
End Select
If bArea Then
    sTargetTok = ""
Else
    sTargetTok = "{target}"
End If

'Cast rows carry the spell's name and number; an item that casts the spell has the number in its cast abilities
'(CastsSp, %Spell), so the rows are written once per spell, not per item. Lines addressed to the affected player
'get the name and number only when the player can be the one affected by their own spell or item (self/friendly
'target types); hostile-spell status text is seen only by the enemy, so it is a realm-wide line and gets neither (one row
'per distinct text). A spell with a blank name gets no number on those lines either.
Select Case Spellrec.Target
    Case 0, 1, 2, 6, 13:
        bFriendly = True
    Case Else:
        bFriendly = False
End Select
ReDim sSelfNames(0)
sSelfNames(0) = ""
nSelfSpell = 0
If bFriendly And (bPlayer Or bItem) And Not sName = "" Then
    sSelfNames(0) = sName
    nSelfSpell = Spellrec.Number
End If

nDesc = SpellAbilityValue(115)
nConf = SpellAbilityValue(101)
nShock = SpellAbilityValue(137)
sEffects = SpellEffects(nDur, dictRoomSpells.Exists(sKey))

'a ConfuseMsg identical to the status text merges into the status row as Fail
sDesc3 = ""
If nDesc > 1 Then sDesc3 = ReadMsgLine(nDesc, 3, sSrc, "desc")
sConf1 = ""
If nConf > 1 Then sConf1 = ReadMsgLine(nConf, 1, sSrc, "confuse")
bMergeFail = False
If Not Trim(sConf1) = "" Then
    If Trim(sConf1) = Trim(sDesc3) Then bMergeFail = True
End If

nRows = 0
nRows = nRows + SpellStatusRow(sSelfNames(0), nSelfSpell, sName, sSrc, nDesc, sDesc3, sEffects, bMergeFail)
If Not bMergeFail Then nRows = nRows + SpellFailRow(sSrc, sConf1)
If bPlayer Or bItem Then
    nCast = SpellCastRow(sName, sSrc, bShort, sTargetTok, sEffects, bStdCast)
    'cast line empty or in a standard form: the start line confirms the cast too
    If bStdCast Then nCast = nCast + SpellStartRow(sName, sSrc, sTargetTok, sEffects)
    nRows = nRows + nCast
ElseIf mdictSelfCast.Exists(sKey) Then
    nRows = nRows + SpellSelfCastRow(sName, sSrc, bShort, sTargetTok, sEffects, mdictSelfCast.Item(sKey))
End If
nRows = nRows + SpellIncomingRow(sSelfNames(0), nSelfSpell, sName, sSrc, nDesc, bShort, sEffects)
nRows = nRows + SpellShieldRows(sSelfNames, 1, nSelfSpell, sSrc, nShock)

If sName = "" And nRows > 0 Then Call LogWarning("Spell " & Spellrec.Number & ": blank spell name")

Exit Sub
error:
Call HandleError("ProcessSpell")
mbFailed = True
End Sub

'DescMsg (115): Msg = line 3, EndMsg = line 1; Kind Self, named sRowName, for spell nSpell. A realm-wide row (nSpell 0)
'notes the spell as its source, so it carries the spell's number and name if no other spell prints the same lines.
Private Function SpellStatusRow(ByVal sRowName As String, ByVal nSpell As Long, ByVal sName As String, ByVal sSrc As String, _
    ByVal nDesc As Long, ByVal sRaw3 As String, ByVal sEffects As String, ByVal bMergeFail As Boolean) As Long
Dim sRaw1 As String, sText As String, sEnd As String, bFlag As Boolean
On Error GoTo error:

SpellStatusRow = 0
If nDesc <= 1 Then Exit Function

sRaw1 = ReadMsgLine(nDesc, 1, sSrc, "desc")
If sRaw3 = "" And sRaw1 = "" Then Exit Function

bFlag = False
sText = NormalizeWith(sRaw3, "", bFlag)
If bFlag Then Call LogUnmatched(sSrc & " desc line 3", sRaw3)
Call LogDmgAsName(sSrc & " desc line 3", sText, sRaw3)

bFlag = False
sEnd = NormalizeWith(sRaw1, sName, bFlag)
If bFlag Then Call LogUnmatched(sSrc & " desc line 1", sRaw1)
Call LogDmgAsName(sSrc & " desc line 1", sEnd, sRaw1)

If bMergeFail Then Call AddEffect(sEffects, "Fail")
If nSpell = 0 And Not sName = "" Then
    SpellStatusRow = AddRow(sRowName, "Self", sText, sEnd, sEffects, nSpell, Spellrec.Number, sName)
Else
    SpellStatusRow = AddRow(sRowName, "Self", sText, sEnd, sEffects, nSpell)
End If

Exit Function
error:
Call HandleError("SpellStatusRow")
mbFailed = True
End Function

'ConfuseMsg (101) line 1, not merged into the status row: Self, nameless, Fail only
Private Function SpellFailRow(ByVal sSrc As String, ByVal sRaw As String) As Long
Dim sText As String, bFlag As Boolean
On Error GoTo error:

SpellFailRow = 0
If Trim(sRaw) = "" Then Exit Function

bFlag = False
sText = NormalizeWith(sRaw, "", bFlag)
If bFlag Then Call LogUnmatched(sSrc & " confuse line 1", sRaw)
Call LogDmgAsName(sSrc & " confuse line 1", sText, sRaw)
SpellFailRow = AddRow("", "Self", sText, "", "Fail")

Exit Function
error:
Call HandleError("SpellFailRow")
mbFailed = True
End Function

'CastMsgB line 1 (what the caster sees); only for player-castable or item-cast spells. The line goes under the
'spell's name and number, standard form or not, so a client can tie it to the spell and, through the item's cast
'abilities, to the items that cast it; except a "You cast/invoke/sing ..." line without an amount that names the
'spell itself, which a client reads by the spell name. bStandard returns True when the line is empty or one of the
'engine's standard forms (the start line is then exported as well, see SpellStartRow).
Private Function SpellCastRow(ByVal sName As String, ByVal sSrc As String, ByVal bShort As Boolean, _
    ByVal sTargetTok As String, ByVal sEffects As String, ByRef bStandard As Boolean) As Long
Dim sRaw As String, sText As String, sList As String, bFlag As Boolean
On Error GoTo error:

SpellCastRow = 0
bStandard = True
If Spellrec.CastMsgB <= 1 Then Exit Function

sRaw = ReadMsgLine(Spellrec.CastMsgB, 1, sSrc, "cast")
If sRaw = "" Then Exit Function

If bShort Then
    sList = sTargetTok & "|{dmg}"
Else
    sList = sName & "|" & sTargetTok & "|{dmg}"
End If
bFlag = False
sText = NormalizeWith(sRaw, sList, bFlag)
If sText = "" Then Exit Function

If InStr(1, sText, "{dmg}", vbBinaryCompare) = 0 Then
    bStandard = IsStandardForm(mReP7, sText)
    If bStandard And Not Trim(sName) = "" Then
        'names the spell itself (the whole name, not part of a longer word): no row
        If HasWord(sText, Trim(sName)) Then Exit Function
    End If
Else
    bStandard = IsStandardForm(mReP1, sText) Or IsStandardForm(mReP3, sText) Or IsStandardForm(mReP4, sText)
End If

If bFlag Then Call LogUnmatched(sSrc & " cast line 1", sRaw)
Call LogDmgAsName(sSrc & " cast line 1", sText, sRaw)
SpellCastRow = AddRow(sName, "Cast", sText, "", sEffects, Spellrec.Number)

Exit Function
error:
Call HandleError("SpellCastRow")
mbFailed = True
End Function

'StartMsg (120) line 1: shown to the caster once the spell has landed (Paradigm Spell.cs), every %s = the target.
'Used only when the cast line itself is empty or standard; Kind Cast, under the spell's name and number.
Private Function SpellStartRow(ByVal sName As String, ByVal sSrc As String, ByVal sTargetTok As String, _
    ByVal sEffects As String) As Long
Dim nStart As Long, sRaw As String, sText As String, bFlag As Boolean
On Error GoTo error:

SpellStartRow = 0
nStart = SpellAbilityValue(120)
If nStart <= 1 Then Exit Function

sRaw = ReadMsgLine(nStart, 1, sSrc, "start")
If sRaw = "" Then Exit Function

bFlag = False
sText = NormalizeWith(sRaw, sTargetTok & "|" & sTargetTok, bFlag)
If sText = "" Then Exit Function
If IsStandardForm(mReP7, sText) Then Exit Function

If bFlag Then Call LogUnmatched(sSrc & " start line 1", sRaw)
Call LogDmgAsName(sSrc & " start line 1", sText, sRaw)
SpellStartRow = AddRow(sName, "Cast", sText, "", sEffects, Spellrec.Number)

Exit Function
error:
Call HandleError("SpellStartRow")
mbFailed = True
End Function

'CastMsgB line 1 of a spell the player casts without choosing it (textblock, cast exit, spell-trap exit): the
'player is the caster, so this is the line they see. Self, nameless, only when the spell does something a
'client tracks (damage, healing, an ailment...). Spell traps add Trap. Monster/item target types never reach
'the player (Paradigm TextBlockPart.cs "cast").
Private Function SpellSelfCastRow(ByVal sName As String, ByVal sSrc As String, ByVal bShort As Boolean, _
    ByVal sTargetTok As String, ByVal sEffects As String, ByVal sTag As String) As Long
Dim sRaw As String, sText As String, sList As String, sEff As String, bFlag As Boolean
On Error GoTo error:

SpellSelfCastRow = 0
If Spellrec.CastMsgB <= 1 Then Exit Function
If Spellrec.Target = 4 Or Spellrec.Target = 7 Then Exit Function

sEff = Replace(Replace(sEffects, ",RoomSpell", ""), "RoomSpell", "")
If sEff = "" Then Exit Function
If sTag = "Trap" Then Call AddEffect(sEff, "Trap")

sRaw = ReadMsgLine(Spellrec.CastMsgB, 1, sSrc, "cast")
If sRaw = "" Then Exit Function

If bShort Then
    sList = sTargetTok & "|{dmg}"
Else
    sList = sName & "|" & sTargetTok & "|{dmg}"
End If
bFlag = False
sText = NormalizeWith(sRaw, sList, bFlag)
If sText = "" Then Exit Function

If IsStandardForm(mReP7, sText) Then Exit Function
If IsStandardForm(mReP1, sText) Then Exit Function
If IsStandardForm(mReP3, sText) Then Exit Function
If IsStandardForm(mReP4, sText) Then Exit Function

If bFlag Then Call LogUnmatched(sSrc & " cast line 1 (self-cast)", sRaw)
Call LogDmgAsName(sSrc & " cast line 1 (self-cast)", sText, sRaw)
SpellSelfCastRow = AddRow("", "Self", sText, "", sEff)

Exit Function
error:
Call HandleError("SpellSelfCastRow")
mbFailed = True
End Function

'CastMsgB line 2 (what the target sees): Self, named sRowName, for spell nSpell
Private Function SpellIncomingRow(ByVal sRowName As String, ByVal nSpell As Long, ByVal sName As String, ByVal sSrc As String, _
    ByVal nDesc As Long, ByVal bShort As Boolean, ByVal sEffects As String) As Long
Dim sRaw As String, sText As String, sList As String, bFlag As Boolean, bExport As Boolean, bFlag2 As Boolean
On Error GoTo error:

SpellIncomingRow = 0
If Spellrec.CastMsgB <= 1 Then Exit Function

sRaw = ReadMsgLine(Spellrec.CastMsgB, 2, sSrc, "cast")
If sRaw = "" Then Exit Function

'GreaterMUD (Paradigm) always passes caster, spell, value to line 2
If mbGmud Or Not bShort Then
    sList = "{source}|" & sName & "|{dmg}"
Else
    sList = "{dmg}"
End If
bFlag = False
sText = NormalizeWith(sRaw, sList, bFlag)

bExport = False
If InStr(1, sText, "{dmg}", vbBinaryCompare) > 0 Then
    bExport = True
    If IsStandardForm(mReP2, sText) Then bExport = False
    If IsStandardForm(mReP3, sText) Then bExport = False
    If IsStandardForm(mReP4, sText) Then bExport = False
End If
If bExport = False And nDesc <= 1 Then
    If SpellHasStatusAbility() Then bExport = True
End If
If bExport = False And nDesc > 1 And InStr(1, sText, "{dmg}", vbBinaryCompare) = 0 Then
    'a status text (printed right after this line) plus a wear-off text already show the effect starting and
    'ending; when the status message lacks either one, this line is the client's only sign of the effect
    '(as the status row has them, normalized: a line of placeholders only is no text)
    bFlag2 = False
    If NormalizeWith(ReadMsgLine(nDesc, 3, sSrc, "desc"), "", bFlag2) = "" Then bExport = True
    If NormalizeWith(ReadMsgLine(nDesc, 1, sSrc, "desc"), sName, bFlag2) = "" Then bExport = True
End If
If bExport = False Then Exit Function

If bFlag Then Call LogUnmatched(sSrc & " cast line 2", sRaw)
Call LogDmgAsName(sSrc & " cast line 2", sText, sRaw)
SpellIncomingRow = AddRow(sRowName, "Self", sText, "", sEffects, nSpell)

Exit Function
error:
Call HandleError("SpellIncomingRow")
mbFailed = True
End Function

'Item damage shields (item ability 137): line 1 of the ShockMsg (the wearer hits back), one row per item name.
'Line 2 is what the wearer's attacker sees, never the wearer, so it is left out.
Private Sub ExportItemShieldRows()
Dim vKey As Variant, sNames() As String, nNames As Long
On Error GoTo error:

frmMME_Export.lblPanel(1).Caption = "Messages: item shields ..."

For Each vKey In mdictItemShield.Keys
    sNames = Split(mdictItemShield.Item(vKey), "|")
    nNames = UBound(sNames) + 1
    Call SpellShieldRows(sNames, nNames, 0, "Item shield message " & vKey & " (" & mdictItemShield.Item(vKey) & ")", CLng(vKey), True)
    If mbFailed Then Exit For
Next vKey

Exit Sub
error:
Call HandleError("ExportItemShieldRows")
mbFailed = True
End Sub

'ShockMsg (137 on a spell or an item): line 1 (shield owner) and line 2 (attacker hit by the shield);
'Self, Damage,DamageShield, once per name, for spell nSpell (0 for items)
Private Function SpellShieldRows(sNames() As String, ByVal nNames As Long, ByVal nSpell As Long, ByVal sSrc As String, _
    ByVal nShock As Long, Optional ByVal bOwnerOnly As Boolean = False) As Long
Dim sRaw As String, sText As String, bFlag As Boolean, nRows As Long
On Error GoTo error:

SpellShieldRows = 0
If nShock <= 1 Then Exit Function

sRaw = ReadMsgLine(nShock, 1, sSrc, "shock")
If Not sRaw = "" Then
    bFlag = False
    sText = NormalizeWith(sRaw, "{attacker}|{dmg}", bFlag)
    If Not (IsStandardForm(mReP3, sText) Or IsStandardForm(mReP4, sText)) Then
        If bFlag Then Call LogUnmatched(sSrc & " shock line 1", sRaw)
        Call LogDmgAsName(sSrc & " shock line 1", sText, sRaw)
        nRows = nRows + AddRowEach(sNames, nNames, nSpell, "Self", sText, "", "Damage,DamageShield")
    End If
End If

If bOwnerOnly Then
    SpellShieldRows = nRows
    Exit Function
End If

sRaw = ReadMsgLine(nShock, 2, sSrc, "shock")
If Not sRaw = "" Then
    bFlag = False
    sText = NormalizeWith(sRaw, "{dmg}", bFlag)
    If Not (IsStandardForm(mReP3, sText) Or IsStandardForm(mReP4, sText)) Then
        If bFlag Then Call LogUnmatched(sSrc & " shock line 2", sRaw)
        Call LogDmgAsName(sSrc & " shock line 2", sText, sRaw)
        nRows = nRows + AddRowEach(sNames, nNames, nSpell, "Self", sText, "", "Damage,DamageShield")
    End If
End If

SpellShieldRows = nRows

Exit Function
error:
Call HandleError("SpellShieldRows")
mbFailed = True
End Function

'---------------------------------------------------------------------------
' Spell ability helpers (read the current Spellrec)
'---------------------------------------------------------------------------

Private Function SpellHasAbil(ByVal nAbil As Integer) As Boolean
Dim x As Integer
On Error GoTo error:

SpellHasAbil = False
For x = 0 To 9
    If Spellrec.AbilityA(x) = nAbil Then
        SpellHasAbil = True
        Exit Function
    End If
Next x

Exit Function
error:
Call HandleError("SpellHasAbil")
mbFailed = True
End Function

'value of the first slot holding nAbil, 0 when absent
Private Function SpellAbilityValue(ByVal nAbil As Integer) As Long
Dim x As Integer
On Error GoTo error:

SpellAbilityValue = 0
For x = 0 To 9
    If Spellrec.AbilityA(x) = nAbil Then
        SpellAbilityValue = Spellrec.AbilityB(x)
        Exit Function
    End If
Next x

Exit Function
error:
Call HandleError("SpellAbilityValue")
mbFailed = True
End Function

Private Function SpellHasStatusAbility() As Boolean
On Error GoTo error:

SpellHasStatusAbility = False
If SpellHasAbil(19) Or SpellHasAbil(71) Or SpellHasAbil(107) Or SpellHasAbil(74) Then SpellHasStatusAbility = True
If SpellHasAbil(75) Or SpellHasAbil(60) Or SpellHasAbil(76) Or SpellHasAbil(170) Then SpellHasStatusAbility = True

Exit Function
error:
Call HandleError("SpellHasStatusAbility")
mbFailed = True
End Function

Private Sub AddEffect(ByRef sList As String, ByVal sID As String)
On Error GoTo error:

If Not sList = "" Then sList = sList & ","
sList = sList & sID

Exit Sub
error:
Call HandleError("AddEffect")
mbFailed = True
End Sub

'value of every slot holding nAbil added up (the engine applies the sum), 0 when absent
Private Function SpellAbilitySum(ByVal nAbil As Integer) As Long
Dim x As Integer
On Error GoTo error:

SpellAbilitySum = 0
For x = 0 To 9
    If Spellrec.AbilityA(x) = nAbil Then SpellAbilitySum = SpellAbilitySum + Spellrec.AbilityB(x)
Next x

Exit Function
error:
Call HandleError("SpellAbilitySum")
mbFailed = True
End Function

'the value nAbil takes: the sum of its slots or, when that is 0 and a slot holds 0, the spell's base range (bLow: its
'lowest roll, else its highest). False when the spell lacks the ability or its value is 0 with no slot of 0.
Private Function SpellAbilityRoll(ByVal nAbil As Integer, ByVal bLow As Boolean, ByRef nValue As Long) As Boolean
Dim x As Integer, bZero As Boolean
On Error GoTo error:

SpellAbilityRoll = False
nValue = 0
If Not SpellHasAbil(nAbil) Then Exit Function
nValue = SpellAbilitySum(nAbil)
If nValue = 0 Then
    bZero = False
    For x = 0 To 9
        If Spellrec.AbilityA(x) = nAbil And Spellrec.AbilityB(x) = 0 Then bZero = True
    Next x
    If Not bZero Then Exit Function
    If bLow Then
        If Spellrec.Min < Spellrec.Max Then nValue = Spellrec.Min Else nValue = Spellrec.Max
    Else
        If Spellrec.Min > Spellrec.Max Then nValue = Spellrec.Min Else nValue = Spellrec.Max
    End If
End If
SpellAbilityRoll = True

Exit Function
error:
Call HandleError("SpellAbilityRoll")
mbFailed = True
SpellAbilityRoll = False
End Function

'HPRegen (123) / ManaRgn (145): True when the spell can give some. The values of the slots add up; on the stock engine
'(wccmmud update_dynamic_stats) each slot with 0 adds the spell's rolled value, so on a stock export it counts when
'the fixed slots plus the top of the spell's range, with its level increase, once per slot of 0, are above 0; a range
'that also reaches below 0 included (owner's choice). GreaterMUD (Paradigm) gives nothing for 0.
Private Function SpellRegenGives(ByVal nAbil As Integer) As Boolean
Dim x As Integer, nZero As Long, nTop As Long
On Error GoTo error:

SpellRegenGives = False
nZero = 0
For x = 0 To 9
    If Spellrec.AbilityA(x) = nAbil And Spellrec.AbilityB(x) = 0 Then nZero = nZero + 1
Next x
If nZero = 0 Or mbGmud Then
    If SpellAbilitySum(nAbil) > 0 Then SpellRegenGives = True
Else
    nTop = Spellrec.Max
    If Spellrec.MaxIncrease > 0 And Spellrec.LVLSMaxIncr > 0 Then
        'no level cap: the increase grows with the caster's level, without end
        If Spellrec.LevelCap < 1 Then
            SpellRegenGives = True
            Exit Function
        End If
        nTop = nTop + (CLng(Spellrec.MaxIncrease) * Spellrec.LevelCap) \ Spellrec.LVLSMaxIncr
    End If
    If SpellAbilitySum(nAbil) + nZero * nTop > 0 Then SpellRegenGives = True
End If

Exit Function
error:
Call HandleError("SpellRegenGives")
mbFailed = True
End Function

'nDur only selects the *OverTime variants. The sign of a value counts where the engine reads it (Paradigm
'Spell.cs / Player.cs): Damage (1, 17) with a negative fixed value heals, Heal (18) with a negative value hurts,
'and a negative HPRegen (123), ManaRgn (145) or HealMana (150) takes away instead of giving, so it gets no word.
'0 means the spell's own range on Damage / Heal / HealMana; on the two regenerations see SpellRegenGives.
'Confusion (71) of 100 or more, its lowest roll when 0, also stuns: every command, attack and cast fails (Paradigm
'ActionFigure.CheckConfusion rolls 1-100 against it). Illuminate (13, room 14, target 54) of -999 or less, its
'brightest roll when 0, makes it too dark to see: Blinded; -998 to -1 only darkens: Darkness (owner, R2.21).
Private Function SpellEffects(ByVal nDur As Integer, bRoomSpell As Boolean) As String
Dim s As String, bHurt As Boolean, bMend As Boolean
Dim nVal As Long, nIllu As Variant, bBlind As Boolean, bDark As Boolean
On Error GoTo error:

s = ""
If SpellHasAbil(19) Then Call AddEffect(s, "Poisoned")
If SpellHasAbil(71) Then Call AddEffect(s, "Confused")
If SpellAbilityRoll(71, True, nVal) Then
    If nVal >= 100 Then Call AddEffect(s, "Stunned")
End If
bBlind = SpellHasAbil(107)
bDark = False
For Each nIllu In Array(13, 14, 54)
    If SpellAbilityRoll(CInt(nIllu), False, nVal) Then
        If nVal <= -999 Then bBlind = True
    End If
    If SpellAbilityRoll(CInt(nIllu), True, nVal) Then
        If nVal < 0 Then bDark = True
    End If
Next nIllu
If bBlind Then
    Call AddEffect(s, "Blinded")
ElseIf bDark Then
    Call AddEffect(s, "Darkness")
End If
If SpellHasAbil(74) Or SpellHasAbil(75) Then Call AddEffect(s, "Held")
If SpellHasAbil(60) Then Call AddEffect(s, "Fear")
If SpellHasAbil(76) Then Call AddEffect(s, "Mute")
If SpellHasAbil(170) Then Call AddEffect(s, "Sleep")

bHurt = False
bMend = False
If SpellHasAbil(1) Then
    If SpellAbilitySum(1) < 0 Then bMend = True Else bHurt = True
End If
If SpellHasAbil(17) Then
    If SpellAbilitySum(17) < 0 Then bMend = True Else bHurt = True
End If
If SpellHasAbil(18) Then
    If SpellAbilitySum(18) < 0 Then bHurt = True Else bMend = True
End If

If bHurt Then
    If nDur > 0 Then
        Call AddEffect(s, "DamageOverTime")
    Else
        Call AddEffect(s, "Damage")
    End If
End If
If SpellHasAbil(8) Or SpellHasAbil(175) Then Call AddEffect(s, "Drain")
If bMend Then
    If nDur > 0 Then
        Call AddEffect(s, "HealOverTime")
    Else
        Call AddEffect(s, "Heal")
    End If
End If
If SpellRegenGives(123) Then Call AddEffect(s, "HPRegen")
If SpellRegenGives(145) Then Call AddEffect(s, "ManaRegen")
If SpellHasAbil(150) Then
    If SpellAbilitySum(150) >= 0 Then Call AddEffect(s, "ManaHeal")
End If
If SpellHasAbil(174) Or SpellHasAbil(176) Then Call AddEffect(s, "ManaSteal")
If SpellHasAbil(72) Then Call AddEffect(s, "DamageShield")
If SpellHasAbil(20) Or SpellHasAbil(73) Or SpellHasAbil(81) Or SpellHasAbil(84) Then Call AddEffect(s, "Cure")
If bRoomSpell Then Call AddEffect(s, "RoomSpell")

SpellEffects = s

Exit Function
error:
Call HandleError("SpellEffects")
mbFailed = True
End Function

'---------------------------------------------------------------------------
' Pass 3: monsters
'---------------------------------------------------------------------------

Private Sub ExportMonsterMessages(ByRef bStop As Boolean)
Dim nStatus As Integer, nCount As Long
On Error GoTo error:

frmMME_Export.lblPanel(0).Caption = "w" & strDatCallLetters & "knms2.dat"
frmMME_Export.lblPanel(1).Caption = "Messages: monsters ..."

nStatus = BTRCALL(BGETFIRST, MonsterPosBlock, Monsterdatabuf, Len(Monsterdatabuf), ByVal MonsterKeyBuffer, KEY_BUF_LEN, 0)
If nStatus <> 0 And nStatus <> 9 Then Call LogWarning("Monsters: could not get first record: " & BtrieveErrorCode(nStatus, True))

Do While nStatus = 0 And bStop = False And mbFailed = False
    MonsterRowToStruct Monsterdatabuf.buf

    nCount = nCount + 1
    If nCount Mod 25 = 0 Then frmMME_Export.lblPanel(1).Caption = "Messages: monsters (" & nCount & ")"

    Call ProcessMonster

    nStatus = BTRCALL(BGETNEXT, MonsterPosBlock, Monsterdatabuf, Len(Monsterdatabuf), ByVal MonsterKeyBuffer, KEY_BUF_LEN, 0)
    If Not bUseCPU Then DoEvents
Loop

Exit Sub
error:
Call HandleError("ExportMonsterMessages")
mbFailed = True
End Sub

Private Sub ProcessMonster()
Dim sMon As String, sSrc As String, i As Integer
Dim nDeath As Long, sRaw As String, sText As String, bFlag As Boolean, nExp As Double
On Error GoTo error:

sMon = RTrim(ClipNull(Monsterrec.Name))
sSrc = "Monster " & Monsterrec.Number & " (" & sMon & ")"

For i = 0 To 4
    If Monsterrec.AttackType(i) = 1 And Monsterrec.AttackHitMsg(i) > 1 Then
        Call MonsterHitRows(Monsterrec.AttackHitMsg(i), sSrc, "attack " & i)
    End If
Next i

'death text only for monsters that regenerate or are game-limited and give at least 101 experience
'(v1.11j+: the experience given is the base times the multiplier)
nExp = SLong2ULong(Monsterrec.Experience)
If eDatFileVersion >= v111j Then
    If Monsterrec.ExpMulti > 1 Then nExp = nExp * SLong2ULong(Monsterrec.ExpMulti)
End If
If Not ((Monsterrec.RegenTime > 0 Or Monsterrec.GameLimit > 0) And nExp >= 101) Then Exit Sub

nDeath = Monsterrec.DeathMsg
If nDeath <= 1 And Monsterrec.AttackType(0) = 1 Then nDeath = Monsterrec.AttackHitMsg(0)
If nDeath <= 1 Then Exit Sub

sRaw = ReadMsgLine(nDeath, 3, sSrc, "death")
If sRaw = "" Then Exit Sub

bFlag = False
sText = NormalizeWith(sRaw, "{source}", bFlag)
If bFlag Then Call LogUnmatched(sSrc & " death line 3", sRaw)
Call LogDmgAsName(sSrc & " death line 3", sText, sRaw)
Call AddRow(sMon, "Other", sText, "", "Death")

Exit Sub
error:
Call HandleError("ProcessMonster")
mbFailed = True
End Sub

'AttackHitMsg line 1 = hit on me (Self); line 2 = hit on someone else (Other), each unless standard. The engine
'passes line 2 its amount as text, so a %s there is the amount. When both lines are the same text, the line does
'not say who was hit: it is one Other row (standard as line 1: none).
Private Sub MonsterHitRows(ByVal nMsg As Long, ByVal sSrc As String, ByVal sRole As String)
Dim sRaw1 As String, sRaw2 As String, sText1 As String, sText2 As String, bFlag1 As Boolean, bFlag2 As Boolean
Dim bSame As Boolean
On Error GoTo error:

sRaw1 = ReadMsgLine(nMsg, 1, sSrc, sRole)
If Not sRaw1 = "" Then sText1 = NormalizeWith(sRaw1, "{source}|{dmg}", bFlag1)
sRaw2 = ReadMsgLine(nMsg, 2, sSrc, sRole)
If Not sRaw2 = "" Then sText2 = NormalizeWith(sRaw2, "{source}|{target}|" & TOK_DMG_TEXT, bFlag2)
bSame = (Not sText1 = "" And sText1 = sText2)

If Not sText1 = "" Then
    If IsStandardForm(mReP5, sText1) Or IsStandardForm(mReP3, sText1) Then sText1 = ""
End If
If Not sText2 = "" Then
    If IsStandardForm(mReP6, sText2) Then sText2 = ""
End If
If bSame Then
    If sText1 = "" Then sText2 = ""
    sText1 = ""
End If

If Not sText1 = "" Then
    If bFlag1 Then Call LogUnmatched(sSrc & " " & sRole & " line 1", sRaw1)
    Call LogDmgAsName(sSrc & " " & sRole & " line 1", sText1, sRaw1)
    Call AddRow("", "Self", sText1, "", "Damage,Monster")
End If
If Not sText2 = "" Then
    If bFlag2 Then Call LogUnmatched(sSrc & " " & sRole & " line 2", sRaw2)
    Call LogDmgAsName(sSrc & " " & sRole & " line 2", sText2, sRaw2)
    Call AddRow("", "Other", sText2, "", "Damage,Monster")
End If

Exit Sub
error:
Call HandleError("MonsterHitRows")
mbFailed = True
End Sub
