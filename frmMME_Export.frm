VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "ComDlg32.OCX"
Begin VB.Form frmMME_Export 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Export to MMUD Explorer"
   ClientHeight    =   7440
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5490
   ClipControls    =   0   'False
   Icon            =   "frmMME_Export.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   7440
   ScaleWidth      =   5490
   Begin VB.CommandButton cmdNote 
      Caption         =   "ReadMe"
      Height          =   315
      Left            =   2220
      TabIndex        =   42
      Top             =   6360
      Width           =   975
   End
   Begin VB.TextBox txtUpdateURL 
      Height          =   285
      Left            =   120
      MaxLength       =   254
      TabIndex        =   10
      Text            =   "https://www.mudinfo.net/mmudexp.php"
      Top             =   1620
      Width           =   5235
   End
   Begin VB.CommandButton cmdSaveConfig 
      Caption         =   "&Save Config ..."
      Height          =   435
      Left            =   4080
      TabIndex        =   5
      Top             =   780
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelectConfig 
      Caption         =   "&Load Config ..."
      Height          =   435
      Left            =   4080
      TabIndex        =   2
      Top             =   180
      Width           =   1335
   End
   Begin VB.TextBox txtConfigFile 
      BackColor       =   &H8000000F&
      Height          =   315
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   300
      Width           =   3795
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   2000
      Left            =   2700
      Top             =   60
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   3240
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      CancelError     =   -1  'True
   End
   Begin VB.TextBox txtCustom 
      Height          =   285
      Left            =   120
      MaxLength       =   20
      TabIndex        =   7
      Top             =   960
      Width           =   1875
   End
   Begin VB.TextBox txtDBVersion 
      Height          =   285
      Left            =   2220
      MaxLength       =   20
      TabIndex        =   8
      Top             =   960
      Width           =   1695
   End
   Begin MSComctlLib.ProgressBar ProgressBar 
      Height          =   315
      Left            =   120
      TabIndex        =   44
      Top             =   6840
      Visible         =   0   'False
      Width           =   5280
      _ExtentX        =   9313
      _ExtentY        =   556
      _Version        =   393216
      Appearance      =   1
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   495
      Left            =   4020
      TabIndex        =   43
      Top             =   6240
      Width           =   1335
   End
   Begin VB.CommandButton cmdGo 
      Caption         =   "&Export to MME"
      Height          =   495
      Left            =   120
      TabIndex        =   41
      Top             =   6240
      Width           =   1395
   End
   Begin VB.Frame fraExcludeRooms 
      Caption         =   "Exclude Rooms"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1995
      Left            =   120
      TabIndex        =   26
      Top             =   4140
      Width           =   5235
      Begin VB.CommandButton cmdHideHelp 
         Caption         =   "?"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   1200
         TabIndex        =   30
         Top             =   750
         Width           =   255
      End
      Begin VB.CheckBox chkHideExcludedRooms 
         Caption         =   "Hide Only"
         Enabled         =   0   'False
         Height          =   195
         Left            =   180
         TabIndex        =   31
         Top             =   780
         Width           =   1095
      End
      Begin VB.CheckBox chkExcludeRooms 
         Caption         =   "Enable"
         Height          =   195
         Left            =   180
         TabIndex        =   27
         Top             =   300
         Width           =   1335
      End
      Begin VB.CheckBox chkNoRooms 
         Caption         =   "Exclude All"
         Enabled         =   0   'False
         Height          =   195
         Left            =   180
         TabIndex        =   28
         Top             =   540
         Width           =   1095
      End
      Begin MSComctlLib.ListView lvExludedRooms 
         Height          =   1635
         Left            =   2700
         TabIndex        =   40
         Top             =   240
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   2884
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         FullRowSelect   =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         Enabled         =   0   'False
         NumItems        =   0
      End
      Begin VB.TextBox txtMap 
         Enabled         =   0   'False
         Height          =   285
         Left            =   900
         TabIndex        =   38
         Text            =   "1"
         Top             =   1560
         Width           =   615
      End
      Begin VB.CommandButton cmdRemove 
         Caption         =   "&Remove"
         Enabled         =   0   'False
         Height          =   435
         Left            =   1680
         TabIndex        =   39
         Top             =   1440
         Width           =   855
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "Clear"
         Enabled         =   0   'False
         Height          =   315
         Left            =   1680
         TabIndex        =   34
         Top             =   960
         Width           =   855
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "&Add -->"
         Enabled         =   0   'False
         Height          =   555
         Left            =   1680
         TabIndex        =   29
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox txtTo 
         Enabled         =   0   'False
         Height          =   315
         Left            =   900
         TabIndex        =   36
         Text            =   "2"
         Top             =   1200
         Width           =   615
      End
      Begin VB.TextBox txtFrom 
         Enabled         =   0   'False
         Height          =   315
         Left            =   180
         TabIndex        =   35
         Text            =   "1"
         Top             =   1200
         Width           =   615
      End
      Begin VB.Label lblExRooms 
         Caption         =   "Map:"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   2
         Left            =   180
         TabIndex        =   37
         Top             =   1560
         Width           =   615
      End
      Begin VB.Label lblExRooms 
         Caption         =   "End"
         Enabled         =   0   'False
         Height          =   195
         Index           =   1
         Left            =   900
         TabIndex        =   33
         Top             =   1020
         Width           =   555
      End
      Begin VB.Label lblExRooms 
         Caption         =   "Start"
         Enabled         =   0   'False
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   32
         Top             =   1020
         Width           =   735
      End
   End
   Begin VB.Frame fraOptions 
      Caption         =   "Export Options"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   120
      TabIndex        =   11
      Top             =   2040
      Width           =   5235
      Begin VB.CheckBox chkOnly 
         Caption         =   "Ability List"
         Enabled         =   0   'False
         Height          =   195
         Index           =   9
         Left            =   3000
         TabIndex        =   50
         Top             =   1740
         Width           =   1215
      End
      Begin VB.CommandButton cmdQ 
         Caption         =   "?"
         Height          =   255
         Index           =   2
         Left            =   2460
         TabIndex        =   48
         Top             =   1080
         Width           =   315
      End
      Begin VB.CommandButton cmdDefaultExcludeList 
         Caption         =   "List"
         Height          =   255
         Left            =   1800
         TabIndex        =   25
         Top             =   1680
         Width           =   735
      End
      Begin VB.CommandButton cmdQ 
         Caption         =   "Help"
         Height          =   255
         Index           =   1
         Left            =   1680
         TabIndex        =   47
         Top             =   350
         Width           =   615
      End
      Begin VB.CheckBox chkLegit 
         Caption         =   "Disable Kai Auto-Learning"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   20
         Top             =   1080
         Width           =   2535
      End
      Begin VB.CheckBox chkLegit 
         Caption         =   "For GreaterMUD Engine"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   17
         Top             =   720
         Width           =   2175
      End
      Begin VB.CheckBox chkExcludeDefault 
         Caption         =   "Exclude Default ""Not in game"" Rooms"
         Height          =   495
         Left            =   240
         TabIndex        =   23
         Top             =   1380
         Value           =   1  'Checked
         Width           =   2655
      End
      Begin VB.CommandButton cmdQ 
         Caption         =   "Help"
         Height          =   255
         Index           =   0
         Left            =   4560
         TabIndex        =   14
         Top             =   180
         Width           =   555
      End
      Begin VB.CheckBox chkOnly 
         Caption         =   "Shops"
         Enabled         =   0   'False
         Height          =   195
         Index           =   7
         Left            =   4140
         TabIndex        =   22
         Top             =   1140
         Width           =   975
      End
      Begin VB.CheckBox chkOnly 
         Caption         =   "Messages"
         Enabled         =   0   'False
         Height          =   195
         Index           =   8
         Left            =   4140
         TabIndex        =   49
         Top             =   1440
         Width           =   1035
      End
      Begin VB.CheckBox chkOnly 
         Caption         =   "Export Only ..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   3000
         TabIndex        =   12
         Top             =   180
         Width           =   1815
      End
      Begin VB.CheckBox chkOnly 
         Caption         =   "Races"
         Enabled         =   0   'False
         Height          =   195
         Index           =   6
         Left            =   4140
         TabIndex        =   19
         Top             =   840
         Value           =   1  'Checked
         Width           =   975
      End
      Begin VB.CheckBox chkOnly 
         Caption         =   "Classes"
         Enabled         =   0   'False
         Height          =   195
         Index           =   5
         Left            =   4140
         TabIndex        =   16
         Top             =   540
         Value           =   1  'Checked
         Width           =   975
      End
      Begin VB.CheckBox chkOnly 
         Caption         =   "Rooms"
         Enabled         =   0   'False
         Height          =   195
         Index           =   4
         Left            =   3000
         TabIndex        =   24
         Top             =   1440
         Width           =   1215
      End
      Begin VB.CheckBox chkOnly 
         Caption         =   "Spells"
         Enabled         =   0   'False
         Height          =   195
         Index           =   3
         Left            =   3000
         TabIndex        =   21
         Top             =   1140
         Width           =   1215
      End
      Begin VB.CheckBox chkOnly 
         Caption         =   "Monsters"
         Enabled         =   0   'False
         Height          =   195
         Index           =   2
         Left            =   3000
         TabIndex        =   18
         Top             =   840
         Width           =   1215
      End
      Begin VB.CheckBox chkOnly 
         Caption         =   "Items"
         Enabled         =   0   'False
         Height          =   195
         Index           =   1
         Left            =   3000
         TabIndex        =   15
         Top             =   540
         Width           =   1215
      End
      Begin VB.CheckBox chkLegit 
         Caption         =   """Legit"" Export"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   13
         Top             =   360
         Width           =   1395
      End
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Update Webpage (Help > Check for Updates in MME)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   1
      Left            =   120
      TabIndex        =   9
      Top             =   1380
      Width           =   4560
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Configuration File"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   1
      Left            =   120
      TabIndex        =   0
      Top             =   60
      Width           =   1500
   End
   Begin VB.Label lblPanel 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   1
      Left            =   2700
      TabIndex        =   46
      Top             =   7200
      Width           =   2895
   End
   Begin VB.Label lblPanel 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      ForeColor       =   &H80000008&
      Height          =   255
      Index           =   0
      Left            =   0
      TabIndex        =   45
      Top             =   7200
      Width           =   2715
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "BBS/Database Name"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   720
      Width           =   1815
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   "Dat Version/Realm"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   0
      Left            =   2220
      TabIndex        =   4
      Top             =   720
      Width           =   1785
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      Caption         =   " - "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Index           =   2
      Left            =   1970
      TabIndex        =   6
      Top             =   900
      Width           =   300
   End
End
Attribute VB_Name = "frmMME_Export"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Base 0
Option Explicit

Const nPasses = 10
Dim bSomethingMarkedInGame As Boolean

Dim clsMonAtkSim As New clsMonsterAttackSim

Dim DB As Database
Dim tabItems As Recordset
Dim tabClasses As Recordset
Dim tabRaces As Recordset
Dim tabSpells As Recordset
Dim tabInfo As Recordset
Dim tabMonsters As Recordset
Dim tabShops As Recordset
Dim tabRooms As Recordset
Dim tabLairs As Recordset
Dim tabMessages As Recordset
Dim tabTitles As Recordset
Dim tabAbilities As Recordset
Dim tabTBInfo As Recordset
Dim tabTempRS As Recordset

'Dim nMonsterPossy() As Currency
'Dim nMonsterSpawnChance() As Currency
'Dim nMonsterAVGLairExp() As Currency
'Dim nAverageMobsPerLair As Currency
Dim nTheoreticalAvgMaxLairsPerRegenPeriod As Integer 'max 1-mob lairs you can clear in 3 minutes (average lair regen of 3 minutes divided by average round of 5 seconds = 36 lairs)

Dim nProgressInterval As Integer
Dim nProgressCount As Integer

Dim bAllInGame As Boolean
Dim bCheckSave As Boolean
Dim bUpdateExistingADB As Boolean
Dim sDataSource As String
Dim sExportPath As String
Dim sConfigFile As String
Dim bStopExport As Boolean

Dim ExcludedRooms() As Long
Dim SpellInGame() As Boolean
Dim MonsterInGame() As Boolean
Dim ItemInGame() As Boolean
Dim TBScanned() As Boolean
Dim TBRandom() As Boolean
Dim TBCommands() As Boolean
Dim MonGroup() As String

Dim SpellFromContainerRef() As Boolean
Dim TBFromBadSource() As Boolean
Dim bRoomCommandItems As Boolean 'add "Room(<command>) <rooms>" to the items' Obtained From (issue #21)
'note 4/1/2016... I couldn't remember what the hell "TBFromBadSource" was and why i ever programmed it.
'It looks like it only gets flagged as from bad source if it's a monster greet text or a spell textblock
'called from an item container opening.  and i believe this indicates that these textblocks only execute
'other textblocks by design.  mushy memory ftl.

'Dim nNewMax As Integer
Dim MaxValue As Double
Dim nScaleCount As Integer
Dim nProgressScale As Integer

Dim nDefaultExcludeMap() As Long
Dim nDefaultExcludeFrom() As Long
Dim nDefaultExcludeTo() As Long
Dim sDefaultExcludeNote() As String

Dim dictLairInfo As New Dictionary
Dim dictTBCastSpells As Dictionary 'spells textblocks cast (not teach), for the Messages pass; "Casted By" can be truncated
Dim dictRefItems As Dictionary 'items a textblock or room exit references, for AddReferencedInvisItems
Dim dictUseCodeOwner As Dictionary 'UseCode -> number (as a string) of the item it belongs to, for ExportItems
Dim dictUseCodeKept As Dictionary 'item number & vbTab & lower-case name -> the code an updated export holds for it
Dim dictUseCodeLoser As Dictionary 'item number -> name, of a row in an updated export whose code a lower-numbered row holds too
Private Type LairInfoType
    sGroupIndex As String
    sMobList As String
    nMobs As Integer
'    nMaxRegen As Integer
    nAvgExp As Currency
    nAvgDmg As Currency
    nAvgDmgPhys As Currency
    nAvgDmgSpell As Currency
'    nAvgDmgSpellResist As Integer
'    nAvgDmgSpellResistAM As Integer
    nAvgHP As Long
    nAvgAC As Integer
    nAvgDR As Integer
    nAvgMR As Integer
    nAvgDodge As Integer
    nScriptValue As Currency
    nAvgDelay As Integer
    nTotalLairs As Long
    sLairRoomNumbers As String
    sNonLairRooms As String
End Type
Dim colLairs() As LairInfoType

'Dim dictNONLairInfo As New Dictionary
'Private Type NONLairInfoType
'    sGroupIndex As String
'    sNonLairRooms As String
'End Type
'Dim colNONLairs() As NONLairInfoType
'
'Private Type RoomExitType
'    Map As Long
'    Room As Long
'    ExitType As String
'End Type

Private Type MonsterStats
    Exp As Currency
    Damage As Long
    DamagePhys As Long
    DamageSpell As Long
'    DamageSpellResist As Integer
'    DamageSpellResistAM As Integer
    HP As Long
    AC As Integer
    DR As Integer
    MR As Integer
    Dodge As Integer
    GameLimit As Integer
    Regen As Integer
    ScriptValue As Long
End Type

Private Type MonsterSimResults
    nAvgDmgTotal As Currency
    nAvgDmgPhys As Currency
    nAvgDmgSpell As Currency
'    nAvgDmgSpellResist As Integer
'    nAvgDmgSpellResistAM As Integer
End Type

Private Enum MarkType
    Spell = 0
    Item = 1
    Monster = 2
    TextBlock = 3
End Enum

Private Function GetLairInfoIndex(sGroupIndex As String) As Long
On Error GoTo error:
If Len(sGroupIndex) < 1 Then Exit Function

If dictLairInfo.Exists(sGroupIndex) Then
    GetLairInfoIndex = Val(dictLairInfo.Item(sGroupIndex))
Else
    GetLairInfoIndex = UBound(colLairs()) + 1
    ReDim Preserve colLairs(GetLairInfoIndex)
    dictLairInfo.add sGroupIndex, GetLairInfoIndex
    colLairs(GetLairInfoIndex).sGroupIndex = sGroupIndex
End If

out:
On Error Resume Next
Exit Function
error:
Call HandleError("GetLairInfoIndex")
Resume out:
End Function

Private Function GetLairInfo(ByVal sGroupIndex As String) As LairInfoType
On Error GoTo error:
Dim x As Long, nMaxRegen As Integer, sArr() As String

If Len(sGroupIndex) < 5 Then Exit Function

sArr() = Split(sGroupIndex, "-", , vbTextCompare)
If UBound(sArr) > 2 Then
    sGroupIndex = sArr(0) & "-" & sArr(1) & "-" & sArr(2)
    nMaxRegen = Val(sArr(3))
End If
x = GetLairInfoIndex(sGroupIndex)

GetLairInfo.sGroupIndex = colLairs(x).sGroupIndex
GetLairInfo.sMobList = colLairs(x).sMobList
GetLairInfo.nMobs = colLairs(x).nMobs
GetLairInfo.nAvgExp = colLairs(x).nAvgExp
GetLairInfo.nAvgDmgPhys = colLairs(x).nAvgDmgPhys
GetLairInfo.nAvgDmgSpell = colLairs(x).nAvgDmgSpell
GetLairInfo.nAvgDmg = colLairs(x).nAvgDmg
'GetLairInfo.nAvgDmgSpellResist = colLairs(x).nAvgDmgSpellResist
'GetLairInfo.nAvgDmgSpellResistAM = colLairs(x).nAvgDmgSpellResistAM
GetLairInfo.nAvgHP = colLairs(x).nAvgHP
GetLairInfo.nAvgAC = colLairs(x).nAvgAC
GetLairInfo.nAvgDR = colLairs(x).nAvgDR
GetLairInfo.nAvgMR = colLairs(x).nAvgMR
GetLairInfo.nAvgDodge = colLairs(x).nAvgDodge
'GetLairInfo.nMaxRegen = colLairs(x).nMaxRegen
GetLairInfo.nAvgDelay = colLairs(x).nAvgDelay
GetLairInfo.nTotalLairs = colLairs(x).nTotalLairs
GetLairInfo.sLairRoomNumbers = colLairs(x).sLairRoomNumbers
GetLairInfo.sNonLairRooms = colLairs(x).sNonLairRooms

If nMaxRegen > 0 And colLairs(x).nAvgExp > 0 Then
    If colLairs(x).nAvgHP + colLairs(x).nAvgDmg <= 0 Then
        colLairs(x).nScriptValue = colLairs(x).nAvgExp * nMaxRegen * 100
    Else
        colLairs(x).nScriptValue = _
            Round( _
                    ( _
                        (colLairs(x).nAvgExp * nMaxRegen) / _
                        ( _
                            (colLairs(x).nAvgHP * nMaxRegen) + _
                            (colLairs(x).nAvgDmg * 2 * ((nMaxRegen * (nMaxRegen + 1)) / 2)) _
                        ) _
                    ) _
                    * 100 _
                )
    End If
Else
    colLairs(x).nScriptValue = 0
End If
GetLairInfo.nScriptValue = colLairs(x).nScriptValue 'the value for this call's max regen
out:
On Error Resume Next
Exit Function
error:
Call HandleError("GetLairInfo")
Resume out:
End Function

Private Sub SetLairInfo(tUpdatedLairInfo As LairInfoType)
On Error GoTo error:

Dim x As Long, sArr() As String, sGroupIndex As String, nMaxRegen As Integer
If Len(tUpdatedLairInfo.sGroupIndex) < 5 Then Exit Sub

sArr() = Split(tUpdatedLairInfo.sGroupIndex, "-", , vbTextCompare)
If UBound(sArr) > 2 Then
    sGroupIndex = sArr(0) & "-" & sArr(1) & "-" & sArr(2)
    nMaxRegen = Val(sArr(3))
Else
    sGroupIndex = tUpdatedLairInfo.sGroupIndex
End If
x = GetLairInfoIndex(sGroupIndex)

'averages are for a single mob, averaged from all of the mobs in the list/index
'the max regen is not taken into account (multiply by that for total average exp, for example)
colLairs(x).sMobList = tUpdatedLairInfo.sMobList
colLairs(x).nMobs = tUpdatedLairInfo.nMobs
colLairs(x).nAvgExp = tUpdatedLairInfo.nAvgExp
colLairs(x).nAvgDmgPhys = tUpdatedLairInfo.nAvgDmgPhys
colLairs(x).nAvgDmgSpell = tUpdatedLairInfo.nAvgDmgSpell
colLairs(x).nAvgDmg = tUpdatedLairInfo.nAvgDmg
'colLairs(x).nAvgDmgSpellResist = tUpdatedLairInfo.nAvgDmgSpellResist
'colLairs(x).nAvgDmgSpellResistAM = tUpdatedLairInfo.nAvgDmgSpellResistAM
colLairs(x).nAvgHP = tUpdatedLairInfo.nAvgHP
colLairs(x).nAvgAC = tUpdatedLairInfo.nAvgAC
colLairs(x).nAvgDR = tUpdatedLairInfo.nAvgDR
colLairs(x).nAvgMR = tUpdatedLairInfo.nAvgMR
colLairs(x).nAvgDodge = tUpdatedLairInfo.nAvgDodge
'colLairs(x).nMaxRegen = tUpdatedLairInfo.nMaxRegen 'only used in nmr to calculate an average script value for mobs against their lairs
colLairs(x).nAvgDelay = tUpdatedLairInfo.nAvgDelay
colLairs(x).nTotalLairs = tUpdatedLairInfo.nTotalLairs
colLairs(x).sLairRoomNumbers = tUpdatedLairInfo.sLairRoomNumbers
colLairs(x).sNonLairRooms = tUpdatedLairInfo.sNonLairRooms

'If colLairs(x).nMaxRegen = 0 Then
'    sArr() = Split(colLairs(x).sGroupIndex, "-")
'    colLairs(x).nMaxRegen = Val(sArr(UBound(sArr())))
'End If
'
'If colLairs(x).nMaxRegen > 0 And colLairs(x).nAvgExp > 0 Then
'    If colLairs(x).nAvgHP + colLairs(x).nAvgDmg <= 0 Then
'        colLairs(x).nScriptValue = colLairs(x).nAvgExp * colLairs(x).nMaxRegen * 100
'    Else
'        colLairs(x).nScriptValue = _
'            Round( _
'                    ( _
'                        (colLairs(x).nAvgExp * colLairs(x).nMaxRegen) / _
'                        ( _
'                            (colLairs(x).nAvgHP * colLairs(x).nMaxRegen) + _
'                            (colLairs(x).nAvgDmg * 2 * ((colLairs(x).nMaxRegen * (colLairs(x).nMaxRegen + 1)) / 2)) _
'                        ) _
'                    ) _
'                    * 100 _
'                )
'    End If
'Else
'    colLairs(x).nScriptValue = 0
'End If

out:
On Error Resume Next
Exit Sub
error:
Call HandleError("SetLairInfo")
Resume out:
End Sub

Private Sub LoadConfig(ByVal sFile As String)
Dim sLine As String, x As Long, y As Long, oLI As ListItem
Dim sTemp As String, sArray() As String, fso As FileSystemObject
On Error GoTo error:

sConfigFile = sFile
If Len(sConfigFile) > 40 Then
    txtConfigFile.Text = Left(sConfigFile, 5) & "..." & Right(sConfigFile, 35)
Else
    txtConfigFile.Text = sConfigFile
End If

Set fso = CreateObject("Scripting.FileSystemObject")

sExportPath = ReadINI("Settings", "ExportPath", sFile)
If Not fso.FolderExists(sExportPath) Then sExportPath = App.Path

sLine = ReadINI("Settings", "CustomName", sFile)
If Not sLine = "0" Then
    txtCustom.Text = sLine
Else
    txtCustom.Text = "My BBS Name"
End If

sLine = ReadINI("Settings", "DB_Ver", sFile)
If Not sLine = "0" Then
    txtDBVersion.Text = sLine
Else
    txtDBVersion.Text = FriendlyDatVersion(eDatFileVersion)
End If

sLine = ReadINI("Settings", "UpdateURL", sFile)
If Not sLine = "0" Then txtUpdateURL.Text = sLine

chkExcludeRooms.Value = ReadINI("Settings", "EnableExcludeRooms", sFile)
chkHideExcludedRooms.Value = ReadINI("Settings", "HideExcludedRooms", sFile)
chkLegit(0).Value = ReadINI("Settings", "Legit", sFile, 0)
chkLegit(1).Value = ReadINI("Settings", "Gmud", sFile, 0)
chkLegit(2).Value = ReadINI("Settings", "DisableKai", sFile, 0)
chkExcludeDefault.Value = ReadINI("Settings", "ExcludeDefault", sFile, "1")
chkNoRooms.Value = ReadINI("Settings", "NoRooms", sFile)
sTemp = ReadINI("Settings", "RoomCommandItems", sFile, "1")
bRoomCommandItems = (Len(sTemp) = 0 Or Val(sTemp) <> 0)

lvExludedRooms.ListItems.clear
sLine = ReadINI("Settings", "ExcludedRooms", sFile)
If Len(sLine) > 5 Then '1/1/1, = 6 chars
    x = 0
    Do While Not InStr(x + 1, sLine, ",") = 0
        y = InStr(x + 1, sLine, ",")
        sTemp = Mid(sLine, x + 1, y - x - 1)
        sArray() = Split(sTemp, "/", 3)
        
        Set oLI = lvExludedRooms.ListItems.add
        oLI.Text = sArray(0)
        oLI.ListSubItems.add 1, , sArray(1)
        oLI.ListSubItems.add 2, , sArray(2)
        
        Set oLI = Nothing
        x = y
    Loop
End If

bCheckSave = False

out:
Erase sArray()
Set oLI = Nothing
Set fso = Nothing
Exit Sub
error:
Call HandleError("LoadConfig")
Resume out:
    
End Sub
Private Function SaveConfig(ByVal sFile As String, _
    Optional ByVal bPromptFile As Boolean) As Integer
Dim sTemp As String, x As Integer
On Error GoTo error:

If bPromptFile Then
    CommonDialog1.Filter = "INI Files (*.ini)|*.ini"
    CommonDialog1.DialogTitle = "Select MME Configuration File ..."
    CommonDialog1.FileName = sConfigFile
    CommonDialog1.InitDir = sConfigFile
    
    On Error GoTo canceled:
    CommonDialog1.ShowSave
    If CommonDialog1.FileName = "" Then GoTo canceled:
    
    On Error GoTo error:
    
    sTemp = CommonDialog1.FileName
    If Right(sTemp, 4) <> ".ini" Then sTemp = sTemp & ".ini"
    
    sFile = sTemp
End If

sConfigFile = sFile
If Len(sConfigFile) > 40 Then
    txtConfigFile.Text = Left(sConfigFile, 5) & "..." & Right(sConfigFile, 35)
Else
    txtConfigFile.Text = sConfigFile
End If

Call WriteINI("Settings", "CustomName", txtCustom.Text, sFile)
Call WriteINI("Settings", "Legit", chkLegit(0).Value, sFile)
Call WriteINI("Settings", "Gmud", chkLegit(1).Value, sFile)
Call WriteINI("Settings", "DisableKai", chkLegit(2).Value, sFile)
Call WriteINI("Settings", "ExcludeDefault", chkExcludeDefault.Value, sFile)
Call WriteINI("Settings", "DB_Ver", txtDBVersion.Text, sFile)
Call WriteINI("Settings", "UpdateURL", txtUpdateURL.Text, sFile)
Call WriteINI("Settings", "EnableExcludeRooms", chkExcludeRooms.Value, sFile)
Call WriteINI("Settings", "HideExcludedRooms", chkHideExcludedRooms.Value, sFile)
Call WriteINI("Settings", "ExportPath", sExportPath, sFile)
Call WriteINI("Settings", "NoRooms", chkNoRooms.Value, sFile)
Call WriteINI("Settings", "RoomCommandItems", IIf(bRoomCommandItems, "1", "0"), sFile)

sTemp = ""
If lvExludedRooms.ListItems.Count > 0 Then
    For x = 1 To lvExludedRooms.ListItems.Count
        sTemp = sTemp & lvExludedRooms.ListItems(x).Text _
            & "/" & lvExludedRooms.ListItems(x).ListSubItems(1).Text _
            & "/" & lvExludedRooms.ListItems(x).ListSubItems(2).Text _
            & ","
    Next x
    Call WriteINI("Settings", "ExcludedRooms", sTemp, sFile)
Else
    Call WriteINI("Settings", "ExcludedRooms", "0", sFile)
End If

bCheckSave = False

GoTo out:

canceled:
SaveConfig = -1

out:
Exit Function
error:
Call HandleError("SaveConfig")
Resume out:

End Function

Private Sub chkExcludeDefault_Click()
bCheckSave = True
End Sub

Private Sub chkExcludeRooms_Click()

If chkExcludeRooms.Value = 1 Then
    Call ExcludeRoomsEnable(True)
Else
    Call ExcludeRoomsEnable(False)
End If

bCheckSave = True

End Sub

Private Sub ExcludeRoomsEnable(ByVal bTrue As Boolean)
Dim x As Integer

On Error GoTo error:

If bTrue = True Then
    txtFrom.Enabled = True
    txtTo.Enabled = True
    txtMap.Enabled = True
    cmdAdd.Enabled = True
    cmdRemove.Enabled = True
    cmdClear.Enabled = True
    lvExludedRooms.Enabled = True
    chkNoRooms.Enabled = True
    chkHideExcludedRooms.Enabled = True
    cmdHideHelp.Enabled = True
    
    For x = 0 To 2
        lblExRooms(x).Enabled = True
    Next x
Else
    txtFrom.Enabled = False
    txtTo.Enabled = False
    txtMap.Enabled = False
    cmdAdd.Enabled = False
    cmdRemove.Enabled = False
    cmdClear.Enabled = False
    lvExludedRooms.Enabled = False
    chkNoRooms.Enabled = False
    chkHideExcludedRooms.Enabled = False
    cmdHideHelp.Enabled = False
    
    For x = 0 To 2
        lblExRooms(x).Enabled = False
    Next x
End If

Exit Sub
error:
Call HandleError("ExcludeRoomsEnable")

End Sub

Private Sub chkHideExcludedRooms_Click()
bCheckSave = True
End Sub



Private Sub EnableLegit(ByVal bTrue As Boolean)
On Error GoTo error:

If bTrue Then
    txtCustom.Enabled = False
    txtUpdateURL.Enabled = False
    fraExcludeRooms.Enabled = False
    
    chkExcludeRooms.Value = 0
    Call ExcludeRoomsEnable(False)
    chkExcludeRooms.Enabled = False
    
    lvExludedRooms.Enabled = False
    chkOnly(0).Value = 0
    chkOnly(0).Enabled = False
Else
    txtCustom.Enabled = True
    txtUpdateURL.Enabled = True
    fraExcludeRooms.Enabled = True
    
    chkExcludeRooms.Enabled = True
    
    If chkExcludeRooms.Value = 1 Then
        Call ExcludeRoomsEnable(True)
    Else
        Call ExcludeRoomsEnable(False)
    End If
    
    lvExludedRooms.Enabled = True
    chkOnly(0).Enabled = True
    chkOnly(0).Value = 0
End If


Exit Sub
error:
Call HandleError("EnableLegit")
End Sub

Private Sub chkLegit_Click(Index As Integer)
If Index = 0 Then
    If chkLegit(Index).Value = 1 Then
        chkLegit(1).Value = 0
        Call EnableLegit(True)
    Else
        Call EnableLegit(False)
    End If
ElseIf Index = 1 Then
    If chkLegit(Index).Value = 1 Then
        chkLegit(0).Value = 0
    End If
End If

bCheckSave = True
End Sub

Private Sub chkNoRooms_Click()
bCheckSave = True
End Sub

Private Sub chkOnly_Click(Index As Integer)
Dim bAction As Boolean, x As Integer

Select Case Index
    Case 0:
        If chkOnly(0).Value = 1 Then bAction = True
        
        For x = 1 To 9
            If Not x = 5 And Not x = 6 Then chkOnly(x).Enabled = bAction
        Next x
    Case 1: 'items
        If chkOnly(1).Value = 0 Then chkOnly(7).Value = 0
    Case 7: 'shops
        If chkOnly(7).Value = 1 Then chkOnly(1).Value = 1
End Select

End Sub

Private Sub cmdDefaultExcludeList_Click()
Dim x As Integer, sMsg As String
On Error GoTo error:

sMsg = "The default rooms to exclude are..."
For x = 0 To UBound(nDefaultExcludeMap())
    sMsg = sMsg & vbCrLf & sDefaultExcludeNote(x) & ": " & nDefaultExcludeMap(x) & "/" & nDefaultExcludeFrom(x)
    If Not nDefaultExcludeFrom(x) = nDefaultExcludeTo(x) Then
        sMsg = sMsg & "-" & nDefaultExcludeTo(x)
    End If
Next x

MsgBox sMsg, vbInformation

out:
Exit Sub
error:
Call HandleError("cmdDefaultExcludeList_Click")
Resume out:
End Sub

Private Sub cmdHideHelp_Click()
MsgBox "Excluded rooms are normally completey excluded (as of v1.6.3).  That means that rooms are not exported at all and everything referenced from those rooms will be considered as NOT in the game (unless they are also referenced from somewhere else).  Turning the HIDE option on will still consider those rooms in the game and basically only the names of the rooms will be exported (as was the case pre v1.6.3).  Users will not be able to map those rooms, effectively hiding them.", vbInformation
End Sub

Private Sub cmdNote_Click()
MsgBox "Excluded rooms will still export the room names so monsters/shops/regen info/etc " _
    & "show a nice name instead of 'Room: 1/234'.  If the 'No Rooms' options is enabled " _
    & "then no room information will be exported at all (this option exists mainly to " _
    & "save export time for personal exports).", vbInformation
End Sub

Private Sub cmdQ_Click(Index As Integer)

If Index = 0 Then
    MsgBox "If you export only one or more databases, no cross-referencing will be done." _
        & " You could use this for quick exports or to more selectively add records to a file. But again, no cross-referencing will be done.", vbInformation
ElseIf Index = 1 Then
    MsgBox "The 'Legit Export' option is just for me (syntax) when I make the default data files to post on MME's website." _
        & vbCrLf & vbCrLf & "The 'For GreaterMUD Engine' option will direct MME to adjust its settings to be more compatible with GreaterMUD engine-based systems.", vbInformation
ElseIf Index = 2 Then
    MsgBox "Utilize the disable kai learning option if you have that disabled in the dll for this realm. This will instruct MME to not consider those spells as auto-learned.", vbInformation
End If

End Sub

Private Sub cmdSaveConfig_Click()
Call SaveConfig(sConfigFile, True)
End Sub

Private Sub AddToDefaultsArr(ByRef x As Integer, nAddMap As Long, nAddFrom As Long, nAddTo As Long, sNote As String)
ReDim Preserve nDefaultExcludeMap(x)
ReDim Preserve nDefaultExcludeFrom(x)
ReDim Preserve nDefaultExcludeTo(x)
ReDim Preserve sDefaultExcludeNote(x)
nDefaultExcludeMap(x) = nAddMap
nDefaultExcludeFrom(x) = nAddFrom
nDefaultExcludeTo(x) = nAddTo
sDefaultExcludeNote(x) = sNote
x = x + 1
End Sub

Private Sub AddDefaultExcludes()
Dim x As Integer
On Error GoTo error:

x = 0

ReDim nDefaultExcludeMap(0) As Long
ReDim nDefaultExcludeFrom(0) As Long
ReDim nDefaultExcludeTo(0) As Long
ReDim sDefaultExcludeNote(0) As String

Call AddToDefaultsArr(x, 1, 288, 288, "fake silver river room")
Call AddToDefaultsArr(x, 1, 289, 289, "halls of training, entrance")
Call AddToDefaultsArr(x, 1, 2306, 2306, "small house, attic")
Call AddToDefaultsArr(x, 4, 1, 1, "silvermere property office")

Call AddToDefaultsArr(x, 1, 164, 164, "sysop support chamber")
Call AddToDefaultsArr(x, 1, 238, 238, "sysop cheat room")
Call AddToDefaultsArr(x, 1, 3347, 3347, "sysop support chamber")
Call AddToDefaultsArr(x, 1, 2779, 2782, "sysop support module test rooms")
Call AddToDefaultsArr(x, 1, 3343, 3346, "sysop support empty rooms")
Call AddToDefaultsArr(x, 1, 3437, 3437, "sysop support rubbish room")
Call AddToDefaultsArr(x, 17, 2867, 2867, "sysop training room")

Call AddToDefaultsArr(x, 2, 2963, 2963, "mod test room, mod 1")
Call AddToDefaultsArr(x, 3, 788, 788, "mod test room, mod 2")
Call AddToDefaultsArr(x, 8, 1407, 1407, "mod test room, mod 3")
Call AddToDefaultsArr(x, 6, 3275, 3275, "mod test room, mod 4")
Call AddToDefaultsArr(x, 9, 1432, 1432, "mod test room, mod 5")
Call AddToDefaultsArr(x, 12, 2258, 2258, "mod test room, mod 6")
Call AddToDefaultsArr(x, 16, 2673, 2673, "mod test room, mod 7")
Call AddToDefaultsArr(x, 15, 2055, 2055, "mod test room, mod 8")
Call AddToDefaultsArr(x, 17, 2839, 2839, "mod test room, mod 9")


out:
Exit Sub
error:
Call HandleError("AddDefaultExcludes")
Resume out:
End Sub



'Private Sub cmdAddtlOptions_Click()
'If fraSpecial.Visible Then
'    fraSpecial.Visible = False
'    fraExcludeRooms.Visible = True
'Else
'    fraSpecial.Visible = True
'    fraExcludeRooms.Visible = False
'End If
'End Sub

Private Sub Form_Load()
On Error Resume Next
Dim fso As FileSystemObject ', x As Integer

lvExludedRooms.ColumnHeaders.clear
lvExludedRooms.ColumnHeaders.add , , "Map", 600
lvExludedRooms.ColumnHeaders.add , , "From", 700
lvExludedRooms.ColumnHeaders.add , , "To", 700

nTheoreticalAvgMaxLairsPerRegenPeriod = 36

Set fso = CreateObject("Scripting.FileSystemObject")

sConfigFile = ReadINI("Options", "MME-ConfigFile")
If Not fso.FileExists(sConfigFile) Then sConfigFile = App.Path & "\MME-Config.ini"

Me.Left = ReadINI("Windows", "MME-Left")
Me.Top = ReadINI("Windows", "MME-Top")

bRoomCommandItems = True   'on unless the config says RoomCommandItems=0
Call LoadConfig(sConfigFile)

Call AddDefaultExcludes

nProgressCount = 1
nProgressInterval = 10

Me.Show
Me.SetFocus
'cmdCancel.SetFocus

Set fso = Nothing
End Sub

Private Sub cmdAdd_Click()
Dim oLI As ListItem
Dim nFrom As Long, nTo As Long, nMap As Long
On Error GoTo error:

nFrom = Val(txtFrom.Text)
nTo = Val(txtTo.Text)
nMap = Val(txtMap.Text)

If nTo < 1 Then Exit Sub
If nFrom < 1 Then Exit Sub
If nTo < nFrom Then Exit Sub
If nMap < 1 Then Exit Sub

Set oLI = lvExludedRooms.ListItems.add
oLI.Text = nMap
oLI.ListSubItems.add 1, , nFrom
oLI.ListSubItems.add 2, , nTo

bCheckSave = True

out:
Set oLI = Nothing
Exit Sub
error:
Call HandleError("cmdAdd_Click")
Resume out:

End Sub

Private Sub cmdClear_Click()
lvExludedRooms.ListItems.clear
bCheckSave = True
End Sub

Private Sub cmdRemove_Click()
On Error GoTo error:

If Not lvExludedRooms.SelectedItem Is Nothing Then
    lvExludedRooms.ListItems.Remove lvExludedRooms.SelectedItem.Index
    bCheckSave = True
End If

out:
Exit Sub
error:
Call HandleError("cmdRemove_Click")
Resume out:
End Sub



Private Sub txtConfigFile_GotFocus()
Call SelectAll(txtConfigFile)
End Sub

Private Sub txtCustom_Change()
bCheckSave = True
End Sub

Private Sub txtDBVersion_Change()
bCheckSave = True
End Sub

Private Sub txtTo_GotFocus()
Call SelectAll(txtTo)

End Sub

Private Sub txtTo_KeyPress(KeyAscii As Integer)
KeyAscii = NumberKeysOnly(KeyAscii)
End Sub

Private Sub txtFrom_GotFocus()
Call SelectAll(txtFrom)

End Sub

Private Sub txtFrom_KeyPress(KeyAscii As Integer)
KeyAscii = NumberKeysOnly(KeyAscii)
End Sub

Private Sub cmdSelectConfig_Click()
Dim sTemp As String, nTemp As Integer
On Error GoTo error:

If bCheckSave Then
    nTemp = MsgBox("Save current config file first?", vbYesNoCancel + vbQuestion, "Save MME Config?")
    If nTemp = vbYes Then
        nTemp = SaveConfig(sConfigFile)
        If nTemp = -1 Then Exit Sub
    ElseIf nTemp = vbCancel Then
        Exit Sub
    End If
End If

CommonDialog1.Filter = "INI Files (*.ini)|*.ini"
CommonDialog1.DialogTitle = "Select MME Configuration File ..."
CommonDialog1.FileName = sConfigFile
CommonDialog1.InitDir = sConfigFile

On Error GoTo canceled:
CommonDialog1.ShowOpen
If CommonDialog1.FileName = "" Then GoTo canceled:

On Error GoTo error:

sTemp = CommonDialog1.FileName
If Right(sTemp, 4) <> ".ini" Then sTemp = sTemp & ".ini"

Call LoadConfig(sTemp)

canceled:

out:
Exit Sub
error:
Call HandleError("cmdSelectConfig_Click")
Resume out:
End Sub


Private Sub cmdGo_Click()
On Error GoTo error:
Dim x As Long, y As Long ', sPath As String
Dim sNewPath() As String
Dim StartTime As Long, nTotalTime As Double, sTotalTime As String
Dim nTmp As Integer, nStatus As Integer, frmForm As Form
Dim nMsgWarnings As Long

'UnloadForms (Me.Name)
Unload frmProgressBar
For Each frmForm In Forms
    If Not frmForm Is Me And Not frmForm Is frmMain Then
        frmForm.WindowState = vbMinimized
        frmForm.Hide
        frmForm.Enabled = False
    End If
Next

txtConfigFile.Enabled = False
cmdGo.Enabled = False
txtDBVersion.Enabled = False
txtCustom.Enabled = False
txtUpdateURL.Enabled = False
cmdSelectConfig.Enabled = False
cmdSaveConfig.Enabled = False
'chkLegit(0).Enabled = False
'chkLegit(1).Enabled = False
'chkLegit(2).Enabled = False
cmdNote.Enabled = False 'readme
'Call ExcludeRoomsEnable(False)
'chkExcludeRooms.Enabled = False
fraExcludeRooms.Enabled = False
fraOptions.Enabled = False
cmdCancel.Caption = "&Cancel"
'cmdAddtlOptions.Enabled = False

Call LockMenus
Timer1.Enabled = True
bStopExport = False

StartTime = Timer
DoEvents

Set dictLairInfo = Nothing
Set dictLairInfo = New Dictionary
dictLairInfo.CompareMode = vbTextCompare
ReDim colLairs(0)
'ReDim colNONLairs(0)
Set dictTBCastSpells = New Dictionary
dictTBCastSpells.CompareMode = vbBinaryCompare
Set dictRefItems = New Dictionary
dictRefItems.CompareMode = vbBinaryCompare

nMsgWarnings = 0
nTmp = CreateDatabase
Select Case nTmp
    Case 3: 'cancel
        GoTo ReEnable:
    Case 2: 'yes (update existing)
        bUpdateExistingADB = True
    Case 1: 'no (create new)
        lblPanel(1).Caption = "Creating Tables..."
        nTmp = CreateTables
        If nTmp = False Then
            MsgBox "Access Database was not created successfully."
            GoTo ReEnable:
        End If
    Case Else: 'else
        MsgBox "Access Database was not created successfully."
        GoTo ReEnable:
End Select

If InStr(1, sDataSource, "\") > 0 Then
    sNewPath = Split(sDataSource, "\")
    sExportPath = sNewPath(LBound(sNewPath()))
    For x = LBound(sNewPath()) + 1 To UBound(sNewPath()) - 1
        sExportPath = sExportPath & "\" & sNewPath(x)
    Next x
    Call WriteINI("Settings", "ExportPath", sConfigFile)
End If
Erase sNewPath()

Call WriteINI("Settings", "FileName", sDataSource, sConfigFile)

Set DB = OpenDatabase(sDataSource)
Call OpenTables

If bUpdateExistingADB Then
    If HasCurrentSchema = False Then
        MsgBox "This export was made by an older version of NMR and lacks the Messages, Titles or Abilities table or the newest columns (item uses, message spells)." & vbCrLf _
            & "Create a new export instead of updating this one.", vbExclamation
        Call CloseDB(True)
        GoTo ReEnable:
    End If
End If

If bUpdateExistingADB Then
    If CheckVersion = False Then
        Call CloseDB(True)
        GoTo ReEnable:
    End If
End If

MaxValue = CalcTotalRecords

nProgressScale = 1
Do While (nProgressScale < 100 And (MaxValue / nProgressScale) > 100) Or (MaxValue / nProgressScale) > MaxInt
    nProgressScale = nProgressScale + 1
Loop
MaxValue = Fix((MaxValue / nProgressScale)) * 1.2

nScaleCount = 1
ProgressBar.Value = 0
ProgressBar.Min = 0
ProgressBar.Max = MaxValue
ProgressBar.Visible = True
nProgressInterval = nProgressScale

Erase MonGroup()
Erase MonsterInGame()
Erase ItemInGame()
Erase SpellInGame()
Erase TBScanned()
Erase TBRandom()
Erase TBCommands()
Erase ExcludedRooms()

Erase SpellFromContainerRef()
Erase TBFromBadSource()
ReDim MonGroup(39, 9999)

If chkLegit(0).Value = 1 _
    Or chkExcludeDefault.Value = 1 _
    Or (chkExcludeRooms.Value = 1 And lvExludedRooms.ListItems.Count > 0) Then
    
    If chkLegit(0).Value = 1 Or chkExcludeDefault.Value = 1 Then
        ReDim ExcludedRooms(1 To 3, lvExludedRooms.ListItems.Count + UBound(nDefaultExcludeMap()))
    Else
        ReDim ExcludedRooms(1 To 3, lvExludedRooms.ListItems.Count)
    End If
    
    x = 0
    If chkLegit(0).Value = 1 Or chkExcludeDefault.Value = 1 Then
        For x = 0 To UBound(nDefaultExcludeMap())
            ExcludedRooms(1, x) = nDefaultExcludeMap(x)
            ExcludedRooms(2, x) = nDefaultExcludeFrom(x)
            ExcludedRooms(3, x) = nDefaultExcludeTo(x)
        Next x
    End If
    
    If chkExcludeRooms.Value = 1 And lvExludedRooms.ListItems.Count > 0 Then
        For y = 1 To lvExludedRooms.ListItems.Count
            ExcludedRooms(1, x) = Val(lvExludedRooms.ListItems(y).Text)
            ExcludedRooms(2, x) = Val(lvExludedRooms.ListItems(y).ListSubItems(1).Text)
            ExcludedRooms(3, x) = Val(lvExludedRooms.ListItems(y).ListSubItems(2).Text)
            x = x + 1
        Next y
    End If
Else
    ReDim ExcludedRooms(1, 0)
    ExcludedRooms(1, 0) = -1
End If

nStatus = BTRCALL(BGETLAST, MonsterPosBlock, Monsterdatabuf, Len(Monsterdatabuf), ByVal MonsterKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    ReDim MonsterInGame(2000)
Else
    MonsterRowToStruct Monsterdatabuf.buf
    ReDim MonsterInGame(Monsterrec.Number)
End If

nStatus = BTRCALL(BGETLAST, SpellPosBlock, Spelldatabuf, Len(Spelldatabuf), ByVal SpellKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    ReDim SpellInGame(2000)
    ReDim SpellFromContainerRef(2000)
Else
    SpellRowToStruct Spelldatabuf.buf
    ReDim SpellInGame(Spellrec.Number)
    ReDim SpellFromContainerRef(Spellrec.Number)
End If

nStatus = BTRCALL(BGETLAST, ItemPosBlock, Itemdatabuf, Len(Itemdatabuf), ByVal ItemKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    ReDim ItemInGame(2500)
Else
    ItemRowToStruct Itemdatabuf.buf
    ReDim ItemInGame(Itemrec.Number)
End If

nStatus = BTRCALL(BGETLAST, TextblockPosBlock, TextblockDataBuf, Len(TextblockDataBuf), ByVal TextblockKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    ReDim TBScanned(15000, 10)
    ReDim TBRandom(15000)
    ReDim TBCommands(15000)
    ReDim TBFromBadSource(15000)
Else
    TextblockRowToStruct TextblockDataBuf.buf
    ReDim TBScanned(TextblockRec.Number, 10)
    ReDim TBRandom(TextblockRec.Number)
    ReDim TBCommands(TextblockRec.Number)
    ReDim TBFromBadSource(TextblockRec.Number)
End If

'''''''ReDim RoomInGame(17, 15000)

If chkOnly(0).Value = 1 Then
    bAllInGame = True
Else
    bAllInGame = False
End If

DoEvents
If (chkOnly(0).Value = 0) Or (chkOnly(0).Value = 1 And chkOnly(1).Value = 1) Then Call ExportItems
DoEvents
If bStopExport Then GoTo canceled:
If (chkOnly(0).Value = 0) Or (chkOnly(0).Value = 1 And chkOnly(3).Value = 1) Then Call ExportSpells
DoEvents
If bStopExport Then GoTo canceled:
If (chkOnly(0).Value = 0) Or (chkOnly(0).Value = 1 And chkOnly(4).Value = 1) Then Call ExportRooms
DoEvents
If bStopExport Then GoTo canceled:
Call ExportClasses
DoEvents
If bStopExport Then GoTo canceled:
Call ExportRaces
DoEvents
If bStopExport Then GoTo canceled:
If (chkOnly(0).Value = 0) Or (chkOnly(0).Value = 1 And chkOnly(9).Value = 1) Then Call ExportAbilities
DoEvents
If bStopExport Then GoTo canceled:
If (chkOnly(0).Value = 0) Or (chkOnly(0).Value = 1 And chkOnly(7).Value = 1) Then Call ExportShops
DoEvents
If bStopExport Then GoTo canceled:
If (chkOnly(0).Value = 0) Or (chkOnly(0).Value = 1 And chkOnly(2).Value = 1) Then Call ExportMonsters
DoEvents
If bStopExport Then GoTo canceled:
Call ExportVersionInfo
If bStopExport Then GoTo canceled:
DoEvents
If chkOnly(0).Value = 0 Then Call LocateRecords
If bStopExport Then GoTo canceled:

'messages run after cross-referencing: its Learnable flags tell player spells from monster-only ones
DoEvents
If (chkOnly(0).Value = 0) Or (chkOnly(0).Value = 1 And chkOnly(8).Value = 1) Then
    nMsgWarnings = MME_ExportMessages(tabMessages, sExportPath & "\NMR-Log_MMEMessages.txt", bStopExport, LearnableSpells(), TextblockCastSpells())
End If
If bStopExport Then GoTo canceled:

DoEvents
If (chkOnly(0).Value = 0) Or (chkOnly(2).Value = 1 And chkOnly(4).Value = 1) Then
    Call CalculateScriptValue
    If bStopExport Then GoTo canceled:
    Call ExportLairs
End If
If bStopExport Then GoTo canceled:

DoEvents
If chkOnly(0).Value = 0 Then Call FillTextblockCommands
If bStopExport Then GoTo canceled:
DoEvents
Call VerifyOneRecordInDBs
Call CloseDB
DoEvents

ProgressBar.Value = ProgressBar.Max
DoEvents

nTotalTime = Timer - StartTime
sTotalTime = CStr(Round(CDbl(nTotalTime / 60), 2))
sTotalTime = Left(sTotalTime, InStr(1, sTotalTime, ".") + 2)

MsgBox "Export Complete." & vbCrLf & vbCrLf & "Total time: " & sTotalTime & " minutes." _
    & IIf(nMsgWarnings > 0, vbCrLf & vbCrLf & nMsgWarnings & " message warnings written to NMR-Log_MMEMessages.txt", IIf(nMsgWarnings < 0, vbCrLf & vbCrLf & "Messages table export FAILED (see the earlier error).", "")), vbInformation
GoTo ReEnable:

canceled:
Call CloseDB(True)
MsgBox "Canceled.", vbOKOnly + vbExclamation

ReEnable:
On Error Resume Next
Erase MonGroup()
Erase MonsterInGame()
Erase SpellInGame()
Erase ItemInGame()
Erase TBScanned()
Erase TBRandom()
Erase TBCommands()
Erase ExcludedRooms()
'Erase RoomInGame()
Erase SpellFromContainerRef()
Erase TBFromBadSource()

Timer1.Enabled = False
Call UnLockMenus

For Each frmForm In Forms
    If Not frmForm Is Me And Not frmForm Is frmMain Then
        'frmForm.WindowState = vbNormal
        'frmForm.Show
        frmForm.Enabled = True
    End If
Next

frmMain.Enabled = True
ProgressBar.Visible = False
lblPanel(0).Caption = ""
lblPanel(1).Caption = ""

cmdCancel.Caption = "&Close"
cmdGo.Enabled = True
cmdNote.Enabled = True
txtDBVersion.Enabled = True
chkLegit(0).Enabled = True
chkLegit(1).Enabled = True
chkLegit(2).Enabled = True
txtConfigFile.Enabled = True
'cmdAddtlOptions.Enabled = True
cmdSelectConfig.Enabled = True
cmdSaveConfig.Enabled = True
txtCustom.Enabled = True
txtUpdateURL.Enabled = True
fraExcludeRooms.Enabled = True
fraOptions.Enabled = True

If chkLegit(0).Value = 1 Then
    Call EnableLegit(True)
Else
    Call EnableLegit(False)
End If

Set frmForm = Nothing
Exit Sub

error:
Call HandleError("cmdGo_Click")
On Error Resume Next
Call CloseDB(True)
Resume ReEnable:
End Sub

Private Function CalculateMonsterItemBonuses(nMonster As Long, nAbilities As Variant) As Integer
Dim x As Integer, y As Integer, nTest As Integer, nStatus As Integer
On Error GoTo error:

If Not IsDimmed(nAbilities) Then Exit Function

If Monsterrec.Number <> nMonster Then
    nStatus = BTRCALL(BGETEQUAL, MonsterPosBlock, Monsterdatabuf, Len(Monsterdatabuf), nMonster, KEY_BUF_LEN, 0)
    If Not nStatus = 0 Then
        MsgBox "Error on BGETEQUAL: " & BtrieveErrorCode(nStatus)
        Exit Function
    End If
    Call MonsterRowToStruct(Monsterdatabuf.buf)
End If

If Monsterrec.WeaponNumber > 0 Then
    If GetItemLimit(Monsterrec.WeaponNumber) = 0 Then
        For y = LBound(nAbilities) To UBound(nAbilities)
            nTest = ItemHasAbility(Monsterrec.WeaponNumber, nAbilities(y))
            If nTest > 0 Then
                CalculateMonsterItemBonuses = CalculateMonsterItemBonuses + nTest
            End If
        Next y
    End If
End If

For x = 0 To 9
    If Monsterrec.ItemNumber(x) > 0 Then
        If GetItemLimit(Monsterrec.ItemNumber(x)) = 0 Then
            For y = LBound(nAbilities) To UBound(nAbilities)
                nTest = ItemHasAbility(Monsterrec.ItemNumber(x), nAbilities(y))
                If nTest > 0 Then
                    If Monsterrec.ItemDropPer(x) > 100 Then Monsterrec.ItemDropPer(x) = 100
                    CalculateMonsterItemBonuses = CalculateMonsterItemBonuses + (nTest * (Monsterrec.ItemDropPer(x) / 100))
                End If
            Next y
        End If
    End If
Next x

out:
On Error Resume Next
Exit Function
error:
Call HandleError("CalculateMonsterItemBonuses")
Resume out:
End Function

Private Function CalculateMonsterAvgDmg(ByVal nMonster As Long) As MonsterSimResults
Dim nStatus As Integer, x As Integer, y As Integer
Dim nPercent As Integer, sTemp As String, nTest As Integer
Dim nDamageArr As Variant, nAccyArr As Variant
Dim nItemDamageBonus As Integer, nItemAccyBonus As Integer
On Error GoTo error:

If Monsterrec.Number <> nMonster Then
    nStatus = BTRCALL(BGETEQUAL, MonsterPosBlock, Monsterdatabuf, Len(Monsterdatabuf), nMonster, KEY_BUF_LEN, 0)
    If Not nStatus = 0 Then
        MsgBox "Error on BGETEQUAL: " & BtrieveErrorCode(nStatus)
        Exit Function
    End If
    Call MonsterRowToStruct(Monsterdatabuf.buf)
End If

Call clsMonAtkSim.ResetValues
clsMonAtkSim.bUseCPU = True
clsMonAtkSim.nCombatLogMaxRounds = 0
clsMonAtkSim.nNumberOfRounds = 2000
clsMonAtkSim.nUserMR = 50
clsMonAtkSim.bDynamicCalc = True
clsMonAtkSim.nDynamicCalcDifference = 0.01

clsMonAtkSim.nEnergyPerRound = Monsterrec.Energy

nDamageArr = Array(4) '4=max damage
nAccyArr = Array(22, 105, 106) '22, 105, 106 = accuracy

nItemDamageBonus = CalculateMonsterItemBonuses(nMonster, nDamageArr)
nItemAccyBonus = CalculateMonsterItemBonuses(nMonster, nAccyArr)

For x = 0 To 4
    If Monsterrec.AttackType(x) > 0 And Monsterrec.AttackType(x) < 4 Then
        sTemp = GetMonsterAttackName(Monsterrec.Number, x, 20)
        If InStr(1, sTemp, " you ", vbTextCompare) Then
            sTemp = Mid(sTemp, 1, InStr(1, sTemp, " you ", vbTextCompare))
        ElseIf Right(sTemp, 4) = " you" Then
            sTemp = Left(sTemp, Len(sTemp) - 4)
        End If
        clsMonAtkSim.sAtkName(x) = Trim(sTemp)
        clsMonAtkSim.nAtkType(x) = Monsterrec.AttackType(x)
        clsMonAtkSim.nAtkEnergy(x) = Monsterrec.AttackEnergy(x)
        clsMonAtkSim.nAtkChance(x) = Monsterrec.AttackPer(x)
        
        If Monsterrec.AttackType(x) = 2 Then 'spell
            nStatus = GetSpell(Monsterrec.AttackAccuSpell(x))
            If nStatus = 0 Then
                If Spellrec.Target = 12 Then
                    nTest = SpellHasAbility(Monsterrec.AttackAccuSpell(x), 1) '1=damage
                    If nTest > -1 Then
                        'MsgBox "Attack #" & (x + 1) & " (" & txtAtkName(x).Text & ") has an area attack spell in a regular attack slot using ability 1 (damage) instead of 17 (damage-MR). " _
                            & "This is an error and MMUD will not cast this.  Area attack spells must use ability 17 (or possibly 8-drain?).  The min/max damage and energy cost has been zero'd out for the sim to reflect the game.", vbExclamation
                        clsMonAtkSim.nAtkDuration(x) = 0
                        clsMonAtkSim.nAtkMin(x) = 0
                        clsMonAtkSim.nAtkMax(x) = 0
                        clsMonAtkSim.nAtkEnergy(x) = 0
                        GoTo next_attack_slot:
                    End If
                End If
                
                clsMonAtkSim.nAtkResist(x) = Spellrec.TypeOfResists
                clsMonAtkSim.nAtkDuration(x) = GetSpellDuration(Monsterrec.AttackAccuSpell(x), Monsterrec.AttackMaxHCastLvl(x))
                clsMonAtkSim.nAtkMin(x) = 0
                clsMonAtkSim.nAtkMax(x) = 0
                
                nTest = SpellHasAbility(Monsterrec.AttackAccuSpell(x), 1) '1=damage
                If nTest >= 0 Then
                    clsMonAtkSim.nAtkMRdmgResist(x) = 0 'NO MR resist
                    If nTest > 0 Then
                        clsMonAtkSim.nAtkMin(x) = nTest
                        clsMonAtkSim.nAtkMax(x) = nTest
                    Else
                        clsMonAtkSim.nAtkMin(x) = GetSpellMinDamage(Monsterrec.AttackAccuSpell(x), Monsterrec.AttackMaxHCastLvl(x))
                        clsMonAtkSim.nAtkMax(x) = GetSpellMaxDamage(Monsterrec.AttackAccuSpell(x), Monsterrec.AttackMaxHCastLvl(x))
                    End If
                End If
                
                nTest = SpellHasAbility(Monsterrec.AttackAccuSpell(x), 17) '17=damage
                If nTest >= 0 Then
                    clsMonAtkSim.nAtkMRdmgResist(x) = 1 'MR resist
                    If nTest > 0 Then
                        clsMonAtkSim.nAtkMin(x) = nTest
                        clsMonAtkSim.nAtkMax(x) = nTest
                    Else
                        clsMonAtkSim.nAtkMin(x) = GetSpellMinDamage(Monsterrec.AttackAccuSpell(x), Monsterrec.AttackMaxHCastLvl(x))
                        clsMonAtkSim.nAtkMax(x) = GetSpellMaxDamage(Monsterrec.AttackAccuSpell(x), Monsterrec.AttackMaxHCastLvl(x))
                    End If
                End If
                
                nTest = SpellHasAbility(Monsterrec.AttackAccuSpell(x), 8) '8=drain
                If nTest >= 0 Then
                    clsMonAtkSim.nAtkMRdmgResist(x) = 0 'NO MR resist
                    If nTest > 0 Then
                        clsMonAtkSim.nAtkMin(x) = nTest
                        clsMonAtkSim.nAtkMax(x) = nTest
                    Else
                        clsMonAtkSim.nAtkMin(x) = GetSpellMinDamage(Monsterrec.AttackAccuSpell(x), Monsterrec.AttackMaxHCastLvl(x))
                        clsMonAtkSim.nAtkMax(x) = GetSpellMaxDamage(Monsterrec.AttackAccuSpell(x), Monsterrec.AttackMaxHCastLvl(x))
                    End If
                End If
                
            Else
                clsMonAtkSim.nAtkMin(x) = 0
                clsMonAtkSim.nAtkMax(x) = 0
            End If
            clsMonAtkSim.nAtkSuccess(x) = Monsterrec.AttackMinHCastPer(x)
        Else
            clsMonAtkSim.nAtkMin(x) = Monsterrec.AttackMinHCastPer(x) + nItemDamageBonus
            clsMonAtkSim.nAtkMax(x) = Monsterrec.AttackMaxHCastLvl(x) + nItemDamageBonus
            clsMonAtkSim.nAtkSuccess(x) = Monsterrec.AttackAccuSpell(x) + nItemAccyBonus
            If Monsterrec.AttackHitSpell(x) > 0 Then
                
                nStatus = GetSpell(Monsterrec.AttackHitSpell(x))
                If nStatus = 0 Then
                    clsMonAtkSim.nAtkResist(x) = Spellrec.TypeOfResists
                    clsMonAtkSim.nAtkDuration(x) = GetSpellDuration(Monsterrec.AttackHitSpell(x))
                    
                    If SpellHasAbility(Monsterrec.AttackHitSpell(x), 1) >= 0 Then
                        clsMonAtkSim.nAtkMRdmgResist(x) = 0
                        clsMonAtkSim.nAtkHitSpellMin(x) = GetSpellMinDamage(Monsterrec.AttackHitSpell(x))
                        clsMonAtkSim.nAtkHitSpellMax(x) = GetSpellMaxDamage(Monsterrec.AttackHitSpell(x))
                        
                    ElseIf SpellHasAbility(Monsterrec.AttackHitSpell(x), 17) >= 0 Then
                        clsMonAtkSim.nAtkMRdmgResist(x) = 1
                        clsMonAtkSim.nAtkHitSpellMin(x) = GetSpellMinDamage(Monsterrec.AttackHitSpell(x))
                        clsMonAtkSim.nAtkHitSpellMax(x) = GetSpellMaxDamage(Monsterrec.AttackHitSpell(x))
                        
                    Else
                        clsMonAtkSim.nAtkHitSpellMin(x) = 0
                        clsMonAtkSim.nAtkHitSpellMax(x) = 0
                    End If
                End If
            End If
        End If
    End If
next_attack_slot:
Next x

nPercent = 0
For x = 0 To 4
    If Monsterrec.SpellNumber(x) > 0 Then
        nStatus = GetSpell(Monsterrec.SpellNumber(x))
        If nStatus = 0 Then
            clsMonAtkSim.sBetweenRoundName(x) = ClipNull(Spellrec.Name)
            clsMonAtkSim.nBetweenRoundResistType(x) = Spellrec.TypeOfResists
            clsMonAtkSim.nBetweenRoundChance(x) = Monsterrec.SpellCastPer(x)
            clsMonAtkSim.nBetweenRoundDuration(x) = GetSpellDuration(Monsterrec.SpellNumber(x), Monsterrec.SpellCastLvl(x))
            
            nTest = SpellHasAbility(Monsterrec.SpellNumber(x), 1) '1=damage
            If nTest >= 0 Then
                clsMonAtkSim.nBetweenRoundResistDmgMR(x) = 0 'NO MR resist
                If nTest > 0 Then
                    clsMonAtkSim.nBetweenRoundMin(x) = nTest
                    clsMonAtkSim.nBetweenRoundMax(x) = nTest
                Else
                    clsMonAtkSim.nBetweenRoundMin(x) = GetSpellMinDamage(Monsterrec.SpellNumber(x), Monsterrec.SpellCastLvl(x))
                    clsMonAtkSim.nBetweenRoundMax(x) = GetSpellMaxDamage(Monsterrec.SpellNumber(x), Monsterrec.SpellCastLvl(x))
                End If
            End If
            
            nTest = SpellHasAbility(Monsterrec.SpellNumber(x), 17) '17=damage-mr
            If nTest >= 0 Then
                clsMonAtkSim.nBetweenRoundResistDmgMR(x) = 1 'MR resist
                If nTest > 0 Then
                    clsMonAtkSim.nBetweenRoundMin(x) = nTest
                    clsMonAtkSim.nBetweenRoundMax(x) = nTest
                Else
                    clsMonAtkSim.nBetweenRoundMin(x) = GetSpellMinDamage(Monsterrec.SpellNumber(x), Monsterrec.SpellCastLvl(x))
                    clsMonAtkSim.nBetweenRoundMax(x) = GetSpellMaxDamage(Monsterrec.SpellNumber(x), Monsterrec.SpellCastLvl(x))
                End If
            End If
            
            nTest = SpellHasAbility(Monsterrec.SpellNumber(x), 8) '8=drain
            If nTest >= 0 Then
                clsMonAtkSim.nBetweenRoundResistDmgMR(x) = 0 'NO MR resist
                If nTest > 0 Then
                    clsMonAtkSim.nBetweenRoundMin(x) = nTest
                    clsMonAtkSim.nBetweenRoundMax(x) = nTest
                Else
                    clsMonAtkSim.nBetweenRoundMin(x) = GetSpellMinDamage(Monsterrec.SpellNumber(x), Monsterrec.SpellCastLvl(x))
                    clsMonAtkSim.nBetweenRoundMax(x) = GetSpellMaxDamage(Monsterrec.SpellNumber(x), Monsterrec.SpellCastLvl(x))
                End If
            End If
        End If
    End If
Next x

For x = 0 To 4
    If Len(clsMonAtkSim.sAtkName(x)) > 0 Then
        For y = 0 To 4
            If y <> x And clsMonAtkSim.sAtkName(x) = clsMonAtkSim.sAtkName(y) Then
                clsMonAtkSim.sAtkName(x) = Trim(clsMonAtkSim.sAtkName(x)) & (x + 1)
                clsMonAtkSim.sAtkName(y) = Trim(clsMonAtkSim.sAtkName(y)) & (y + 1)
            End If
        Next y
    End If
Next x

clsMonAtkSim.RunSim
'If nMonster = 53 Then
'    Debug.Print 53
'End If
CalculateMonsterAvgDmg.nAvgDmgTotal = clsMonAtkSim.nAverageDamage
CalculateMonsterAvgDmg.nAvgDmgPhys = clsMonAtkSim.nAverageDamagePhys
CalculateMonsterAvgDmg.nAvgDmgSpell = clsMonAtkSim.nAverageDamageSpell

out:
On Error Resume Next
Exit Function
error:
Call HandleError("CalculateMonsterAvgDmg")
Resume out:
End Function

Private Sub VerifyOneRecordInDBs()
Dim x As Integer
On Error GoTo error:

If chkOnly(0).Value = 1 Then
    If tabShops.RecordCount = 0 Then
        tabShops.AddNew
        tabShops.Fields("Number") = 0
        tabShops.Fields("Name") = "filler"
        tabShops.Fields("ShopType") = 0
        tabShops.Fields("MinLVL") = 0
        tabShops.Fields("MaxLVL") = 0
        tabShops.Fields("Markup%") = 0
        tabShops.Fields("ClassRest") = 0
        tabShops.Fields("In Game") = 0
        tabShops.Fields("Assigned To") = Chr(0)
        
        For x = 0 To 19
            tabShops.Fields("Item-" & x) = 0
            tabShops.Fields("Max-" & x) = 0
            tabShops.Fields("Time-" & x) = 0
            tabShops.Fields("Amount-" & x) = 0
            tabShops.Fields("%-" & x) = 0
        Next
        
        tabShops.Update
    End If
    If tabItems.RecordCount = 0 Then
        tabItems.AddNew
        tabItems.Fields("Number") = 0
        tabItems.Fields("Name") = "filler"
        tabItems.Fields("Limit") = 0
        tabItems.Fields("Encum") = 0
        tabItems.Fields("ItemType") = 0
        tabItems.Fields("UseCount") = 0
        tabItems.Fields("Price") = 0
        tabItems.Fields("Currency") = 0
        tabItems.Fields("Min") = 0
        tabItems.Fields("Max") = 0
        tabItems.Fields("ArmourClass") = 0
        tabItems.Fields("DamageResist") = 0
        tabItems.Fields("WeaponType") = 0
        tabItems.Fields("ArmourType") = 0
        tabItems.Fields("Worn") = 0
        tabItems.Fields("Accy") = 0
        tabItems.Fields("Gettable") = 0
        tabItems.Fields("StrReq") = 0
        tabItems.Fields("Speed") = 0
        tabItems.Fields("Not Droppable") = 0
        tabItems.Fields("Destroy On Death") = 0
        tabItems.Fields("Retain After Uses") = 0
        tabItems.Fields("In Game") = 0
        tabItems.Fields("Obtained From") = Chr(0)
        tabItems.Fields("References") = Chr(0)
        tabItems.Fields("HitVerbs") = Chr(0)
        tabItems.Fields("HitVerbsOther") = Chr(0)
        tabItems.Fields("MissVerbs") = Chr(0)
        tabItems.Fields("UseCode") = Chr(0)
        If ItemsHasOldSpellLists Then
            tabItems.Fields("UseSpells") = Chr(0)
            tabItems.Fields("HitSpells") = Chr(0)
        End If
        
        For x = 0 To 9
            tabItems.Fields("ClassRest-" & x) = 0
        Next
        
        For x = 0 To 9
            tabItems.Fields("RaceRest-" & x) = 0
        Next
        
        For x = 0 To 9
            tabItems.Fields("NegateSpell-" & x) = 0
        Next
        
        For x = 0 To 19
            tabItems.Fields("Abil-" & x) = 0
            tabItems.Fields("AbilVal-" & x) = 0
        Next
    
        tabItems.Update
    End If
    If tabMonsters.RecordCount = 0 Then
        tabMonsters.AddNew
        tabMonsters.Fields("Number") = 0
        tabMonsters.Fields("Name") = "filler"
        tabMonsters.Fields("Weapon") = 0
        tabMonsters.Fields("ArmourClass") = 0
        tabMonsters.Fields("DamageResist") = 0
        tabMonsters.Fields("Follow%") = 0
        tabMonsters.Fields("MagicRes") = 0
        tabMonsters.Fields("BSDefense") = 0
        tabMonsters.Fields("EXP") = 0
        
        If eDatFileVersion >= v111j Then
            tabMonsters.Fields("ExpMulti") = 0
        End If
        
        tabMonsters.Fields("HP") = 0
        tabMonsters.Fields("Energy") = 0
        tabMonsters.Fields("AvgDmg") = 0
        tabMonsters.Fields("AvgDmgPhys") = 0 '2025.06.05
        tabMonsters.Fields("AvgDmgSpell") = 0
'        tabMonsters.Fields("AvgDmgSpellResist") = 0
'        tabMonsters.Fields("AvgDmgSpellResistAM") = 0
        tabMonsters.Fields("GreetTXT") = 0
        tabMonsters.Fields("HPRegen") = 0
        tabMonsters.Fields("CharmLvL") = 0
        tabMonsters.Fields("Type") = 0
        tabMonsters.Fields("Undead") = 0
        tabMonsters.Fields("Align") = 0
        tabMonsters.Fields("RegenTime") = 0
        tabMonsters.Fields("R") = 0
        tabMonsters.Fields("P") = 0
        tabMonsters.Fields("G") = 0
        tabMonsters.Fields("S") = 0
        tabMonsters.Fields("C") = 0
        tabMonsters.Fields("DeathSpell") = 0
        tabMonsters.Fields("CreateSpell") = 0
        tabMonsters.Fields("In Game") = 0
        tabMonsters.Fields("Summoned By") = Chr(0)
        
        For x = 0 To 4
            tabMonsters.Fields("AttName-" & x) = ""
            tabMonsters.Fields("AttType-" & x) = 0
            tabMonsters.Fields("AttAcc-" & x) = 0
            tabMonsters.Fields("Att%-" & x) = 0
            tabMonsters.Fields("AttTrue%-" & x) = 0
            tabMonsters.Fields("AttMin-" & x) = 0
            tabMonsters.Fields("AttMax-" & x) = 0
            tabMonsters.Fields("AttEnergy-" & x) = 0
            tabMonsters.Fields("AttHitSpell-" & x) = 0
            tabMonsters.Fields("MidSpell-" & x) = 0
            tabMonsters.Fields("MidSpell%-" & x) = 0
            tabMonsters.Fields("MidSpellLVL-" & x) = 0
        Next
        
        For x = 0 To 9
            tabMonsters.Fields("DropItem-" & x) = 0
            'tabMonsters.Fields("DropItemUses-" & x) = Monsterrec.ItemUses(x)
            tabMonsters.Fields("DropItem%-" & x) = 0
        Next
        
        For x = 0 To 9
            tabMonsters.Fields("Abil-" & x) = 0
            tabMonsters.Fields("AbilVal-" & x) = 0
        Next
        tabMonsters.Update
    End If
    If tabSpells.RecordCount = 0 Then
        tabSpells.AddNew
        tabSpells.Fields("Number") = 0
        tabSpells.Fields("Name") = "filler"
        tabSpells.Fields("Short") = Chr(0)
        tabSpells.Fields("ReqLevel") = 0
        tabSpells.Fields("EnergyCost") = 0
        tabSpells.Fields("ManaCost") = 0
        tabSpells.Fields("MinBase") = 0
        tabSpells.Fields("MaxBase") = 0
        tabSpells.Fields("Diff") = 0
        tabSpells.Fields("Targets") = 0
        tabSpells.Fields("Dur") = 0
        tabSpells.Fields("AttType") = 0
        tabSpells.Fields("TypeOfResists") = 0
        tabSpells.Fields("Magery") = 0
        tabSpells.Fields("MageryLVL") = 0
        tabSpells.Fields("Cap") = 0
        tabSpells.Fields("MaxIncLVLs") = 0
        tabSpells.Fields("MaxInc") = 0
        tabSpells.Fields("MinIncLVLs") = 0
        tabSpells.Fields("MinInc") = 0
        tabSpells.Fields("DurIncLVLs") = 0
        tabSpells.Fields("DurInc") = 0
        tabSpells.Fields("Learnable") = 0
        tabSpells.Fields("Learned From") = Chr(0)
        tabSpells.Fields("Casted By") = Chr(0)
        tabSpells.Fields("Classes") = Chr(0)
        
        For x = 0 To 9
            tabSpells.Fields("Abil-" & x) = 0
            tabSpells.Fields("AbilVal-" & x) = 0
        Next
    
        tabSpells.Update
    End If
'    If tabRooms.RecordCount = 0 Then
'        tabRooms.AddNew
'        tabRooms.Fields("Map Number") = 1
'        tabRooms.Fields("Room Number") = 1
'        tabRooms.Fields("Name") = "null"
'        tabRooms.Update
'    End If
End If
    

out:
Exit Sub
error:
Call HandleError("VerifyOneRecordInDBs")
Resume out:
    
End Sub
'True when sEntry is one of the ", " separated entries of sList. A plain InStr would also find
'"Room 3/1" in "Room 3/10" or "Textblock #14" in "Textblock #142" and skip them.
'An empty sEntry counts as listed (there is nothing to add).
Private Function EntryListed(ByVal sList As String, ByVal sEntry As String) As Boolean

If sEntry = "" Then
    EntryListed = True
Else
    EntryListed = InStr(1, ", " & sList & ", ", ", " & sEntry & ", ") > 0
End If

End Function

Private Sub MarkShopInGame(ByVal nNum As Long, sFrom As String)
Dim sTemp As String

Dim nYesNo As Integer
On Error GoTo error:

If nNum = 0 Then Exit Sub

tabShops.Index = "pkShops"
tabShops.Seek "=", nNum
If tabShops.NoMatch = False Then
    
    'if the "sFrom" is already in the assigned to field, dont do it again
    sTemp = tabShops.Fields("Assigned To")
    If EntryListed(sTemp, sFrom) Then Exit Sub
    
    If sTemp = Chr(0) Then
        sTemp = ""
    Else
        sTemp = sTemp & ", "
    End If
    
    sTemp = sTemp & sFrom
    If Len(sTemp) > 250 Then sTemp = Left(sTemp, 248) & "+" & Chr(0)
    
    tabShops.Edit
    tabShops.Fields("In Game") = 1
    tabShops.Fields("Assigned To") = sTemp
    tabShops.Update
End If

Exit Sub

error:
Call HandleError("MarkShopInGame: #" & nNum)
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then bStopExport = True
        
End Sub
Private Sub MarkMonsterInGame(ByVal nNum As Long, sFrom As String)
Dim sTemp As String

Dim nYesNo As Integer
On Error GoTo error:

If nNum = 0 Then Exit Sub

If UBound(MonsterInGame()) < nNum Then ReDim Preserve MonsterInGame(nNum)
If Not MonsterInGame(nNum) Then bSomethingMarkedInGame = True
MonsterInGame(nNum) = True

tabMonsters.Index = "pkMonsters"
tabMonsters.Seek "=", nNum
If Not tabMonsters.NoMatch = True Then

    'if the "sFrom" is already in the assigned to field, dont do it again
    sTemp = tabMonsters.Fields("Summoned By")
    If EntryListed(sTemp, sFrom) Then Exit Sub
    
    If sTemp = Chr(0) Then
        sTemp = ""
    Else
        sTemp = sTemp & ", "
    End If
        
    sTemp = sTemp & sFrom
    If Len(sTemp) > 20000 Then sTemp = Left(sTemp, 19999) & "+" & Chr(0)
    
    tabMonsters.Edit
    tabMonsters.Fields("In Game") = 1
    tabMonsters.Fields("Summoned By") = sTemp
    tabMonsters.Update
End If

Exit Sub

error:
Call HandleError("MarkMonsterInGame: #" & nNum)
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then bStopExport = True
        
End Sub

Private Sub MarkItemInGame(ByVal nNum As Long, Optional ByVal sFrom As String, _
    Optional ByVal DontMarkInGame As Boolean, Optional ByVal bReference As Boolean = False)
Dim sTemp As String, sField As String
Dim nYesNo As Integer
On Error GoTo error:

If nNum = 0 Then Exit Sub

If bReference Then
    sField = "References"
Else
    sField = "Obtained From"
End If

If UBound(ItemInGame()) < nNum Then ReDim Preserve ItemInGame(nNum)
If Not ItemInGame(nNum) Then bSomethingMarkedInGame = True
ItemInGame(nNum) = True

'hidden room items are exported as placed only when referenced and not gettable (see AddReferencedInvisItems)
If bReference And Not dictRefItems Is Nothing Then
    If Not dictRefItems.Exists(CStr(nNum)) Then dictRefItems.add CStr(nNum), True
End If

'If InStr(1, sFrom, "9494") > 0 Then
'    Debug.Print ""
'End If

tabItems.Index = "pkItems"
tabItems.Seek "=", nNum
If tabItems.NoMatch = False Then
    
    'if the "sFrom" is already in the assigned to field, dont do it again
    sTemp = tabItems.Fields(sField)
    If sFrom = "" Then GoTo nofrom:
    'whole entries only ("Room(x) 1/5" is not present because "Room(x) 1/50-52(3%)" is)
    If EntryListed(sTemp, sFrom) Then Exit Sub

    If sTemp = Chr(0) Then
        sTemp = ""
    Else
        sTemp = sTemp & ", "
    End If
        
    sTemp = sTemp & sFrom
    If Len(sTemp) > 2000 Then sTemp = Left(sTemp, 1995) & "+" & Chr(0)

nofrom:
    tabItems.Edit
    If Not DontMarkInGame Then tabItems.Fields("In Game") = 1
    tabItems.Fields(sField) = sTemp
    tabItems.Update
End If

Exit Sub

error:
Call HandleError("MarkItemInGame: #" & nNum)
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then bStopExport = True
        
End Sub
Private Sub MarkSpellInGame(ByVal nNum As Long, Optional ByVal sFrom As String, _
    Optional bLearned As Boolean, Optional sClasses As String)
Dim sTemp As String, sNewArr() As String ', x As Long

Dim nYesNo As Integer
On Error GoTo error:

If nNum = 0 Then Exit Sub

If UBound(SpellInGame()) < nNum Then ReDim Preserve SpellInGame(nNum)
If Not SpellInGame(nNum) Then bSomethingMarkedInGame = True
SpellInGame(nNum) = True


'if we are not defining where the spell is learned from, exit

tabSpells.Index = "pkSpells"
tabSpells.Seek "=", nNum
If tabSpells.NoMatch = False Then
    
    If bLearned = True And Not sFrom = "" Then
        'if the "sFrom" is already in the assigned to field, dont do it again
        sTemp = tabSpells.Fields("Learned From")
        If EntryListed(sTemp, sFrom) Then Exit Sub
        
        If sTemp = Chr(0) Then
            sTemp = ""
        Else
            sTemp = sTemp & ", "
        End If
            
        sTemp = sTemp & sFrom
        If Len(sTemp) > 250 Then sTemp = Left(sTemp, 248) & "+" & Chr(0)
        
        tabSpells.Edit
        tabSpells.Fields("Learnable") = 1
        tabSpells.Fields("Learned From") = sTemp
        
        If Not sClasses = "" And Not tabSpells.Fields("Classes") = "(*)" Then
            If sClasses = "(*)" Or tabSpells.Fields("Classes") = "" Or tabSpells.Fields("Classes") = Chr(0) Then
                tabSpells.Fields("Classes") = sClasses
            Else
                sNewArr = MergeStringArrays(StringOfNumbersToArray(tabSpells.Fields("Classes")), StringOfNumbersToArray(sClasses))
                sClasses = "(" & Join(sNewArr, "),(") & ")"
                tabSpells.Fields("Classes") = sClasses
            End If
        End If
        
        tabSpells.Update
    Else
        'if the "sFrom" is already in the assigned to field, dont do it again
        sTemp = tabSpells.Fields("Casted By")
        If EntryListed(sTemp, sFrom) Then Exit Sub
        
        If sFrom = "" Then GoTo nofrom:
        
        If sTemp = Chr(0) Then
            sTemp = ""
        Else
            sTemp = sTemp & ", "
        End If
            
        sTemp = sTemp & sFrom
        If Len(sTemp) > 250 Then sTemp = Left(sTemp, 248) & "+" & Chr(0)
        
nofrom:
        tabSpells.Edit
        tabSpells.Fields("Casted By") = sTemp
        tabSpells.Update
    End If
End If

Exit Sub

error:
Call HandleError("MarkSpellInGame: #" & nNum)
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then bStopExport = True
        
End Sub
Private Sub MarkTBInGame(ByVal nNum As Long, ByVal sFrom As String, Optional ByVal bRandom As Boolean)
Dim sTemp As String

Dim nYesNo As Integer
On Error GoTo error:

If nNum = 0 Then Exit Sub

tabTBInfo.Index = "pkTBInfo"
tabTBInfo.Seek "=", nNum
'if nomatch add a new one, if match add sfrom
If tabTBInfo.NoMatch = True Then
    bSomethingMarkedInGame = True
    tabTBInfo.AddNew
    tabTBInfo.Fields("Number") = nNum
    tabTBInfo.Fields("LinkTo") = 0
    tabTBInfo.Fields("Action") = Chr(0)
    'tabTBInfo.Fields("Random") = 0
    sTemp = ""
Else
    'if the "sFrom" is already in the Called From field, dont do it again
    sTemp = tabTBInfo.Fields("Called From")
    If EntryListed(sTemp, sFrom) Then Exit Sub
    
    If sTemp = Chr(0) Then
        sTemp = ""
    Else
        sTemp = sTemp & ", "
    End If
    tabTBInfo.Edit
End If

sTemp = sTemp & sFrom
If Len(sTemp) > 250 Then sTemp = Left(sTemp, 248) & "+" & Chr(0)

tabTBInfo.Fields("Called From") = sTemp
If bRandom Then
'    tabTBInfo.Fields("Random") = 1
    'if this is a randomized block
    'commented out because can only resize last dimension -- If UBound(TBRandom(), 1) < TextblockRec.Number Then ReDim Preserve TBRandom(TextblockRec.Number, UBound(TBRandom(), 2))
    'If UBound(TBRandom(), 2) < TextblockRec.PartNum Then ReDim Preserve TBRandom(UBound(TBRandom(), 1), TextblockRec.PartNum)
    
    TBRandom(nNum) = True
End If
tabTBInfo.Update

Exit Sub

error:
Call HandleError("MarkTBInGame: #" & nNum)
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then bStopExport = True

End Sub

Private Function IsExcludedRoom(nMap As Long, nRoom As Long, Optional bDefaultOnly As Boolean = False) As Boolean
Dim x As Long, nMaxIterate As Long
On Error GoTo error:

IsExcludedRoom = False

If Not ExcludedRooms(1, 0) = -1 Then
    If bDefaultOnly Then
        nMaxIterate = UBound(nDefaultExcludeMap())
    Else
        nMaxIterate = UBound(ExcludedRooms(), 2)
    End If
    
    For x = 0 To nMaxIterate
        If nMap = ExcludedRooms(1, x) Then
            If nRoom >= ExcludedRooms(2, x) And nRoom <= ExcludedRooms(3, x) Then
                IsExcludedRoom = True
                Exit Function
            End If
        End If
    Next x
End If

out:
Exit Function
error:
Call HandleError("IsExcludedRoom")
Resume out:
End Function

Private Sub ScanRooms()
On Error GoTo error:
Dim nStatus As Integer, x As Integer, nRec As Long, y As Integer ', nIndexExp As Double
Dim tLairInfo As LairInfoType, nYesNo As Integer ', nMobsInIndex As Integer
Dim sGroupIndex As String ', tNONLairInfo As NONLairInfoType
Dim nTempLairCount As Long

'-------------------------------
'       ROOMS
'-------------------------------

nStatus = BTRCALL(BGETFIRST, RoomPosBlock, Roomdatabuf, Len(Roomdatabuf), ByVal RoomKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then Exit Sub

lblPanel(1).Caption = "Searching Rooms (" & 0 & ")"

nRec = 1
Do While nStatus = 0 And bStopExport = False
    RoomRowToStruct Roomdatabuf.buf
    
    'lblPanel(1).Caption = "Searching Rooms (" & nRec & ")"
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = "Searching Rooms (" & nRec & ")"
    End If
    
    If chkHideExcludedRooms.Value = 1 Then
        If IsExcludedRoom(Roomrec.MapNumber, Roomrec.RoomNumber, True) Then GoTo Skip:
    Else
        If IsExcludedRoom(Roomrec.MapNumber, Roomrec.RoomNumber, False) Then GoTo Skip:
    End If
    
    'mark items that are placed items as in the game
    For x = 0 To 9
        If Roomrec.PlacedItems(x) > 0 Then
            Call MarkItemInGame(Roomrec.PlacedItems(x), "Room " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber)
        End If
    Next
    
    'mark sign items that are hidden in room as in the game (some items are just always hidden cause they aren't getable)
    For x = 0 To 14
        If Roomrec.InvisItems(x) > 0 Then
            If GetItemTypeNumber(Roomrec.InvisItems(x)) = 3 Then 'sign
                Call MarkItemInGame(Roomrec.InvisItems(x), "Room " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber)
            End If
        End If
    Next
    
    'mark shops that are assigned to a room as in game
    If Roomrec.Type = 1 And Roomrec.ShopNum > 0 Then
        Call MarkShopInGame(Roomrec.ShopNum, "Room " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber)
    End If
    
    'mark monsters assigned as a perm npc as in game
    If Roomrec.PermNPC > 0 Then
        Call MarkMonsterInGame(Roomrec.PermNPC, "Room " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber)
    End If
    
    'insert/mark command textblock into tbinfo so it gets scanned
    If Roomrec.CmdText > 0 Then
        TBCommands(Roomrec.CmdText) = True
        Call MarkTBInGame(Roomrec.CmdText, "Room " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber)
    End If
    
    'room spell
    If Roomrec.Spell > 0 Then
        Call MarkSpellInGame(Roomrec.Spell, "Room " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber)
    End If
    
    'room exits
    For x = 0 To 9
        If Not Roomrec.RoomExit(x) = 0 Then
            Select Case Roomrec.RoomType(x)
                Case 2, 3, 17: 'ticket, item , key
                    Call MarkItemInGame(Roomrec.Para1(x), "Room " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber, True, True)
                Case 7, 11, 12: 'door, gate, remote act
                    Call MarkItemInGame(Roomrec.Para4(x), "Room " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber, True, True)
                Case 22: 'Cast
                    Call MarkSpellInGame(Roomrec.Para1(x), "Room " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber)
                    Call MarkSpellInGame(Roomrec.Para2(x), "Room " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber)
                Case 24: 'Spell Trap
                    Call MarkSpellInGame(Roomrec.Para1(x), "Room " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber)
            End Select
        End If
    Next x

    'mark which group and indexs this room includes
    If Roomrec.MinIndex <= Roomrec.MaxIndex And Roomrec.MaxIndex > 0 Then
        
        sGroupIndex = CStr(Roomrec.MonsterType) & "-" & CStr(Roomrec.MinIndex) & "-" & CStr(Roomrec.MaxIndex)
        tLairInfo = GetLairInfo(sGroupIndex) ' & "-" & CStr(Roomrec.MaxRegen)
        
        If Roomrec.MaxRegen > 0 And Roomrec.Type = 3 Then 'lair
            
            If nTempLairCount >= nProgressScale Then
                ProgressBar.Max = ProgressBar.Max + 1
                nTempLairCount = 0
            Else
                nTempLairCount = nTempLairCount + 1
            End If
            
            If tLairInfo.nMobs = 0 Then
                For x = Roomrec.MinIndex To Roomrec.MaxIndex
                    For y = 0 To 14
                        If Not MGIL(Roomrec.MonsterType, x).nNumber(y) = 0 Then
                            If GetMonsterRegen(MGIL(Roomrec.MonsterType, x).nNumber(y)) = 0 Then
                                
                                tLairInfo.sMobList = tLairInfo.sMobList & MGIL(Roomrec.MonsterType, x).nNumber(y) & ","
                                tLairInfo.nAvgExp = tLairInfo.nAvgExp + GetMonsterExp(MGIL(Roomrec.MonsterType, x).nNumber(y))
                                tLairInfo.nMobs = tLairInfo.nMobs + 1
                                
                            End If
                        End If
                    Next y
                Next x
                
                If tLairInfo.nMobs > 0 Then
                    tLairInfo.sMobList = Left(tLairInfo.sMobList, Len(tLairInfo.sMobList) - 1)
                    tLairInfo.nAvgExp = Round(tLairInfo.nAvgExp / tLairInfo.nMobs)
                    'Call SetLairInfo(tLairInfo)
                End If
            End If
            
            If Roomrec.Delay = 0 Then
                tLairInfo.nAvgDelay = tLairInfo.nAvgDelay + 5
            Else
                tLairInfo.nAvgDelay = tLairInfo.nAvgDelay + Roomrec.Delay
            End If
            
            tLairInfo.nTotalLairs = tLairInfo.nTotalLairs + 1
            
            If Len(tLairInfo.sLairRoomNumbers) = 0 Then
                tLairInfo.sLairRoomNumbers = "," & Roomrec.MapNumber & "/" & Roomrec.RoomNumber & ","
            ElseIf InStr(1, tLairInfo.sLairRoomNumbers, "," & Roomrec.MapNumber & "/" & Roomrec.RoomNumber & ",", vbTextCompare) = 0 Then
                tLairInfo.sLairRoomNumbers = tLairInfo.sLairRoomNumbers & Roomrec.MapNumber & "/" & Roomrec.RoomNumber & ","
            End If
        Else
            If Len(tLairInfo.sNonLairRooms) = 0 Then
                tLairInfo.sNonLairRooms = "," & Roomrec.MapNumber & "/" & Roomrec.RoomNumber & ","
            ElseIf InStr(1, tLairInfo.sNonLairRooms, "," & Roomrec.MapNumber & "/" & Roomrec.RoomNumber & ",", vbTextCompare) = 0 Then
                tLairInfo.sNonLairRooms = tLairInfo.sNonLairRooms & Roomrec.MapNumber & "/" & Roomrec.RoomNumber & ","
            End If
        End If
        
        Call SetLairInfo(tLairInfo)
                
        For x = Roomrec.MinIndex To Roomrec.MaxIndex
            If UBound(MonGroup(), 2) < x Then ReDim Preserve MonGroup(UBound(MonGroup(), 1), x)
            If Not MonGroup(Roomrec.MonsterType, x) = "" Then MonGroup(Roomrec.MonsterType, x) = MonGroup(Roomrec.MonsterType, x) & ","
            If Roomrec.Type = 3 And Roomrec.MaxRegen > 0 Then  'lair
            'If Roomrec.Type = 3 And nMobsInIndex > 0 Then  'lair
                MonGroup(Roomrec.MonsterType, x) = MonGroup(Roomrec.MonsterType, x) & "[" & sGroupIndex & "][" & Roomrec.MaxRegen & "]Group(lair): " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber
                'MonGroup(Roomrec.MonsterType, x) = MonGroup(Roomrec.MonsterType, x) & "[" & Round(nIndexExp / nMobsInIndex) & "][" & nMobsInIndex & "][" & Roomrec.MaxRegen & "]Group(lair): " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber
            Else
                MonGroup(Roomrec.MonsterType, x) = MonGroup(Roomrec.MonsterType, x) & "Group: " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber
            End If
        Next x
    End If
    
Skip:
    nStatus = BTRCALL(BGETNEXT, RoomPosBlock, Roomdatabuf, Len(Roomdatabuf), ByVal RoomKeyBuffer, KEY_BUF_LEN, 0)
    If Not bUseCPU Then DoEvents
    nRec = nRec + 1
    'Call IncreaseProgressBar
    If nProgressCount >= nProgressInterval Then
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
Loop

'''''''Open "c:\group.txt" For Output As #1
'''''''
'''''''Dim y As Integer
'''''''
'''''''For y = 0 To 39
'''''''    For x = 0 To 9999
'''''''        If MonGroup(y, x) = True Then Write #1, "Group " & y & ": " & x & " - " & "True"
'''''''    Next x
'''''''Next y
'''''''
'''''''Close #1

Exit Sub
error:
lblPanel(1).Caption = Roomrec.MapNumber & "/" & Roomrec.RoomNumber
DoEvents
Call HandleError("ScanRooms")
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then
    bStopExport = True
Else
    Resume Next
End If

End Sub

Private Sub CalculateScriptValue()
On Error GoTo error:
Dim sRegexLairPattern As String, tMatches() As RegexMatches, sGroupIndex As String ', sRoomKey As String
Dim nLairs As Long, nMaxRegen As Integer, nMaxLairsPerHour As Currency, tLairInfo As LairInfoType
Dim nLairMobAvgDmg As Currency, nLairMobPhysDamage As Currency, nLairMobMagDamage As Currency, nLairMobHP As Currency, nLairPCT As Currency
Dim nMobScriptValue As Currency, nMobsTotal As Long, nPossy As Integer, nAvgLairExp As Currency
Dim iLair As Long, iMonster As Integer, arrMonsters() As String, tMonsterStats As MonsterStats
Dim nLairMobAC As Long, nLairMobDR As Long, nLairMobMR As Long, nLairMobDodge As Long
'Dim nLairMobMagDamageResist As Integer, nLairMobMagDamageResistAM As Integer
'calculate lair damage and script value now that monsters have had their damage calculated

lblPanel(1).Caption = "Calculating Script Value..."
DoEvents

For iLair = 0 To UBound(colLairs())
    If colLairs(iLair).nMobs > 0 Then
        
        nLairMobAvgDmg = 0
        nLairMobPhysDamage = 0
        nLairMobMagDamage = 0
'        nLairMobMagDamageResist = 0
'        nLairMobMagDamageResistAM = 0
        nLairMobHP = 0
        nLairMobAC = 0
        nLairMobDR = 0
        nLairMobMR = 0
        nLairMobDodge = 0
        
        arrMonsters() = Split(colLairs(iLair).sMobList, ",")
        For iMonster = 0 To UBound(arrMonsters())
            If Val(arrMonsters(iMonster)) > 0 Then
                tMonsterStats = MDB_GetMonsterScriptValue(Val(arrMonsters(iMonster)))
                nLairMobAvgDmg = nLairMobAvgDmg + tMonsterStats.Damage
                nLairMobPhysDamage = nLairMobPhysDamage + tMonsterStats.DamagePhys
                nLairMobMagDamage = nLairMobMagDamage + tMonsterStats.DamageSpell
'                nLairMobMagDamageResist = nLairMobMagDamageResist + tMonsterStats.DamageSpellResist
'                nLairMobMagDamageResistAM = nLairMobMagDamageResistAM + tMonsterStats.DamageSpellResistAM
                nLairMobHP = nLairMobHP + tMonsterStats.HP
                nLairMobAC = nLairMobAC + tMonsterStats.AC
                nLairMobDR = nLairMobDR + tMonsterStats.DR
                nLairMobMR = nLairMobMR + tMonsterStats.MR
                nLairMobDodge = nLairMobDodge + tMonsterStats.Dodge
            End If
        Next iMonster
        
        colLairs(iLair).nAvgDmgPhys = Round(nLairMobPhysDamage / colLairs(iLair).nMobs)
        colLairs(iLair).nAvgDmgSpell = Round(nLairMobMagDamage / colLairs(iLair).nMobs)
        colLairs(iLair).nAvgDmg = Round(nLairMobAvgDmg / colLairs(iLair).nMobs)
'        colLairs(iLair).nAvgDmgSpellResist = Round(nLairMobMagDamageResist / colLairs(iLair).nMobs)
'        colLairs(iLair).nAvgDmgSpellResistAM = Round(nLairMobMagDamageResistAM / colLairs(iLair).nMobs)
        colLairs(iLair).nAvgHP = Round(nLairMobHP / colLairs(iLair).nMobs)
        colLairs(iLair).nAvgAC = Round(nLairMobAC / colLairs(iLair).nMobs)
        colLairs(iLair).nAvgDR = Round(nLairMobDR / colLairs(iLair).nMobs)
        colLairs(iLair).nAvgMR = Round(nLairMobMR / colLairs(iLair).nMobs)
        colLairs(iLair).nAvgDodge = Round(nLairMobDodge / colLairs(iLair).nMobs)
        
        If colLairs(iLair).nTotalLairs > 0 And colLairs(iLair).nAvgDelay > 0 Then
            colLairs(iLair).nAvgDelay = Round(colLairs(iLair).nAvgDelay / colLairs(iLair).nTotalLairs)
        End If
        
        Call SetLairInfo(colLairs(iLair))
    End If
Next iLair

Set tabTempRS = DB.OpenRecordset( _
    "SELECT [Number],[Summoned By] FROM Monsters WHERE [RegenTime]=0 AND [Summoned By] Like ""*(lair)*""", dbOpenSnapshot)

sRegexLairPattern = "\[([\d\-]+)\]\[(\d+)\]Group\(lair\): (\d+)\/(\d+)"

If Not tabTempRS.EOF Then
    tabTempRS.MoveFirst
    Do While Not tabTempRS.EOF
        nMobsTotal = 0
        nLairs = 0
        nPossy = 0
        nAvgLairExp = 0
        nMobScriptValue = 0
        tMatches() = RegExpFindv2(tabTempRS.Fields("Summoned By"), sRegexLairPattern)
        If UBound(tMatches()) > 0 Or Len(tMatches(0).sFullMatch) > 0 Then
            
            nLairs = UBound(tMatches()) + 1
            For iLair = 0 To UBound(tMatches())
                'nMap = 0
                'nRoom = 0
                nMaxRegen = 0
                sGroupIndex = ""
                
                Select Case UBound(tMatches(iLair).sSubMatches())
                    Case 0: 'error
                    Case 1: 'map/room only
                        'nMap = tMatches(iLair).sSubMatches(0)
                        'nRoom = tMatches(iLair).sSubMatches(1)
                    Case 2: '+max regen
                        nMaxRegen = Val(tMatches(iLair).sSubMatches(0))
                        'nMap = tMatches(iLair).sSubMatches(1)
                        'nRoom = tMatches(iLair).sSubMatches(2)
                    Case 3: '+group-min-max
                        sGroupIndex = tMatches(iLair).sSubMatches(0)
                        nMaxRegen = Val(tMatches(iLair).sSubMatches(1))
                        'nMap = tMatches(iLair).sSubMatches(2)
                        'nRoom = tMatches(iLair).sSubMatches(3)
                End Select
                
                If nMaxRegen > 0 And Len(sGroupIndex) > 4 Then
                    tLairInfo = GetLairInfo(sGroupIndex & "-" & CStr(nMaxRegen))
                    nAvgLairExp = nAvgLairExp + (tLairInfo.nAvgExp * nMaxRegen)
                    nMobScriptValue = nMobScriptValue + tLairInfo.nScriptValue
                    nMobsTotal = nMobsTotal + nMaxRegen 'tLairInfo.nMaxRegen
                ElseIf nMaxRegen > 0 Then
                    nMobsTotal = nMobsTotal + nMaxRegen
                End If
            Next iLair

            nMobScriptValue = Round(nMobScriptValue / nLairs)
            
            nPossy = Round(nMobsTotal / nLairs, 1) 'average number of monsters per lair
            nMaxLairsPerHour = nTheoreticalAvgMaxLairsPerRegenPeriod
            If nPossy > 1 Then nMaxLairsPerHour = Round((nMaxLairsPerHour / nPossy) + 1, 2)
            If nLairs < nMaxLairsPerHour Then
                nLairPCT = Round(nLairs / nMaxLairsPerHour, 2)
                nMobScriptValue = Round(nMobScriptValue * nLairPCT)
            End If
            
            If nMobScriptValue >= 1 Or nAvgLairExp > 0 Then
                tabMonsters.Index = "pkMonsters"
                tabMonsters.Seek "=", tabTempRS.Fields("Number")
                If Not tabMonsters.NoMatch = True Then
                    tabMonsters.Edit
                    tabMonsters.Fields("AvgLairExp") = Round(nAvgLairExp / nLairs)
                    tabMonsters.Fields("ScriptValue") = nMobScriptValue
                    tabMonsters.Update
                End If
            End If
        End If
        
        tabTempRS.MoveNext
    Loop
    
    tabTempRS.MoveLast
    
    tabTempRS.Close
    Set tabTempRS = Nothing
End If

out:
On Error Resume Next
Exit Sub
error:
Call HandleError("CalculateScriptValue")
Resume out:
End Sub

Private Function MDB_GetRoomLairMobs(ByVal nMap As Long, ByVal nRoom As Long) As String
Dim tExit As RoomExitType ', sName As String

MDB_GetRoomLairMobs = ""
tExit.Map = nMap
tExit.Room = nRoom
If tExit.Map = 0 Or tExit.Room = 0 Then Exit Function
If tabRooms.RecordCount = 0 Then Exit Function

tabRooms.Index = "idxRooms"
tabRooms.Seek "=", tExit.Map, tExit.Room
If tabRooms.NoMatch = False Then
    MDB_GetRoomLairMobs = tabRooms.Fields("Lair")
    If Right(MDB_GetRoomLairMobs, 1) = "," Then MDB_GetRoomLairMobs = Left(MDB_GetRoomLairMobs, Len(MDB_GetRoomLairMobs) - 1)
    If InStr(1, MDB_GetRoomLairMobs, ":", vbTextCompare) Then
        MDB_GetRoomLairMobs = Mid(MDB_GetRoomLairMobs, InStr(1, MDB_GetRoomLairMobs, ":", vbTextCompare) + 2)
    End If
End If

End Function

Private Function MDB_GetMonsterScriptValue(ByVal nNum As Long) As MonsterStats
On Error GoTo error:
Dim nExp As Currency, x As Integer

If nNum = 0 Then Exit Function
If tabMonsters.RecordCount = 0 Then Exit Function

tabMonsters.Index = "pkMonsters"
tabMonsters.Seek "=", nNum
If tabMonsters.NoMatch = False Then
    nExp = tabMonsters.Fields("EXP")
    If eDatFileVersion >= v111j Then
         nExp = nExp * tabMonsters.Fields("ExpMulti")
    End If
    MDB_GetMonsterScriptValue.Exp = nExp
    MDB_GetMonsterScriptValue.Damage = tabMonsters.Fields("AvgDmg")
    MDB_GetMonsterScriptValue.DamagePhys = tabMonsters.Fields("AvgDmgPhys")
    MDB_GetMonsterScriptValue.DamageSpell = tabMonsters.Fields("AvgDmgSpell")
'    MDB_GetMonsterScriptValue.DamageSpellResist = tabMonsters.Fields("AvgDmgSpellResist")
'    MDB_GetMonsterScriptValue.DamageSpellResistAM = tabMonsters.Fields("AvgDmgSpellResistAM")
    MDB_GetMonsterScriptValue.HP = tabMonsters.Fields("HP")
    MDB_GetMonsterScriptValue.Regen = tabMonsters.Fields("RegenTime")
    MDB_GetMonsterScriptValue.GameLimit = tabMonsters.Fields("GameLimit")
    MDB_GetMonsterScriptValue.ScriptValue = tabMonsters.Fields("ScriptValue")
    MDB_GetMonsterScriptValue.AC = tabMonsters.Fields("ArmourClass")
    MDB_GetMonsterScriptValue.DR = tabMonsters.Fields("DamageResist")
    MDB_GetMonsterScriptValue.MR = tabMonsters.Fields("MagicRes")
    For x = 0 To 9
        Select Case tabMonsters.Fields("Abil-" & x)
            Case 34: 'dodge
                MDB_GetMonsterScriptValue.Dodge = tabMonsters.Fields("AbilVal-" & x)
        End Select
    Next
End If

Exit Function
error:
Call HandleError("GetMonsterName")
End Function

Private Sub ScanShops()
Dim nStatus As Integer, x As Integer

'-------------------------------
'       SHOPS
'-------------------------------
Dim nYesNo As Integer
On Error GoTo error:

nStatus = BTRCALL(BGETFIRST, ShopPosBlock, Shopdatabuf, Len(Shopdatabuf), ByVal ShopKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then Exit Sub

lblPanel(1).Caption = "Searching Shops (" & 0 & ")"

Do While nStatus = 0 And bStopExport = False
    ShopRowToStruct Shopdatabuf.buf
    
    'lblPanel(1).Caption = "Searching Shops (" & Shoprec.Number & ")"
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = "Searching Shops (" & Shoprec.Number & ")"
    End If
    
    tabShops.Index = "pkShops"
    tabShops.Seek "=", Shoprec.Number
    If tabShops.NoMatch = True Then GoTo skipshop:
    If tabShops.Fields("In Game") = 0 Then GoTo skipshop:
    
    'mark items sold by shop as in game
    For x = 0 To 19
        If Not Shoprec.ShopItemNumber(x) = 0 Then
            'if max stock is = 0 mark as sale only
            If Shoprec.ShopMax(x) = 0 Then
                Call MarkItemInGame(Shoprec.ShopItemNumber(x), "Shop(sell) #" & Shoprec.Number, True)
            Else
                If Shoprec.ShopRgnPercentage(x) = 0 Or Shoprec.ShopRgnNumber(x) = 0 Then
                    Call MarkItemInGame(Shoprec.ShopItemNumber(x), "Shop(nogen) #" & Shoprec.Number, True)
                Else
                    Call MarkItemInGame(Shoprec.ShopItemNumber(x), "Shop #" & Shoprec.Number)
                End If
            End If
        End If
    Next

skipshop:
    nStatus = BTRCALL(BGETNEXT, ShopPosBlock, Shopdatabuf, Len(Shopdatabuf), ByVal ShopKeyBuffer, KEY_BUF_LEN, 0)
    If Not bUseCPU Then DoEvents
    'Call IncreaseProgressBar
    If nProgressCount >= nProgressInterval Then
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
Loop

Exit Sub

error:
Call HandleError("ScanShops")
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then
    bStopExport = True
Else
    Resume Next
End If

End Sub

Private Sub ScanMonsters()
Dim nStatus As Integer, x As Integer

'-------------------------------
'       MONSTERS
'-------------------------------
Dim nYesNo As Integer
On Error GoTo error:

nStatus = BTRCALL(BGETFIRST, MonsterPosBlock, Monsterdatabuf, Len(Monsterdatabuf), ByVal MonsterKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then Exit Sub

lblPanel(1).Caption = "Searching Monsters (" & 0 & ")"

Do While nStatus = 0 And bStopExport = False
    MonsterRowToStruct Monsterdatabuf.buf
    
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = "Searching Monsters (" & Monsterrec.Number & ")"
    End If
    
    'if it begins with "sdf" then we know it's NOT in the game
    If LCase(Left(Monsterrec.Name, 3)) = "sdf" Then GoTo skipmon:
    
    'if it's index is within the scanned rooms then it's in the game
    If UBound(MonGroup(), 2) < x Then ReDim Preserve MonGroup(UBound(MonGroup(), 1), Monsterrec.Index)
    If Not MonGroup(Monsterrec.Group, Monsterrec.Index) = "" Then
        Call MarkMonsterInGame(Monsterrec.Number, MonGroup(Monsterrec.Group, Monsterrec.Index)) '"Group(Lair): " &
    End If
    
    'if not detected as in the game yet, skip it
    If MonsterInGame(Monsterrec.Number) = False Then GoTo skipmon:
    
    'check to see what items it drops and mark them as in game
    For x = 0 To 9
        If Not Monsterrec.ItemNumber(x) = 0 Then
            Call MarkItemInGame(Monsterrec.ItemNumber(x), "Monster #" & Monsterrec.Number & "(" & Monsterrec.ItemDropPer(x) & "%)")
        End If
    Next

    'insert/mark textblocks that the mons greet text executes
    If Not Monsterrec.GreetTxt = 0 Then
        If UBound(TBFromBadSource()) < Monsterrec.GreetTxt Then _
            ReDim Preserve TBFromBadSource(Monsterrec.GreetTxt)
        TBFromBadSource(Monsterrec.GreetTxt) = True
        
        TBCommands(Monsterrec.GreetTxt) = True
        Call MarkTBInGame(Monsterrec.GreetTxt, "Monster #" & Monsterrec.Number)
    End If

    'insert/mark textblocks that the mons talk text executes'
    'commented out because talktext doesn't have commands
'    If Not Monsterrec.TalkTxt = 0 Then
'        Call MarkTBInGame(Monsterrec.TalkTxt, "Monster #" & Monsterrec.Number)
'    End If
    
    'mark death spell as in game
    If Not Monsterrec.CreateSpellNumber = 0 Then
        Call MarkSpellInGame(Monsterrec.CreateSpellNumber, "Monster #" & Monsterrec.Number)
    End If
    
    'mark death spell as in game
    If Not Monsterrec.DeathSpellNumber = 0 Then
        Call MarkSpellInGame(Monsterrec.DeathSpellNumber, "Monster #" & Monsterrec.Number)
    End If
    
    For x = 0 To 9
        Select Case Monsterrec.AbilityA(x)
            Case 0: 'nothing
            
            'summons monster?
            Case 12: 'summon
                Call MarkMonsterInGame(Monsterrec.AbilityB(x), "Monster #" & Monsterrec.Number)
                
            'learns any spells?
            Case 42: 'learnspell
                Call MarkSpellInGame(Monsterrec.AbilityB(x), "Monster #" & Monsterrec.Number, True)
            
            'casts any spells?
            Case 43, 151, 153: '43-castssp, 151-end cast, 153-killspell
                Call MarkSpellInGame(Monsterrec.AbilityB(x), "Monster #" & Monsterrec.Number)
            
            'calls any textblocks?
            Case 148, 155: '148-textblock, 155-deathtext
                TBCommands(Monsterrec.AbilityB(x)) = True
                Call MarkTBInGame(Monsterrec.AbilityB(x), "Monster #" & Monsterrec.Number)
                
        End Select
    
    Next
    
    For x = 0 To 4
        If Not Monsterrec.AttackType(x) = 0 Then
            Call MarkSpellInGame(Monsterrec.AttackHitSpell(x), "Monster #" & Monsterrec.Number)
        End If
        
        If Monsterrec.AttackType(x) = 2 Then
            Call MarkSpellInGame(Monsterrec.AttackAccuSpell(x), "Monster #" & Monsterrec.Number)
        End If
        
        If Not Monsterrec.SpellNumber(x) = 0 Then
            Call MarkSpellInGame(Monsterrec.SpellNumber(x), "Monster #" & Monsterrec.Number)
        End If
    Next
    
skipmon:
    nStatus = BTRCALL(BGETNEXT, MonsterPosBlock, Monsterdatabuf, Len(Monsterdatabuf), ByVal MonsterKeyBuffer, KEY_BUF_LEN, 0)
    If Not bUseCPU Then DoEvents
    'Call IncreaseProgressBar
    If nProgressCount >= nProgressInterval Then
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
Loop

Exit Sub

error:
Call HandleError("ScanMonsters")
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then
    bStopExport = True
Else
    Resume Next
End If

End Sub

Private Sub ScanItems()
Dim nStatus As Integer, x As Integer, sClasses As String

'-------------------------------
'       ITEMS
'-------------------------------
Dim nYesNo As Integer, bContainer As Boolean
On Error GoTo error:

nStatus = BTRCALL(BGETFIRST, ItemPosBlock, Itemdatabuf, Len(Itemdatabuf), ByVal ItemKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then Exit Sub

lblPanel(1).Caption = "Searching Items (" & 0 & ")"

Do While nStatus = 0 And bStopExport = False
    ItemRowToStruct Itemdatabuf.buf
    'lblPanel(1).Caption = "Searching Items (" & Itemrec.Number & ")"
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = "Searching Items (" & Itemrec.Number & ")"
    End If
    
    'if item not detected as in game yet, skip it
    If UBound(ItemInGame()) < Itemrec.Number Then ReDim Preserve ItemInGame(Itemrec.Number)
    If ItemInGame(Itemrec.Number) = False Then GoTo skipitem:
    
    If Itemrec.Type = 8 Then 'container
        bContainer = True
    Else
        bContainer = False
    End If
    
    sClasses = ""
    For x = 0 To 9
        If Itemrec.Class(x) > 0 Then
            If InStr(1, sClasses, "(" & Itemrec.Class(x) & ")", vbTextCompare) = 0 Then
                If Not sClasses = "" Then sClasses = sClasses & ","
                sClasses = sClasses & "(" & Itemrec.Class(x) & ")"
            End If
        End If
    Next x
    If sClasses = "" Then sClasses = "(*)"
    
    For x = 0 To 19
        If Itemrec.AbilityA(x) > 0 And Itemrec.AbilityB(x) > 0 Then
            Select Case Itemrec.AbilityA(x)
                'summons monster?
                Case 12: 'summon
                    Call MarkMonsterInGame(Itemrec.AbilityB(x), "Item #" & Itemrec.Number)
                    
                'learns any spells?
                Case 42: 'learnspell
                    Call MarkSpellInGame(Itemrec.AbilityB(x), "Item #" & Itemrec.Number, True, sClasses)
                
                'casts any spells?
                Case 43: '43-castssp
                    If bContainer Then
                        If UBound(SpellFromContainerRef()) < Itemrec.AbilityB(x) Then _
                            ReDim Preserve SpellFromContainerRef(Itemrec.AbilityB(x))
                        SpellFromContainerRef(Itemrec.AbilityB(x)) = True
                    End If
                    
                    'If Not bContainer Then
                        Call MarkSpellInGame(Itemrec.AbilityB(x), "Item #" & Itemrec.Number)
                    'End If
                    
                Case 151, 153: '151-end cast, 153-killspell
                    Call MarkSpellInGame(Itemrec.AbilityB(x), "Item #" & Itemrec.Number)
                
                'calls any textblocks?
                Case 148, 155: '148-textblock, 155-deathtext
                    TBCommands(Itemrec.AbilityB(x)) = True
                    Call MarkTBInGame(Itemrec.AbilityB(x), "Item #" & Itemrec.Number)
                    
            End Select
        End If
    Next x

    'mark read textblock as in game
    'commented out, no commands
'    If Not Itemrec.ReadTB = 0 Then
'        Call MarkTBInGame(Itemrec.ReadTB, "Item #" & Itemrec.Number)
'    End If

skipitem:
    nStatus = BTRCALL(BGETNEXT, ItemPosBlock, Itemdatabuf, Len(Itemdatabuf), ByVal ItemKeyBuffer, KEY_BUF_LEN, 0)
    If Not bUseCPU Then DoEvents
    'Call IncreaseProgressBar
    If nProgressCount >= nProgressInterval Then
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
Loop

Exit Sub

error:
Call HandleError("ScanItems")
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then
    bStopExport = True
Else
    Resume Next
End If

End Sub
Private Sub ScanSpells()
Dim nStatus As Integer, x As Integer, y1 As Long, y2 As Long
Dim nNumber As Long

'-------------------------------
'       SPELLS
'-------------------------------
Dim nYesNo As Integer
On Error GoTo error:

nStatus = BTRCALL(BGETFIRST, SpellPosBlock, Spelldatabuf, Len(Spelldatabuf), ByVal SpellKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then Exit Sub

lblPanel(1).Caption = "Searching Spells (" & 0 & ")"

Do While nStatus = 0 And bStopExport = False
    SpellRowToStruct Spelldatabuf.buf
    
    'lblPanel(1).Caption = "Searching Spells (" & Spellrec.Number & ")"
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = "Searching Spells (" & Spellrec.Number & ")"
    End If
    
    'if spell not marked as in game, skip
    If UBound(SpellInGame()) < Spellrec.Number Then ReDim Preserve SpellInGame(Spellrec.Number)
    If SpellInGame(Spellrec.Number) = False Then GoTo skipspell:
    
    'check spell abilities for stuff
    For x = 0 To 9
        If Spellrec.AbilityA(x) > 0 Then
            nNumber = Spellrec.AbilityB(x) 'this is because some spells have 0 for the abilityB and the number would be in the min/max
            If nNumber = 0 Then
                y1 = Spellrec.Min
                y2 = Spellrec.Max
                If y2 < y1 Then y2 = y1
            Else
                y1 = nNumber
                y2 = nNumber
            End If
            
            If y1 > 0 And y2 > 0 Then
                For nNumber = y1 To y2
                    Select Case Spellrec.AbilityA(x)
                        'summons monster?
                        Case 12: 'summon
                            Call MarkMonsterInGame(nNumber, "Spell #" & Spellrec.Number)
                            
                        'learns any spells?
                        Case 42: 'learnspell
                            Call MarkSpellInGame(nNumber, "Spell #" & Spellrec.Number, True)
                        
                        'casts any spells?
                        Case 43, 151, 153: '43-castssp, 151-end cast, 153-killspell
                            Call MarkSpellInGame(nNumber, "Spell #" & Spellrec.Number)
                            
                        'calls any textblocks?
                        Case 148, 155: '148-textblock, 155-deathtext
                            If UBound(SpellFromContainerRef()) >= Spellrec.Number Then
                                If SpellFromContainerRef(Spellrec.Number) = True Then
                                    If UBound(TBFromBadSource()) < nNumber Then _
                                        ReDim Preserve TBFromBadSource(nNumber)
                                    'TBFromBadSource(nNumber) = True
                                    '^ commented 5/5/2016
                                End If
                            End If
                            
                            TBCommands(nNumber) = True
                            Call MarkTBInGame(nNumber, "Spell #" & Spellrec.Number)
                            
                    End Select
                Next nNumber
            End If
        End If
    Next x

skipspell:
    nStatus = BTRCALL(BGETNEXT, SpellPosBlock, Spelldatabuf, Len(Spelldatabuf), ByVal SpellKeyBuffer, KEY_BUF_LEN, 0)
    If Not bUseCPU Then DoEvents
    'Call IncreaseProgressBar
    If nProgressCount >= nProgressInterval Then
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
Loop

Exit Sub

error:
Call HandleError("ScanSpells")
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then
    bStopExport = True
Else
    Resume Next
End If

End Sub

Private Sub ScanTextblocks()
Dim nStatus As Integer
Dim decrypted As String, bCleared(1) As Boolean, nCurrentTB As Long, nCurrentPart As Long

'-------------------------------
'       TEXTBLOCKS
'-------------------------------
Dim nYesNo As Integer
On Error GoTo error:

nStatus = BTRCALL(BGETFIRST, TextblockPosBlock, TextblockDataBuf, Len(TextblockDataBuf), ByVal TextblockKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then Exit Sub

lblPanel(1).Caption = "Searching Textblocks (" & 0 & ")"

Do While nStatus = 0 And bStopExport = False
    TextblockRowToStruct TextblockDataBuf.buf
    
    nCurrentTB = TextblockRec.Number
    nCurrentPart = TextblockRec.PartNum
    
    'lblPanel(1).Caption = "Searching Textblocks (" & TextblockRec.Number & ")"
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = "Searching Textblocks (" & TextblockRec.Number & ")"
    End If
    
'    If TextblockRec.Number = 428 Then
'        Debug.Print ""
'    End If

    'if this block has already been scanned and cleared, dont scan it again
    'commented out because can only resize last dimension -- If UBound(TBScanned(), 1) < TextblockRec.Number Then ReDim Preserve TBScanned(TextblockRec.Number, UBound(TBScanned(), 2))
    If UBound(TBScanned(), 2) < TextblockRec.PartNum Then ReDim Preserve TBScanned(UBound(TBScanned(), 1), TextblockRec.PartNum)
    
    If TBScanned(TextblockRec.Number, TextblockRec.PartNum) = True Then GoTo skipTB:

    tabTBInfo.Index = "pkTBInfo"
    tabTBInfo.Seek "=", TextblockRec.Number  'this will cover even if the textblock is part 1+ cause it will still succesfully call part 0
    If tabTBInfo.NoMatch = True Then GoTo skipTB:   'if there isn't a textblock entry then no monster/room/item/spell executes it
    
    '----- [checking to see if it has a link to]
    If TextblockRec.LinkTo > 0 Then
        If tabTBInfo.Fields("LinkTo") < 1 Then
            tabTBInfo.Edit
            tabTBInfo.Fields("LinkTo") = TextblockRec.LinkTo
            tabTBInfo.Update
        End If
        
        If UBound(TBFromBadSource()) < TextblockRec.Number Then _
            ReDim Preserve TBFromBadSource(TextblockRec.Number)
        If UBound(TBFromBadSource()) < TextblockRec.LinkTo Then _
            ReDim Preserve TBFromBadSource(TextblockRec.LinkTo)
        If TBFromBadSource(TextblockRec.Number) = True Then
            TBFromBadSource(TextblockRec.LinkTo) = True
        End If
        
        Call MarkTBInGame(TextblockRec.LinkTo, "Textblock #" & TextblockRec.Number)
    End If
    
    decrypted = DecryptTextblock(TextblockRec.Data)

    bCleared(1) = True 'bCleared is to see if this block needs to be scanned again because one line of code failed
    
    '----- [checking for cast]
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "cast ", Spell)
    If bCleared(0) = False Then bCleared(1) = False
    
    '----- [checking for learn spell]
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "learnspell ", Spell)
    If bCleared(0) = False Then bCleared(1) = False
    
    '----- [checking for item gives]
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "giveitem ", Item)
    If bCleared(0) = False Then bCleared(1) = False
    
    '----- [checking for item references]
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "takeitem ", Item)
    If bCleared(0) = False Then bCleared(1) = False
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "checkitem ", Item)
    If bCleared(0) = False Then bCleared(1) = False
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "failitem ", Item)
    If bCleared(0) = False Then bCleared(1) = False
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "failroomitem ", Item)
    If bCleared(0) = False Then bCleared(1) = False
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "roomitem ", Item)
    If bCleared(0) = False Then bCleared(1) = False
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "clearitem ", Item)
    If bCleared(0) = False Then bCleared(1) = False
    
    '----- [checking for monster summons]
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "summon ", Monster)
    If bCleared(0) = False Then bCleared(1) = False
    
    '----- [checking to see if it executs any other textblocks]
    'checks for "random X" textblocks
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "random ", TextBlock)
    If bCleared(0) = False Then bCleared(1) = False
    
    'checks for "text X" textblocks
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "testskill ", TextBlock)
    If bCleared(0) = False Then bCleared(1) = False
    
    'checks for "text X" textblocks
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "text ", TextBlock)
    If bCleared(0) = False Then bCleared(1) = False
    
    'checkspell
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "checkspell ", TextBlock)
    If bCleared(0) = False Then bCleared(1) = False
    
    'failspell
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, "failspell ", TextBlock)
    If bCleared(0) = False Then bCleared(1) = False
    
    'checks for ":<textblock>"
    bCleared(0) = CheckTBString(nCurrentTB, decrypted, ":", TextBlock)
    
    If Not TextblockRec.Number = nCurrentTB Then
        TextblockKey.Number = nCurrentTB
        TextblockKey.PartNum = nCurrentPart
        nStatus = BTRCALL(BGETEQUAL, TextblockPosBlock, TextblockDataBuf, TextblockMaxBufSize, ByVal TextblockKey, KEY_BUF_LEN, 0)
        Call TextblockRowToStruct(TextblockDataBuf.buf)
    End If
    
    If bCleared(1) Then TBScanned(TextblockRec.Number, TextblockRec.PartNum) = True
    
skipTB:
    nStatus = BTRCALL(BGETNEXT, TextblockPosBlock, TextblockDataBuf, Len(TextblockDataBuf), ByVal TextblockKeyBuffer, KEY_BUF_LEN, 0)
    
    'Call IncreaseProgressBar
    If nProgressCount >= nProgressInterval Then
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
    
    If Not bUseCPU Then DoEvents
Loop

Exit Sub

error:
Call HandleError("ScanTextblocks")
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then
    bStopExport = True
Else
    Resume Next
End If

End Sub

Private Sub FillTextblockCommands()
Dim nStatus As Integer
Dim decrypted As String

'-------------------------------
'       TEXTBLOCKS
'-------------------------------
nStatus = BTRCALL(BGETFIRST, TextblockPosBlock, TextblockDataBuf, Len(TextblockDataBuf), ByVal TextblockKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then Exit Sub

lblPanel(1).Caption = "Entering textblock commands (" & 0 & ")"

Do While nStatus = 0 And bStopExport = False
    TextblockRowToStruct TextblockDataBuf.buf
    
    'lblPanel(1).Caption = "Entering textblock commands (" & TextblockRec.Number & ")"
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = "Entering textblock commands (" & TextblockRec.Number & ")"
    End If
    
    decrypted = DecryptTextblock(TextblockRec.Data)
    
    tabTBInfo.Index = "pkTBInfo"
    tabTBInfo.Seek "=", TextblockRec.Number  'this will cover even if the textblock is part 1+ cause it will still succesfully call part 0
    If tabTBInfo.NoMatch = True Then GoTo skipTB:   'if there isn't a textblock entry then no monster/room/item/spell executes it
        
    If TBCommands(TextblockRec.Number) = True Then
        tabTBInfo.Seek "=", TextblockRec.Number
        tabTBInfo.Edit
        If TextblockRec.PartNum = 0 Then
            tabTBInfo.Fields("Action") = decrypted
        Else
            tabTBInfo.Fields("Action") = tabTBInfo.Fields("Action") & decrypted
        End If
        tabTBInfo.Update
    End If
    
skipTB:
    nStatus = BTRCALL(BGETNEXT, TextblockPosBlock, TextblockDataBuf, Len(TextblockDataBuf), ByVal TextblockKeyBuffer, KEY_BUF_LEN, 0)
    
    'Call IncreaseProgressBar
    If nProgressCount >= nProgressInterval Then
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
    
    If Not bUseCPU Then DoEvents
Loop

End Sub

Private Sub ScanGreets()
Dim nStatus As Integer, nCurrentMonster As Long ', x As Long, nRec As Long

'-------------------------------
'       Greets
'-------------------------------
Dim nYesNo As Integer, sData As String, z As Long, nTBNumber As Long
Dim nNest As Long, nMonsterItems() As Currency, nDataPos As Long ', y As Long
Dim nMonsterSpells() As Currency, sMonsterSpellsClasses() As String

On Error GoTo error:

nStatus = BTRCALL(BGETFIRST, MonsterPosBlock, Monsterdatabuf, Len(Monsterdatabuf), ByVal MonsterKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then Exit Sub

lblPanel(1).Caption = "Scanning Greets (" & 0 & ")"
DoEvents

Do While nStatus = 0 And bStopExport = False
    MonsterRowToStruct Monsterdatabuf.buf
    
    'lblPanel(1).Caption = "Scanning Greets (" & Monsterrec.Number & ")"
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = "Scanning Greets (" & Monsterrec.Number & ")"
    End If
    
    nCurrentMonster = Monsterrec.Number
    'if Monster not detected as in game yet, skip it
    If UBound(MonsterInGame()) < Monsterrec.Number Then _
        ReDim Preserve MonsterInGame(Monsterrec.Number)
    If MonsterInGame(Monsterrec.Number) = False Then GoTo skipMonster:
    
    If Not Monsterrec.GreetTxt > 0 Then GoTo skipMonster: 'Greet
    
    TextblockKey.PartNum = 0
    TextblockKey.Number = Monsterrec.GreetTxt
    
    nStatus = BTRCALL(BGETEQUAL, TextblockPosBlock, TextblockDataBuf, _
        TextblockMaxBufSize, ByVal TextblockKey, KEY_BUF_LEN, 0)
        
    If Not nStatus = 0 Then GoTo skipMonster:
    Call TextblockRowToStruct(TextblockDataBuf.buf)
    
    'Call MarkTBInGame(TextblockRec.Number, "Spell #" & Spellrec.Number)
    
    If Len(TextblockRec.Data) < 5 Then GoTo skipMonster:
    sData = DecryptTextblock(TextblockRec.Data)
    
check_next_part:
    nStatus = BTRCALL(BGETNEXT, TextblockPosBlock, TextblockDataBuf, _
        TextblockMaxBufSize, ByVal TextblockKeyBuffer, KEY_BUF_LEN, 0)
    If nStatus = 0 Then
        Call TextblockRowToStruct(TextblockDataBuf.buf)
        If TextblockRec.Number = Monsterrec.GreetTxt And TextblockRec.PartNum > 0 Then
            sData = sData & DecryptTextblock(TextblockRec.Data)
            GoTo check_next_part:
        End If
    End If
    
    Erase nMonsterSpells()
    Erase sMonsterSpellsClasses()
    
    ReDim nMonsterSpells(0)
    ReDim sMonsterSpellsClasses(0)
    
    Erase nMonsterItems()
    ReDim nMonsterItems(1 To 3, 0) '1=number, 2=percent, 3=percent failure
    nDataPos = 1
    
    Do While InStr(nDataPos, sData, ":") > 0
        nDataPos = InStr(nDataPos, sData, ":") + 1
        
        For z = nDataPos To Len(sData)
            Select Case Mid(sData, z, 1)
                Case "0", "1", "2", "3", "4", "5", "6", "7", "8", "9":
                Case Else: Exit For
            End Select
        Next z
        
        If z > nDataPos Then
            nTBNumber = Val(Mid(sData, nDataPos, z - nDataPos))
            
            TextblockKey.PartNum = 0
            TextblockKey.Number = nTBNumber
            
            nStatus = BTRCALL(BGETEQUAL, TextblockPosBlock, TextblockDataBuf, _
                TextblockMaxBufSize, ByVal TextblockKey, KEY_BUF_LEN, 0)
                
            If nStatus = 0 Then
                Call TextblockRowToStruct(TextblockDataBuf.buf)
                nTBNumber = TextblockRec.LinkTo
                If nTBNumber > 0 Then
                    Call GetTBItems(nMonsterItems(), nTBNumber, nNest, True, nMonsterSpells(), sMonsterSpellsClasses())
                End If
            End If
        End If
    Loop
    
    If UBound(nMonsterItems(), 2) > 0 Then
        For z = 0 To UBound(nMonsterItems(), 2)
            If nMonsterItems(1, z) > 0 Then
                Call MarkItemInGame(nMonsterItems(1, z), "NPC #" & nCurrentMonster)
            End If
        Next z
        
        Erase nMonsterItems()
    End If
    
    If UBound(nMonsterSpells()) > 0 Then
        For z = 0 To UBound(nMonsterSpells())
            If nMonsterSpells(z) > 0 Then
                Call MarkSpellInGame(nMonsterSpells(z), "NPC #" & nCurrentMonster, True, sMonsterSpellsClasses(z))
            End If
        Next z
        
        Erase nMonsterSpells()
        Erase sMonsterSpellsClasses()
    End If

skipMonster:
    If Not nCurrentMonster = Monsterrec.Number Then
        nStatus = BTRCALL(BGETEQUAL, MonsterPosBlock, Monsterdatabuf, _
                Len(Monsterdatabuf), nCurrentMonster, KEY_BUF_LEN, 0)
        If Not nStatus = 0 Then
            MsgBox "Error regetting current Monster.", vbExclamation
            GoTo out:
        End If
    End If
    
    nStatus = BTRCALL(BGETNEXT, MonsterPosBlock, Monsterdatabuf, Len(Monsterdatabuf), ByVal MonsterKeyBuffer, KEY_BUF_LEN, 0)
    
    'Call IncreaseProgressBar
    If nProgressCount >= nProgressInterval Then
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
    
    If Not bUseCPU Then DoEvents
Loop

out:
Erase nMonsterSpells()
Erase sMonsterSpellsClasses()
Erase nMonsterItems()
Exit Sub

error:
Call HandleError("ScanGreets")
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then
    bStopExport = True
    Resume out:
Else
    Resume Next
End If

End Sub

Private Sub ScanContainers()
Dim nStatus As Integer, x As Long, nRec As Long, nCurrentItem As Long

'-------------------------------
'       CONTAINERs
'-------------------------------
Dim nYesNo As Integer, nTBNumber As Long, sData As String, z As Long
Dim nNest As Long, nChestItems() As Currency, nDataPos As Long, y As Long, sLazyProgrammerTrashVar() As String
Dim nDummyArray() As Currency '=bad programming is what this is

On Error GoTo error:

nStatus = BTRCALL(BGETFIRST, ItemPosBlock, Itemdatabuf, Len(Itemdatabuf), ByVal ItemKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then Exit Sub

lblPanel(1).Caption = "Scanning Chests (" & 0 & ")"

Do While nStatus = 0 And bStopExport = False
    ItemRowToStruct Itemdatabuf.buf
    
    
    'lblPanel(1).Caption = "Scanning Chests (" & Itemrec.Number & ")"
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = "Scanning Chests (" & Itemrec.Number & ")"
    End If
    
    nCurrentItem = Itemrec.Number
    'if item not detected as in game yet, skip it
    If UBound(ItemInGame()) < Itemrec.Number Then ReDim Preserve ItemInGame(Itemrec.Number)
    If ItemInGame(Itemrec.Number) = False Then GoTo skipitem:
    
    If Not Itemrec.Type = 8 Then GoTo skipitem: 'container
    
    For x = 0 To 19
        
        If Itemrec.AbilityA(x) = 43 And Itemrec.AbilityB(x) > 0 Then
            nRec = Itemrec.AbilityB(x)
            nStatus = BTRCALL(BGETEQUAL, SpellPosBlock, Spelldatabuf, _
                Len(Spelldatabuf), nRec, KEY_BUF_LEN, 0)
            If nStatus = 0 Then
                Call SpellRowToStruct(Spelldatabuf.buf)
                
                'Call MarkSpellInGame(Spellrec.Number, "Item #" & nCurrentItem)
                
                For y = 0 To 9
                    If Spellrec.AbilityA(y) = 148 Then 'castsp
                        If Spellrec.AbilityB(y) = 0 Then
                            If Spellrec.Min > 0 Then
                                nTBNumber = Spellrec.Min
                            Else
                                nTBNumber = Spellrec.Max
                            End If
                        Else
                            nTBNumber = Spellrec.AbilityB(y)
                        End If
                        
                        TextblockKey.PartNum = 0
                        TextblockKey.Number = nTBNumber
                        
                        nStatus = BTRCALL(BGETEQUAL, TextblockPosBlock, TextblockDataBuf, _
                            TextblockMaxBufSize, ByVal TextblockKey, KEY_BUF_LEN, 0)
                        If nStatus = 0 Then
                            Call TextblockRowToStruct(TextblockDataBuf.buf)
                            
                            'Call MarkTBInGame(TextblockRec.Number, "Spell #" & Spellrec.Number)
                            
                            If Len(TextblockRec.Data) > 5 Then
                                sData = DecryptTextblock(TextblockRec.Data)
                                
                                Erase nDummyArray()
                                ReDim nDummyArray(0)
                                Erase nChestItems()
                                ReDim nChestItems(1 To 3, 0) '1=number, 2=percent, 3=percent failure
                                nDataPos = 1
                                
                                Do While InStr(nDataPos, sData, "random ") > 0
                                    nDataPos = InStr(nDataPos, sData, "random ") + Len("random ")
                                    
                                    For z = nDataPos To Len(sData)
                                        Select Case Mid(sData, z, 1)
                                            Case "0", "1", "2", "3", "4", "5", "6", "7", "8", "9":
                                            Case Else: Exit For
                                        End Select
                                    Next z
                                    
                                    If z > nDataPos Then
                                        nTBNumber = Val(Mid(sData, nDataPos, z - nDataPos))
                                        Call GetRandomTBItems(nChestItems(), nTBNumber, nNest, 1, False, nDummyArray(), sLazyProgrammerTrashVar())
                                    End If
                                Loop
                                
                                If UBound(nChestItems(), 2) > 0 Then
                                    For z = 0 To UBound(nChestItems(), 2)
                                        If nChestItems(1, z) > 0 Then
                                            Call MarkItemInGame(nChestItems(1, z), "Item #" _
                                                & nCurrentItem & "(" _
                                                & Round(nChestItems(2, z) * 100, 1) & "%)")
                                        End If
                                    Next z
                                End If
                                
                            End If
                        End If
                    End If
                Next y
            End If
        End If
    Next x

skipitem:
    If Not nCurrentItem = Itemrec.Number Then
        nStatus = BTRCALL(BGETEQUAL, ItemPosBlock, Itemdatabuf, _
                Len(Itemdatabuf), nCurrentItem, KEY_BUF_LEN, 0)
        If Not nStatus = 0 Then
            MsgBox "Error regetting current item.", vbExclamation
            GoTo out:
        End If
    End If
    
    nStatus = BTRCALL(BGETNEXT, ItemPosBlock, Itemdatabuf, Len(Itemdatabuf), ByVal ItemKeyBuffer, KEY_BUF_LEN, 0)
    
    'Call IncreaseProgressBar
    If nProgressCount >= nProgressInterval Then
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
    
    If Not bUseCPU Then DoEvents
Loop

out:
Erase nDummyArray()
Erase nChestItems()
Exit Sub

error:
Call HandleError("ScanContainers")
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then
    bStopExport = True
    Resume out:
Else
    Resume Next
End If

End Sub

'=====================================================================================
' Room command item sources   (Nightmare-Redux issue #21 / MMUD-Explorer issue #105)
'
' Adds   Room(<command>[|<command>...]) <map/room>[|<map/room>...][(<n>%)]
' entries to the "Obtained From" column of the Items table for every item that a
' command of a room's command textblock hands out (giveitem, or through "random").
'=====================================================================================
Private Sub ScanRoomCommands()
Dim nStatus As Integer, nRec As Long, nYesNo As Integer
Dim dictFound As Dictionary     'command textblock number -> Dictionary of what its commands give
Dim dictGroups As Dictionary    '"item<Tab>chance<Tab>commands" -> "map/room|map/room|..."
Dim dictGives As Dictionary
Dim vKey As Variant, sKey As String, sGroup As String, sRoom As String
Dim sParts() As String, sEntry As String

On Error GoTo error:

Set dictFound = New Dictionary
Set dictGroups = New Dictionary

lblPanel(1).Caption = "Scanning Room Commands (0)"
DoEvents

nStatus = BTRCALL(BGETFIRST, RoomPosBlock, Roomdatabuf, Len(Roomdatabuf), ByVal RoomKeyBuffer, KEY_BUF_LEN, 0)

nRec = 1
Do While nStatus = 0 And bStopExport = False
    RoomRowToStruct Roomdatabuf.buf

    If Roomrec.CmdText <= 0 Then GoTo Skip:

    'the same test as at the top of ScanRooms
    If chkHideExcludedRooms.Value = 1 Then
        If IsExcludedRoom(Roomrec.MapNumber, Roomrec.RoomNumber, True) Then GoTo Skip:
    Else
        If IsExcludedRoom(Roomrec.MapNumber, Roomrec.RoomNumber, False) Then GoTo Skip:
    End If

    'each command textblock is read once, however many rooms use it
    sKey = CStr(Roomrec.CmdText)
    If Not dictFound.Exists(sKey) Then
        lblPanel(1).Caption = "Scanning Room Commands (" & nRec & ")"
        dictFound.add sKey, GetRoomCommandGives(Roomrec.CmdText)
    End If
    Set dictGives = dictFound(sKey)

    If dictGives.Count > 0 Then
        sRoom = Roomrec.MapNumber & "/" & Roomrec.RoomNumber
        For Each vKey In dictGives.Keys
            'rooms that give the same item with the same chance by the same commands share one entry
            sGroup = vKey & vbTab & dictGives(vKey)
            If dictGroups.Exists(sGroup) Then
                dictGroups(sGroup) = dictGroups(sGroup) & "|" & sRoom
            Else
                dictGroups.add sGroup, sRoom
            End If
        Next vKey
    End If

Skip:
    nStatus = BTRCALL(BGETNEXT, RoomPosBlock, Roomdatabuf, Len(Roomdatabuf), ByVal RoomKeyBuffer, KEY_BUF_LEN, 0)
    If Not bUseCPU Then DoEvents
    nRec = nRec + 1
Loop

If bStopExport Then GoTo out:

'The items are marked only now: TestItemFail (in GetRoomCommandGives) must see the
'"in game" state the cross reference passes left behind, not these marks.
'DontMarkInGame = True: these items already have their "Textblock #" reference,
'only the "Obtained From" text grows.
For Each vKey In dictGroups.Keys
    If bStopExport Then Exit For
    sParts = Split(CStr(vKey), vbTab)       '0 = item number, 1 = chance, 2 = commands
    sEntry = "Room(" & sParts(2) & ") " & RoomListText(dictGroups(vKey))
    If Len(sParts(1)) > 0 Then sEntry = sEntry & "(" & sParts(1) & "%)"
    Call MarkItemInGame(Val(sParts(0)), sEntry, True)
Next vKey

out:
Set dictGives = Nothing
Set dictGroups = Nothing
Set dictFound = Nothing
Exit Sub

error:
Call HandleError("ScanRoomCommands")
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then
    bStopExport = True
    Resume out:
Else
    Resume Next
End If

End Sub

'What the commands of a room command textblock hand out.
'Returns a Dictionary:  "<item number><Tab><chance>" -> "<command>|<command>..."
'  chance ""     = the command gives the item itself (giveitem)
'  chance "18.6" = the item comes out of a "random" textblock, percent as for the chests
'  chance "?"    = it comes out of one, but the arithmetic gives nothing above 0
Private Function GetRoomCommandGives(ByVal nTBNumber As Long) As Dictionary
Dim dictOut As Dictionary
Dim sData As String, sLower As String, sLine As String, sCommand As String
Dim nLineStart As Long, nLineEnd As Long, nColon As Long, nSep As Long
Dim nPos As Long, nKeyPos As Long, nKeyLen As Long, nDigits As Long, nValue As Long
Dim nGiven() As Long, nGivenCount As Long, bGiven As Boolean
Dim nChest() As Currency, nDummyArray() As Currency, sTrash() As String, nNest As Long
Dim nChance As Currency, sChance As String, x As Long, z As Long

On Error GoTo error:

Set dictOut = New Dictionary
Set GetRoomCommandGives = dictOut

sData = GetWholeTextblock(nTBNumber)
If Len(sData) = 0 Then GoTo out:
sLower = LCase(sData)

'a command textblock is made of lines "<command>:<action>:<action>..."
nLineStart = 1
Do While nLineStart <= Len(sLower)
    nLineEnd = InStr(nLineStart, sLower, Chr(10))
    If nLineEnd = 0 Then nLineEnd = Len(sLower) + 1
    sLine = Mid(sLower, nLineStart, nLineEnd - nLineStart)

    nColon = InStr(1, sLine, ":")
    If nColon = 0 Then GoTo next_line:

    'the command is taken from the original text (not the lower case copy)
    sCommand = CleanRoomCommand(Mid(sData, nLineStart, nColon - 1))
    If Len(sCommand) = 0 Then GoTo next_line:

    nGivenCount = 0
    ReDim nGiven(0)
    Erase nChest()
    ReDim nChest(1 To 3, 0) '1=number, 2=percent, 3=percent failure (as in ScanContainers)
    Erase nDummyArray()
    ReDim nDummyArray(0)

    'look at what follows each ":" of the line
    nSep = nColon
    Do While nSep > 0
        nPos = nSep + 1
        Do While Mid(sLine, nPos, 1) = " "
            nPos = nPos + 1
        Loop

        nKeyPos = nPos
        nKeyLen = 0
        If Mid(sLine, nPos, 8) = "giveitem" Then
            nKeyLen = 8
        ElseIf Mid(sLine, nPos, 6) = "random" Then
            nKeyLen = 6
        End If

        'the word, at least one blank, then the number
        If nKeyLen > 0 And Mid(sLine, nPos + nKeyLen, 1) = " " Then
            nPos = nPos + nKeyLen
            Do While Mid(sLine, nPos, 1) = " "
                nPos = nPos + 1
            Loop

            nDigits = 0
            Do While IsRoomCmdDigit(Mid(sLine, nPos + nDigits, 1))
                nDigits = nDigits + 1
            Loop

            nValue = 0
            If nDigits > 0 And nDigits < 10 Then nValue = Val(Mid(sLine, nPos, nDigits))

            If nValue > 0 Then
                'an action behind a checkitem / roomitem / takeitem of an item that is
                'not in the game does not count (the same rule as CheckTBString)
                If Not TestItemFail(sLower, nLineStart + nKeyPos - 1) Then
                    If nKeyLen = 8 Then
                        'giveitem
                        bGiven = False
                        For x = 1 To nGivenCount
                            If nGiven(x) = nValue Then bGiven = True
                        Next x
                        If Not bGiven Then
                            nGivenCount = nGivenCount + 1
                            ReDim Preserve nGiven(nGivenCount)
                            nGiven(nGivenCount) = nValue
                        End If
                    Else
                        'random: the items of that textblock and of the ones it draws from
                        nNest = 0
                        Call GetRandomTBItems(nChest(), nValue, nNest, 1, False, nDummyArray(), sTrash())
                    End If
                End If
            End If
        End If

        nSep = InStr(nSep + 1, sLine, ":")
    Loop

    'what the command gives for sure ...
    For x = 1 To nGivenCount
        Call AddRoomCommandGive(dictOut, nGiven(x), "", sCommand)
    Next x

    '... and what it may give, with the chance worked out as for the chests
    For z = 0 To UBound(nChest(), 2)
        If nChest(1, z) > 0 Then
            bGiven = False
            For x = 1 To nGivenCount
                If nGiven(x) = nChest(1, z) Then bGiven = True
            Next x
            If Not bGiven Then
                nChance = Round(nChest(2, z) * 100, 1)
                If nChance <= 0 Then nChance = Round(nChest(2, z) * 100, 2)
                If nChance > 0 Then
                    sChance = "" & nChance
                Else
                    sChance = "?"
                End If
                Call AddRoomCommandGive(dictOut, CLng(nChest(1, z)), sChance, sCommand)
            End If
        End If
    Next z

next_line:
    nLineStart = nLineEnd + 1
Loop

out:
Erase nGiven()
Erase nChest()
Erase nDummyArray()
Exit Function

error:
Call HandleError("GetRoomCommandGives-#" & nTBNumber)
Resume out:

End Function

Private Sub AddRoomCommandGive(ByRef dictOut As Dictionary, ByVal nItem As Long, _
    ByVal sChance As String, ByVal sCommand As String)
Dim sKey As String

sKey = nItem & vbTab & sChance
If dictOut.Exists(sKey) Then
    'the same item with the same chance from another command of this textblock
    If InStr(1, "|" & dictOut(sKey) & "|", "|" & sCommand & "|") = 0 Then
        dictOut(sKey) = dictOut(sKey) & "|" & sCommand
    End If
Else
    dictOut.add sKey, sCommand
End If

End Sub

Private Function IsRoomCmdDigit(ByVal sChar As String) As Boolean
Select Case sChar
    Case "0", "1", "2", "3", "4", "5", "6", "7", "8", "9": IsRoomCmdDigit = True
End Select
End Function

'A room command as it is written into the reference: blanks squeezed, and the characters
'that separate references (", ") or delimit the command ("(", ")", "|") replaced.
Private Function CleanRoomCommand(ByVal sText As String) As String

sText = Replace(sText, vbTab, " ")
sText = Replace(sText, vbCr, " ")
sText = Replace(sText, vbLf, " ")
Do While InStr(1, sText, "  ") > 0
    sText = Replace(sText, "  ", " ")
Loop
sText = Trim(sText)

sText = Replace(sText, ",", ";")
sText = Replace(sText, "(", "[")
sText = Replace(sText, ")", "]")
sText = Replace(sText, "|", "/")

CleanRoomCommand = sText

End Function

'"17/278|17/287|17/2073|17/2074|17/2075" -> "17/278|17/287|17/2073-2075"
'(three or more consecutive room numbers of a map are written first-last)
Private Function RoomListText(ByVal sRooms As String) As String
Dim sArr() As String, nMap() As Long, nRoom() As Long
Dim i As Long, j As Long, n As Long, sOut As String
Dim nTmpMap As Long, nTmpRoom As Long

sArr = Split(sRooms, "|")
n = UBound(sArr)
ReDim nMap(n)
ReDim nRoom(n)
For i = 0 To n
    j = InStr(1, sArr(i), "/")
    nMap(i) = Val(Left(sArr(i), j - 1))
    nRoom(i) = Val(Mid(sArr(i), j + 1))
Next i

'The room file's key is read room number first (1/1, 2/1, 3/1 ... 1/2, 2/2 ...),
'so the list is sorted here: by map, then by room.
For i = 1 To n
    nTmpMap = nMap(i)
    nTmpRoom = nRoom(i)
    j = i - 1
    Do While j >= 0
        If nMap(j) > nTmpMap Or (nMap(j) = nTmpMap And nRoom(j) > nTmpRoom) Then
            nMap(j + 1) = nMap(j)
            nRoom(j + 1) = nRoom(j)
            j = j - 1
        Else
            Exit Do
        End If
    Loop
    nMap(j + 1) = nTmpMap
    nRoom(j + 1) = nTmpRoom
Next i

i = 0
Do While i <= n
    j = i
    Do While j < n
        If nMap(j + 1) = nMap(j) And nRoom(j + 1) = nRoom(j) + 1 Then
            j = j + 1
        Else
            Exit Do
        End If
    Loop

    If Len(sOut) > 0 Then sOut = sOut & "|"
    If j - i >= 2 Then
        sOut = sOut & nMap(i) & "/" & nRoom(i) & "-" & nRoom(j)
        i = j + 1
    Else
        sOut = sOut & nMap(i) & "/" & nRoom(i)
        i = i + 1
    End If
Loop

RoomListText = sOut

End Function

'Part 0 of a textblock followed by its other parts, decrypted
'(the same BGETEQUAL / BGETNEXT loop as at the top of GetRandomTBItems).
Private Function GetWholeTextblock(ByVal nTBNumber As Long) As String
Dim nStatus As Integer, sData As String

On Error GoTo error:

TextblockKey.PartNum = 0
TextblockKey.Number = nTBNumber

nStatus = BTRCALL(BGETEQUAL, TextblockPosBlock, TextblockDataBuf, _
    TextblockMaxBufSize, ByVal TextblockKey, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then Exit Function

Call TextblockRowToStruct(TextblockDataBuf.buf)
sData = DecryptTextblock(TextblockRec.Data)

If Len(sData) >= 5 Then
    Do
        nStatus = BTRCALL(BGETNEXT, TextblockPosBlock, TextblockDataBuf, _
            TextblockMaxBufSize, ByVal TextblockKeyBuffer, KEY_BUF_LEN, 0)
        If Not nStatus = 0 Then Exit Do
        
        Call TextblockRowToStruct(TextblockDataBuf.buf)
        If Not (TextblockRec.Number = nTBNumber And TextblockRec.PartNum > 0) Then Exit Do
        
        sData = sData & DecryptTextblock(TextblockRec.Data)
    Loop
End If

GetWholeTextblock = sData

Exit Function
error:
Call HandleError("GetWholeTextblock-#" & nTBNumber)

End Function

Private Sub GetTBItems(ByRef nReturnArray() As Currency, ByVal nTBNumber As Long, _
    ByRef nNest As Long, ByVal bCheckSpells As Boolean, ByRef nReturnSpellArray() As Currency, ByRef sReturnSpellsClasses() As String)
Dim sData As String, nDataPos As Long, x As Long, y As Long, nLineStart As Long
Dim sLine As String, nValue As Long, nPercent As Currency, sClassesTest As String, sNewArr() As String
Dim nItemArray() As Currency, nStatus As Integer
On Error GoTo error:

If nNest > 5 Then Exit Sub

TextblockKey.PartNum = 0
TextblockKey.Number = nTBNumber

nStatus = BTRCALL(BGETEQUAL, TextblockPosBlock, TextblockDataBuf, _
    TextblockMaxBufSize, ByVal TextblockKey, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then Exit Sub

Call TextblockRowToStruct(TextblockDataBuf.buf)
sData = DecryptTextblock(TextblockRec.Data)
If Len(sData) < 5 Then Exit Sub

check_next_part:
nStatus = BTRCALL(BGETNEXT, TextblockPosBlock, TextblockDataBuf, _
    TextblockMaxBufSize, ByVal TextblockKeyBuffer, KEY_BUF_LEN, 0)
If nStatus = 0 Then
    Call TextblockRowToStruct(TextblockDataBuf.buf)
    If TextblockRec.Number = nTBNumber And TextblockRec.PartNum > 0 Then
        sData = sData & DecryptTextblock(TextblockRec.Data)
        GoTo check_next_part:
    End If
End If

nDataPos = 1

nNest = nNest + 1

ReDim nItemArray(1 To 2, 0) '1=number, 2=percent

'first we collect all the items
Do While nDataPos < Len(sData)
    x = InStr(nDataPos, sData, Chr(10))
    If x <= 0 Then x = Len(sData)
    sLine = LCase(Mid(sData, nDataPos, x - nDataPos))
    nLineStart = nDataPos
    nDataPos = x + 1
    
    'items not in game
    If TestItemFail(sData, nDataPos - 1) = True Then GoTo next_line:
        
    y = 1
check_give_again:
    y = InStr(y, sLine, "giveitem ")
    If y > 0 Then
        nValue = ExtractValueFromString(Mid(sLine, y), "giveitem ")
        
        For x = 0 To UBound(nItemArray(), 2)
            If nItemArray(1, x) = nValue Then
                nItemArray(2, x) = nItemArray(2, x) + 1
                x = -1
                Exit For
            End If
        Next x
        If x >= 0 Then
            x = UBound(nItemArray(), 2) + 1
            ReDim Preserve nItemArray(1 To 2, x)
            nItemArray(1, x) = nValue
            nItemArray(2, x) = 1
        End If
        y = y + 1
        GoTo check_give_again:
    End If
    
    If bCheckSpells Then
        y = 1
check_spell_again:
        y = InStr(y, sLine, "learnspell ")
        If y > 0 Then
            nValue = ExtractValueFromString(Mid(sLine, y), "learnspell ")
            
            For x = 0 To UBound(nReturnSpellArray())
                If nReturnSpellArray(x) = nValue Then
                    sClassesTest = CheckForClassRestriction(sData, nLineStart + y)
                    If Not sClassesTest = "(*)" Then
                        sNewArr = MergeStringArrays(StringOfNumbersToArray(sClassesTest), StringOfNumbersToArray(sReturnSpellsClasses(x)))
                        sReturnSpellsClasses(x) = "(" & Join(sNewArr, "),(") & ")"
                    Else
                        sReturnSpellsClasses(x) = sClassesTest
                    End If
                    x = -1
                    Exit For
                End If
            Next x
            If x >= 0 Then
                x = UBound(nReturnSpellArray()) + 1
                ReDim Preserve nReturnSpellArray(x)
                ReDim Preserve sReturnSpellsClasses(x)
                nReturnSpellArray(x) = nValue
                
                sClassesTest = CheckForClassRestriction(sData, nLineStart + y)
                sReturnSpellsClasses(x) = sClassesTest
            End If
            y = y + 1
            GoTo check_spell_again:
        End If
    End If
    
    y = 1
check_random_again:
    y = InStr(y, sLine, "random ")
    If y > 0 Then
        nValue = ExtractValueFromString(Mid(sLine, y), "random ")
        If nValue > 0 Then
            Call GetRandomTBItems(nReturnArray(), nValue, nNest, 1, bCheckSpells, nReturnSpellArray(), sReturnSpellsClasses())
        End If
        y = y + 1
        GoTo check_random_again:
    End If
    
next_line:
Loop

'then we put the collected items into the chest array
'...this is actually sort of unecessary i found out afterwards
For y = 0 To UBound(nItemArray(), 2)
    If nItemArray(1, y) > 0 Then
        nPercent = nItemArray(2, y)
        
        For x = 0 To UBound(nReturnArray(), 2)
            If nReturnArray(1, x) = nItemArray(1, y) Then
                'If nReturnArray(3, x) = 0 Then nReturnArray(3, x) = 1
                nReturnArray(2, x) = nReturnArray(2, x) + _
                    (nReturnArray(3, x) * nPercent)
                nReturnArray(3, x) = nReturnArray(3, x) * (1 - nPercent)
                x = -1
                Exit For
            End If
        Next x
        If x >= 0 Then
            x = UBound(nReturnArray(), 2) + 1
            ReDim Preserve nReturnArray(1 To 3, x)
            nReturnArray(1, x) = nItemArray(1, y)
            nReturnArray(2, x) = nPercent
            nReturnArray(3, x) = 1 - nReturnArray(2, x)
        End If
        
    End If
Next y

nNest = nNest - 1

Erase nItemArray()

Exit Sub
error:
Call HandleError("GetTBItems-#" & nTBNumber)
Erase nItemArray()
End Sub


Private Sub GetRandomTBItems(ByRef nReturnArray() As Currency, ByVal nTBNumber As Long, _
    ByRef nNest As Long, ByVal nPercentMod As Currency, _
    ByVal bCheckSpells As Boolean, ByRef nReturnSpellArray() As Currency, ByRef sReturnSpellsClasses() As String)
Dim sData As String, nDataPos As Long, x As Long, y As Long, nLineStart As Long
Dim nPer1 As Long, nPer2 As Long, sLine As String, nValue As Long, nPercent As Currency
Dim nItemArray() As Currency, nStatus As Integer, sClassesTest As String, sNewArr() As String
On Error GoTo error:

If nNest > 5 Then Exit Sub

TextblockKey.PartNum = 0
TextblockKey.Number = nTBNumber

nStatus = BTRCALL(BGETEQUAL, TextblockPosBlock, TextblockDataBuf, _
    TextblockMaxBufSize, ByVal TextblockKey, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then Exit Sub

Call TextblockRowToStruct(TextblockDataBuf.buf)
sData = DecryptTextblock(TextblockRec.Data)
If Len(sData) < 5 Then Exit Sub

check_next_part:
nStatus = BTRCALL(BGETNEXT, TextblockPosBlock, TextblockDataBuf, _
    TextblockMaxBufSize, ByVal TextblockKeyBuffer, KEY_BUF_LEN, 0)
If nStatus = 0 Then
    Call TextblockRowToStruct(TextblockDataBuf.buf)
    If TextblockRec.Number = nTBNumber And TextblockRec.PartNum > 0 Then
        sData = sData & DecryptTextblock(TextblockRec.Data)
        GoTo check_next_part:
    End If
End If

nDataPos = 1

nNest = nNest + 1

If nPercentMod <= 0 Then nPercentMod = 1
ReDim nItemArray(1 To 2, 0) '1=number, 2=percent

'first we collect all the items and total their %'s
Do While nDataPos < Len(sData)
    x = InStr(nDataPos, sData, ":")
    If x > nDataPos Then
        nPer1 = Val(Mid(sData, nDataPos, x - nDataPos))
        nPercent = (nPer1 - nPer2) / 100
        nPer2 = nPer1
        
        nDataPos = x + 1
        
        x = InStr(nDataPos, sData, Chr(10))
        If x <= 0 Then x = Len(sData)
        sLine = LCase(Mid(sData, nDataPos, x - nDataPos))
        nLineStart = nDataPos
        nDataPos = x
        
        y = 1
check_give_again:
        y = InStr(y, sLine, "giveitem ")
        If y > 0 Then
            nValue = ExtractValueFromString(Mid(sLine, y), "giveitem ")
            
            For x = 0 To UBound(nItemArray(), 2)
                If nItemArray(1, x) = nValue Then
                    nItemArray(2, x) = nItemArray(2, x) + nPercent
                    x = -1
                    Exit For
                End If
            Next x
            If x >= 0 Then
                x = UBound(nItemArray(), 2) + 1
                ReDim Preserve nItemArray(1 To 2, x)
                nItemArray(1, x) = nValue
                nItemArray(2, x) = nPercent
            End If
            
            y = y + 1
            GoTo check_give_again:
        End If
        
        If bCheckSpells Then
            y = 1
check_spell_again:
            y = InStr(y, sLine, "learnspell ")
            If y > 0 Then
                nValue = ExtractValueFromString(Mid(sLine, y), "learnspell ")
                
                For x = 0 To UBound(nReturnSpellArray())
                    If nReturnSpellArray(x) = nValue Then
                        sClassesTest = CheckForClassRestriction(sData, nLineStart + y)
                        If Not sClassesTest = "(*)" Then
                            sNewArr = MergeStringArrays(StringOfNumbersToArray(sClassesTest), StringOfNumbersToArray(sReturnSpellsClasses(x)))
                            sReturnSpellsClasses(x) = "(" & Join(sNewArr, "),(") & ")"
                        Else
                            sReturnSpellsClasses(x) = sClassesTest
                        End If
                        x = -1
                        Exit For
                    End If
                Next x
                If x >= 0 Then
                    x = UBound(nReturnSpellArray()) + 1
                    ReDim Preserve nReturnSpellArray(x)
                    ReDim Preserve sReturnSpellsClasses(x)
                    nReturnSpellArray(x) = nValue
                    
                    sClassesTest = CheckForClassRestriction(sData, nLineStart + y)
                    sReturnSpellsClasses(x) = sClassesTest
                End If
                y = y + 1
                GoTo check_spell_again:
            End If
        End If
        
        y = 1
check_random_again:
        y = InStr(y, sLine, "random ")
        If y > 0 Then
            
            nValue = ExtractValueFromString(Mid(sLine, y), "random ")
            If nValue > 0 Then
                Call GetRandomTBItems(nReturnArray(), nValue, nNest, (nPercent * nPercentMod), bCheckSpells, nReturnSpellArray(), sReturnSpellsClasses())
            End If
            
            y = y + 1
            GoTo check_random_again:
        End If
    ElseIf x = 0 Then
        Exit Do
    Else
        nDataPos = nDataPos + 1
    End If
Loop

'then we put the collected items into the chest array
'...this is actually sort of unecessary i found out afterwards
For y = 0 To UBound(nItemArray(), 2)
    If nItemArray(1, y) > 0 Then
        nPercent = nItemArray(2, y)
        
        For x = 0 To UBound(nReturnArray(), 2)
            If nReturnArray(1, x) = nItemArray(1, y) Then
                'If nReturnArray(3, x) = 0 Then nReturnArray(3, x) = 1
                nReturnArray(2, x) = nReturnArray(2, x) + _
                    (nReturnArray(3, x) * nPercent * nPercentMod)
                nReturnArray(3, x) = nReturnArray(3, x) * (1 - nPercent)
                x = -1
                Exit For
            End If
        Next x
        If x >= 0 Then
            x = UBound(nReturnArray(), 2) + 1
            ReDim Preserve nReturnArray(1 To 3, x)
            nReturnArray(1, x) = nItemArray(1, y)
            nReturnArray(2, x) = nPercent * nPercentMod
            nReturnArray(3, x) = 1 - nReturnArray(2, x)
        End If
        
    End If
Next y

nNest = nNest - 1

Erase nItemArray()

Exit Sub
error:
Call HandleError("GetRandomTBItems-#" & nTBNumber)
Erase nItemArray()
End Sub



Private Function CheckTBString(ByVal TBNumber As Long, ByVal WholeString As String, _
    ByVal StringToLookFor As String, RecordType As MarkType) As Boolean
Dim x As Integer, y1 As Integer, y2 As Integer, bTestSkill As Boolean
Dim nNumber As Long, sWhole As String, sLook As String, sSuffix As String, sClasses As String
Dim bLearnSpell As Boolean, sChar As String, bItemFail As Boolean, bRandom As Boolean
Dim bGiveItem As Boolean, bDontMarkInGame As Boolean, bItemReferenceOnly As Boolean, bCheckSpell As Boolean
Dim sAddText As String, nNumber2 As Long, bFailSpell As Boolean

sWhole = LCase(WholeString)
sLook = LCase(StringToLookFor)

If Left(sLook, 5) = "learn" Then bLearnSpell = True 'learnspell?
If Left(sLook, 6) = "random" Then bRandom = True 'random?
If Left(sLook, 9) = "testskill" Then bTestSkill = True 'testskill
If Left(sLook, 8) = "giveitem" Then bGiveItem = True
If Left(sLook, 10) = "checkspell" Then bCheckSpell = True
If Left(sLook, 9) = "failspell" Then bFailSpell = True

bDontMarkInGame = False
bItemReferenceOnly = False
    
If Left(sLook, 8) = "takeitem" Or Left(sLook, 9) = "checkitem" _
    Or Left(sLook, 8) = "failitem" Or Left(sLook, 12) = "failroomitem" _
    Or Left(sLook, 8) = "roomitem" Or Left(sLook, 9) = "clearitem" Then
    bGiveItem = False
    bDontMarkInGame = True
    bItemReferenceOnly = True
    'sAddText = "(" & Trim(Look) & ")"
End If

CheckTBString = True

x = 1
checknext:
If Not InStr(x, sWhole, sLook) = 0 Then
    x = InStr(x, sWhole, sLook)
    y1 = x + Len(sLook) 'len of string searching (to position y1 at first number)
    y2 = 0
    
    If bTestSkill Then
        x = InStr(y1, sWhole, " ") + 1 'position after the skill tested
        If x = 1 Then x = y1: GoTo checknext:
        x = InStr(x, sWhole, " ") + 1 'position after the amount of the skill test
        If x = 1 Then x = y1: GoTo checknext:
        y2 = InStr(y1, sWhole, ":") 'check to make sure there was another command between these
        If y2 > 0 And y2 < x Then x = y1: GoTo checknext:
        y2 = InStr(y1, sWhole, Chr(10)) 'check to make sure there was another command between these
        If y2 > 0 And y2 < x Then x = y1: GoTo checknext:
        y1 = x
        y2 = 0
    End If
    
nextnumber:
    sChar = Mid(sWhole, y1 + y2, 1)

    Select Case sChar
        Case "0", "1", "2", "3", "4", "5", "6", "7", "8", "9":
            If Not y1 + y2 - 1 >= Len(sWhole) Then
                y2 = y2 + 1
                GoTo nextnumber:
            End If
        Case Else:
    End Select
    
    If y2 = 0 Then
        'if there were no numbers after the string
        x = y1
        GoTo checknext:
    End If
    
    nNumber = Val(Mid(sWhole, y1, y2))
    
    If bCheckSpell Or bFailSpell Then
        If nNumber = 0 Then x = y1: GoTo checknext:
        
        y1 = y1 + y2 + 1 'len of string searching (to position y1 at first number)
        y2 = 0
nextnumber2:
        sChar = Mid(sWhole, y1 + y2, 1)
    
        Select Case sChar
            Case "0", "1", "2", "3", "4", "5", "6", "7", "8", "9":
                If Not y1 + y2 - 1 >= Len(sWhole) Then
                    y2 = y2 + 1
                    GoTo nextnumber2:
                End If
            Case Else:
        End Select
        
        If y2 = 0 Then
            'if there were no numbers after the last number
            x = y1
            GoTo checknext:
        End If
        
        nNumber2 = Val(Mid(sWhole, y1, y2))
        
        If nNumber2 = 0 Then x = y1: GoTo checknext:
        If UBound(SpellInGame()) < nNumber Then ReDim Preserve SpellInGame(nNumber)
        
        If Not SpellInGame(nNumber) Then
            CheckTBString = False
            x = y1
            GoTo checknext:
        End If
        
        nNumber = nNumber2
    End If
    

    sSuffix = ""
    bItemFail = TestItemFail(sWhole, x) 'test to make sure any items required for this block are in the game
    If bItemFail = False Then
        
        'tabTBInfo.Index = "pkTBInfo"
        'tabTBInfo.Seek "=", TBNumber
        'If Not tabTBInfo.NoMatch Then
            'if this is a randomized block
            'commented out because can only resize last dimension -- If UBound(TBRandom(), 1) < TextblockRec.Number Then ReDim Preserve TBRandom(TextblockRec.Number, UBound(TBRandom(), 2))
            'If UBound(TBRandom(), 2) < TextblockRec.PartNum Then ReDim Preserve TBRandom(UBound(TBRandom(), 1), TextblockRec.PartNum)
            
            If TBRandom(TBNumber) = True Then
            'If tabTBInfo.Fields("Random") = 1 Then
                sSuffix = GetTBPercent(sWhole, x)
            End If
        'End If
        
        TBCommands(TBNumber) = True
        
        Select Case RecordType
            Case 0: 'spell
                If bLearnSpell Then
                    If UBound(TBFromBadSource()) < TBNumber Then _
                        ReDim Preserve TBFromBadSource(TBNumber)
                    If TBFromBadSource(TBNumber) = True Then
                        'Text1.Text = Text1.Text & vbCrLf & "TB/Spell:" & TBNumber & "/" & nNumber
                        Call MarkSpellInGame(nNumber)
                    Else
                        sClasses = CheckForClassRestriction(sWhole, x)
                        Call MarkSpellInGame(nNumber, "Textblock #" & TBNumber & sSuffix, bLearnSpell, sClasses)
                    End If
                Else
                    Call MarkSpellInGame(nNumber, "Textblock #" & TBNumber & sSuffix, bLearnSpell)
                    If nNumber > 0 And Not dictTBCastSpells Is Nothing Then
                        If Not dictTBCastSpells.Exists(CStr(nNumber)) Then dictTBCastSpells.add CStr(nNumber), True
                    End If
                End If
                
            Case 1: 'item
'                If nNumber = 950 Then
'                    nNumber = nNumber
'                End If
                If bGiveItem Then
                    If UBound(TBFromBadSource()) < TBNumber Then _
                        ReDim Preserve TBFromBadSource(TBNumber)
                    If TBFromBadSource(TBNumber) = True Then
                        'Text1.Text = Text1.Text & vbCrLf & "TB/Item:" & TBNumber & "/" & nNumber
                        Call MarkItemInGame(nNumber)
                    Else
                        Call MarkItemInGame(nNumber, "Textblock #" & TBNumber & sSuffix)
                    End If
                Else
                    Call MarkItemInGame(nNumber, "Textblock" & sAddText & " #" & TBNumber & sSuffix, bDontMarkInGame, bItemReferenceOnly)
                End If
                
            Case 2: 'monster
                Call MarkMonsterInGame(nNumber, "Textblock #" & TBNumber & sSuffix)
                
            Case 3: 'textblock
                If UBound(TBFromBadSource()) < TBNumber Then _
                    ReDim Preserve TBFromBadSource(TBNumber)
                If UBound(TBFromBadSource()) < nNumber Then _
                    ReDim Preserve TBFromBadSource(nNumber)
                If TBFromBadSource(TBNumber) = True Then
                    TBFromBadSource(nNumber) = True
                End If
                
                If bRandom Then
                    Call MarkTBInGame(nNumber, "Textblock(rndm) #" & TBNumber & sSuffix, True)
                    TBCommands(nNumber) = True
                Else
                    Call MarkTBInGame(nNumber, "Textblock #" & TBNumber & sSuffix)
                    TBCommands(GetTextblockLink(nNumber)) = True
                End If
                
        End Select
    Else
        CheckTBString = False
    End If
    x = y1
    GoTo checknext:
End If

End Function

Private Function GetTBPercent(ByVal sWholeData As String, ByVal nCurrentPosition As Long) As String
Dim nPercent As Integer, nLastPercent As Integer, sTest As String, sChar As String
Dim x As Integer, y1 As Integer, y2 As Integer

'make sTest just the the part of the data up until the current position
sTest = Mid(sWholeData, 1, nCurrentPosition - 1)

x = 1
NextLine:
'move x to the position of the first linebreak before the current position
If Not InStr(x, sTest, Chr(10)) = 0 Then

    'get the previous percent
    y2 = InStr(x, sTest, ":")
    If y2 = 0 Then
        GetTBPercent = "(?%)"
        Exit Function
    End If
    
    'set y1 to the position of the first number before the ":"
    y1 = y2 - 1
next_prev:
    If Not y1 = 0 Then
        sChar = Mid(sTest, y1, 1)
        Select Case sChar
            Case "0", "1", "2", "3", "4", "5", "6", "7", "8", "9":
                y1 = y1 - 1
                GoTo next_prev:
            Case Else:
        End Select
    End If
    
    If Not y2 - y1 + 1 = 0 Then
        nLastPercent = Val(Mid(sTest, y1 + 1, y2 - y1 + 1))
    End If
    
    x = InStr(x, sTest, Chr(10)) + 1
    GoTo NextLine:
End If

sTest = Mid(sWholeData, x, nCurrentPosition - x)

'get the percent for this one
y2 = InStr(1, sTest, ":")
If y2 = 0 Then
    GetTBPercent = "(?%)"
    Exit Function
End If

'set y1 to the position of the first number before the ":"
y1 = y2 - 1
next_num:
If Not y1 = 0 Then
    sChar = Mid(sTest, y1, 1)
    Select Case sChar
        Case "0", "1", "2", "3", "4", "5", "6", "7", "8", "9":
            y1 = y1 - 1
            GoTo next_num:
        Case Else:
    End Select
End If

If Not y2 - y1 + 1 = 0 Then
    nPercent = Val(Mid(sTest, y1 + 1, y2 - y1 + 1)) - nLastPercent
Else
    GetTBPercent = "(?%)"
    Exit Function
End If

If nPercent = 0 Then
    'if there was no percent found
    GetTBPercent = "(?%)"
Else
    GetTBPercent = "(" & nPercent & "%)"
End If

End Function


Private Function TestItemFail(ByVal sWholeData As String, ByVal nCurrentPosition As Long) As Boolean
Dim sLook As String, sChar As String, sTest As String
Dim x As Integer, y1 As Integer, y2 As Integer, z As Integer, nItem As Long

'make sTest just the the part of the data up until the current position
sTest = Mid(sWholeData, 1, nCurrentPosition - 1)

x = 1
NextLine:
'move x to the position of the first linebreak
If Not InStr(x, sTest, Chr(10)) = 0 Then
    x = InStr(x, sTest, Chr(10)) + 1
    GoTo NextLine:
End If

sTest = Mid(sWholeData, x, nCurrentPosition - x)

For z = 1 To 3
    
    x = 1
    'check for each type of item fail textblock
    Select Case z
        Case 1: sLook = "checkitem "
        Case 2: sLook = "roomitem "    'took out failitem because it means fail if you DO have it
        Case 3: sLook = "takeitem "
    End Select

checknext:
    'if there is one of those strings in there before our current position,
    'see if there is a linebreak between the string and the current position
    '(which would mean it was in a different command string)
    If Not InStr(x, sTest, sLook) = 0 Then

        x = InStr(x, sTest, sLook) 'sets x to the position of the failed string
        
        If z = 2 And x > 4 Then 'check for "failroomitem X" which we dont want to block
            If Mid(sTest, x - 4, 4) = "fail" Then
                x = x + 1
                GoTo checknext:
            End If
        End If
        
        y1 = x + Len(sLook) 'len of string searching (to position y1 at first number)
        y2 = 0
nextnumber:
        sChar = Mid(sTest, y1 + y2, 1)
        Select Case sChar
            Case "0", "1", "2", "3", "4", "5", "6", "7", "8", "9":
                If Not y1 + y2 - 1 = Len(sTest) Then
                    y2 = y2 + 1
                    GoTo nextnumber:
                End If
            Case Else:
        End Select
        
        If y2 = 0 Then
            'if there were no numbers after the string
            x = y1
            GoTo checknext:
        End If
        
        nItem = Val(Mid(sTest, y1, y2))
    
        'if the item is in the game then we're clear, check for any more matches
        If UBound(ItemInGame()) < nItem Then ReDim Preserve ItemInGame(nItem)
        If ItemInGame(nItem) Then
            x = y1
            GoTo checknext:
        Else
            'item not in game, line fails
            TestItemFail = True
            Exit Function
        End If
    End If
Next z

End Function

Private Function CheckForClassRestriction(ByVal sWholeData As String, ByVal nCurrentPosition As Long) As String
Dim sLook As String, sChar As String, sTest As String
Dim x As Integer, y1 As Integer, y2 As Integer ', z As Integer, nClass As Long

'make sTest just the the part of the data up until the current position
sTest = Mid(sWholeData, 1, nCurrentPosition - 1)

CheckForClassRestriction = "(*)"

x = 1
NextLine:
'move x to the position of the first linebreak
If Not InStr(x, sTest, Chr(10)) = 0 Then
    x = InStr(x, sTest, Chr(10)) + 1
    GoTo NextLine:
End If

sTest = Mid(sWholeData, x, nCurrentPosition - x)

x = 1
sLook = "class "

checknext:
If Not InStr(x, sTest, sLook) = 0 Then

    x = InStr(x, sTest, sLook) 'sets x to the position of the failed string
    
    'check to make sure this isn't part of another word
    If x > 1 Then
        sChar = Mid(sTest, x - 1, 1)
        Select Case sChar
            Case "a", "b", "c", "d", "e", "f", "g", "h", "i", "j", "k", "l", "m", "n", "o", "p", "q", _
                "r", "s", "t", "u", "v", "w", "x", "y", "z":
                x = x + 1
                GoTo checknext:
            Case Else:
        End Select
    End If
    
    y1 = x + Len(sLook) 'len of string searching (to position y1 at first number)
    y2 = 0
    
nextnumber:
    sChar = Mid(sTest, y1 + y2, 1)
    Select Case sChar
        Case "0", "1", "2", "3", "4", "5", "6", "7", "8", "9":
            If Not y1 + y2 - 1 = Len(sTest) Then
                y2 = y2 + 1
                GoTo nextnumber:
            End If
        Case Else:
    End Select
    
    If y2 = 0 Then
        'if there were no numbers after the string
        x = y1
        GoTo checknext:
    End If
    
    CheckForClassRestriction = "(" & Mid(sTest, y1, y2) & ")"
End If

End Function

Private Sub LocateRecords()
Dim x As Integer

x = 1
lblPanel(1).Caption = ""
lblPanel(0).Caption = "Cross Referencing (" & x & "/" & nPasses & ") ..."
DoEvents
If bStopExport = True Then Exit Sub
Call ScanRooms

DoEvents
If bStopExport = True Then Exit Sub
Call ScanShops

x = 1
Do While (x <= nPasses Or bSomethingMarkedInGame = True) And x < 20
    bSomethingMarkedInGame = False
    
    If bStopExport = True Then Exit Sub
    lblPanel(0).Caption = "Cross Referencing (" & x & "/" & nPasses & ") ..."
    DoEvents
    Call ScanMonsters
    If bStopExport = True Then Exit Sub
    DoEvents
    Call ScanSpells
    If bStopExport = True Then Exit Sub
    DoEvents
    Call ScanTextblocks
    If bStopExport = True Then Exit Sub
    DoEvents
    Call ScanItems
    If bStopExport = True Then Exit Sub
    
    x = x + 1
Loop

DoEvents
Call ScanContainers
If bStopExport = True Then Exit Sub
DoEvents
Call ScanGreets

'room commands that give items (issue #21) - must stay the last scan, see ScanRoomCommands
If bStopExport = True Then Exit Sub
DoEvents
If bRoomCommandItems Then Call ScanRoomCommands

'not a scan: it needs every reference the scans above recorded
If bStopExport = True Then Exit Sub
DoEvents
Call AddReferencedInvisItems

End Sub

'Hidden (invisible) room items are added to the room's "Placed" list only when a textblock
'(roomitem, checkitem, takeitem, ...) or a room exit (key, item, ticket, door) references them
'and players cannot pick them up; the others are left out (players hide what they can carry, and
'live dats keep those). ExportRooms has already written the rooms, so this edits their rows.
'The added items are marked in game like the other placed items.
Private Sub AddReferencedInvisItems()
Dim nStatus As Integer, nYesNo As Integer, x As Integer
Dim sPlaced As String, bFound As Boolean, bChanged As Boolean
Dim dictNotGettable As Dictionary, vKey As Variant

On Error GoTo error:

If dictRefItems Is Nothing Then Exit Sub
If dictRefItems.Count = 0 Then Exit Sub
If chkLegit(0).Value = 0 And chkExcludeRooms.Value = 1 And chkNoRooms.Value = 1 Then Exit Sub 'ExportRooms exported none
If tabRooms.RecordCount = 0 Then Exit Sub

lblPanel(1).Caption = "Adding referenced hidden items"
DoEvents

'referenced items that exist and are not gettable
Set dictNotGettable = New Dictionary
For Each vKey In dictRefItems.Keys
    If GetItem(CLng(vKey)) = 0 Then
        If Itemrec.Gettable = 0 Then dictNotGettable.add vKey, True
    End If
Next vKey
If dictNotGettable.Count = 0 Then Exit Sub

tabRooms.Index = "idxRooms"
nStatus = BTRCALL(BGETFIRST, RoomPosBlock, Roomdatabuf, Len(Roomdatabuf), ByVal RoomKeyBuffer, KEY_BUF_LEN, 0)
Do While nStatus = 0 And bStopExport = False
    RoomRowToStruct Roomdatabuf.buf

    'excluded rooms were exported blank (or not at all)
    If IsExcludedRoom(Roomrec.MapNumber, Roomrec.RoomNumber, False) Then GoTo Skip:

    bFound = False
    bChanged = False
    For x = 0 To 14
        If Roomrec.InvisItems(x) > 0 Then
            If dictNotGettable.Exists(CStr(Roomrec.InvisItems(x))) Then
                If Not bFound Then
                    'buffer rooms are not in the table
                    tabRooms.Seek "=", Roomrec.MapNumber, Roomrec.RoomNumber
                    If tabRooms.NoMatch = True Then GoTo Skip:
                    sPlaced = Replace(tabRooms.Fields("Placed") & "", Chr(0), "")
                    If Len(sPlaced) > 0 And Not Right(sPlaced, 1) = "," Then sPlaced = sPlaced & ","
                    bFound = True
                End If

                'skip items already listed (placed as well as hidden, or hidden twice)
                If InStr(1, "," & sPlaced, "," & Roomrec.InvisItems(x) & ",") = 0 Then
                    sPlaced = sPlaced & Roomrec.InvisItems(x) & ","
                    bChanged = True
                    Call MarkItemInGame(Roomrec.InvisItems(x), "Room " & Roomrec.MapNumber & "/" & Roomrec.RoomNumber)
                End If
            End If
        End If
    Next x

    If bChanged Then
        tabRooms.Edit
        tabRooms.Fields("Placed") = sPlaced & Chr(0)
        tabRooms.Update
    End If

Skip:
    nStatus = BTRCALL(BGETNEXT, RoomPosBlock, Roomdatabuf, Len(Roomdatabuf), ByVal RoomKeyBuffer, KEY_BUF_LEN, 0)
    If Not bUseCPU Then DoEvents
Loop

Exit Sub
error:
lblPanel(1).Caption = Roomrec.MapNumber & "/" & Roomrec.RoomNumber
DoEvents
Call HandleError("AddReferencedInvisItems")
nYesNo = MsgBox("Stop Export?", vbYesNo + vbDefaultButton2 + vbQuestion)
If nYesNo = vbYes Then
    bStopExport = True
Else
    Resume Next
End If

End Sub
Private Sub cmdCancel_Click()

If cmdGo.Enabled = False Then
    bStopExport = True
    DoEvents
Else
    Unload Me
End If

End Sub

Private Sub ExportVersionInfo()
On Error GoTo error:

tryagain:
If tabInfo.RecordCount <> 0 Then
    tabInfo.MoveFirst
    tabInfo.Delete
    GoTo tryagain:
End If

tabInfo.AddNew
tabInfo.Fields("NMR Version") = sAppVersion

tabInfo.Fields("Dat File Version") = txtDBVersion.Text

tabInfo.Fields("Date") = Date
tabInfo.Fields("Time") = Time

If chkLegit(0).Value = 1 Then
    tabInfo.Fields("Legit") = 1
ElseIf chkLegit(1).Value = 1 Then
    tabInfo.Fields("Legit") = 2
Else
    tabInfo.Fields("Legit") = 0
End If

If chkLegit(2).Value = 1 Then
    tabInfo.Fields("DisableKai") = 1
Else
    tabInfo.Fields("DisableKai") = 0
End If

If chkLegit(0).Value = 1 Then
    tabInfo.Fields("UpdateURL") = "https://www.mudinfo.net/mmudexp.php"
    tabInfo.Fields("Custom") = "Default"
Else
    tabInfo.Fields("UpdateURL") = txtUpdateURL.Text
    tabInfo.Fields("Custom") = txtCustom.Text
End If

tabInfo.Update


Exit Sub
error:
Call HandleError("ExportVersionInfo")
End Sub

Private Sub ExportLairs()
On Error GoTo error:
Dim iLair As Long, sArr() As String, sGroupIndex As String, nWalkDistance As Double, x As Long ', y As Long
Dim nNonLairs As Long, nLairsToRooms As Double ', tNONLairInfo As NONLairInfoType
Dim arrLairs() As RoomExitType, reTemp As RoomExitType 'arrNonLairs() As RoomExitType,
Dim nWalkTotal As Long, nWalkCount As Long, arrChainedRooms() As RoomExitType
Dim nGroup As Integer, nMinIndex As Integer, nMaxIndex As Integer
Dim nRefGroup As Integer, nRET() As Long ', nRefMinIndex As Integer, nRefMaxIndex As Integer
tryagain:
If tabLairs.RecordCount <> 0 Then
    tabLairs.MoveFirst
    tabLairs.Delete
    GoTo tryagain:
End If

tabLairs.Index = "pkLairs"

lblPanel(1).Caption = "Exporting Lairs..."
DoEvents

For iLair = 0 To UBound(colLairs())
    sArr() = Split(colLairs(iLair).sGroupIndex, "-", , vbTextCompare)
    If colLairs(iLair).nMobs > 0 And UBound(sArr()) = 2 Then
        
        ReDim arrNonLairs(0)
        ReDim arrLairs(0)
        nWalkTotal = 0
        nWalkCount = 0
        nNonLairs = 0
        nLairsToRooms = 0
        nWalkDistance = 0
        
        nGroup = Val(sArr(0))
        nMinIndex = Val(sArr(1))
        nMaxIndex = Val(sArr(2))
        sGroupIndex = sArr(0) & "-" & sArr(1) & "-" & sArr(2)
        tabLairs.Seek "=", sGroupIndex
        If tabLairs.NoMatch = True Then
            tabLairs.AddNew
            tabLairs.Fields("GroupIndex") = sGroupIndex
            tabLairs.Fields("TotalLairs") = colLairs(iLair).nTotalLairs
            tabLairs.Fields("MobList") = colLairs(iLair).sMobList
            tabLairs.Fields("Mobs") = colLairs(iLair).nMobs
            tabLairs.Fields("AvgDelay") = colLairs(iLair).nAvgDelay
'            tabLairs.Fields("MaxRegen") = colLairs(iLair).nMaxRegen
            tabLairs.Fields("AvgExp") = colLairs(iLair).nAvgExp
            tabLairs.Fields("AvgDmgPhys") = colLairs(iLair).nAvgDmgPhys
            tabLairs.Fields("AvgDmgSpell") = colLairs(iLair).nAvgDmgSpell
            tabLairs.Fields("AvgDmg") = colLairs(iLair).nAvgDmg
'            tabLairs.Fields("AvgDmgSpellResist") = colLairs(iLair).nAvgDmgSpellResist
'            tabLairs.Fields("AvgDmgSpellResistAM") = colLairs(iLair).nAvgDmgSpellResistAM
            tabLairs.Fields("AvgHP") = colLairs(iLair).nAvgHP
            tabLairs.Fields("AvgAC") = colLairs(iLair).nAvgAC
            tabLairs.Fields("AvgDR") = colLairs(iLair).nAvgDR
            tabLairs.Fields("AvgMR") = colLairs(iLair).nAvgMR
            tabLairs.Fields("AvgDodge") = colLairs(iLair).nAvgDodge
            'tabLairs.Fields("ScriptValue") = colLairs(iLair).nScriptValue
            
'            If tabLairs.Fields("GroupIndex") = "11-10-13" Then
'                Debug.Print tabLairs.Fields("GroupIndex")
'            End If

            If Len(colLairs(iLair).sNonLairRooms) > 0 Then
                colLairs(iLair).sNonLairRooms = Mid(colLairs(iLair).sNonLairRooms, 2, Len(colLairs(iLair).sNonLairRooms) - 2)
                sArr() = Split(colLairs(iLair).sNonLairRooms, ",")
                nNonLairs = UBound(sArr) + 1
                
'                If UBound(sArr) > 0 Then ReDim arrNonLairs(UBound(sArr))
'                For x = 0 To UBound(sArr)
'                    reTemp = ExtractMapRoom(sArr(x))
'                    If reTemp.Map > 0 And reTemp.Room > 0 Then arrNonLairs(x) = reTemp
'                Next x
            End If
            
            If colLairs(iLair).nTotalLairs > 0 And nNonLairs > 0 Then
                nLairsToRooms = Round((nNonLairs + colLairs(iLair).nTotalLairs) / colLairs(iLair).nTotalLairs, 2)
            End If
            
            If Len(colLairs(iLair).sLairRoomNumbers) > 0 Then
                colLairs(iLair).sLairRoomNumbers = Mid(colLairs(iLair).sLairRoomNumbers, 2, Len(colLairs(iLair).sLairRoomNumbers) - 2)
'                nWalkDistance = CalcAvgGap(colLairs(iLair).sLairRoomNumbers)
                
                sArr() = Split(colLairs(iLair).sLairRoomNumbers, ",")
                If UBound(sArr) > 0 Then ReDim arrLairs(UBound(sArr))
                For x = 0 To UBound(sArr)
                    reTemp = ExtractMapRoom(sArr(x))
                    If reTemp.Map > 0 And reTemp.Room > 0 Then arrLairs(x) = reTemp
                Next x
            End If
            
            If UBound(arrLairs) > 0 Then
                For x = 0 To UBound(arrLairs)
                    
                    nRefGroup = nGroup
                    'nRefMinIndex = nMinIndex
                    'nRefMaxIndex = nMaxIndex
                    ReDim arrChainedRooms(0)
                    arrChainedRooms(0) = arrLairs(x)
                    
                    nRET = GetLairWalk(arrLairs(x), arrLairs, arrChainedRooms, nRefGroup, 1)  'nRefMinIndex, nRefMaxIndex,
                    If UBound(nRET) = 1 Then
                        If nRET(1) > 0 Then
                            'nRet(0):total walk, nRet(1):count
                            nWalkTotal = nWalkTotal + (nRET(0) / nRET(1))
                            nWalkCount = nWalkCount + 1
                        End If
                    End If
                Next x
                If nWalkCount > 0 Then nWalkDistance = Round(nWalkTotal / nWalkCount, 2)
            End If
                        
            If nLairsToRooms > 0 And nLairsToRooms < nWalkDistance Then
                tabLairs.Fields("AvgWalk") = nLairsToRooms
            ElseIf nWalkDistance > 0 Then
                tabLairs.Fields("AvgWalk") = nWalkDistance
            Else
                tabLairs.Fields("AvgWalk") = nLairsToRooms
            End If
            
            tabLairs.Update
        End If
    End If
    
    Call IncreaseProgressBar
    
Next iLair

Exit Sub
error:
Call HandleError("ExportLairs")
End Sub

Private Function GetLairWalk(tStartRoom As RoomExitType, _
    ByRef aLairs() As RoomExitType, ByRef aChainedRooms() As RoomExitType, _
    ByRef nMatchGroup As Integer, _
    ByVal nDepth As Long) As Long() 'ByRef nMatchMinIndex As Integer, ByRef nMatchMaxIndex As Integer,
Dim x As Long, y As Long, tExits() As RoomExitType
Dim nTotal As Long, nCount As Long, tQueuedRooms() As RoomExitType, nQueue As Long
Dim sArr() As String, nGroup As Integer, nMinIndex As Integer, nMaxIndex As Integer
Dim nResult() As Long, nReturn() As Long
On Error GoTo error:

ReDim nReturn(1)
GetLairWalk = nReturn

If nDepth > 99 Then Exit Function
If tStartRoom.Map = 0 Or tStartRoom.Room = 0 Then Exit Function

nQueue = -1
ReDim tQueuedRooms(0)

tExits = GetRoomExits(tStartRoom.Map, tStartRoom.Room, True)
For x = 0 To 9
    If tExits(x).Map > 0 And tExits(x).Room > 0 Then
        
        sArr() = Split(tExits(x).ExitType, "-", , vbTextCompare)
        If UBound(sArr) <> 2 Then GoTo nextexit:
        nGroup = Val(sArr(0))
        nMinIndex = Val(sArr(1))
        nMaxIndex = Val(sArr(2))
        
        If nMatchGroup > 0 And nMatchGroup <> nGroup Then GoTo nextexit:
'        If nMatchMinIndex > 0 And nMatchMaxIndex > 0 Then
'            If nMinIndex > (nMatchMaxIndex + 2) Then GoTo nextexit:
'            If nMaxIndex < (nMatchMinIndex - 2) Then GoTo nextexit:
'            If nMatchMinIndex > nMinIndex Then nMatchMinIndex = nMinIndex
'            If nMatchMaxIndex < nMaxIndex Then nMatchMaxIndex = nMaxIndex
'        End If
        
        If RoomInRoomArray(tExits(x), aChainedRooms) = False Then
            If IsRoomLair(tExits(x).Map, tExits(x).Room) Then
                nTotal = nTotal + nDepth
                nCount = nCount + 1
            Else
                nQueue = nQueue + 1
                If nQueue > 0 Then ReDim Preserve tQueuedRooms(nQueue)
                tQueuedRooms(nQueue) = tExits(x)
            End If
            
            y = UBound(aChainedRooms) + 1
            ReDim Preserve aChainedRooms(y)
            aChainedRooms(y) = tExits(x)
        End If
    End If
nextexit:
Next x

If nQueue >= 0 Then
    For x = 0 To nQueue
        nResult = GetLairWalk(tQueuedRooms(x), aLairs, aChainedRooms, nMatchGroup, nDepth + 1) 'nMatchMinIndex, nMatchMaxIndex,
        If UBound(nResult) = 1 Then
            nTotal = nTotal + nResult(0)
            nCount = nCount + nResult(1)
        End If
    Next x
End If

If nTotal > 0 And nCount > 0 Then
    nReturn(0) = nTotal
    nReturn(1) = nCount
    GetLairWalk = nReturn
End If

out:
Exit Function
error:
Call HandleError("GetAverageWalk")
Resume out:
End Function

Private Function RoomInRoomArray(reNeedle As RoomExitType, reHaystack() As RoomExitType) As Boolean
On Error GoTo error:
Dim x As Long

For x = 0 To UBound(reHaystack)
    If reNeedle.Map = reHaystack(x).Map And reNeedle.Room = reHaystack(x).Room Then
        RoomInRoomArray = True
        Exit Function
    End If
Next x

out:
Exit Function
error:
Call HandleError("RoomInRoomArray")
Resume out:
End Function

Private Sub ExportItems()
Dim nStatus As Integer, recnum As Long
Dim x As Long, sUse As String, sHit As String, bOldLists As Boolean

recnum = 1
nStatus = BTRCALL(BGETFIRST, ItemPosBlock, Itemdatabuf, Len(Itemdatabuf), ByVal ItemKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    MsgBox "Items: Could not get first record, Error: " & BtrieveErrorCode(nStatus)
    Exit Sub
End If

Call PrepareUseCodes
bOldLists = ItemsHasOldSpellLists

lblPanel(0).Caption = "w" & strDatCallLetters & "item2.dat"
lblPanel(1).Caption = recnum

Do While nStatus = 0 And bStopExport = False
    
    RowToStruct Itemdatabuf.buf, ItemFldMap, Itemrec, LenB(Itemrec)
    'this item gets its own code below
    If dictUseCodeLoser.Exists(CStr(Itemrec.Number)) Then dictUseCodeLoser.Remove CStr(Itemrec.Number)
    
    recnum = Itemrec.Number
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = recnum
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
    
    If bUpdateExistingADB = True Then
        If tabItems.RecordCount = 0 Then
            tabItems.AddNew
        Else
            tabItems.Index = "pkItems"
            tabItems.Seek "=", Itemrec.Number
            If tabItems.NoMatch = True Then
                tabItems.AddNew
            Else
                tabItems.Edit
            End If
        End If
    Else
        tabItems.AddNew
    End If
    
    tabItems.Fields("Number") = Itemrec.Number
    tabItems.Fields("Name") = ClipNull(Itemrec.Name)
    tabItems.Fields("Limit") = Itemrec.GameLimit
    tabItems.Fields("Encum") = Itemrec.Weight
    tabItems.Fields("ItemType") = Itemrec.Type
    tabItems.Fields("UseCount") = Itemrec.Uses
    tabItems.Fields("Price") = Itemrec.Cost
    tabItems.Fields("Currency") = Itemrec.CostType
    tabItems.Fields("Min") = Itemrec.Minhit
    tabItems.Fields("Max") = Itemrec.Maxhit
    tabItems.Fields("ArmourClass") = Itemrec.AC
    tabItems.Fields("DamageResist") = Itemrec.DR
    tabItems.Fields("WeaponType") = Itemrec.Weapon
    tabItems.Fields("ArmourType") = Itemrec.Armour
    tabItems.Fields("Worn") = Itemrec.WornOn
    tabItems.Fields("Accy") = Itemrec.Accuracy
    tabItems.Fields("Gettable") = Itemrec.Gettable
    tabItems.Fields("StrReq") = Itemrec.ReqStr
    tabItems.Fields("Speed") = Itemrec.Speed
    tabItems.Fields("Not Droppable") = Itemrec.NotDroppable
    tabItems.Fields("Destroy On Death") = Itemrec.DestroyOnDeath
    tabItems.Fields("Retain After Uses") = Itemrec.RetainAfterUses
    tabItems.Fields("In Game") = IIf(bAllInGame, True, False)
    tabItems.Fields("Obtained From") = Chr(0)
    tabItems.Fields("References") = Chr(0)
    'swing verbs only mean something on a weapon (item type 1); other items carry leftover message numbers.
    'not Itemrec.Weapon: that is the weapon class, and 0 = 1H Blunt
    If Itemrec.Type = 1 Then
        tabItems.Fields("HitVerbs") = MsgLineOrNull(Itemrec.HitMsg, 1)
        tabItems.Fields("HitVerbsOther") = MsgLineOrNull(Itemrec.HitMsg, 2)
        tabItems.Fields("MissVerbs") = MsgLineOrNull(Itemrec.MissMsg, 1)
    Else
        tabItems.Fields("HitVerbs") = Chr(0)
        tabItems.Fields("HitVerbsOther") = Chr(0)
        tabItems.Fields("MissVerbs") = Chr(0)
    End If
    'only items with a spell cast on use (decoded from the ability slots) get a command code
    Call ItemSpellLists(sUse, sHit)
    If sUse = "" Then
        tabItems.Fields("UseCode") = Chr(0)
    Else
        tabItems.Fields("UseCode") = ItemUseCode(Itemrec.Number, ClipNull(Itemrec.Name))
    End If
    If bOldLists Then
        tabItems.Fields("UseSpells") = Chr(0)
        tabItems.Fields("HitSpells") = Chr(0)
    End If
    
    For x = 0 To 9
        tabItems.Fields("ClassRest-" & x) = Itemrec.Class(x)
    Next
    
    For x = 0 To 9
        tabItems.Fields("RaceRest-" & x) = Itemrec.Race(x)
    Next
    
    For x = 0 To 9
        tabItems.Fields("NegateSpell-" & x) = Itemrec.Negate(x * 2)
    Next
    
    For x = 0 To 19
        tabItems.Fields("Abil-" & x) = Itemrec.AbilityA(x)
        tabItems.Fields("AbilVal-" & x) = Itemrec.AbilityB(x)
    Next
    
    tabItems.Update
    
    nStatus = BTRCALL(BGETNEXT, ItemPosBlock, Itemdatabuf, Len(Itemdatabuf), ByVal ItemKeyBuffer, KEY_BUF_LEN, 0)
    
    If Not bUseCPU Then DoEvents
    
Loop

If bStopExport = False Then Call RecodeRetainedUseCodes

Set dictUseCodeOwner = Nothing
Set dictUseCodeKept = Nothing
Set dictUseCodeLoser = Nothing

End Sub

'Rows of an updated export that are no longer in the item dat keep their old values, the UseCode included. Where
'such a row shares its code with a lower-numbered row (an export made when items of one name shared it), it gets a
'new code, so no two rows hold one code. Runs after every item in the dat has its code.
Private Sub RecodeRetainedUseCodes()
Dim vKey As Variant
On Error GoTo error:

If dictUseCodeLoser.Count = 0 Then Exit Sub
tabItems.Index = "pkItems"
For Each vKey In dictUseCodeLoser.Keys
    tabItems.Seek "=", CLng(vKey)
    If Not tabItems.NoMatch Then
        tabItems.Edit
        tabItems.Fields("UseCode") = ItemUseCode(CLng(vKey), dictUseCodeLoser.Item(vKey))
        tabItems.Update
    End If
Next vKey

Exit Sub
error:
Call HandleError("RecodeRetainedUseCodes")
End Sub

'True when the Items table still has the UseSpells / HitSpells columns, which an export made by a test build of
'1.8.4 holds; updating such an export blanks them.
Private Function ItemsHasOldSpellLists() As Boolean
Dim fld As DAO.field
On Error GoTo notfound:

ItemsHasOldSpellLists = False
Set fld = tabItems.Fields("UseSpells")
Set fld = tabItems.Fields("HitSpells")
Set fld = Nothing
ItemsHasOldSpellLists = True
Exit Function

notfound:
If Not Err.Number = 3265 Then Call HandleError("ItemsHasOldSpellLists")
Set fld = Nothing
ItemsHasOldSpellLists = False
End Function

'UseCode bookkeeping for ExportItems. Updating an export keeps the code each item already holds while its name is
'unchanged: the codes are reserved (by item number) before any new code is made, so a new item cannot take one.
Private Sub PrepareUseCodes()
Dim sCode As String, sLName As String, sNum As String
On Error GoTo error:

Set dictUseCodeOwner = New Dictionary
dictUseCodeOwner.CompareMode = vbBinaryCompare
Set dictUseCodeKept = New Dictionary
dictUseCodeKept.CompareMode = vbBinaryCompare
Set dictUseCodeLoser = New Dictionary
dictUseCodeLoser.CompareMode = vbBinaryCompare

If bUpdateExistingADB = False Then Exit Sub
If tabItems.RecordCount = 0 Then Exit Sub

'number order, so of two items holding the same code (an export made when items of one name shared it) the
'lower-numbered one keeps it
tabItems.Index = "pkItems"
tabItems.MoveFirst
Do While Not tabItems.EOF
    sCode = LCase(Trim(Replace(tabItems.Fields("UseCode") & "", Chr(0), "")))
    If Len(sCode) >= 2 And Len(sCode) <= 5 And Left(sCode, 1) = "#" Then
        sNum = CStr(tabItems.Fields("Number"))
        sLName = LCase(Trim(Replace(tabItems.Fields("Name") & "", Chr(0), "")))
        If Not dictUseCodeOwner.Exists(sCode) Then
            dictUseCodeOwner.add sCode, sNum
            dictUseCodeKept.add sNum & vbTab & sLName, sCode
        ElseIf Not dictUseCodeLoser.Exists(sNum) Then
            dictUseCodeLoser.add sNum, Trim(Replace(tabItems.Fields("Name") & "", Chr(0), ""))
        End If
    End If
    tabItems.MoveNext
Loop

Exit Sub
error:
Call HandleError("PrepareUseCodes")
End Sub

'The UseCode of item nNumber, which has a use spell: "#" + up to 4 letters made from its name, one code per item.
'Items come in number order, so of two items with the same name the lower-numbered one gets the natural code.
Private Function ItemUseCode(ByVal nNumber As Long, ByVal sName As String) As String
Dim sNum As String, sLName As String, sCode As String
On Error GoTo error:

sNum = CStr(nNumber)
sLName = LCase(Trim(sName))
If dictUseCodeKept.Exists(sNum & vbTab & sLName) Then
    ItemUseCode = dictUseCodeKept.Item(sNum & vbTab & sLName)
    Exit Function
End If

sCode = "#" & NewUseCode(sName, sNum)
If Not dictUseCodeOwner.Exists(sCode) Then dictUseCodeOwner.add sCode, sNum
ItemUseCode = sCode

Exit Function
error:
Call HandleError("ItemUseCode")
ItemUseCode = Chr(0)
End Function

'A free code (without the "#") for item sNum named sName. First choice: one word = its first 4 letters; several
'words = the initials, with the last initial replaced by the whole last word when there are fewer than 4, cut to 4.
'Taken by another item: the first 2, then 3 letters of the first word + the other initials + the last word, cut
'to 4; then any 4 letters of the name in order starting with its first letter; digits only when all are taken.
Private Function NewUseCode(ByVal sName As String, ByVal sNum As String) As String
Dim sWords() As String, nWords As Long, sIni As String, sMid As String, sFirst As String, sCode As String
Dim sAll As String, nLen As Long, i As Long, j As Long, k As Long, n As Long, x As Long
On Error GoTo error:

nWords = UseCodeWords(sName, sWords)
If nWords = 0 Then
    sFirst = "item"
ElseIf nWords = 1 Then
    sFirst = Left(sWords(0), 4)
Else
    For x = 0 To nWords - 1
        sIni = sIni & Left(sWords(x), 1)
    Next x
    If Len(sIni) >= 4 Then
        sFirst = Left(sIni, 4)
    Else
        sFirst = Left(Left(sIni, Len(sIni) - 1) & sWords(nWords - 1), 4)
    End If
End If
If UseCodeFree(sFirst, sNum) Then
    NewUseCode = sFirst
    Exit Function
End If

If nWords > 1 Then
    sMid = Mid(sIni, 2, Len(sIni) - 2)
    For k = 2 To 3
        sCode = Left(Left(sWords(0), k) & sMid & sWords(nWords - 1), 4)
        If UseCodeFree(sCode, sNum) Then
            NewUseCode = sCode
            Exit Function
        End If
    Next k
End If

For x = 0 To nWords - 1
    sAll = sAll & sWords(x)
Next x
nLen = Len(sAll)
For i = 2 To nLen
    For j = i + 1 To nLen
        For k = j + 1 To nLen
            sCode = Left(sAll, 1) & Mid(sAll, i, 1) & Mid(sAll, j, 1) & Mid(sAll, k, 1)
            If UseCodeFree(sCode, sNum) Then
                NewUseCode = sCode
                Exit Function
            End If
        Next k
    Next j
Next i

n = 2
Do
    sCode = Left(sFirst, 4 - Len(CStr(n))) & CStr(n)
    If UseCodeFree(sCode, sNum) Then Exit Do
    n = n + 1
Loop Until n > 9999
NewUseCode = sCode

Exit Function
error:
Call HandleError("NewUseCode")
NewUseCode = "item"
End Function

'Lower-case words of an item name for its UseCode: a possessive "'s" dropped, other apostrophes removed, letters
'only, and "a", "an", "the", "of" left out unless nothing else is left. Returns the count.
Private Function UseCodeWords(ByVal sName As String, sWords() As String) As Long
Dim s As String, sClean As String, sCh As String, sParts() As String, nLen As Long, x As Long, n As Long
Dim bStopOnly As Boolean
On Error GoTo error:

s = LCase(sName)
nLen = Len(s)
x = 1
Do While x <= nLen
    sCh = Mid(s, x, 1)
    If sCh = "'" Then
        If Mid(s, x + 1, 1) = "s" And Not (Mid(s, x + 2, 1) Like "[a-z]") Then x = x + 1 'possessive: skip the "s" too
    ElseIf sCh Like "[a-z]" Then
        sClean = sClean & sCh
    Else
        sClean = sClean & " "
    End If
    x = x + 1
Loop

sParts = Split(Trim(sClean), " ")
bStopOnly = True
For x = 0 To UBound(sParts)
    Select Case sParts(x)
        Case "", "a", "an", "the", "of":
        Case Else: bStopOnly = False
    End Select
Next x

ReDim sWords(0)
n = 0
For x = 0 To UBound(sParts)
    If Not sParts(x) = "" Then
        Select Case sParts(x)
            Case "a", "an", "the", "of": If bStopOnly = False Then GoTo nextpart:
        End Select
        ReDim Preserve sWords(n)
        sWords(n) = sParts(x)
        n = n + 1
    End If
nextpart:
Next x

UseCodeWords = n

Exit Function
error:
Call HandleError("UseCodeWords")
UseCodeWords = 0
End Function

'True when sCode (without the "#") is unused, or already belongs to item sNum
Private Function UseCodeFree(ByVal sCode As String, ByVal sNum As String) As Boolean
On Error GoTo error:

UseCodeFree = True
If dictUseCodeOwner.Exists("#" & sCode) Then
    If Not dictUseCodeOwner.Item("#" & sCode) = sNum Then UseCodeFree = False
End If

Exit Function
error:
Call HandleError("UseCodeFree")
UseCodeFree = False
End Function

'A weapon's verb line ("|"-separated alternatives) for HitVerbs / HitVerbsOther / MissVerbs. A phrase ends where the
'target begins, so an alternative that names it ("shoot an arrow at %s but miss") is cut before the placeholder.
Private Function MsgLineOrNull(ByVal nMsg As Long, ByVal nLine As Integer) As String
On Error GoTo error:
Dim sTemp As String, sParts() As String, sOut As String, sAlt As String, x As Long, nPos As Long, nPosD As Long

MsgLineOrNull = Chr(0)
If nMsg <= 1 Then Exit Function

sTemp = GetMessages(nMsg, nLine)
If sTemp = "none" Or sTemp = "MSG NOT IN DATABASE!" Then Exit Function
sTemp = RTrim(StripControl(sTemp))
If InStr(1, sTemp, "%", vbBinaryCompare) > 0 Then
    sParts = Split(sTemp, "|")
    sOut = ""
    For x = 0 To UBound(sParts)
        sAlt = sParts(x)
        nPos = InStr(1, sAlt, "%s", vbBinaryCompare)
        nPosD = InStr(1, sAlt, "%d", vbBinaryCompare)
        If nPosD > 0 And (nPos = 0 Or nPosD < nPos) Then nPos = nPosD
        If nPos > 0 Then sAlt = Left(sAlt, nPos - 1)
        sAlt = Trim(sAlt)
        If Not sAlt = "" Then
            If Not sOut = "" Then sOut = sOut & "|"
            sOut = sOut & sAlt
        End If
    Next x
    sTemp = sOut
End If
If sTemp = "" Then Exit Function

MsgLineOrNull = Left(sTemp, 74)

Exit Function
error:
Call HandleError("MsgLineOrNull")
MsgLineOrNull = Chr(0)
End Function
Private Sub ExportSpells()
Dim nStatus As Integer, recnum As Long, x As Integer

recnum = 1
nStatus = BTRCALL(BGETFIRST, SpellPosBlock, Spelldatabuf, Len(Spelldatabuf), ByVal SpellKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    MsgBox "Spells: Could not get first record, Error: " & BtrieveErrorCode(nStatus)
    Exit Sub
End If
   
lblPanel(0).Caption = "w" & strDatCallLetters & "spel2.dat"
lblPanel(1).Caption = recnum

Do While nStatus = 0 And bStopExport = False
    
    RowToStruct Spelldatabuf.buf, SpellFldMap, Spellrec, LenB(Spellrec)
    
    recnum = Spellrec.Number
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = recnum
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
    
    If bUpdateExistingADB = True Then
        If tabSpells.RecordCount = 0 Then
            tabSpells.AddNew
        Else
            tabSpells.Index = "pkSpells"
            tabSpells.Seek "=", Spellrec.Number
            If tabSpells.NoMatch = True Then
                tabSpells.AddNew
            Else
                tabSpells.Edit
            End If
        End If
    Else
        tabSpells.AddNew
    End If
    
    tabSpells.Fields("Number") = Spellrec.Number
    tabSpells.Fields("Name") = ClipNull(Spellrec.Name)
    tabSpells.Fields("Short") = ClipNull(Spellrec.ShortName)
    tabSpells.Fields("ReqLevel") = Spellrec.Level
    tabSpells.Fields("EnergyCost") = Spellrec.Energy
    tabSpells.Fields("ManaCost") = Spellrec.Mana
    tabSpells.Fields("MinBase") = Spellrec.Min
    tabSpells.Fields("MaxBase") = Spellrec.Max
    tabSpells.Fields("Diff") = Spellrec.Difficulty
    tabSpells.Fields("TypeOfResists") = Spellrec.TypeOfResists
    tabSpells.Fields("Targets") = Spellrec.Target
    tabSpells.Fields("Dur") = Spellrec.duration
    tabSpells.Fields("AttType") = Spellrec.TypeOfAttack
    tabSpells.Fields("Magery") = Spellrec.MageryA
    tabSpells.Fields("MageryLVL") = Spellrec.MageryB
    tabSpells.Fields("Cap") = Spellrec.LevelCap
    tabSpells.Fields("MaxIncLVLs") = Spellrec.LVLSMaxIncr
    tabSpells.Fields("MaxInc") = Spellrec.MaxIncrease
    tabSpells.Fields("MinIncLVLs") = Spellrec.LVLSMinIncr
    tabSpells.Fields("MinInc") = Spellrec.MinIncrease
    tabSpells.Fields("DurIncLVLs") = Spellrec.LVLSDurIncr
    tabSpells.Fields("DurInc") = Spellrec.DurIncrease
    tabSpells.Fields("Learnable") = 0
    tabSpells.Fields("Learned From") = Chr(0)
    tabSpells.Fields("Casted By") = Chr(0)
    tabSpells.Fields("Classes") = Chr(0)
    
    For x = 0 To 9
        tabSpells.Fields("Abil-" & x) = Spellrec.AbilityA(x)
        tabSpells.Fields("AbilVal-" & x) = Spellrec.AbilityB(x)
    Next

    tabSpells.Update
    
    nStatus = BTRCALL(BGETNEXT, SpellPosBlock, Spelldatabuf, Len(Spelldatabuf), ByVal SpellKeyBuffer, KEY_BUF_LEN, 0)

    If Not bUseCPU Then DoEvents
Loop


End Sub

Private Sub ExportClasses()
Dim nStatus As Integer, recnum As Long, x As Integer, sTitles As String

'titles are rewritten with the classes (one row per class)
cleartitles:
If tabTitles.RecordCount <> 0 Then
    tabTitles.MoveFirst
    tabTitles.Delete
    GoTo cleartitles:
End If

recnum = 1
nStatus = BTRCALL(BGETFIRST, ClassPosBlock, Classdatabuf, Len(Classdatabuf), ByVal ClassKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    MsgBox "Classes: Could not get first record, Error: " & BtrieveErrorCode(nStatus)
    Exit Sub
End If

lblPanel(0).Caption = "w" & strDatCallLetters & "clas2.dat"
lblPanel(1).Caption = recnum

Do While nStatus = 0 And bStopExport = False
    
    RowToStruct Classdatabuf.buf, ClassFldMap, Classrec, LenB(Classrec)
    
    recnum = Classrec.Number
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = recnum
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
    
    If bUpdateExistingADB = True Then
        If tabClasses.RecordCount = 0 Then
            tabClasses.AddNew
        Else
            tabClasses.Index = "pkClasses"
            tabClasses.Seek "=", Classrec.Number
            If tabClasses.NoMatch = True Then
                tabClasses.AddNew
            Else
                tabClasses.Edit
            End If
        End If
    Else
        tabClasses.AddNew
    End If
    
    tabClasses.Fields("Number") = Classrec.Number
    tabClasses.Fields("Name") = ClipNull(Classrec.Name)
    tabClasses.Fields("MinHits") = Classrec.MinHp
    tabClasses.Fields("MaxHits") = Classrec.MaxHP
    tabClasses.Fields("ExpTable") = Classrec.Exp
    tabClasses.Fields("MageryType") = Classrec.MagicType
    tabClasses.Fields("MageryLVL") = Classrec.MagicLvL
    tabClasses.Fields("WeaponType") = Classrec.Weapon
    tabClasses.Fields("ArmourType") = Classrec.Armour
    tabClasses.Fields("CombatLVL") = Classrec.Combat
    
    For x = 0 To 9
        tabClasses.Fields("Abil-" & x) = Classrec.AbilityA(x)
        tabClasses.Fields("AbilVal-" & x) = Classrec.AbilityB(x)
    Next

    tabClasses.Update
    
    sTitles = ClassTitleRuns(Classrec.TitleText)
    tabTitles.AddNew
    tabTitles.Fields("Class") = Classrec.Number
    tabTitles.Fields("Titles") = IIf(sTitles = "", Chr(0), sTitles)
    tabTitles.Update
    
    nStatus = BTRCALL(BGETNEXT, ClassPosBlock, Classdatabuf, Len(Classdatabuf), ByVal ClassKeyBuffer, KEY_BUF_LEN, 0)

    If Not bUseCPU Then DoEvents
Loop


End Sub

'A class's title textblock as level runs for the Titles table: "1-1:Apprentice,2-4:Warrior Novice,...,70-109:Dragonslayer".
'Line N of the textblock is the title at level N. "Male|Female" is kept as the game writes it; colour codes and
'the spaces around each title are removed. Empty when the class has no title textblock.
Private Function ClassTitleRuns(ByVal nTBNumber As Long) As String
Dim sLines() As String, sTitle As String, sRunTitle As String, sOut As String
Dim nLine As Long, nLast As Long, nRunStart As Long, nBar As Long
On Error GoTo error:

ClassTitleRuns = ""
If nTBNumber <= 0 Then Exit Function

sLines = Split(GetWholeTextblock(nTBNumber), vbLf)
nLast = UBound(sLines)
If nLast < 0 Then Exit Function
'every line ends with a line feed, so the piece after the last one is not a level
If sLines(nLast) = "" Then nLast = nLast - 1

For nLine = 0 To nLast
    sTitle = StripControl(sLines(nLine))
    nBar = InStr(1, sTitle, "|")
    If nBar > 0 Then
        sTitle = Trim$(Left$(sTitle, nBar - 1)) & "|" & Trim$(Mid$(sTitle, nBar + 1))
    Else
        sTitle = Trim$(sTitle)
    End If

    If nLine = 0 Then
        nRunStart = 1
        sRunTitle = sTitle
    ElseIf Not sTitle = sRunTitle Then
        sOut = sOut & IIf(sOut = "", "", ",") & nRunStart & "-" & nLine & ":" & sRunTitle
        nRunStart = nLine + 1
        sRunTitle = sTitle
    End If
Next nLine
If nLast >= 0 Then sOut = sOut & IIf(sOut = "", "", ",") & nRunStart & "-" & (nLast + 1) & ":" & sRunTitle

ClassTitleRuns = sOut

Exit Function
error:
Call HandleError("ClassTitleRuns-#" & nTBNumber)
ClassTitleRuns = ""
End Function
Private Sub ExportRaces()
Dim nStatus As Integer, recnum As Long, x As Integer

recnum = 1
nStatus = BTRCALL(BGETFIRST, RacePosBlock, Racedatabuf, Len(Racedatabuf), ByVal RaceKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    MsgBox "Races: Could not get first record, Error: " & BtrieveErrorCode(nStatus)
    Exit Sub
End If

lblPanel(0).Caption = "w" & strDatCallLetters & "race2.dat"
lblPanel(1).Caption = recnum

Do While nStatus = 0 And bStopExport = False
    
    RowToStruct Racedatabuf.buf, RaceFldMap, Racerec, LenB(Racerec)
        
    recnum = Racerec.Number
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = recnum
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
    
    If bUpdateExistingADB = True Then
        If tabRaces.RecordCount = 0 Then
            tabRaces.AddNew
        Else
            tabRaces.Index = "pkRaces"
            tabRaces.Seek "=", Racerec.Number
            If tabRaces.NoMatch = True Then
                tabRaces.AddNew
            Else
                tabRaces.Edit
            End If
        End If
    Else
        tabRaces.AddNew
    End If
    
    tabRaces.Fields("Number") = Racerec.Number
    tabRaces.Fields("Name") = ClipNull(Racerec.Name)
    tabRaces.Fields("mINT") = Racerec.MinInt
    tabRaces.Fields("mWIL") = Racerec.MinWil
    tabRaces.Fields("mSTR") = Racerec.MinStr
    tabRaces.Fields("mHEA") = Racerec.MinHea
    tabRaces.Fields("mAGL") = Racerec.MinAgl
    tabRaces.Fields("mCHM") = Racerec.MinChm
    tabRaces.Fields("xINT") = Racerec.MaxInt
    tabRaces.Fields("xWIL") = Racerec.MaxWil
    tabRaces.Fields("xSTR") = Racerec.MaxStr
    tabRaces.Fields("xHEA") = Racerec.MaxHea
    tabRaces.Fields("xAGL") = Racerec.MaxAgl
    tabRaces.Fields("xCHM") = Racerec.MaxChm
    tabRaces.Fields("HPPerLVL") = Racerec.HPBonus
    tabRaces.Fields("ExpTable") = Racerec.ExpChart
    tabRaces.Fields("BaseCP") = Racerec.CP
    
    For x = 0 To 9
        tabRaces.Fields("Abil-" & x) = Racerec.AbilityA(x)
        tabRaces.Fields("AbilVal-" & x) = Racerec.AbilityB(x)
    Next

    tabRaces.Update
    
    nStatus = BTRCALL(BGETNEXT, RacePosBlock, Racedatabuf, Len(Racedatabuf), ByVal RaceKeyBuffer, KEY_BUF_LEN, 0)

    If Not bUseCPU Then DoEvents
Loop


End Sub

'The loaded ability list (ability.mdb) as Number/Name rows, so clients can name the Abil-# columns.
'Left as it is when ability.mdb could not be opened.
Private Sub ExportAbilities()
On Error GoTo error:
Dim sName As String

If bAbilityDBOpen = False Then Exit Sub

clearabilities:
If tabAbilities.RecordCount <> 0 Then
    tabAbilities.MoveFirst
    tabAbilities.Delete
    GoTo clearabilities:
End If

lblPanel(0).Caption = "ability.mdb"

rsAbilities.Index = "PrimaryKey"
If rsAbilities.RecordCount > 0 Then rsAbilities.MoveFirst
Do Until rsAbilities.EOF Or bStopExport
    lblPanel(1).Caption = rsAbilities.Fields("Number")
    sName = rsAbilities.Fields("Name") & ""

    tabAbilities.AddNew
    tabAbilities.Fields("Number") = rsAbilities.Fields("Number")
    tabAbilities.Fields("Name") = IIf(sName = "", Chr(0), sName)
    tabAbilities.Update

    rsAbilities.MoveNext
Loop

Exit Sub
error:
Call HandleError("ExportAbilities")
End Sub

Private Sub ExportShops()
Dim nStatus As Integer, recnum As Long, x As Long

recnum = 1
nStatus = BTRCALL(BGETFIRST, ShopPosBlock, Shopdatabuf, Len(Shopdatabuf), ByVal ShopKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    MsgBox "Shops: Could not get first record, Error: " & BtrieveErrorCode(nStatus)
    Exit Sub
End If

lblPanel(0).Caption = "w" & strDatCallLetters & "shop2.dat"
lblPanel(1).Caption = recnum

Do While nStatus = 0 And bStopExport = False
    
    RowToStruct Shopdatabuf.buf, ShopFldMap, Shoprec, LenB(Shoprec)
    
    recnum = Shoprec.Number
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = recnum
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
    
    If bUpdateExistingADB = True Then
        If tabShops.RecordCount = 0 Then
            tabShops.AddNew
        Else
            tabShops.Index = "pkShops"
            tabShops.Seek "=", Shoprec.Number
            If tabShops.NoMatch = True Then
                tabShops.AddNew
            Else
                tabShops.Edit
            End If
        End If
    Else
        tabShops.AddNew
    End If
    
    tabShops.Fields("Number") = Shoprec.Number
    tabShops.Fields("Name") = ClipNull(Shoprec.Name)
    tabShops.Fields("ShopType") = Shoprec.ShopType
    tabShops.Fields("MinLVL") = Shoprec.ShopMinLvL
    tabShops.Fields("MaxLVL") = Shoprec.ShopMaxLvl
    tabShops.Fields("Markup%") = Shoprec.ShopMarkUp
    tabShops.Fields("ClassRest") = Shoprec.ShopClassLimit
    tabShops.Fields("In Game") = IIf(bAllInGame, True, False)
    tabShops.Fields("Assigned To") = Chr(0)
    
    If Shoprec.ShopType = 11 Then 'gang shop
        For x = 0 To 19
            tabShops.Fields("Item-" & x) = 0
            tabShops.Fields("Max-" & x) = 0
            tabShops.Fields("Time-" & x) = 0
            tabShops.Fields("Amount-" & x) = 0
            tabShops.Fields("%-" & x) = 0
        Next
    Else
        For x = 0 To 19
            tabShops.Fields("Item-" & x) = Shoprec.ShopItemNumber(x)
            tabShops.Fields("Max-" & x) = Shoprec.ShopMax(x)
            tabShops.Fields("Time-" & x) = Shoprec.ShopRgnTime(x)
            tabShops.Fields("Amount-" & x) = Shoprec.ShopRgnNumber(x)
            tabShops.Fields("%-" & x) = Shoprec.ShopRgnPercentage(x)
        Next
    End If
    
    tabShops.Update
    
    nStatus = BTRCALL(BGETNEXT, ShopPosBlock, Shopdatabuf, Len(Shopdatabuf), ByVal ShopKeyBuffer, KEY_BUF_LEN, 0)

    If Not bUseCPU Then DoEvents
Loop


End Sub
Private Sub ExportMonsters()
Dim nStatus As Integer, recnum As Long, x As Long ', sTemp As String, y As Integer, z As Integer
Dim tMSR As MonsterSimResults

recnum = 1
nStatus = BTRCALL(BGETFIRST, MonsterPosBlock, Monsterdatabuf, Len(Monsterdatabuf), ByVal MonsterKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    MsgBox "Monsters: Could not get first record, Error: " & BtrieveErrorCode(nStatus)
    Exit Sub
End If

lblPanel(0).Caption = "w" & strDatCallLetters & "knms2.dat"
lblPanel(1).Caption = recnum

Do While nStatus = 0 And bStopExport = False
    
    RowToStruct Monsterdatabuf.buf, MonsterFldMap, Monsterrec, LenB(Monsterrec)
    
    recnum = Monsterrec.Number
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = recnum
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
    
    If bUpdateExistingADB = True Then
        If tabMonsters.RecordCount = 0 Then
            tabMonsters.AddNew
        Else
            tabMonsters.Index = "pkMonsters"
            tabMonsters.Seek "=", Monsterrec.Number
            If tabMonsters.NoMatch = True Then
                tabMonsters.AddNew
            Else
                tabMonsters.Edit
            End If
        End If
    Else
        tabMonsters.AddNew
    End If
    
    tabMonsters.Fields("Number") = Monsterrec.Number
    tabMonsters.Fields("Name") = ClipNull(Monsterrec.Name)
    tabMonsters.Fields("Weapon") = Monsterrec.WeaponNumber
    tabMonsters.Fields("ArmourClass") = Monsterrec.AC
    tabMonsters.Fields("DamageResist") = Monsterrec.DR
    tabMonsters.Fields("Follow%") = Monsterrec.Follow
    tabMonsters.Fields("MagicRes") = Monsterrec.MR
    tabMonsters.Fields("BSDefense") = Monsterrec.BSDefence
    tabMonsters.Fields("EXP") = SLong2ULong(Monsterrec.Experience)
    
    If eDatFileVersion >= v111j Then
        tabMonsters.Fields("ExpMulti") = SLong2ULong(Monsterrec.ExpMulti)
    End If
    
    Call clsMonAtkSim.ResetValues
    
    tabMonsters.Fields("HP") = Monsterrec.Hitpoints
    tabMonsters.Fields("Energy") = Monsterrec.Energy
    
    tMSR = CalculateMonsterAvgDmg(Monsterrec.Number)
    tabMonsters.Fields("AvgDmg") = tMSR.nAvgDmgTotal
    tabMonsters.Fields("AvgDmgPhys") = tMSR.nAvgDmgPhys
    tabMonsters.Fields("AvgDmgSpell") = tMSR.nAvgDmgSpell
'    tabMonsters.Fields("AvgDmgSpellResist") = tMSR.nAvgDmgSpellResist
'    tabMonsters.Fields("AvgDmgSpellResistAM") = tMSR.nAvgDmgSpellResistAM
    tabMonsters.Fields("GreetTXT") = Monsterrec.GreetTxt
    tabMonsters.Fields("HPRegen") = Monsterrec.HPRegen
    tabMonsters.Fields("CharmLvL") = Monsterrec.CharmLvL
    tabMonsters.Fields("Type") = Monsterrec.Type
    tabMonsters.Fields("Undead") = Monsterrec.Undead
    tabMonsters.Fields("Align") = Monsterrec.Alignment
    tabMonsters.Fields("RegenTime") = Monsterrec.RegenTime
    tabMonsters.Fields("GameLimit") = Monsterrec.GameLimit
    tabMonsters.Fields("AvgLairExp") = 0
    tabMonsters.Fields("ScriptValue") = 0
    tabMonsters.Fields("R") = Monsterrec.Runic
    tabMonsters.Fields("P") = Monsterrec.Platinum
    tabMonsters.Fields("G") = Monsterrec.Gold
    tabMonsters.Fields("S") = Monsterrec.Silver
    tabMonsters.Fields("C") = Monsterrec.Copper
    tabMonsters.Fields("DeathSpell") = Monsterrec.DeathSpellNumber
    tabMonsters.Fields("CreateSpell") = Monsterrec.CreateSpellNumber
    tabMonsters.Fields("In Game") = IIf(bAllInGame, True, False)
    tabMonsters.Fields("Summoned By") = Chr(0)
    
    For x = 0 To 4
        tabMonsters.Fields("AttName-" & x) = GetMonsterAttackName(Monsterrec.Number, x, 49)
        tabMonsters.Fields("AttType-" & x) = Monsterrec.AttackType(x)
        tabMonsters.Fields("AttAcc-" & x) = Monsterrec.AttackAccuSpell(x)
        tabMonsters.Fields("Att%-" & x) = Monsterrec.AttackPer(x)
        
        If clsMonAtkSim.nStatAtkAttempted(x) > 0 And clsMonAtkSim.nTotalAttacks > 0 Then
            tabMonsters.Fields("AttTrue%-" & x) = Round(clsMonAtkSim.nStatAtkAttempted(x) / clsMonAtkSim.nTotalAttacks, 3) * 100
        Else
            tabMonsters.Fields("AttTrue%-" & x) = 0
        End If
        
        tabMonsters.Fields("AttMin-" & x) = Monsterrec.AttackMinHCastPer(x)
        tabMonsters.Fields("AttMax-" & x) = Monsterrec.AttackMaxHCastLvl(x)
        tabMonsters.Fields("AttEnergy-" & x) = Monsterrec.AttackEnergy(x)
        tabMonsters.Fields("AttHitSpell-" & x) = Monsterrec.AttackHitSpell(x)
        tabMonsters.Fields("MidSpell-" & x) = Monsterrec.SpellNumber(x)
        tabMonsters.Fields("MidSpell%-" & x) = Monsterrec.SpellCastPer(x)
        tabMonsters.Fields("MidSpellLVL-" & x) = Monsterrec.SpellCastLvl(x)
    Next
    
    For x = 0 To 9
        tabMonsters.Fields("DropItem-" & x) = Monsterrec.ItemNumber(x)
        'tabMonsters.Fields("DropItemUses-" & x) = Monsterrec.ItemUses(x)
        tabMonsters.Fields("DropItem%-" & x) = Monsterrec.ItemDropPer(x)
    Next
    
    For x = 0 To 9
        tabMonsters.Fields("Abil-" & x) = Monsterrec.AbilityA(x)
        tabMonsters.Fields("AbilVal-" & x) = Monsterrec.AbilityB(x)
    Next

    tabMonsters.Update
    
    nStatus = BTRCALL(BGETNEXT, MonsterPosBlock, Monsterdatabuf, Len(Monsterdatabuf), ByVal MonsterKeyBuffer, KEY_BUF_LEN, 0)

    If Not bUseCPU Then DoEvents
Loop


End Sub
Private Sub ExportRooms()
On Error GoTo error:
Dim nStatus As Integer, recnum As Long, sDir As String, sTemp As String
Dim sMonsters As String, nAction As Integer, nNumActions As Long 'sActionNum As String,
Dim nTempMap As Long, nTempRoom As Long, sActions() As String, sNewActions() As String
Dim x As Integer, y As Integer, z As Integer
Dim x2 As Integer, y2 As Integer ', z2 As Integer
Dim sActionsDone As String, sActionKey As String

If chkLegit(0).Value = 0 And chkExcludeRooms.Value = 1 And chkNoRooms.Value = 1 Then Exit Sub

nStatus = BTRCALL(BGETFIRST, RoomPosBlock, Roomdatabuf, Len(Roomdatabuf), ByVal RoomKeyBuffer, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    MsgBox "Rooms: Could not get first record, Error: " & BtrieveErrorCode(nStatus)
    Exit Sub
End If

lblPanel(0).Caption = "w" & strDatCallLetters & "knms2.dat"
lblPanel(1).Caption = "creating group/index list ..."
DoEvents
Call CreateMGIL

recnum = 0
lblPanel(0).Caption = "w" & strDatCallLetters & "mp002.dat"
lblPanel(1).Caption = recnum
DoEvents
nStatus = BTRCALL(BGETFIRST, RoomPosBlock, Roomdatabuf, Len(Roomdatabuf), ByVal RoomKeyBuffer, KEY_BUF_LEN, 0)
Do While nStatus = 0 And bStopExport = False
    RoomRowToStruct Roomdatabuf.buf
    
    recnum = recnum + 1
    If nProgressCount >= nProgressInterval Then
        lblPanel(1).Caption = recnum
        Call IncreaseProgressBar(nProgressCount)
        nProgressCount = 1
    Else
        nProgressCount = nProgressCount + 1
    End If
    
'    'only going to export the names that have shops assigned
'    If Not Roomrec.Type = 1 Or Roomrec.ShopNum = 0 Then GoTo skiproom:
    
    If UCase(Left(Roomrec.Name, 11)) = "BUFFER ROOM" Then GoTo skiproom:
    
    If chkHideExcludedRooms.Value = 1 Then
        If IsExcludedRoom(Roomrec.MapNumber, Roomrec.RoomNumber, True) Then GoTo skiproom:
    Else
        If IsExcludedRoom(Roomrec.MapNumber, Roomrec.RoomNumber, False) Then GoTo skiproom:
    End If
    
    If bUpdateExistingADB = True Then
        If tabRooms.RecordCount = 0 Then
            tabRooms.AddNew
        Else
            tabRooms.Index = "idxRooms"
            tabRooms.Seek "=", Roomrec.MapNumber, Roomrec.RoomNumber
            If tabRooms.NoMatch = True Then
                tabRooms.AddNew
            Else
                tabRooms.Edit
            End If
        End If
    Else
        tabRooms.AddNew
    End If
    
    tabRooms.Fields("Map Number") = Roomrec.MapNumber
    tabRooms.Fields("Room Number") = Roomrec.RoomNumber
    tabRooms.Fields("Name") = ClipNull(Roomrec.Name)
    
    If IsExcludedRoom(Roomrec.MapNumber, Roomrec.RoomNumber, False) Then

        tabRooms.Fields("Shop") = 0
        tabRooms.Fields("Light") = 0
        tabRooms.Fields("Spell") = 0
        tabRooms.Fields("NPC") = 0
        tabRooms.Fields("CMD") = 0
        tabRooms.Fields("Placed") = Chr(0)
        tabRooms.Fields("Delay") = 0
        
        For y = 0 To 9
                Select Case y
                    Case 0: sDir = "N"
                    Case 1: sDir = "S"
                    Case 2: sDir = "E"
                    Case 3: sDir = "W"
                    Case 4: sDir = "NE"
                    Case 5: sDir = "NW"
                    Case 6: sDir = "SE"
                    Case 7: sDir = "SW"
                    Case 8: sDir = "U"
                    Case 9: sDir = "D"
                End Select

                tabRooms.Fields(sDir) = Chr(0)
        Next y
        tabRooms.Fields("Lair") = Chr(0)

        GoTo excluded:
    End If
    
    If Roomrec.Type = 1 And Roomrec.ShopNum > 0 Then
        tabRooms.Fields("Shop") = Roomrec.ShopNum
    Else
        tabRooms.Fields("Shop") = 0
    End If
    
    tabRooms.Fields("Light") = Roomrec.Light
    tabRooms.Fields("Spell") = Roomrec.Spell
    tabRooms.Fields("NPC") = Roomrec.PermNPC
    tabRooms.Fields("CMD") = Roomrec.CmdText
    If Roomrec.Delay = 0 Then
        tabRooms.Fields("Delay") = 5
    Else
        tabRooms.Fields("Delay") = Roomrec.Delay
    End If
    
    sTemp = ""
    For x = 0 To 9
        If Roomrec.PlacedItems(x) > 0 Then sTemp = sTemp & Roomrec.PlacedItems(x) & ","
    Next x
    tabRooms.Fields("Placed") = sTemp & Chr(0)
    sTemp = ""
    
    ReDim sActions(0 To 9, 0 To 9, 1 To 2)
    'exit number, action number, 1=room - 2=string
    
    ReDim sNewActions(0 To 9)
    'action string for exit
    
    For x = 0 To 9
        Select Case x
            Case 0: sDir = "N"
            Case 1: sDir = "S"
            Case 2: sDir = "E"
            Case 3: sDir = "W"
            Case 4: sDir = "NE"
            Case 5: sDir = "NW"
            Case 6: sDir = "SE"
            Case 7: sDir = "SW"
            Case 8: sDir = "U"
            Case 9: sDir = "D"
        End Select
            
        If Not Roomrec.RoomExit(x) = 0 Then
            Select Case Roomrec.RoomType(x)
                Case 0: 'Normal
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x)
                    
                Case 1: 'Spell
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x)
                
                Case 2: 'Key
                    sTemp = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Key: " & Roomrec.Para1(x)
                    If Not Roomrec.Para3(x) = 0 Then
                        sTemp = sTemp & " [or " & IIf(Roomrec.Para3(x) < 0, Abs(Roomrec.Para3(x) - 1), "any") _
                            & " picklocks])"
                    Else
                        sTemp = sTemp & ")"
                    End If
                    tabRooms.Fields(sDir) = sTemp
                    
                Case 3: 'Item
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Item: " & Roomrec.Para1(x) & ")"
                    
                Case 4: 'Toll
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Toll: " & Roomrec.Para1(x) & ")"
            
                Case 5: 'Action
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x)
                
                Case 6: 'Hidden
                    Select Case Roomrec.Para1(x)
                        Case 0:
                            tabRooms.Fields(sDir) = 0 'error, no exit
                            GoTo nextexit:
                        Case 1, 3: 'passable
                            sTemp = " (Hidden/Passable)"
                        Case 2, 4: 'searchable
                            sTemp = " (Hidden/Searchable)"
                        Case Else:
                            If Not Roomrec.Para2(x) = 0 Then 'does it require more than 1 action?
                                If Roomrec.Para2(x) < 0 Then
                                    sTemp = " (Hidden/Needs " & Abs(Roomrec.Para2(x)) & " Actions, any order)"
                                Else
                                    sTemp = " (Hidden/Needs " & Roomrec.Para2(x) & " Actions, specific order)"
                                End If
                            Else
                                sTemp = " (Hidden/Unknown)"
                            End If
                            
                    End Select
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & sTemp
                    
                Case 7, 11: 'Door
                    If Roomrec.Para4(x) <= 0 Then 'para 4 is key req
                        sTemp = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Door"
                        
                        If Not Roomrec.Para2(x) = 0 Then
                            sTemp = sTemp & " [" & IIf(Roomrec.Para2(x) < 0, Abs(Roomrec.Para2(x) - 1), "any") _
                                & " picklocks/strength])"
                        Else
                            sTemp = sTemp & ")"
                        End If
                    Else
                        sTemp = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Key: " & Roomrec.Para4(x)
                        
                        If Not Roomrec.Para2(x) = 0 Then
                            sTemp = sTemp & " [or " & IIf(Roomrec.Para2(x) < 0, Abs(Roomrec.Para2(x) - 1), "any") _
                                & " picklocks/strength])"
                        Else
                            sTemp = sTemp & ")"
                        End If
                    End If
                    
                    tabRooms.Fields(sDir) = sTemp
                    
                Case 8: 'Map Change
                    tabRooms.Fields(sDir) = Roomrec.Para1(x) & "/" & Roomrec.RoomExit(x)
                    
                Case 9: 'Trap
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Trap, " & Roomrec.Para1(x) & " damage)"
                    
                Case 10: 'Text
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Text: " & GetMessages(Roomrec.Para1(x), -1) & ")"
                    
                Case 12: 'Remote Action
                    
                    If Roomrec.RoomNumber = Roomrec.RoomExit(x) Then
                        sTemp = "[on the " & GetFriendlyRoomExit(Roomrec.Para2(x) Mod 10, False) _
                            & " exit of this room]: "
                    Else
                        sTemp = "[on the " & GetFriendlyRoomExit(Roomrec.Para2(x) Mod 10, False) _
                            & " exit of room " & Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & "]: "
                    End If
                    
                    sTemp = sTemp & GetMessages(Roomrec.Para1(x), -1)
                    
                    If Not Roomrec.Para4(x) = 0 Then sTemp = sTemp & " (Item: " & Roomrec.Para4(x) & ")"
                    
                    
                    If Roomrec.Para2(x) > 9 And Roomrec.Para2(x) < 100 Then
                        If Not Roomrec.RoomExit(x) = Roomrec.RoomNumber Then
                            nTempMap = Roomrec.MapNumber
                            nTempRoom = Roomrec.RoomNumber
                            
                            nNumActions = GetTotalActions(Roomrec.MapNumber, Roomrec.RoomExit(x), Roomrec.Para2(x) Mod 10)

                            RoomKeyStruct.MapNum = nTempMap
                            RoomKeyStruct.RoomNum = nTempRoom
                            nStatus = BTRCALL(BGETEQUAL, RoomPosBlock, Roomdatabuf, Len(Roomdatabuf), ByVal RoomKeyStruct, KEY_BUF_LEN, 0)
                            If Not nStatus = 0 Then
                                MsgBox "Error regetting room " & nTempMap & "/" & nTempRoom, vbCritical
                                bStopExport = True
                                Exit Sub
                            Else
                                Call RoomRowToStruct(Roomdatabuf.buf)
                            End If
                        Else
                            If Roomrec.RoomType(Roomrec.Para2(x) Mod 10) = 6 Then 'hidden/action
                                nNumActions = Abs(Roomrec.Para2(Roomrec.Para2(x) Mod 10))
                            Else
                                nNumActions = -1
                            End If
                        End If
                        
                        If nNumActions > 0 And nNumActions < 10 Then
                            nAction = Fix(Roomrec.Para2(x) / 10)
                            
                            nAction = nNumActions - nAction + 1
                            
                            'an action number above the exit's #actions comes out < 1: list it as a plain action
                            If nAction < 1 Then nNumActions = -1
                        End If

                        If nNumActions > 0 And nNumActions < 10 Then
                            sTemp = "Action#" & nAction & " " & sTemp
                            
                            sActions(x, nAction, 1) = Roomrec.RoomExit(x)
                            sActions(x, nAction, 2) = sTemp
                            sNewActions(x) = "open"
                        Else
                            sTemp = "Action " & sTemp
                            tabRooms.Fields(sDir) = sTemp
                        End If
                    Else
                        sTemp = "Action " & sTemp
                        tabRooms.Fields(sDir) = sTemp
                    End If
                    
                Case 13: 'Class
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Class: " & Roomrec.Para1(x) & " OK, " & Roomrec.Para2(x) & " NO)"
                    
                Case 14: 'Race
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Race: " & Roomrec.Para1(x) & " OK, " & Roomrec.Para2(x) & " NO)"
                    
                Case 15: 'Level
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Level: " & Roomrec.Para1(x) & " to " & Roomrec.Para2(x) & ")"
                    
                Case 16: 'Timed
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Timed: " & Roomrec.Para2(x) & "*5 minutes)"
                    
                Case 17: 'Ticket
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Ticket/Item: " & Roomrec.Para1(x) & ")"
                    
                Case 18: 'User Count
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Max Users: " & Roomrec.Para1(x) & ")"
                    
                Case 19: 'Block Guard
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) '& " (Block Guard)"
                    
                Case 20: 'Alignment
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) _
                        & " (Alignment: " & GetAlignmentValue(Roomrec.Para1(x)) & " to " _
                        & GetAlignmentValue(Roomrec.Para2(x)) & ")"
                    
                Case 21: 'Delay
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) '& " (Delay?)"
                    
                Case 22: 'Cast
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Cast: " & "pre-" & Roomrec.Para1(x) & ", post-" & Roomrec.Para2(x) & ")"
                    
                Case 23: 'Ability
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Ability: " & Roomrec.Para1(x) & " w/value " & Roomrec.Para2(x) & " to " & Roomrec.Para3(x) & ")"
                    
                Case 24: 'Spell Trap
                    tabRooms.Fields(sDir) = Roomrec.MapNumber & "/" & Roomrec.RoomExit(x) & " (Spell Trap: " & Roomrec.Para1(x) & ")"
                    
            End Select
        Else
            tabRooms.Fields(sDir) = 0
        End If
nextexit:
    Next x
    
    'write the numbered actions into the "open" exits, each target exit's actions once and in action order.
    'grouped by target room and target exit (para2 mod 10): a room can work more than one exit of the same room
    sActionsDone = "|"
    For x = 0 To 9
        For y = 1 To 9
            If Val(sActions(x, y, 1)) > 0 Then
                sActionKey = sActions(x, y, 1) & "/" & (Roomrec.Para2(x) Mod 10)
                If InStr(1, sActionsDone, "|" & sActionKey & "|") = 0 Then
                    sActionsDone = sActionsDone & sActionKey & "|"
                    For z = 1 To 9 'action number
                        For x2 = 0 To 9
                            If sActions(x2, z, 1) = sActions(x, y, 1) _
                                And (Roomrec.Para2(x2) Mod 10) = (Roomrec.Para2(x) Mod 10) Then
                                For y2 = 0 To 9
                                    If sNewActions(y2) = "open" Then
                                        sNewActions(y2) = sActions(x2, z, 2)
                                        Exit For
                                    End If
                                Next y2
                            End If
                        Next x2
                    Next z
                End If
            End If
        Next y
    Next x
    
    For x = 0 To 9
        If Not sNewActions(x) = "" Then
            Select Case x
                Case 0: sDir = "N"
                Case 1: sDir = "S"
                Case 2: sDir = "E"
                Case 3: sDir = "W"
                Case 4: sDir = "NE"
                Case 5: sDir = "NW"
                Case 6: sDir = "SE"
                Case 7: sDir = "SW"
                Case 8: sDir = "U"
                Case 9: sDir = "D"
            End Select
            tabRooms.Fields(sDir) = sNewActions(x)
        End If
    Next x
    
    
    sMonsters = ""
    If Roomrec.MaxRegen > 0 And Roomrec.Type = 3 And Roomrec.MinIndex <= Roomrec.MaxIndex And Roomrec.MaxIndex > 0 Then   '3=lair
        
        If UBound(MGIL(), 2) < Roomrec.MinIndex Then ReDim Preserve MGIL(UBound(MGIL(), 1), Roomrec.MinIndex)
        If UBound(MGIL(), 2) < Roomrec.MaxIndex Then ReDim Preserve MGIL(UBound(MGIL(), 1), Roomrec.MaxIndex)
        
        For x = Roomrec.MinIndex To Roomrec.MaxIndex
            For y = 0 To 14
                If Not MGIL(Roomrec.MonsterType, x).nNumber(y) = 0 Then
                    sMonsters = sMonsters & MGIL(Roomrec.MonsterType, x).nNumber(y) & ","
                End If
            Next y
        Next x
        
    End If
    
    If sMonsters = "" Then
        sMonsters = Chr(0)
    Else
        sMonsters = "(Max " & Roomrec.MaxRegen & "): " & sMonsters & "[" & Roomrec.MonsterType & "-" & Roomrec.MinIndex & "-" & Roomrec.MaxIndex & "-" & Roomrec.MaxRegen & "]"
    End If
    tabRooms.Fields("Lair") = sMonsters

excluded:

    tabRooms.Update

skiproom:
    nStatus = BTRCALL(BGETNEXT, RoomPosBlock, Roomdatabuf, Len(Roomdatabuf), ByVal RoomKeyBuffer, KEY_BUF_LEN, 0)
    
    If Not bUseCPU Then DoEvents
Loop

FinishedAccess:
Erase sActions
Erase sNewActions
Exit Sub
error:
On Error Resume Next
lblPanel(1).Caption = Roomrec.MapNumber & "/" & Roomrec.RoomNumber
DoEvents
Call HandleError("ExportRooms")
bStopExport = True
Erase sActions
Erase sNewActions
End Sub

'tables and columns added since the previous release (an export without them cannot be updated)
Private Function HasCurrentSchema() As Boolean
On Error GoTo notfound:
Dim tdf As DAO.TableDef, fld As DAO.field

HasCurrentSchema = False

Set tdf = DB.TableDefs("Titles")
Set tdf = DB.TableDefs("Abilities")
Set tdf = DB.TableDefs("Messages")
Set fld = tdf.Fields("Spell")
Set tdf = DB.TableDefs("Items")
Set fld = tdf.Fields("HitVerbs")
Set fld = tdf.Fields("UseCode")

Set fld = Nothing
Set tdf = Nothing
HasCurrentSchema = True
Exit Function

notfound:
If Not Err.Number = 3265 Then Call HandleError("HasCurrentSchema")
Set fld = Nothing
Set tdf = Nothing
HasCurrentSchema = False
End Function

'Spell numbers (as strings) marked Learnable in the export's Spells table, for the Messages pass.
'Empty when nothing is marked (an "Export Only" run that re-exported spells without cross-referencing).
Private Function LearnableSpells() As Scripting.Dictionary
Dim dict As Scripting.Dictionary
On Error GoTo error:

Set dict = New Scripting.Dictionary
dict.CompareMode = vbBinaryCompare

If tabSpells.RecordCount > 0 Then
    tabSpells.MoveFirst
    Do While Not tabSpells.EOF
        If Val(tabSpells.Fields("Learnable") & "") = 1 Then
            If Not dict.Exists(CStr(tabSpells.Fields("Number"))) Then dict.add CStr(tabSpells.Fields("Number")), True
        End If
        tabSpells.MoveNext
    Loop
End If

Set LearnableSpells = dict
Set dict = Nothing
Exit Function

error:
Call HandleError("LearnableSpells")
Set LearnableSpells = New Scripting.Dictionary
Set dict = Nothing
End Function

'Spell numbers (as strings) whose "Casted By" in the export's Spells table names a textblock, for the Messages
'pass (a textblock "cast" makes the player the caster). Empty without cross-reference data.
'"Casted By" is cut at 250 characters, so a spell many monsters also cast can lose its textblock entry; the
'textblock casts seen by this run's cross-referencing (dictTBCastSpells) are added as well.
Private Function TextblockCastSpells() As Scripting.Dictionary
Dim dict As Scripting.Dictionary, sBy As String, vKey As Variant
On Error GoTo error:

Set dict = New Scripting.Dictionary
dict.CompareMode = vbBinaryCompare

If Not dictTBCastSpells Is Nothing Then
    For Each vKey In dictTBCastSpells.Keys
        If Not dict.Exists(CStr(vKey)) Then dict.add CStr(vKey), True
    Next vKey
End If

If tabSpells.RecordCount > 0 Then
    tabSpells.MoveFirst
    Do While Not tabSpells.EOF
        sBy = tabSpells.Fields("Casted By") & ""
        If InStr(1, sBy, "Textblock #", vbTextCompare) > 0 Then
            If Not dict.Exists(CStr(tabSpells.Fields("Number"))) Then dict.add CStr(tabSpells.Fields("Number")), True
        End If
        tabSpells.MoveNext
    Loop
End If

Set TextblockCastSpells = dict
Set dict = Nothing
Exit Function

error:
Call HandleError("TextblockCastSpells")
Set TextblockCastSpells = New Scripting.Dictionary
Set dict = Nothing
End Function

Private Function CheckVersion() As Boolean
On Error GoTo error:
Dim nYesNo As Integer, sVer As String, sCurrentVer As String, sNMRVer As String

CheckVersion = False

If tabInfo.RecordCount = 0 Then
    nYesNo = MsgBox("Unable to verify export file version information, continue anyway?", vbYesNo + vbQuestion)
    If nYesNo = vbYes Then CheckVersion = True
    Exit Function
End If

tabInfo.MoveLast
sVer = tabInfo.Fields("Dat File Version")
sNMRVer = tabInfo.Fields("NMR Version")
sCurrentVer = FriendlyDatVersion(eDatFileVersion)

If Not sVer = sCurrentVer Or Not sNMRVer = sAppVersion Then
    nYesNo = MsgBox("Warning, current NMR Version/Dat File Version does not match the export file's versions." & vbCrLf _
        & "Current: " & sAppVersion & "/" & sCurrentVer & ", Export file: " & sNMRVer & "/" & sVer & vbCrLf & vbCrLf _
        & "Often the export database is updated and changed between releases as new fields are found." & vbCrLf _
        & "Errors may occur, Continue anyway?", vbYesNo + vbQuestion)
    If nYesNo = vbNo Then Exit Function
End If

CheckVersion = True

Exit Function
error:
Call HandleError("CheckVersion")
nYesNo = MsgBox("Unable to verify export file version information, continue anyway?", vbYesNo + vbQuestion)
If nYesNo = vbYes Then CheckVersion = True
End Function

Private Function CreateDatabase() As Integer
On Error GoTo error:
Dim sTemp As String, nYesNo As Integer, catDB As ADOX.Catalog
Dim fso As FileSystemObject ', x As Integer, nTemp As Integer, nTemp2 As Integer

CreateDatabase = 0

CommonDialog1.Filter = "MDB Files (*.mdb)|*.mdb"
CommonDialog1.DialogTitle = "Save As ..."

sTemp = ReadINI("Settings", "FileName", sConfigFile)
If Len(sTemp) < 5 Then sTemp = "data-" & RemoveCharacter(txtCustom.Text, " ") & ".mdb"

CommonDialog1.FileName = sTemp
CommonDialog1.InitDir = sExportPath

On Error GoTo canceled:
CommonDialog1.ShowSave
If CommonDialog1.FileName = "" Then GoTo canceled:

On Error GoTo error:

sDataSource = CommonDialog1.FileName
If LCase(Right(sDataSource, 4)) <> ".mdb" Then sDataSource = sDataSource & ".mdb"

Set fso = CreateObject("Scripting.FileSystemObject")

If fso.FileExists(sDataSource) = True Then
    nYesNo = MsgBox(Chr(34) & sDataSource & Chr(34) & " already exists." & vbCrLf & vbCrLf _
        & "Attempt to add to and/or update it?" & vbCrLf & vbCrLf _
        & "Click Yes to update, No to delete and create new, or Cancel to cancel.", vbYesNoCancel + vbQuestion, "File already exits...")

    If nYesNo = vbNo Then
        fso.DeleteFile sDataSource, True
    ElseIf nYesNo = vbYes Then
        CreateDatabase = 2
        Set fso = Nothing
        Exit Function
    Else
        CreateDatabase = 3
        Set fso = Nothing
        Exit Function
    End If
End If

bUpdateExistingADB = False
lblPanel(1).Caption = "Creating Database..."
DoEvents

Set catDB = New ADOX.Catalog
catDB.Create "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & sDataSource
Set catDB = Nothing

CreateDatabase = 1

Set fso = Nothing
Set catDB = Nothing

Exit Function
canceled:
CreateDatabase = 3
Set fso = Nothing
Set catDB = Nothing
Exit Function
error:
Call HandleError("CreateDatabase")
Set fso = Nothing
Set catDB = Nothing

End Function

Private Function CreateTables() As Boolean

On Error GoTo error:
Dim catNewDB As ADOX.Catalog
Dim tabNewMonsters As ADOX.Table, tabNewSpells As ADOX.Table, tabNewShops As ADOX.Table
Dim tabNewClasses As ADOX.Table, tabNewRaces As ADOX.Table, tabNewItems As ADOX.Table
Dim tabNewInfo As ADOX.Table, tabNewRooms As ADOX.Table, tabNewTBInfo As ADOX.Table
Dim tabNewLairs As ADOX.Table, tabNewMessages As ADOX.Table, tabNewTitles As ADOX.Table
Dim tabNewAbilities As ADOX.Table

Dim pkClasses As New ADOX.Key
Dim pkRaces As New ADOX.Key
Dim pkItems As New ADOX.Key
Dim pkMonsters As New ADOX.Key
Dim pkShops As New ADOX.Key
Dim pkSpells As New ADOX.Key
Dim idxRooms As New ADOX.Index
Dim pkTBInfo As New ADOX.Key
Dim pkLairs As New ADOX.Key
Dim pkMessages As New ADOX.Key
Dim pkTitles As New ADOX.Key
Dim pkAbilities As New ADOX.Key
Dim x As Integer

CreateTables = False

Set catNewDB = New ADOX.Catalog
Set tabNewClasses = New ADOX.Table
Set tabNewRaces = New ADOX.Table
Set tabNewItems = New ADOX.Table
Set tabNewMonsters = New ADOX.Table
Set tabNewShops = New ADOX.Table
Set tabNewSpells = New ADOX.Table
Set tabNewRooms = New ADOX.Table
Set tabNewTBInfo = New ADOX.Table
Set tabNewInfo = New ADOX.Table
Set tabNewLairs = New ADOX.Table
Set tabNewMessages = New ADOX.Table
Set tabNewTitles = New ADOX.Table
Set tabNewAbilities = New ADOX.Table

'open the database
catNewDB.ActiveConnection = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & sDataSource
'create new table object

DoEvents
With tabNewRooms
    .Name = "Rooms"
    .Columns.Append "Map Number", adInteger
    .Columns.Append "Room Number", adInteger
    .Columns.Append "Name", adVarWChar, 55
    .Columns.Append "Light", adInteger
    .Columns.Append "Shop", adInteger
    .Columns.Append "NPC", adInteger
    .Columns.Append "CMD", adInteger
    .Columns.Append "Spell", adInteger
    .Columns.Append "Lair", adVarWChar
    .Columns.Append "Delay", adInteger
    .Columns.Append "Placed", adVarWChar
    .Columns.Append "N", adVarWChar
    .Columns.Append "S", adVarWChar
    .Columns.Append "E", adVarWChar
    .Columns.Append "W", adVarWChar
    .Columns.Append "NE", adVarWChar
    .Columns.Append "NW", adVarWChar
    .Columns.Append "SE", adVarWChar
    .Columns.Append "SW", adVarWChar
    .Columns.Append "U", adVarWChar
    .Columns.Append "D", adVarWChar
    
'    For x = 0 To 9
'        .Columns.Append CStr("Exit " & x), adInteger
'        .Columns.Append CStr("Type " & x), adInteger
'        .Columns.Append CStr("Para1 " & x), adInteger
'        .Columns.Append CStr("Para2 " & x), adInteger
'        .Columns.Append CStr("Para3 " & x), adInteger
'        .Columns.Append CStr("Para4 " & x), adInteger
'    Next

End With
catNewDB.Tables.Append tabNewRooms

DoEvents
With tabNewLairs
    .Name = "Lairs"
    .Columns.Append "GroupIndex", adVarWChar
    .Columns.Append "MobList", adVarWChar
    .Columns.Append "Mobs", adInteger
    .Columns.Append "TotalLairs", adInteger
    .Columns.Append "AvgDelay", adInteger
    .Columns.Append "AvgWalk", adDouble
    .Columns.Append "AvgExp", adDouble
    .Columns.Append "AvgDmg", adDouble
    .Columns.Append "AvgDmgPhys", adDouble
    .Columns.Append "AvgDmgSpell", adDouble
'    .Columns.Append "AvgDmgSpellResist", adInteger
'    .Columns.Append "AvgDmgSpellResistAM", adInteger
    .Columns.Append "AvgHP", adDouble
    .Columns.Append "AvgAC", adInteger
    .Columns.Append "AvgDR", adInteger
    .Columns.Append "AvgMR", adInteger
    .Columns.Append "AvgDodge", adInteger
    '.Columns.Append "ScriptValue", adDouble
End With
catNewDB.Tables.Append tabNewLairs

DoEvents
With tabNewClasses
    .Name = "Classes"
    .Columns.Append "Number", adInteger
    .Columns.Append "Name", adVarWChar, 29
    .Columns.Append "MinHits", adInteger
    .Columns.Append "MaxHits", adInteger
    .Columns.Append "ExpTable", adInteger
    .Columns.Append "MageryType", adInteger
    .Columns.Append "MageryLVL", adInteger
    .Columns.Append "WeaponType", adInteger
    .Columns.Append "ArmourType", adInteger
    .Columns.Append "CombatLVL", adInteger
    
    For x = 0 To 9
        .Columns.Append CStr("Abil-" & x), adInteger
        .Columns.Append CStr("AbilVal-" & x), adInteger
    Next
    
End With
catNewDB.Tables.Append tabNewClasses

DoEvents
With tabNewRaces
    .Name = "Races"
    .Columns.Append "Number", adInteger
    .Columns.Append "Name", adVarWChar, 29
    .Columns.Append "mINT", adInteger
    .Columns.Append "mWIL", adInteger
    .Columns.Append "mSTR", adInteger
    .Columns.Append "mHEA", adInteger
    .Columns.Append "mAGL", adInteger
    .Columns.Append "mCHM", adInteger
    .Columns.Append "xINT", adInteger
    .Columns.Append "xWIL", adInteger
    .Columns.Append "xSTR", adInteger
    .Columns.Append "xHEA", adInteger
    .Columns.Append "xAGL", adInteger
    .Columns.Append "xCHM", adInteger
    .Columns.Append "HPPerLVL", adInteger
    .Columns.Append "ExpTable", adInteger
    .Columns.Append "BaseCP", adInteger
    
    For x = 0 To 9
        .Columns.Append CStr("Abil-" & x), adInteger
        .Columns.Append CStr("AbilVal-" & x), adInteger
    Next
    
End With
catNewDB.Tables.Append tabNewRaces

DoEvents
With tabNewSpells
    .Name = "Spells"
    .Columns.Append "Number", adInteger
    .Columns.Append "Name", adVarWChar, 29
    .Columns.Append "Short", adVarWChar, 5
    .Columns.Append "ReqLevel", adInteger
    .Columns.Append "EnergyCost", adInteger
    .Columns.Append "ManaCost", adInteger
    .Columns.Append "MinBase", adInteger
    .Columns.Append "MaxBase", adInteger
    .Columns.Append "Diff", adInteger
    .Columns.Append "TypeOfResists", adInteger
    .Columns.Append "Targets", adInteger
    .Columns.Append "Dur", adInteger
    .Columns.Append "AttType", adInteger
    .Columns.Append "Magery", adInteger
    .Columns.Append "MageryLVL", adInteger
    .Columns.Append "Cap", adInteger
    .Columns.Append "MaxIncLVLs", adInteger
    .Columns.Append "MaxInc", adInteger
    .Columns.Append "MinIncLVLs", adInteger
    .Columns.Append "MinInc", adInteger
    .Columns.Append "DurIncLVLs", adInteger
    .Columns.Append "DurInc", adInteger
    
    For x = 0 To 9
        .Columns.Append CStr("Abil-" & x), adInteger
        .Columns.Append CStr("AbilVal-" & x), adInteger
    Next
    
    .Columns.Append "Learnable", adInteger
    .Columns.Append "Learned From", adVarWChar
    .Columns.Append "Casted By", adVarWChar
    .Columns.Append "Classes", adVarWChar
    
End With
catNewDB.Tables.Append tabNewSpells

DoEvents
With tabNewMonsters
    .Name = "Monsters"
    .Columns.Append "Number", adInteger
    .Columns.Append "Name", adVarWChar, 29
    .Columns.Append "Weapon", adInteger
    .Columns.Append "ArmourClass", adInteger
    .Columns.Append "DamageResist", adInteger
    .Columns.Append "Follow%", adInteger
    .Columns.Append "MagicRes", adInteger
    .Columns.Append "BSDefense", adInteger
    .Columns.Append "EXP", adDouble
    If eDatFileVersion >= v111j Then .Columns.Append "ExpMulti", adDouble
    .Columns.Append "HP", adInteger
    .Columns.Append "Energy", adInteger
    .Columns.Append "AvgDmg", adDouble
    .Columns.Append "AvgDmgPhys", adDouble
    .Columns.Append "AvgDmgSpell", adDouble
'    .Columns.Append "AvgDmgSpellResist", adDouble
'    .Columns.Append "AvgDmgSpellResistAM", adDouble
    .Columns.Append "GreetTXT", adInteger
    .Columns.Append "HPRegen", adInteger
    .Columns.Append "CharmLVL", adInteger
    .Columns.Append "Type", adInteger
    .Columns.Append "Undead", adInteger
    .Columns.Append "Align", adInteger
    .Columns.Append "RegenTime", adInteger
    .Columns.Append "GameLimit", adInteger
    .Columns.Append "AvgLairExp", adDouble
    .Columns.Append "ScriptValue", adDouble
    .Columns.Append "R", adInteger
    .Columns.Append "P", adInteger
    .Columns.Append "G", adInteger
    .Columns.Append "S", adInteger
    .Columns.Append "C", adInteger
    .Columns.Append "DeathSpell", adInteger
    .Columns.Append "CreateSpell", adInteger

    For x = 0 To 4
        .Columns.Append CStr("AttName-" & x), adVarWChar, 50
        .Columns.Append CStr("AttType-" & x), adInteger
        .Columns.Append CStr("AttAcc-" & x), adInteger
        .Columns.Append CStr("Att%-" & x), adInteger
        .Columns.Append CStr("AttTrue%-" & x), adDouble
        .Columns.Append CStr("AttMin-" & x), adInteger
        .Columns.Append CStr("AttMax-" & x), adInteger
        .Columns.Append CStr("AttEnergy-" & x), adInteger
        .Columns.Append CStr("AttHitSpell-" & x), adInteger
    Next
    
    For x = 0 To 4
        .Columns.Append CStr("MidSpell-" & x), adInteger
        .Columns.Append CStr("MidSpell%-" & x), adInteger
        .Columns.Append CStr("MidSpellLVL-" & x), adInteger
    Next
    
    For x = 0 To 9
        .Columns.Append CStr("DropItem-" & x), adInteger
        '.Columns.Append CStr("DropItemUses-" & x), adInteger
        .Columns.Append CStr("DropItem%-" & x), adInteger
    Next
    
    For x = 0 To 9
        .Columns.Append CStr("Abil-" & x), adInteger
        .Columns.Append CStr("AbilVal-" & x), adInteger
    Next

    .Columns.Append "In Game", adInteger
    .Columns.Append "Summoned By", adLongVarWChar
    
End With
catNewDB.Tables.Append tabNewMonsters

DoEvents
With tabNewItems
    .Name = "Items"
    .Columns.Append "Number", adInteger
    .Columns.Append "Name", adVarWChar, 29
    .Columns.Append "Limit", adInteger
    .Columns.Append "Encum", adInteger
    .Columns.Append "ItemType", adInteger
    .Columns.Append "UseCount", adInteger
    .Columns.Append "Price", adInteger
    .Columns.Append "Currency", adInteger
    .Columns.Append "Min", adInteger
    .Columns.Append "Max", adInteger
    .Columns.Append "ArmourClass", adInteger
    .Columns.Append "DamageResist", adInteger
    .Columns.Append "WeaponType", adInteger
    .Columns.Append "ArmourType", adInteger
    .Columns.Append "Worn", adInteger
    .Columns.Append "Accy", adInteger
    .Columns.Append "Gettable", adInteger
    .Columns.Append "StrReq", adInteger
    .Columns.Append "Speed", adInteger
    .Columns.Append "Not Droppable", adInteger
    .Columns.Append "Destroy On Death", adInteger
    .Columns.Append "Retain After Uses", adInteger
    
    For x = 0 To 9
        .Columns.Append ("ClassRest-" & x), adInteger
    Next
    
    For x = 0 To 9
        .Columns.Append ("RaceRest-" & x), adInteger
    Next
    
    For x = 0 To 9
        .Columns.Append ("NegateSpell-" & x), adInteger
    Next

    For x = 0 To 19
        .Columns.Append ("Abil-" & x), adInteger
        .Columns.Append ("AbilVal-" & x), adInteger
    Next
    
    .Columns.Append "In Game", adInteger
    .Columns.Append "Obtained From", adLongVarWChar, 2000 ', adVarWChar
    .Columns.Append "References", adLongVarWChar, 2000
    .Columns.Append "HitVerbs", adVarWChar, 74
    .Columns.Append "HitVerbsOther", adVarWChar, 74
    .Columns.Append "MissVerbs", adVarWChar, 74
    .Columns.Append "UseCode", adVarWChar, 5
    
End With
catNewDB.Tables.Append tabNewItems

DoEvents
With tabNewShops
    .Name = "Shops"
    .Columns.Append "Number", adInteger
    .Columns.Append "Name", adVarWChar, 39
    .Columns.Append "ShopType", adInteger
    .Columns.Append "MinLVL", adInteger
    .Columns.Append "MaxLVL", adInteger
    .Columns.Append "Markup%", adInteger
    .Columns.Append "ClassRest", adInteger
    
    For x = 0 To 19
        .Columns.Append CStr("Item-" & x), adInteger
        .Columns.Append CStr("Max-" & x), adInteger
        .Columns.Append CStr("Time-" & x), adInteger
        .Columns.Append CStr("Amount-" & x), adInteger
        .Columns.Append CStr("%-" & x), adInteger
    Next
    
    .Columns.Append "In Game", adInteger
    .Columns.Append "Assigned To", adVarWChar

End With
catNewDB.Tables.Append tabNewShops

DoEvents
With tabNewInfo
    .Name = "Info"
    .Columns.Append "NMR Version", adVarWChar
    .Columns.Append "Dat File Version", adVarWChar
    .Columns.Append "Date", adVarWChar
    .Columns.Append "Time", adVarWChar
    .Columns.Append "Custom", adVarWChar
    .Columns.Append "Legit", adInteger
    .Columns.Append "DisableKai", adInteger
    .Columns.Append "UpdateURL", adVarWChar
End With
catNewDB.Tables.Append tabNewInfo

DoEvents
With tabNewTBInfo
    .Name = "TBInfo"
    .Columns.Append "Number", adInteger
    .Columns.Append "LinkTo", adInteger
    .Columns.Append "Action", adLongVarWChar, 2000
    .Columns.Append "Called From", adVarWChar
    '.Columns.Append "Random", adInteger
End With
'tabNewTBInfo("Action").Attributes = adColNullable
catNewDB.Tables.Append tabNewTBInfo

DoEvents
With tabNewMessages
    .Name = "Messages"
    .Columns.Append "ID", adInteger
    .Columns.Append "Name", adVarWChar, 100
    .Columns.Append "Kind", adVarWChar, 12
    .Columns.Append "Msg", adVarWChar, 100
    .Columns.Append "EndMsg", adVarWChar, 100
    .Columns.Append "Effects", adVarWChar, 255
    .Columns.Append "Spell", adInteger
End With
catNewDB.Tables.Append tabNewMessages

DoEvents
With tabNewTitles
    .Name = "Titles"
    .Columns.Append "Class", adInteger
    .Columns.Append "Titles", adLongVarWChar, 2000
End With
catNewDB.Tables.Append tabNewTitles

DoEvents
With tabNewAbilities
    .Name = "Abilities"
    .Columns.Append "Number", adInteger
    .Columns.Append "Name", adVarWChar, 50
End With
catNewDB.Tables.Append tabNewAbilities

'-------
'index's
'-------

DoEvents
With pkSpells
    .Name = "pkSpells"
    .Type = adKeyPrimary
    .RelatedTable = "Spells"
    .Columns.Append "Number"
    .Columns("Number").RelatedColumn = "Number"
    .UpdateRule = adRINone
End With

DoEvents
With pkShops
    .Name = "pkShops"
    .Type = adKeyPrimary
    .RelatedTable = "Shops"
    .Columns.Append "Number"
    .Columns("Number").RelatedColumn = "Number"
    .UpdateRule = adRINone
End With

DoEvents
With pkMonsters
    .Name = "pkMonsters"
    .Type = adKeyPrimary
    .RelatedTable = "Monsters"
    .Columns.Append "Number"
    .Columns("Number").RelatedColumn = "Number"
    .UpdateRule = adRINone
End With

DoEvents
With pkItems
    .Name = "pkItems"
    .Type = adKeyPrimary
    .RelatedTable = "Items"
    .Columns.Append "Number"
    .Columns("Number").RelatedColumn = "Number"
    .UpdateRule = adRINone
End With

DoEvents
With pkRaces
    .Name = "pkRaces"
    .Type = adKeyPrimary
    .RelatedTable = "Races"
    .Columns.Append "Number"
    .Columns("Number").RelatedColumn = "Number"
    .UpdateRule = adRINone
End With

DoEvents
With pkClasses
    .Name = "pkClasses"
    .Type = adKeyPrimary
    .RelatedTable = "Classes"
    .Columns.Append "Number"
    .Columns("Number").RelatedColumn = "Number"
    .UpdateRule = adRINone
End With

DoEvents
With pkTBInfo
    .Name = "pkTBInfo"
    .Type = adKeyPrimary
    .RelatedTable = "TBInfo"
    .Columns.Append "Number"
    .Columns("Number").RelatedColumn = "Number"
    .UpdateRule = adRINone
End With

DoEvents
With pkLairs
    .Name = "pkLairs"
    .Type = adKeyPrimary
    .RelatedTable = "Lairs"
    .Columns.Append "GroupIndex"
    .Columns("GroupIndex").RelatedColumn = "GroupIndex"
    .UpdateRule = adRINone
End With

DoEvents
With pkMessages
    .Name = "pkMessages"
    .Type = adKeyPrimary
    .RelatedTable = "Messages"
    .Columns.Append "ID"
    .Columns("ID").RelatedColumn = "ID"
    .UpdateRule = adRINone
End With

DoEvents
With pkTitles
    .Name = "pkTitles"
    .Type = adKeyPrimary
    .RelatedTable = "Titles"
    .Columns.Append "Class"
    .Columns("Class").RelatedColumn = "Class"
    .UpdateRule = adRINone
End With

DoEvents
With pkAbilities
    .Name = "pkAbilities"
    .Type = adKeyPrimary
    .RelatedTable = "Abilities"
    .Columns.Append "Number"
    .Columns("Number").RelatedColumn = "Number"
    .UpdateRule = adRINone
End With

DoEvents
With idxRooms
    .Name = "idxRooms"
    .Columns.Append "Map Number"
    .Columns.Append "Room Number"
    .Unique = False
End With

tabNewRaces.Keys.Append pkRaces
tabNewClasses.Keys.Append pkClasses
tabNewItems.Keys.Append pkItems
tabNewMonsters.Keys.Append pkMonsters
tabNewSpells.Keys.Append pkSpells
tabNewShops.Keys.Append pkShops
tabNewTBInfo.Keys.Append pkTBInfo
tabNewMessages.Keys.Append pkMessages
tabNewTitles.Keys.Append pkTitles
tabNewAbilities.Keys.Append pkAbilities
tabNewRooms.Indexes.Append idxRooms
tabNewLairs.Keys.Append pkLairs

DoEvents

'------
'close
'------

Set pkRaces = Nothing
Set pkClasses = Nothing
Set pkShops = Nothing
Set pkMonsters = Nothing
Set pkSpells = Nothing
Set pkItems = Nothing
Set idxRooms = Nothing
Set pkTBInfo = Nothing
Set pkLairs = Nothing
Set pkMessages = Nothing
Set pkTitles = Nothing
Set pkAbilities = Nothing

Set tabNewTBInfo = Nothing
Set tabNewInfo = Nothing
Set tabNewClasses = Nothing
Set tabNewRaces = Nothing
Set tabNewSpells = Nothing
Set tabNewShops = Nothing
Set tabNewItems = Nothing
Set tabNewMonsters = Nothing
Set tabNewRooms = Nothing
Set tabNewLairs = Nothing
Set tabNewMessages = Nothing
Set tabNewTitles = Nothing
Set tabNewAbilities = Nothing

Set catNewDB = Nothing

CreateTables = True
DoEvents

Exit Function
error:
Call HandleError("CreateTables")
Set pkRaces = Nothing
Set pkClasses = Nothing
Set pkShops = Nothing
Set pkMonsters = Nothing
Set pkSpells = Nothing
Set pkItems = Nothing
Set idxRooms = Nothing
Set pkTBInfo = Nothing
Set pkLairs = Nothing
Set pkMessages = Nothing
Set pkTitles = Nothing
Set pkAbilities = Nothing

Set tabNewTBInfo = Nothing
Set tabNewClasses = Nothing
Set tabNewRaces = Nothing
Set tabNewSpells = Nothing
Set tabNewShops = Nothing
Set tabNewItems = Nothing
Set tabNewMonsters = Nothing
Set tabNewInfo = Nothing
Set tabNewRooms = Nothing
Set tabNewLairs = Nothing
Set tabNewMessages = Nothing
Set tabNewTitles = Nothing
Set tabNewAbilities = Nothing

Set catNewDB = Nothing
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error Resume Next
Dim nTemp As Integer

If cmdGo.Enabled = False Then
    Cancel = 1
    Call cmdCancel_Click
    Exit Sub
End If

If bCheckSave Then
    nTemp = MsgBox("Save current config file first?", vbYesNoCancel + vbQuestion, "Save MME Config?")
    If nTemp = vbYes Then
        nTemp = SaveConfig(sConfigFile)
        If nTemp = -1 Then
            Cancel = 1
            Exit Sub
        End If
    ElseIf nTemp = vbCancel Then
        Cancel = 1
        Exit Sub
    End If
End If

Call WriteINI("Options", "MME-ConfigFile", sConfigFile)

If Not Me.WindowState = vbMinimized Then
    Call WriteINI("Windows", "MME-Left", Me.Left)
    Call WriteINI("Windows", "MME-Top", Me.Top)
End If

Set tabMonsters = Nothing
Set tabShops = Nothing
Set tabItems = Nothing
Set tabSpells = Nothing
Set tabRaces = Nothing
Set tabClasses = Nothing
Set tabInfo = Nothing
Set tabRooms = Nothing
Set tabTBInfo = Nothing
Set tabLairs = Nothing
Set tabMessages = Nothing
Set tabTitles = Nothing
Set tabAbilities = Nothing

Set DB = Nothing

Timer1.Enabled = False

End Sub

Private Function CalcTotalRecords() As Long
On Error GoTo error:
Dim nStatus As Integer

CalcTotalRecords = 0

nStatus = BTRCALL(BSTAT, ItemPosBlock, DBStatDatabuf, Len(Itemdatabuf), 0, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    CalcTotalRecords = CalcTotalRecords + 2500
Else
    DBStatRowToStruct DBStatDatabuf.buf
    CalcTotalRecords = CalcTotalRecords + (DBStat.nRecords * (nPasses + 2)) 'containers
End If

nStatus = BTRCALL(BSTAT, SpellPosBlock, DBStatDatabuf, Len(Spelldatabuf), 0, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    CalcTotalRecords = CalcTotalRecords + 15000
Else
    DBStatRowToStruct DBStatDatabuf.buf
    CalcTotalRecords = CalcTotalRecords + (DBStat.nRecords * (nPasses + 1))
End If

nStatus = BTRCALL(BSTAT, ShopPosBlock, DBStatDatabuf, Len(Shopdatabuf), 0, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    CalcTotalRecords = CalcTotalRecords + 3000
Else
    DBStatRowToStruct DBStatDatabuf.buf
    CalcTotalRecords = CalcTotalRecords + (DBStat.nRecords * 2)
End If

nStatus = BTRCALL(BSTAT, MonsterPosBlock, DBStatDatabuf, Len(Monsterdatabuf), 0, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    CalcTotalRecords = CalcTotalRecords + 15000
Else
    DBStatRowToStruct DBStatDatabuf.buf
    CalcTotalRecords = CalcTotalRecords + (DBStat.nRecords * (nPasses + 2)) 'greets
End If

nStatus = BTRCALL(BSTAT, RacePosBlock, DBStatDatabuf, Len(Racedatabuf), 0, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    CalcTotalRecords = CalcTotalRecords + 30
Else
    DBStatRowToStruct DBStatDatabuf.buf
    CalcTotalRecords = CalcTotalRecords + DBStat.nRecords
End If

nStatus = BTRCALL(BSTAT, ClassPosBlock, DBStatDatabuf, Len(Classdatabuf), 0, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    CalcTotalRecords = CalcTotalRecords + 30
Else
    DBStatRowToStruct DBStatDatabuf.buf
    CalcTotalRecords = CalcTotalRecords + DBStat.nRecords
End If

nStatus = BTRCALL(BSTAT, RoomPosBlock, DBStatDatabuf, Len(Roomdatabuf), 0, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    CalcTotalRecords = CalcTotalRecords + 50000
Else
    DBStatRowToStruct DBStatDatabuf.buf
    CalcTotalRecords = CalcTotalRecords + (DBStat.nRecords * _
        IIf(chkLegit(0).Value = 0 And chkNoRooms.Value = 1 And chkExcludeRooms.Value = 1, 1, 2))
End If

nStatus = BTRCALL(BSTAT, TextblockPosBlock, DBStatDatabuf, Len(TextblockDataBuf), 0, KEY_BUF_LEN, 0)
If Not nStatus = 0 Then
    CalcTotalRecords = CalcTotalRecords + 20000
Else
    DBStatRowToStruct DBStatDatabuf.buf
    CalcTotalRecords = CalcTotalRecords + (DBStat.nRecords * (nPasses + 1)) 'chests, tb commands
End If

If CalcTotalRecords <= 0 Then CalcTotalRecords = 100000
'If CalcTotalRecords > 32767 Then CalcTotalRecords = 32767

Exit Function

error:
Call HandleError("CalcTotalRecords")
End Function

Private Sub OpenTables()
On Error GoTo error:

Set tabItems = DB.OpenRecordset("Items")
Set tabClasses = DB.OpenRecordset("Classes")
Set tabRaces = DB.OpenRecordset("Races")
Set tabSpells = DB.OpenRecordset("Spells")
Set tabMonsters = DB.OpenRecordset("Monsters")
Set tabShops = DB.OpenRecordset("Shops")
Set tabInfo = DB.OpenRecordset("Info")
Set tabRooms = DB.OpenRecordset("Rooms")
Set tabTBInfo = DB.OpenRecordset("TBInfo")
Set tabLairs = DB.OpenRecordset("Lairs")
If HasCurrentSchema Then
    Set tabMessages = DB.OpenRecordset("Messages")
    Set tabTitles = DB.OpenRecordset("Titles")
    Set tabAbilities = DB.OpenRecordset("Abilities")
End If

Exit Sub
error:
Call HandleError("OpenTables")
Resume Next
End Sub
Private Sub CloseDB(Optional DontCompact As Boolean)
On Error Resume Next
Dim temp As String
Dim fso As FileSystemObject

tabItems.Close
tabSpells.Close
tabRaces.Close
tabClasses.Close
tabInfo.Close
tabMonsters.Close
tabShops.Close
tabRooms.Close
tabTBInfo.Close
tabLairs.Close
tabMessages.Close
tabTitles.Close
tabAbilities.Close

DB.Close

If DontCompact Then GoTo NoCompact:

lblPanel(0).Caption = ""
lblPanel(1).Caption = "Compacting Database ..."
DoEvents
On Error GoTo NoCompact:
Set fso = CreateObject("Scripting.FileSystemObject")

temp = sDataSource & "_temp.mdb"
Call CompactDatabase(sDataSource, temp)

If fso.FileExists(temp) Then
    fso.DeleteFile sDataSource
    fso.CopyFile temp, sDataSource
    fso.DeleteFile temp, True
End If

NoCompact:
On Error Resume Next
lblPanel(1).Caption = ""

finish:
Set fso = Nothing
DoEvents
End Sub

Private Sub IncreaseProgressBar(Optional ByVal nAmount As Integer = 1)
On Error Resume Next

If nProgressScale > 0 Then
    nAmount = nAmount / nProgressScale
    If nAmount < 1 Then nAmount = 1
    If nScaleCount + nAmount >= nProgressScale Then
        If ProgressBar.Value + nScaleCount + nAmount < ProgressBar.Max Then
            ProgressBar.Value = ProgressBar.Value + nScaleCount + nAmount
        Else
            ProgressBar.Value = ProgressBar.Max
        End If
        nScaleCount = 0
    Else
        nScaleCount = nScaleCount + nAmount
    End If
Else
    If ProgressBar.Value + nAmount < ProgressBar.Max Then
        ProgressBar.Value = ProgressBar.Value + nAmount
    Else
        ProgressBar.Value = ProgressBar.Max
    End If
End If

End Sub


Private Sub Timer1_Timer()
DoEvents
End Sub

Private Sub txtCustom_GotFocus()
Call SelectAll(txtCustom)

End Sub

Private Sub txtDBVersion_GotFocus()
Call SelectAll(txtDBVersion)

End Sub

Private Sub txtMap_GotFocus()
Call SelectAll(txtMap)

End Sub

Private Sub txtMap_KeyPress(KeyAscii As Integer)
KeyAscii = NumberKeysOnly(KeyAscii)
End Sub

Private Sub txtUpdateURL_Change()
bCheckSave = True
End Sub

Private Sub txtUpdateURL_GotFocus()
Call SelectAll(txtUpdateURL)

End Sub

'Private Function GetNONLairInfoIndex(sGroupIndex As String) As Long
'On Error GoTo error:
'If Len(sGroupIndex) < 1 Then Exit Function
'
'If dictNONLairInfo.Exists(sGroupIndex) Then
'    GetNONLairInfoIndex = Val(dictNONLairInfo.Item(sGroupIndex))
'Else
'    GetNONLairInfoIndex = UBound(colNONLairs()) + 1
'    ReDim Preserve colNONLairs(GetNONLairInfoIndex)
'    dictNONLairInfo.add sGroupIndex, GetNONLairInfoIndex
'    colNONLairs(GetNONLairInfoIndex).sGroupIndex = sGroupIndex
'End If
'
'out:
'On Error Resume Next
'Exit Function
'error:
'Call HandleError("GetNONLairInfoIndex")
'Resume out:
'End Function
'
'Private Function GetNONLairInfo(sGroupIndex As String) As NONLairInfoType
'On Error GoTo error:
'Dim x As Long
'
'If Len(sGroupIndex) < 5 Then Exit Function
'x = GetNONLairInfoIndex(sGroupIndex)
'
'GetNONLairInfo.sGroupIndex = colNONLairs(x).sGroupIndex
'GetNONLairInfo.sNonLairRooms = colNONLairs(x).sNonLairRooms
'
'out:
'On Error Resume Next
'Exit Function
'error:
'Call HandleError("GetNONLairInfo")
'Resume out:
'End Function
'
'Private Sub SetNONLairInfo(tUpdatedNONLairInfo As NONLairInfoType)
'On Error GoTo error:
'
'Dim x As Long, sArr() As String, i As Integer
'If Len(tUpdatedNONLairInfo.sGroupIndex) < 5 Then Exit Sub
'x = GetNONLairInfoIndex(tUpdatedNONLairInfo.sGroupIndex)
'
'colNONLairs(x).sGroupIndex = tUpdatedNONLairInfo.sGroupIndex
'colNONLairs(x).sNonLairRooms = tUpdatedNONLairInfo.sNonLairRooms
'
'out:
'On Error Resume Next
'Exit Sub
'error:
'Call HandleError("SetNONLairInfo")
'Resume out:
'End Sub
