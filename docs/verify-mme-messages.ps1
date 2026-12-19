# Verifies an MME export that contains the Messages table (Revision 2 schema, with the Spell column), the Titles and
# Abilities tables and the Items weapon-verb and UseCode columns (NMR 1.8.4).
# Must run under 32-bit PowerShell (Jet 4.0 is 32-bit only):
#   C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -NoProfile -ExecutionPolicy Bypass -File docs\verify-mme-messages.ps1 -New "C:\path\new-export.mdb" [-Old "C:\path\previous-version-export.mdb"]
# Jet SQL through ADO uses % and _ as LIKE wildcards; reserved names ([Name], [Msg]) are bracketed.
param(
  [Parameter(Mandatory=$true)][string]$New,
  [string]$Old = ""
)
$ErrorActionPreference = "Continue"
$fail = 0
function Pass($m){ Write-Output ("PASS  " + $m) }
function Fail($m){ $script:fail++; Write-Output ("FAIL  " + $m) }

function OpenDb($path){ $cn = New-Object -ComObject ADODB.Connection; $cn.Open("Provider=Microsoft.Jet.OLEDB.4.0;Data Source=$path"); return $cn }
function Schema($cn){
  $out = @{}
  $tabs = $cn.OpenSchema(20)
  while (-not $tabs.EOF) {
    if ($tabs.Fields.Item("TABLE_TYPE").Value -eq "TABLE") {
      $t = $tabs.Fields.Item("TABLE_NAME").Value
      $rs = New-Object -ComObject ADODB.Recordset
      $rs.Open("SELECT TOP 1 * FROM [$t]", $cn)
      $cols = New-Object System.Collections.Specialized.OrderedDictionary
      for ($i=0;$i -lt $rs.Fields.Count;$i++){ $cols[$rs.Fields.Item($i).Name] = $rs.Fields.Item($i).Type }
      $rs.Close()
      $out[$t] = $cols
    }
    $tabs.MoveNext()
  }
  return $out
}
function Indexes($cn){
  $out = @{}
  $ix = $cn.OpenSchema(12)
  while (-not $ix.EOF) { $k = $ix.Fields.Item("TABLE_NAME").Value + "." + $ix.Fields.Item("INDEX_NAME").Value; $out[$k] = $ix.Fields.Item("COLUMN_NAME").Value; $ix.MoveNext() }
  return $out
}
function Q($cn,$sql){ $rs = New-Object -ComObject ADODB.Recordset; try { $rs.Open($sql,$cn) } catch { Write-Output ("ERROR running: " + $sql + " :: " + $_.Exception.Message); return @() }; $list=@(); while(-not $rs.EOF){ $h=@{}; for($i=0;$i -lt $rs.Fields.Count;$i++){ $v=$rs.Fields.Item($i).Value; if($v -is [string]){ $v=$v.TrimEnd([char]0).Trim() }; $h[$rs.Fields.Item($i).Name]=$v }; $list += ,$h; $rs.MoveNext() }; $rs.Close(); return $list }
function Count($cn,$sql){ $r = @(Q $cn $sql); if ($r.Count -eq 0) { return -1 }; return ($r[0].Values | Select-Object -First 1) }
# the spells an Items row casts, decoded from its Abil-n columns as NMR does: a CastsSp (43) is cast on use unless a
# %Spell (114) comes before it (then on hit, at that chance). Use = spell numbers, Hit = "<spell>:<chance>", slot order
function ItemSpells($it){
  $use = @(); $hit = @(); $pending = $false; $chance = 0
  for ($i=0; $i -lt 20; $i++) {
    $a = [int]$it["Abil-$i"]; $b = [int]$it["AbilVal-$i"]
    if ($a -eq 114) { $pending = $true; $chance = $b }
    elseif ($a -eq 43) {
      if ($pending) { $pending = $false; if ($b -gt 0) { $e = "$($b):$chance"; if ($hit -notcontains $e) { $hit += $e } } }
      elseif ($b -gt 0) { if ($use -notcontains "$b") { $use += "$b" } }
    }
  }
  return @{ Use = $use; Hit = $hit }
}

$cnNew = OpenDb $New
$sNew = Schema $cnNew
$iNew = Indexes $cnNew

# ---- 1. schema diff against a previous-version export (optional)
if ($Old -ne "" -and (Test-Path $Old)) {
  $cnOld = OpenDb $Old
  $sOld = Schema $cnOld
  $iOld = Indexes $cnOld
  foreach ($t in $sOld.Keys) {
    if ($t -eq "Messages" -or $t -eq "Titles" -or $t -eq "Abilities") { continue }
    if (-not $sNew.ContainsKey($t)) { Fail "table missing in new export: $t"; continue }
    $oldCols = @($sOld[$t].Keys); $newCols = @($sNew[$t].Keys)
    # UseSpells / HitSpells (1.8.4 test builds before 2026-12-10, still there in an export updated since) are dropped
    if ($t -eq "Items") { $drop = @("UseSpells","HitSpells"); $oldCols = @($oldCols | Where-Object { $drop -notcontains $_ }); $newCols = @($newCols | Where-Object { $drop -notcontains $_ }) }
    for ($i=0; $i -lt $oldCols.Count; $i++) {
      if ($i -ge $newCols.Count -or $newCols[$i] -ne $oldCols[$i]) { Fail "$t column order/name differs at position $i (old '$($oldCols[$i])' new '$($newCols[$i])')"; break }
      if ($sOld[$t][$oldCols[$i]] -ne $sNew[$t][$oldCols[$i]]) { Fail "$t.$($oldCols[$i]) type changed $($sOld[$t][$oldCols[$i]]) -> $($sNew[$t][$oldCols[$i]])" }
    }
    $extra = $newCols | Where-Object { $oldCols -notcontains $_ }
    if ($t -eq "Items") {
      # against a 1.8.3 export all four are new; against an earlier 1.8.4 export UseCode or none
      $okExtra = @("HitVerbs,HitVerbsOther,MissVerbs,UseCode", "UseCode", "")
      if ($okExtra -contains ($extra -join ",")) { Pass "Items columns: only the verb / use columns are new" } else { Fail "Items extra columns: '$($extra -join ',')'" }
    } elseif ($extra.Count -gt 0) { Fail "$t has unexpected extra columns: $($extra -join ',')" }
  }
  foreach ($k in $iOld.Keys) { if (-not $iNew.ContainsKey($k) -and $k -notlike "Messages.*" -and $k -notlike "Titles.*" -and $k -notlike "Abilities.*") { Fail "index missing: $k" } }
  # hashtable key order is arbitrary, so test each new table against the allowed set
  $newTabs = @($sNew.Keys | Where-Object { -not $sOld.ContainsKey($_) })
  $unexpected = @($newTabs | Where-Object { @("Messages","Titles","Abilities") -notcontains $_ })
  if ($unexpected.Count -eq 0) { Pass "no unexpected new tables (new: $($newTabs -join ','))" } else { Fail "unexpected new tables: $($unexpected -join ',')" }
  $cnOld.Close()
} else { Write-Output "SKIP  no previous export given for the schema diff" }

# ---- 2. Messages table shape
if (-not $sNew.ContainsKey("Messages")) { Fail "Messages table missing"; $cnNew.Close(); exit 1 }
$want = "ID,Name,Kind,Msg,EndMsg,Effects,Spell"
$have = (@($sNew["Messages"].Keys) -join ",")
if ($have -eq $want) { Pass "Messages columns = $want" } else { Fail "Messages columns = $have" }
if ($iNew.ContainsKey("Messages.pkMessages")) { Pass "pkMessages exists" } else { Fail "pkMessages missing" }
$n = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages"
Write-Output "INFO  Messages rows: $n"
foreach ($k in "Cast","Self","Other") { $c = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE Kind='$k'"; Write-Output ("INFO  Kind {0,-6} {1}" -f $k, $c) }
Write-Output ("INFO  Self rows with EndMsg (tracked effects): " + (Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE Kind='Self' AND Len([EndMsg])>1"))
Write-Output ("INFO  Fail rows: " + (Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE Effects LIKE '%Fail%'"))
Write-Output ("INFO  Monster hit rows: " + (Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE Effects LIKE '%Monster%'"))
Write-Output ("INFO  Death rows: " + (Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE Effects LIKE '%Death%'"))
Write-Output ("INFO  Trap rows: " + (Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE Effects LIKE '%Trap%'"))
Write-Output ("INFO  Trap rows only a failed disarm prints (Disarm): " + (Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE Effects LIKE '%Disarm%'"))

# ---- 3. negative checks
$bad = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg] LIKE '%[%]s%' OR [Msg] LIKE '%[%]d%' OR [EndMsg] LIKE '%[%]s%' OR [EndMsg] LIKE '%[%]d%'"
if ($bad -eq 0) { Pass "no raw %s/%d left" } else { Fail "$bad rows still contain raw %s/%d" }
$bad = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE Kind NOT IN ('Cast','Self','Other')"
if ($bad -eq 0) { Pass "all Kind values known" } else { Fail "$bad rows with unknown Kind" }
$bad = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg] LIKE '%{caster}%' OR [Msg] LIKE '%{monster}%' OR [Msg] LIKE '%{spell}%'"
if ($bad -eq 0) { Pass "no retired tokens ({caster}/{monster}/{spell})" } else { Fail "$bad rows use retired tokens" }
$bad = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE Effects LIKE '%Timed%'"
if ($bad -eq 0) { Pass "no Timed effect" } else { Fail "$bad rows carry Timed" }
$bad = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE Effects LIKE '%Chase%' OR Effects LIKE '%CheckRoom%'"
if ($bad -eq 0) { Pass "no Chase / CheckRoom rows (the fixed chase and entrance rows were dropped)" } else { Fail "$bad Chase / CheckRoom rows" }
$bad = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE Kind='Cast' AND (Len([Name])<=1)"
if ($bad -eq 0) { Pass "every Cast row is named" } else { Fail "$bad Cast rows have no Name" }
$bad = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg] LIKE '%' + Chr(27) + '%' OR [EndMsg] LIKE '%' + Chr(27) + '%'"
if ($bad -eq 0) { Pass "no ANSI escape codes" } else { Fail "$bad rows contain ANSI escape codes" }
$q = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg] LIKE '%{?}%' OR [EndMsg] LIKE '%{?}%'"
Write-Output "INFO  rows with unresolved {?} placeholder: $q (should match the warning log)"
$hasSpell = @($sNew["Messages"].Keys) -contains "Spell"
$allRows = Q $cnNew ("SELECT Kind,[Name],[Msg],[EndMsg],Effects" + $(if ($hasSpell) { ",Spell" } else { "" }) + " FROM Messages")
$seen = @{}; $dup = 0; $sameText = 0; $seenText = @{}; $youForms = New-Object System.Collections.Hashtable; $twins = 0; $noName = 0
foreach ($r in $allRows) {
  # two spells that share a name keep their own rows, so the spell number is part of a row's identity
  $k = $r.Kind + "|" + $r.Spell + "|" + $r.Name + "|" + $r.Msg + "|" + $r.EndMsg
  if ($seen.ContainsKey($k)) { $dup++ } else { $seen[$k] = 1 }
  if ($r.Kind -ne "Cast") { $t = $r.Kind + "|" + $r.Msg + "|" + $r.EndMsg; if ($seenText.ContainsKey($t)) { $sameText++ } else { $seenText[$t] = 1 } }
  if ($r.Kind -ne "Self" -and $r.EndMsg -eq "" -and $r.Msg.Contains("{target}")) { $youForms[$r.Msg.Replace("{target}'s","your").Replace("{target}","you")] = 1 }
  if ($r.Name -eq "") { $noName++ }
}
foreach ($r in $allRows) { if ($r.Kind -eq "Self" -and $r.EndMsg -eq "" -and $youForms.ContainsKey($r.Msg)) { $twins++ } }
if ($dup -eq 0) { Pass "no duplicate rows" } else { Fail "$dup duplicate rows" }
Write-Output "INFO  Self/Other rows whose text another row (another spell, or an item shield) also has: $sameText"
if ($twins -eq 0) { Pass "no Self row is the you-form of a Cast/Other row" } else { Fail "$twins Self rows duplicate a {target} row with you/your" }
if ($noName -eq 0) { Pass "every row has a Name (the cleaned Msg text when no source name applies)" } else { Fail "$noName rows have an empty Name" }
$lists = @($allRows | Where-Object { $_.Name.Contains("|") }).Count
if ($lists -eq 0) { Pass "every Name is a single spell, item, monster or text (no lists)" } else { Fail "$lists rows carry a |-separated Name list" }
# every learnable spell aimed at the caster or a friend keeps its name on the row its own wear-off line belongs to
$friendly = Q $cnNew "SELECT Number,[Name] FROM Spells WHERE Learnable=1 AND Targets IN (0,1,2,6,13)"
$lost = 0; $checked = 0
foreach ($s in $friendly) {
  $sn = $s.Name; if ($sn -eq "") { continue }
  $own = @($allRows | Where-Object { $_.Kind -eq "Self" -and $_.EndMsg -like ("*effects of " + $sn + " wear*") })
  if ($own.Count -eq 0) { continue }
  $checked++
  $hit = $false; foreach ($r in $own) { if ($r.Name -eq $sn) { $hit = $true } }
  if (-not $hit) { $lost++; if ($lost -le 8) { Write-Output ("      spell lost its name: {0} -> row '{1}'" -f $sn, $own[0].Name) } }
}
if ($lost -eq 0) { Pass "learnable friendly spells keep their name on their own wear-off row ($checked checked)" } else { Fail "$lost of $checked learnable friendly spells are missing from their wear-off row's Name" }
$dirty = 0
foreach ($r in $allRows) { if ($r.Name.StartsWith("The {source} ") -or $r.Name.StartsWith("{source} ") -or $r.Name.StartsWith("The {source}'s ") -or $r.Name.StartsWith("{source}'s ") -or $r.Name.EndsWith("{dmg} damage!") -or $r.Name.EndsWith("{dmg} hit points!") -or $r.Name.Contains("{target} ") -or $r.Name.Contains("{target}'s ")) { $dirty++ } }
if ($dirty -eq 0) { Pass "text-derived names are cleaned of {source}/{target}/{dmg} boilerplate" } else { Fail "$dirty names still carry {source}/{target}/{dmg} boilerplate" }
# standard-form lines that should have been excluded
$rows = Q $cnNew "SELECT Kind, [Msg] AS MsgText, Effects FROM Messages"
if ($rows.Count -eq 0 -or -not ($rows[0] -is [hashtable])) { Fail "could not read the Messages rows for the standard-form checks: $($rows | Select-Object -First 1)"; $rows = @() }
$rx = @(
  '^You cast .+ (on|at|upon) .*\{dmg\} (damage|healing|hit points)!?$',
  '^\{source\} casts .+ (on|at|upon) you.*\{dmg\} damage!?$',
  '^You are .* for \{dmg\} damage!?$',
  '^You take {dmg} damage',
  'you for {dmg} damage',
  '^{target} .*{dmg}.* damage',
  '^{attacker} .*{dmg}.* damage'
)
# P5 and P6 filter only monster hit lines (a spell trap's "... rips {target} for {dmg} damage!" is exported)
$rxMon = @(
  '^(The |An? )?\{source\} [a-z-]+ you for \{dmg\} damage!$',
  '{target} for {dmg} damage'
)
$leak = 0
# Cast rows are exempt: a player or item spell keeps its cast line, standard form or not (own-name lines: below).
# So is a Self row with a status word: a spell with a status ability and no status line of its own keeps its
# incoming line, standard or not.
$statusWords = @("Poisoned","Confused","Stunned","Blinded","Darkness","Held","Fear","Mute","Sleep")
foreach ($r in $rows) { if ($r.Kind -eq "Cast") { continue }; if ($r.Kind -eq "Self" -and @(([string]$r.Effects).Split(",") | Where-Object { $statusWords -contains $_ }).Count -gt 0) { continue }; $pats = $rx; if (@(([string]$r.Effects).Split(",")) -contains "Monster") { $pats = $rx + $rxMon }; foreach ($p in $pats) { if ($r.MsgText -cmatch $p) { $leak++; if ($leak -le 8) { Write-Output ("      standard-form row exported: [{0}] {1}" -f $r.Kind, $r.MsgText) }; break } } }
if ($leak -eq 0) { Pass "no standard-form lines exported" } else { Fail "$leak standard-form lines exported" }
$plain = 0
foreach ($r in $rows) { if ($r.Kind -ne "Cast" -and $r.MsgText -cmatch '^You (cast|invoke|sing) ' -and -not $r.MsgText.Contains("{dmg}")) { $plain++; if ($plain -le 5) { Write-Output ("      standard cast line exported: [{0}] {1}" -f $r.Kind, $r.MsgText) } } }
if ($plain -eq 0) { Pass "no standard 'You cast/invoke/sing ...' line without an amount exported" } else { Fail "$plain standard cast lines without an amount exported" }
# a player or item spell's "You cast/invoke/sing ..." line without an amount that names the spell itself has no row
$ownName = @{}; foreach ($sp in @(Q $cnNew "SELECT [Number], [Name] FROM Spells")) { $ownName[[string]$sp.Number] = [string]$sp.Name }
$own = 0
foreach ($r in $allRows) {
  if ($r.Kind -ne "Cast" -or $r.Msg.Contains("{dmg}") -or $r.Msg -cnotmatch '^You (cast|invoke|sing) ') { continue }
  $sn = $ownName[[string]$r.Spell]; if (-not $sn) { continue }
  if ($r.Msg -imatch ('(?<![A-Za-z0-9])' + [regex]::Escape($sn) + '(?![A-Za-z0-9])')) { $own++; if ($own -le 5) { Write-Output ("      own-name cast line exported: " + $r.Msg) } }
}
if ($own -eq 0) { Pass "no 'You cast <own name> ...' line without an amount exported" } else { Fail "$own own-name cast lines without an amount exported" }

# ---- 3b. merges, signs, placeholders and cuts (2026-12-09, after MegaMMUD's findings)
$bad = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE Effects LIKE '%Disarm%' AND NOT (Kind='Self' AND Effects LIKE '%Trap%')"
if ($bad -eq 0) { Pass "Disarm only on Self trap rows" } else { Fail "$bad rows carry Disarm without being a Self trap row" }
$cut = 0; $numName = 0; $noText = 0
foreach ($r in $allRows) {
  foreach ($v in @($r.Msg, $r.EndMsg, $r.Name)) { if ($v -cmatch '\{[a-z?]*$') { $cut++; if ($cut -le 5) { Write-Output ("      token cut in two: " + $v) } } }
  # an amount where a name belongs: the line starts with it, or "The" does
  if ($r.Msg -cmatch '^(The )?\{dmg\} (?!damage|hit|point|healing|mana)[a-z]') { $numName++; if ($numName -le 5) { Write-Output ("      {dmg} where a name belongs: " + $r.Msg) } }
  if ($r.Kind -eq "Cast" -and $r.Name -ne "") {
    $t = ($r.Msg.Replace($r.Name, "") -creplace '\{[a-z?]+\}', '')
    if ($t -cnotmatch '[A-Za-z0-9]') { $noText++; if ($noText -le 5) { Write-Output ("      Cast row with no text of its own: " + $r.Msg) } }
  }
}
if ($cut -eq 0) { Pass "no value ends in part of a token" } else { Fail "$cut values end in part of a token" }
if ($numName -eq 0) { Pass "no {dmg} where a name belongs" } else { Fail "$numName rows have {dmg} where a name belongs" }
if ($noText -eq 0) { Pass "every Cast row has text besides its spell name and tokens" } else { Fail "$noText Cast rows have no text of their own" }
# a monster hit line printed alike to the victim and the room is one Other row, not a Self and an Other row
$selfHit = @{}; foreach ($r in $allRows) { if ($r.Kind -eq "Self" -and $r.Effects -match "Monster") { $selfHit[$r.Msg] = $true } }
$both = @($allRows | Where-Object { $_.Kind -eq "Other" -and $_.Effects -match "Monster" -and $selfHit.ContainsKey($_.Msg) })
foreach ($r in ($both | Select-Object -First 5)) { Write-Output ("      monster hit as Self and Other: " + $r.Msg) }
if ($both.Count -eq 0) { Pass "no monster hit line is both a Self and an Other row" } else { Fail "$($both.Count) monster hit lines are both a Self and an Other row" }
$c = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg]='You feel unlucky!' AND Spell=0 AND (Effects LIKE '%Held%' OR Effects LIKE '%Mute%')"
if ($c -eq 0) { Pass "realm-wide 'You feel unlucky!' carries no Held / Mute (only what curse and wrathful curse share)" } else { Fail "realm-wide 'You feel unlucky!' carries Held or Mute" }
$c = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Items WHERE HitVerbs LIKE '%[%]%' OR HitVerbsOther LIKE '%[%]%' OR MissVerbs LIKE '%[%]%'"
if ($c -eq 0) { Pass "no placeholder left in weapon verbs" } else { Fail "$c items have a placeholder in their weapon verbs" }
if ($hasSpell) {
  # the sign of an ability decides its word, as the engine applies it: the rows of one spell carry that spell's words
  # HPRegen / ManaRgn of 0: the spell's rolled value on the stock engine (counts when the fixed slots plus the top
  # of the range, with its level increase, once per slot of 0, are above 0), nothing on GreaterMUD (Info.Legit = 2)
  $gmud = $false
  $inf = @(Q $cnNew "SELECT * FROM Info")
  if ($inf.Count -gt 0) { $gmud = ([string]$inf[0]["Legit"] -eq "2") }
  $sign = @{}
  foreach ($sp in @(Q $cnNew "SELECT * FROM Spells")) {
    $s = @{}; foreach ($a in 1,17,18,123,145,150) { $s["has$a"] = $false; $s["sum$a"] = 0; $s["zero$a"] = 0 }
    for ($i=0; $i -lt 10; $i++) { $a = [int]$sp["Abil-$i"]; if ($s.ContainsKey("has$a")) { $s["has$a"] = $true; $s["sum$a"] += [int]$sp["AbilVal-$i"]; if ([int]$sp["AbilVal-$i"] -eq 0) { $s["zero$a"]++ } } }
    $s["mend"] = ($s.has18 -and $s.sum18 -ge 0) -or ($s.has1 -and $s.sum1 -lt 0) -or ($s.has17 -and $s.sum17 -lt 0)
    $top = [int]$sp["MaxBase"]; $endless = $false
    if ([int]$sp["MaxInc"] -gt 0 -and [int]$sp["MaxIncLVLs"] -gt 0) { if ([int]$sp["Cap"] -lt 1) { $endless = $true } else { $top += [math]::Floor([int]$sp["MaxInc"] * [int]$sp["Cap"] / [int]$sp["MaxIncLVLs"]) } }
    # each slot of 0 adds the roll to the fixed slots (stock engine; R2.22): a gain when that can be above 0
    foreach ($a in 123,145) { if ($s["zero$a"] -eq 0 -or $gmud) { $s["gives$a"] = ($s["sum$a"] -gt 0) } else { $s["gives$a"] = $endless -or ($s["sum$a"] + $s["zero$a"] * $top -gt 0) } }
    $sign[[string]$sp["Number"]] = $s
  }
  $badSign = 0
  foreach ($r in $allRows) {
    if ($r.Spell -le 0 -or -not $sign.ContainsKey([string]$r.Spell)) { continue }
    $s = $sign[[string]$r.Spell]; $w = @(([string]$r.Effects).Split(",")); $why = ""
    if ($w -contains "HPRegen" -and -not $s.gives123) { $why = "HPRegen with HPRegen $($s.sum123)" }
    elseif ($w -contains "ManaRegen" -and -not $s.gives145) { $why = "ManaRegen with ManaRgn $($s.sum145)" }
    elseif ($w -contains "ManaHeal" -and $s.sum150 -lt 0) { $why = "ManaHeal with HealMana $($s.sum150)" }
    elseif (($w -contains "Heal" -or $w -contains "HealOverTime") -and -not $s.mend) { $why = "Heal without a heal (Heal $($s.sum18))" }
    if ($why -ne "") { $badSign++; if ($badSign -le 5) { Write-Output ("      spell {0} '{1}': {2}" -f $r.Spell, $r.Name, $why) } }
  }
  if ($badSign -eq 0) { Pass "regeneration, heal and mana words follow the sign of the spell's abilities" } else { Fail "$badSign rows carry a word their spell's ability sign rules out" }
  $kai = @(Q $cnNew "SELECT [Number] FROM Spells WHERE Magery=5 AND ReqLevel>0")
  $kaiCast = @($kai | Where-Object { $n = [int]$_.Number; @($allRows | Where-Object { $_.Kind -eq "Cast" -and $_.Spell -eq $n }).Count -gt 0 }).Count
  Write-Output ("INFO  kai spells with a level that have a Cast row: $kaiCast of " + $kai.Count + " (none when the export has DisableKai = 1 and no other source teaches them)")
}

# ---- 4. spot checks (stock data; a check fails harmlessly if your realm renamed the record)
function Expect($desc, $sql, $pred) {
  $rows = @(Q $cnNew $sql)
  $ok = $false; foreach ($r in $rows) { if (& $pred $r) { $ok = $true; break } }
  if ($ok) { Pass $desc } else { Fail ($desc + "  (got " + $rows.Count + " rows" + $(if($rows.Count){": " + (($rows | ForEach-Object { $_.Msg + " / " + $_.EndMsg + " / " + $_.Effects }) -join " || ")}) + ")") }
}
function ExpectNone($desc, $sql) { $c = Count $cnNew $sql; if ($c -eq 0) { Pass $desc } else { Fail "$desc  ($c rows)" } }
Expect "bless effect row named bless" "SELECT * FROM Messages WHERE [Msg]='You feel lucky!' AND Kind='Self'" { param($r) $r.EndMsg -eq "The effects of bless wear off!" -and $r.Name -eq "bless" }
Expect "resist cold effect row named resist cold" "SELECT * FROM Messages WHERE [Msg]='You feel resistant to cold!' AND Kind='Self'" { param($r) $r.EndMsg -eq "The effects of resist cold wear off!" -and $r.Name -eq "resist cold" }
ExpectNone "ice shield (monster-only, magery type) has no named row" "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Name]='ice shield'"
Expect "acid rain effect row (hostile spell: Name = Msg)" "SELECT * FROM Messages WHERE [Msg]='You are covered in acid!' AND Kind='Self'" { param($r) ($r.Name -eq $r.Msg -or $r.Msg.EndsWith($r.Name + " for {dmg} damage!") -or $r.Msg.EndsWith($r.Name + " {dmg} damage!")) -and $r.EndMsg -eq "The acid covering you dries up." -and $r.Effects -match "DamageOverTime" }
Expect "poison Poisoned (Name = Msg)" "SELECT * FROM Messages WHERE [Msg]='You feel ill.' AND Kind='Self'" { param($r) ($r.Name -eq $r.Msg -or $r.Msg.EndsWith($r.Name + " for {dmg} damage!") -or $r.Msg.EndsWith($r.Name + " {dmg} damage!")) -and $r.Effects -match "Poisoned" }
Expect "magic missile Cast"      "SELECT * FROM Messages WHERE [Name]='magic missile' AND Kind='Cast'" { param($r) $r.Msg -eq "You fire a magic missile at {target} for {dmg} damage!" }
ExpectNone "magic missile incoming line is standard (contains 'you for {dmg} damage')" "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg]='{source} fires a magic missile at you for {dmg} damage!'"
Expect "greater healing rain keeps its standard cast line (player spell)" "SELECT * FROM Messages WHERE Kind='Cast' AND [Name]='greater healing rain'" { param($r) $r.Msg -like "You cast greater healing rain on*" }
Expect "fumble once, Name = Msg"  "SELECT * FROM Messages WHERE [Msg]='You fumble in confusion!'"      { param($r) $r.Effects -eq "Fail" -and ($r.Name -eq $r.Msg -or $r.Msg.EndsWith($r.Name + " for {dmg} damage!") -or $r.Msg.EndsWith($r.Name + " {dmg} damage!")) }
$fumbles = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg]='You fumble in confusion!'"
if ($fumbles -eq 1) { Pass "fumble appears only once" } else { Fail "fumble appears $fumbles times" }
$flat = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg]='You are flat on your back!'"
if ($flat -eq 1) { Pass "knockdown status appears once (effects merged)" } else { Fail "knockdown status appears $flat times" }
# gaze of luck: one row per spell (duplicates are covered by the duplicate-row check)
ExpectNone "lightning hit line is standard (contains 'you for {dmg} damage')" "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg]='Lightning strikes you for {dmg} damage!'"
Expect "stunned merged Fail (Name = Msg)" "SELECT * FROM Messages WHERE Kind='Self' AND [Msg]='You are stunned!'" { param($r) ($r.Name -eq $r.Msg -or $r.Msg.EndsWith($r.Name + " for {dmg} damage!") -or $r.Msg.EndsWith($r.Name + " {dmg} damage!")) -and $r.Effects -match "Fail" -and $r.Effects -match "Confused" }
$stun = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg]='You are stunned!'"
if ($stun -le 2) { Pass "stunned text appears at most twice (one with an EndMsg, one without)" } else { Fail "stunned text appears $stun times" }
# dark force is monster-only on stock; a realm whose weapons cast a dark force spell on hit (Paradigm) has Cast rows
# for those spells only
if ($hasSpell) {
  $itemSpells = @{}
  foreach ($it in @(Q $cnNew "SELECT * FROM Items")) { $sp = ItemSpells $it; foreach ($x in @($sp.Use) + @($sp.Hit)) { if ($x) { $itemSpells[$x.Split(":")[0]] = $true } } }
  $df = @(Q $cnNew "SELECT Spell FROM Messages WHERE [Name]='dark force' AND Kind='Cast'" | Where-Object { -not $itemSpells.ContainsKey([string]$_.Spell) }).Count
  if ($df -eq 0) { Pass "dark force has no Cast row unless an item casts it" } else { Fail "dark force has $df Cast rows of spells no item casts" }
} else { ExpectNone "dark force has no Cast row (monster-only)" "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Name]='dark force' AND Kind='Cast'" }
ExpectNone "dark force standard incoming line absent" "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg]='You are struck by a dark force for {dmg} damage!'"
# a status row that one named spell prints carries its number and name; one that several print stays realm-wide (R2.21)
if ($hasSpell) {
  Expect "blinded by the sand: status row of one spell (sand blind) carries its number and name" "SELECT * FROM Messages WHERE [Msg]='You are blinded by the sand!' AND Kind='Self'" { param($r) $r.Spell -gt 0 -and $r.Name -ne $r.Msg -and $r.Effects -match "Blinded" }
  ExpectNone "legs paralyzed (several hold spells) stays realm-wide" "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg]='Your legs are paralyzed!' AND Kind='Self' AND Spell<>0"
}
# Confusion 100 or more stuns; Illuminate -999 or less blinds, -998 to -1 darkens (R2.21)
Expect "unconscious (mistweed, Confusion 100) is Stunned" "SELECT * FROM Messages WHERE [Msg]='You are unconscious.' AND Kind='Self' AND EndMsg<>''" { param($r) $r.Effects -match "Confused" -and $r.Effects -match "Stunned" }
Expect "enveloped in darkness (Illuminate -9999 and blind globe) is Blinded" "SELECT * FROM Messages WHERE [Msg]='You are enveloped in darkness!' AND Kind='Self'" { param($r) $r.Effects -match "Blinded" }
ExpectNone "status line a player spell's row also holds stays realm-wide (You feel lucky!: bless, chant, dark blessing)" "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg]='You feel lucky!' AND Kind='Self' AND [Name]='dark blessing'"
ExpectNone "no row is both Blinded and Darkness" "SELECT COUNT(*) AS Cnt FROM Messages WHERE Effects LIKE '%Blinded%' AND Effects LIKE '%Darkness%'"
ExpectNone "deathly afraid (Confusion 10-40) is not Stunned" "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg]='You are deathly afraid!' AND Effects LIKE '%Stunned%'"
Expect "hold person Held (Name = Msg)" "SELECT * FROM Messages WHERE [Msg]='Your legs are paralyzed!' AND Kind='Self'" { param($r) ($r.Name -eq $r.Msg -or $r.Msg.EndsWith($r.Name + " for {dmg} damage!") -or $r.Msg.EndsWith($r.Name + " {dmg} damage!")) -and $r.Effects -match "Held" }
Expect "a death text row exists (Other, Death)" "SELECT TOP 1 * FROM Messages WHERE Kind='Other' AND Effects='Death'" { param($r) $r.Msg -ne "" }
ExpectNone "no death text for monsters worth 1 exp or less (practice dummy)" "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Name]='practice dummy'"
ExpectNone "no death text for monsters under 101 exp (giant rat, 9 exp)" "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg] LIKE 'The giant rat falls to the ground%'"
# "you for {dmg} damage" / "{target} for {dmg} damage" anywhere in a hit line is standard, however many words
# come before it (R2.20)
ExpectNone "lashworm hit on me is standard (contains 'you for {dmg} damage')" "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg] LIKE '%darts forward and bites you for {dmg} damage!'"
ExpectNone "lashworm hit on other is standard (contains '{target} for {dmg} damage')" "SELECT COUNT(*) AS Cnt FROM Messages WHERE Kind='Other' AND [Msg] LIKE '%darts forward and bites {target} for {dmg} damage!'"
Expect "filthbug hit on me (non-standard phrase)" "SELECT * FROM Messages WHERE Kind='Self' AND [Msg] LIKE '%claws you with its pincers%'" { param($r) $r.Msg -eq "The {source} claws you with its pincers for {dmg} damage!" -and $r.Name -eq "claws you with its pincers" -and $r.Effects -eq "Damage,Monster" }
# the arrow trap's trigger and failed-disarm lines are the same text, so the row has no Disarm (R2.20)
Expect "arrow trap row (no Disarm: also a trigger line)" "SELECT * FROM Messages WHERE Effects='Damage,Trap' AND [Msg] LIKE 'An arrow shoots out of the wall%'" { param($r) $r.Kind -eq "Self" -and $r.Name -ne "" }
ExpectNone "you-form of a monster hit on another is dropped" "SELECT COUNT(*) AS Cnt FROM Messages WHERE Kind='Self' AND [Msg]='The {source} pounds you with its fist for {dmg} damage!'"
Expect "black wind cast line without an amount (Cast, named)" "SELECT * FROM Messages WHERE Kind='Cast' AND [Name]='black wind'" { param($r) $r.Msg -eq "A cool wind blows throughout the room!" }
Expect "annointed hands start line stands in for its standard cast line" "SELECT * FROM Messages WHERE Kind='Cast' AND [Name]='annointed hands'" { param($r) $r.Msg -eq "You lay hands on {target}." }
Expect "spiked shield damage shield (item, owner line)" "SELECT * FROM Messages WHERE Kind='Self' AND [Name]='spiked shield'" { param($r) $r.Msg -eq "The shield spike stabs {attacker} for {dmg} damage!" -and $r.Effects -eq "Damage,DamageShield" }
ExpectNone "item shield attacker line not exported (enigma gloves line 2)" "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg]='A counterstrike at you does {dmg} damage!'"
Expect "desert damage (textblock-cast, player is caster)" "SELECT * FROM Messages WHERE Kind='Self' AND [Msg]='You suffer in the desert heat... you need water, soon!'" { param($r) $r.Effects -match "Damage" }
Expect "agony keeps its standard cast line" "SELECT * FROM Messages WHERE Kind='Cast' AND [Name]='agony'" { param($r) $r.Msg -eq "You cast agony on {target} for {dmg} damage!" }
Expect "bane dart incoming line (status message has no status text)" "SELECT * FROM Messages WHERE Kind='Self' AND [Msg]='{source} hurls a bane dart at you!'" { param($r) $r.Msg -ne "" }
ExpectNone "flay incoming line stays out (status and wear-off follow)" "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg]='{source} flays you viciously!'"
ExpectNone "no fixed chase row" "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg]='{target} slips into the dark alley.'"
$heads = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE [Msg]='A horde of severed heads descend upon you!'"
if ($heads -le 1) { Pass "severed heads line at most once" } else { Fail "severed heads appears $heads times" }
ExpectNone "no swing verbs on non-weapons" "SELECT COUNT(*) AS Cnt FROM Items WHERE ItemType<>1 AND (Len(HitVerbs)>1 OR Len(HitVerbsOther)>1 OR Len(MissVerbs)>1)"
# WeaponType 0 is 1H Blunt (club, mace...), a weapon class like any other
$blunt = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Items WHERE ItemType=1 AND WeaponType=0 AND Len(HitVerbs)>1"
if ($blunt -gt 0) { Pass "1H blunt weapons carry swing verbs ($blunt)" } else { Fail "no 1H blunt weapon (ItemType 1, WeaponType 0) has swing verbs" }
Expect "longsword verbs"         "SELECT [Name], HitVerbs AS Msg, HitVerbsOther AS EndMsg, MissVerbs AS Effects FROM Items WHERE [Name]='longsword'" { param($r) $r.Msg -eq "slash|impale|hack" -and $r.EndMsg -eq "slashes|impales|hacks" -and $r.Effects -eq "swing at" }

# ---- 4b. Items: UseCode (one per usable item), and the Messages Spell column that ties item spells to their lines
$itemCols = @($sNew["Items"].Keys)
$useByItem = @{}
if (($itemCols -contains "UseSpells") -or ($itemCols -contains "HitSpells")) {
  # an export made by a 1.8.4 test build before 2026-12-10 and updated since keeps the columns, blanked
  $c = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Items WHERE Len(UseSpells & '')>1 OR Len(HitSpells & '')>1"
  if ($c -eq 0) { Pass "the dropped UseSpells / HitSpells columns of an updated older export are blank" } else { Fail "$c items still fill the dropped UseSpells / HitSpells columns" }
} else { Pass "Items has no UseSpells / HitSpells (dropped; decode Abil-n instead)" }
if (-not ($itemCols -contains "UseCode")) { Fail "Items lacks UseCode" } else {
  Pass "Items has UseCode"
  $badCode = 0; $usable = 0; $hitters = 0; $ex = @(); $itemByCode = @{}; $countByName = @{}
  foreach ($it in @(Q $cnNew "SELECT * FROM Items")) {
    $sp = ItemSpells $it; $num = [string]$it["Number"]; $code = [string]$it["UseCode"]
    if ($sp.Use.Count -gt 0) {
      $usable++; $useByItem[$num] = $sp.Use
      $lname = ([string]$it["Name"]).ToLower(); $countByName[$lname] = 1 + [int]$countByName[$lname]
      if ($code -cnotmatch '^#[a-z0-9]{1,4}$') { $badCode++; if ($ex.Count -lt 8) { $ex += ("{0}: bad UseCode '{1}'" -f $it["Name"], $code) } }
      elseif ($itemByCode.ContainsKey($code)) { $badCode++; if ($ex.Count -lt 8) { $ex += ("{0}: used by items {1} and {2}" -f $code, $itemByCode[$code], $num) } }
      else { $itemByCode[$code] = $num }
    } elseif ($code -ne "") { $badCode++; if ($ex.Count -lt 8) { $ex += ("{0}: UseCode '{1}' without a use spell" -f $it["Name"], $code) } }
    if ($sp.Hit.Count -gt 0) { $hitters++ }
  }
  foreach ($x in $ex) { Write-Output ("      " + $x) }
  if ($badCode -eq 0) { Pass "UseCode: '#' + up to 4 letters on usable items only, one per item ($($itemByCode.Count) codes; $usable usable items, $hitters with on-hit spells)" } else { Fail "$badCode UseCode problems" }
  $digits = @($itemByCode.Keys | Where-Object { $_ -match '[0-9]' }).Count
  Write-Output ("INFO  UseCodes that needed a digit: " + $digits)
  $shared = 0; foreach ($v in $countByName.Values) { if ($v -gt 1) { $shared += $v } }
  Write-Output ("INFO  usable items that share their name with another usable item (each has its own code): " + $shared)
  Expect "jade amulet is usable (code #ja.., use spell)" "SELECT Items.*, UseCode AS Msg FROM Items WHERE [Name]='jade amulet'" { param($r) $r.Msg -like "#ja*" -and (ItemSpells $r).Use.Count -gt 0 }
}
if (-not $hasSpell) { Fail "Messages lacks Spell" } else {
  # rows of one spell carry its number: every Cast row, the named Self rows of a friendly player or item spell, and
  # (R2.21) a status row (Self, with an EndMsg) that exactly one named spell prints, whatever the spell.
  # A spell's rows are named after it (text-named when its name is blank), never after an item that casts it.
  $spellName = @{}; $endCast = @{}
  foreach ($sp in @(Q $cnNew "SELECT * FROM Spells")) {
    $num = [string]$sp["Number"]; $spellName[$num] = [string]$sp["Name"]; $next = @()
    for ($i=0; $i -lt 10; $i++) { if ([int]$sp["Abil-$i"] -eq 151 -and [int]$sp["AbilVal-$i"] -gt 0) { $next += [string]$sp["AbilVal-$i"] } }
    $endCast[$num] = $next
  }
  $badSpell = 0; $markers = 0; $castSpells = @{}
  foreach ($r in $allRows) {
    $num = [string]$r.Spell; $why = ""
    if (@(([string]$r.Effects).Split(",") | Where-Object { $_ -eq "Use" -or $_ -eq "OnHit" }).Count -gt 0) { $markers++ }
    if ($r.Spell -eq 0) { if ($r.Kind -eq "Cast") { $why = "Cast row without a spell" } }
    elseif (-not $spellName.ContainsKey($num)) { $why = "spell $num is not in Spells" }
    elseif ($r.Kind -eq "Other") { $why = "Other row with a spell" }
    elseif ($spellName[$num] -eq "") { if ($r.Kind -ne "Cast") { $why = "Self row of blank-named spell $num" } }
    elseif ($r.Name -ne $spellName[$num]) { $why = "named '$($r.Name)', spell $num is '$($spellName[$num])'" }
    if ($why -ne "") { $badSpell++; if ($badSpell -le 8) { Write-Output ("      [{0}] {1}: {2}" -f $r.Kind, $r.Msg, $why) } }
    if ($r.Kind -eq "Cast" -and $r.Spell -gt 0) { $castSpells[$num] = $true }
  }
  if ($badSpell -eq 0) { Pass "Spell: on every Cast row, never on Other rows, and a row with a spell is named after it (not after an item)" } else { Fail "$badSpell rows with a wrong or missing Spell" }
  if ($markers -eq 0) { Pass "no Use / OnHit markers (the Spell column replaces them)" } else { Fail "$markers rows still carry Use / OnHit" }
  # only spells players can learn (Learnable, or taught by an item: ability 42; or reached from one through EndCast)
  # or items cast (directly, or through EndCast from an item spell) have rows with their number; without Learnable flags (an "Export Only" run) NMR falls
  # back to the magery type, so the check is skipped
  $learnable = @{}; foreach ($sp in @(Q $cnNew "SELECT [Number] FROM Spells WHERE Learnable<>0")) { $learnable[[string]$sp.Number] = $true }
  if ($learnable.Count -gt 0) {
    # kai spells with a level are learned without a teacher unless the export says "Disable Kai Auto-Learning"
    if ((Count $cnNew "SELECT TOP 1 DisableKai AS Cnt FROM Info") -ne 1) {
      foreach ($sp in @(Q $cnNew "SELECT [Number] FROM Spells WHERE Magery=5 AND ReqLevel>0")) { $learnable[[string]$sp.Number] = $true }
    }
    $itemCast = @{}; $todo = @()
    foreach ($it in @(Q $cnNew "SELECT * FROM Items")) {
      $sp = ItemSpells $it; foreach ($x in @($sp.Use) + @($sp.Hit)) { if ($x) { $todo += $x.Split(":")[0] } }
      for ($i=0; $i -lt 20; $i++) { if ([int]$it["Abil-$i"] -eq 42 -and [int]$it["AbilVal-$i"] -gt 0) { $learnable[[string]$it["AbilVal-$i"]] = $true } }
    }
    # a spell a learnable spell reaches through EndCast is cast by the player too (R2.21)
    $lt = @($learnable.Keys); $ld = 0
    while ($lt.Count -gt 0 -and $ld -le 10) {
      $ln = @(); foreach ($x in $lt) { if ($endCast.ContainsKey($x)) { foreach ($y in $endCast[$x]) { if (-not $learnable.ContainsKey($y)) { $learnable[$y] = $true; $ln += $y } } } }
      $lt = $ln; $ld++
    }
    $depth = 0
    while ($todo.Count -gt 0 -and $depth -le 10) {
      $nxt = @(); foreach ($x in $todo) { if (-not $itemCast.ContainsKey($x)) { $itemCast[$x] = $true; if ($endCast.ContainsKey($x)) { $nxt += $endCast[$x] } } }
      $todo = $nxt; $depth++
    }
    # a status row of one spell is that spell's row even when no player learns or casts it (R2.21)
    $stray = @($allRows | Where-Object { $_.Spell -gt 0 -and -not ($_.Kind -eq "Self" -and $_.EndMsg -ne "") -and -not $learnable.ContainsKey([string]$_.Spell) -and -not $itemCast.ContainsKey([string]$_.Spell) })
    $hostile = @($allRows | Where-Object { $_.Spell -gt 0 -and $_.Kind -eq "Self" -and $_.EndMsg -ne "" -and -not $learnable.ContainsKey([string]$_.Spell) -and -not $itemCast.ContainsKey([string]$_.Spell) }).Count
    Write-Output "INFO  status rows of one spell no player learns or casts (they carry its number, R2.21): $hostile"
    foreach ($r in ($stray | Select-Object -First 5)) { Write-Output ("      [{0}] spell {1} '{2}' is neither learnable nor item-cast: {3}" -f $r.Kind, $r.Spell, $r.Name, $r.Msg) }
    if ($stray.Count -eq 0) { Pass "rows with a Spell belong to learnable (kai included) or item-cast spells only ($($itemCast.Count) item-cast spells, chains included)" } else { Fail "$($stray.Count) rows carry a spell no player learns and no item casts" }
  } else { Write-Output "SKIP  no spell is marked Learnable; the learnable / item-cast check needs the cross-reference data" }
  # what a client does: an item's use lines are the rows whose Spell is one of its use spells, or reached from one
  # through EndCast (spell ability 151), transitively; NMR follows at most 10 links
  $noCast = 0
  foreach ($ln in $useByItem.Keys) {
    $reach = @{}; $todo = @($useByItem[$ln]); $depth = 0
    while ($todo.Count -gt 0 -and $depth -le 10) {
      $nxt = @(); foreach ($x in $todo) { if (-not $reach.ContainsKey($x)) { $reach[$x] = $true; if ($endCast.ContainsKey($x)) { $nxt += $endCast[$x] } } }
      $todo = $nxt; $depth++
    }
    if (@($reach.Keys | Where-Object { $castSpells.ContainsKey($_) }).Count -eq 0) { $noCast++ }
  }
  Write-Output ("INFO  usable items none of whose use spells (or their EndCast chains) has a Cast row (no cast line, or an own-name one): " + $noCast + " of " + $useByItem.Count)
  $jade = @(Q $cnNew "SELECT * FROM Items WHERE [Name]='jade amulet'")
  $js = ""; if ($jade.Count -gt 0) { $u = @((ItemSpells $jade[0]).Use); if ($u.Count -gt 0) { $js = $u[0] } }
  if ($js -match '^\d+$') { Expect "jade amulet's use spell ($js) has its Cast row" "SELECT * FROM Messages WHERE Kind='Cast' AND Spell=$js" { param($r) $r.Msg -ne "" } } else { Fail "jade amulet has no use spell" }
  Expect "food line is a Cast row of the food spell (stock spell 316), not one per food item" "SELECT * FROM Messages WHERE Kind='Cast' AND [Msg]='You feel a little better.' AND [Name]='food'" { param($r) $r.Spell -eq 316 }
  Write-Output ("INFO  Cast rows with 'You feel a little better.' (one per spell that prints it): " + (Count $cnNew "SELECT COUNT(*) AS Cnt FROM Messages WHERE Kind='Cast' AND [Msg]='You feel a little better.'"))
}

# ---- 5. Titles table (one row per class: "<first>-<last>:<title>" runs from level 1, in level order)
if (-not $sNew.ContainsKey("Titles")) { Fail "Titles table missing" } else {
  $have = (@($sNew["Titles"].Keys) -join ",")
  if ($have -eq "Class,Titles") { Pass "Titles columns = Class,Titles" } else { Fail "Titles columns = $have" }
  if ($iNew.ContainsKey("Titles.pkTitles")) { Pass "pkTitles exists" } else { Fail "pkTitles missing" }
  $nT = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Titles"
  $nC = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Classes"
  if ($nT -eq $nC) { Pass "one Titles row per class ($nT)" } else { Fail "Titles has $nT rows, Classes has $nC" }
  $bad = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Titles WHERE [Class] NOT IN (SELECT [Number] FROM Classes)"
  if ($bad -eq 0) { Pass "every Titles row belongs to a class" } else { Fail "$bad Titles rows have no matching class" }
  $bad = 0; $empty = 0
  foreach ($r in (Q $cnNew "SELECT [Class], [Titles] FROM Titles")) {
    $t = [string]$r.Titles
    if ($t -eq "") { $empty++; continue }
    $ok = -not ($t.IndexOf([char]27) -ge 0); $next = 1
    # a "," inside a title belongs to the entry before it: split only where a new "<digits>-<digits>:" starts
    foreach ($piece in [regex]::Split($t, ',(?=\d+-\d+:)')) {
      if (-not $ok) { break }
      $m = [regex]::Match($piece, '^(\d+)-(\d+):(.*)$')
      if (-not $m.Success) { $ok = $false; break }
      $a = [int]$m.Groups[1].Value; $b = [int]$m.Groups[2].Value
      if ($a -ne $next -or $b -lt $a) { $ok = $false; break }
      $next = $b + 1
    }
    if (-not $ok) { $bad++; if ($bad -le 5) { Write-Output ("      malformed Titles for class {0}: {1}" -f $r.Class, $t) } }
  }
  if ($bad -eq 0) { Pass "every Titles string is contiguous level ranges from 1 with no colour codes" } else { Fail "$bad Titles strings are malformed" }
  if ($empty -gt 0) { Write-Output "INFO  classes without a title textblock: $empty" }
  Expect "class 1 titles start at level 1 (stock: Apprentice)" "SELECT [Class], [Titles] AS Msg FROM Titles WHERE [Class]=1" { param($r) $r.Msg -like "1-1:Apprentice,*" }
}

# ---- 6. Abilities table (NMR's loaded ability list: one row per ability number)
if (-not $sNew.ContainsKey("Abilities")) { Fail "Abilities table missing" } else {
  $have = (@($sNew["Abilities"].Keys) -join ",")
  if ($have -eq "Number,Name") { Pass "Abilities columns = Number,Name" } else { Fail "Abilities columns = $have" }
  if ($iNew.ContainsKey("Abilities.pkAbilities")) { Pass "pkAbilities exists" } else { Fail "pkAbilities missing" }
  $nA = Count $cnNew "SELECT COUNT(*) AS Cnt FROM Abilities"
  if ($nA -gt 0) { Pass "Abilities has $nA rows" } else { Fail "Abilities is empty" }
  ExpectNone "no blank ability names" "SELECT COUNT(*) AS Cnt FROM Abilities WHERE Len([Name] & '')=0 OR [Name]=Chr(0)"
  Expect "ability 1 is named (stock: Damage)" "SELECT [Number], [Name] AS Msg FROM Abilities WHERE [Number]=1" { param($r) $r.Msg -ne "" }
  # the game data can use ability numbers NMR's list does not name; report them, they are not an export fault
  $unnamed = @()
  foreach ($t in "Items","Monsters","Spells","Classes","Races") {
    $n = if ($t -eq "Items") { 19 } else { 9 }
    for ($x = 0; $x -le $n; $x++) {
      foreach ($r in (Q $cnNew "SELECT DISTINCT [Abil-$x] AS A FROM [$t] WHERE [Abil-$x]>0 AND [Abil-$x] NOT IN (SELECT [Number] FROM Abilities)")) { if ($unnamed -notcontains $r.A) { $unnamed += $r.A } }
    }
  }
  if ($unnamed.Count -eq 0) { Pass "every Abil-# value in the export has an Abilities row" } else { Write-Output ("INFO  ability numbers used but not in the list: " + (($unnamed | Sort-Object) -join ",")) }
}
$cnNew.Close()
Write-Output ""
if ($fail -eq 0) { Write-Output "ALL CHECKS PASSED" } else { Write-Output "$fail CHECK(S) FAILED" }
