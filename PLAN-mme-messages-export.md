# Plan: game-message export for the MME export

Source prompt: `PROMPT-mme-messages-export.md`. Status: **approved and implemented in the working tree (not compiled, not committed)**. Implementation notes: the message logic lives in `modMMEMessages.bas`; `CalcTotalRecords` was left unchanged (the message pass updates the status labels only); `OpenTables` probes the schema before opening `Messages`; the "Export Only" filler row sets the three new Items columns. Verification script: `docs/verify-mme-messages.ps1`.

All counts below come from the stock-ish sample export (`NMR-EuphStockishDataExport.mdb`: 1,429 spells, 1,111 monsters, 1,979 items, 297 trap exits, 3,891 messages) and from the engine sources cited in the prompt. I re-read the two display routines that matter most (`display_spell_success` in the stock DLL and `Spell.cs:1216-1300` in Paradigm) and Paradigm's `Message.cs` role comments; they agree with the prompt's role table.

---

## 1. Schema

### 1.1 New table `Messages` (one row per client-relevant line, keyed by surrogate id)

| Column | Jet type | Size | Null | Meaning |
|---|---|---|---|---|
| `ID` | adInteger | | no | Surrogate row id, 1-based in export order. Primary key `pkMessages`. |
| `Name` | adVarWChar | 50 | no | Spell name or monster name as the client sees it in play; `Chr(0)` for hit and trap rows (see 2.4) |
| `Kind` | adVarWChar | 12 | no | Role of `Msg`: `Status`, `Target`, `Self`, `Fail`, `Shield`, `ShieldOwner`, `Hit`, `HitOther`, `Death`, `Trap`, `TrapFail`. The kind also tells the source: spell kinds, monster kinds (`Hit`, `HitOther`, `Death`), trap kinds. |
| `Msg` | adVarWChar | 100 | no | The normalized line (tokens, see 2.2). Named `Msg` rather than `Msg` because `Msg` is a Jet reserved word |
| `EndMsg` | adVarWChar | 100 | no | Wear-off line for `Status` rows; `Chr(0)` otherwise |
| `Effects` | adVarWChar | 255 | no | CSV of effect identifiers (see 2.3); `Chr(0)` when none |
| `Duration` | adInteger | | no | Spell duration field (0 for instant and for non-spell rows) |

No source, record-number or attack-slot columns: a row can come from several records, and nothing a client does needs the originating record. `Kind` + `Name` is the whole key a client uses.

Why rows rather than one wide row per spell: a spell can yield up to five different lines with different roles, and monster/trap rows have no spell at all. Narrow rows dedupe cleanly and let a client index by `Name` + `Kind`. Clients that want "one record per spell" group by `Name`.

Why no message numbers: they would let anyone join the rows back to a sysop's full message file. `ID` is meaningless outside this export.

### 1.2 Appended columns on `Items` (after `References`)

| Column | Jet type | Size | Meaning |
|---|---|---|---|
| `HitVerbs` | adVarWChar | 74 | Item `HitMsg` line 1: the attacker's own verbs, `slash\|impale\|hack` |
| `HitVerbsOther` | adVarWChar | 74 | Item `HitMsg` line 2: third-person forms, `slashes\|impales\|hacks` (what the room sees when another player hits) |
| `MissVerbs` | adVarWChar | 74 | Item `MissMsg` line 1: `swing at`, `lunge at`, `thrust at` |

Line 3 of `HitMsg` equals line 2 in every sampled record, and `MissMsg` lines 2-3 are the third-person forms of line 1; they are not exported. 296 of 304 weapons carry verbs; 96 non-weapons carry them too (shields and odd items) and are exported as-is. Empty → `Chr(0)`.

### 1.3 Untouched contracts

- Table names `Items, Classes, Races, Spells, Monsters, Shops, Rooms, Info, TBInfo, Lairs`; all existing columns, types and order; indexes `pkItems, pkSpells, pkMonsters, pkClasses, pkRaces, pkShops, pkTBInfo, pkLairs, idxRooms`; the single `Info` row and its columns; `NMR Version` stays the current numeric string (no bump).
- No new columns on `Spells`, `Monsters`, `Rooms`. `Monsters` stays at its current width.

---

## 2. Rules

### 2.1 Which lines become rows (per source)

**Spells** (iterate every spell record; inclusion is "everything referenced", so simply every spell with a usable message):

| Kind | Taken from | Exported when | Msg / EndMsg |
|---|---|---|---|
| `Status` | DescMsg (ability 115) line 3 / line 1 | DescMsg exists and line 3 or line 1 is non-blank | `Msg` = line 3 (stat text, printed to the target when the spell lands; Paradigm also prints it on each poison tick), `EndMsg` = line 1 (wear-off) |
| `Target` | `CastMsgB` line 2 | line contains `%d` **and** is not a hard-coded form (2.5); **or** the spell has a status ability (19/71/107/74/75/60/76/170) but no DescMsg and line 2 is non-blank (28 spells; the cast line is then the only signal) | `Msg` = normalized line 2 |
| `Self` | `CastMsgB` line 1 | line contains `%d` and is not a hard-coded form | `Msg` = normalized line 1 (your own spell/item damage or heal: "You fire a {spell} at {target} for {dmg} damage!") |
| `Fail` | ConfuseMsg (ability 101) line 1 | non-blank | `Msg` = line 1 ("You fumble in confusion!", "You are too afraid to do that!") |
| `Shield` | ShockMsg (ability 137) line 2 | non-blank | the attacker's line: "You are shocked for {dmg} damage!" |
| `ShieldOwner` | ShockMsg line 1 | non-blank | the owner's line: "{attacker} is shocked for {dmg} damage!" |

Not exported from spells: cast line 3 (room), StartMsg (ability 120, all lines: flavor gestures), DescMsg line 2 (look text), ConfuseMsg lines 2-3, ShockMsg line 3, `CastMsgA` (never read by any engine). Cast lines without `%d` are not exported because the status line already identifies the effect, and they are the most content-revealing lines.

Sample counts: 439 spells have a DescMsg (383 distinct name+text, 231 distinct text pairs); 349 target lines and 233 self lines carry damage in a non-hard-coded form; 77 ConfuseMsg; 6 ShockMsg.

**Monsters** (iterate every monster; attack slots 0-4 with `AttackType = 1`; type-2 attacks are spells and are covered by spell rows):

| Kind | Taken from | Exported when | Text |
|---|---|---|---|
| `Hit` | `AttackHitMsg(i)` line 1 | line is not the standard single-verb form (2.5) | "{monster} darts forward and bites you for {dmg} damage!" |
| `HitOther` | `AttackHitMsg(i)` line 2 | the same attack produced a `Hit` row, and line 2 is not the standard form `^(The \|An? )?\{monster\} [a-z-]+ \{target\} for \{dmg\} damage!$`; deduped by text | "{monster} darts forward and bites {target} for {dmg} damage!" (what you see when a party member is hit) |
| `Death` | `DeathMsg` line 3 (fallback: `AttackHitMsg(0)` line 3 when `DeathMsg` ≤ 1) | non-blank | "The giant rat falls to the ground with a tortured squeak." |

Sample: 1,745 melee attacks → 241 distinct hit lines, of which 181 are non-standard (multi-word verbs, "with its pincers", "all-out slashes"); roughly the same number of distinct `HitOther` lines; 585 distinct death texts.

**Traps** (iterate rooms; exit types 9 and 24):

| Kind | Taken from | Text |
|---|---|---|
| `Trap` | Para3 line 1 (type 9), Para4 line 1 (type 24, stock trigger; Paradigm uses Para3) | "An arrow shoots out of the wall and strikes you!" |
| `TrapFail` | Para4 line 1 (type 9), Para3 line 1 (type 24) | "You try and disarm the trap, but trigger it!" |

Because stock and Paradigm swap Para3/Para4 for type 24, both messages of a type-24 exit are exported and the `Kind` is assigned by the stock rule; the consumer doc says the two kinds are interchangeable for parsing. Excluded rooms are **not** skipped (inclusion is everything), but buffer rooms are. Sample: 297 exits → 27 + 20 distinct texts.

Not exported: monster move/miss/dodge messages, item destruct messages, exit command words, text/action/hidden exit narrative, textblocks.

### 2.2 Normalization (tokens)

Replace the n-th `%s`/`%d` with the n-th token of the role's argument list. Lines are read with `ClipNull` (stop at the first `Chr(0)`), never `RTrim` — the full-dump export used `RTrim` and shows garbage after the terminator ("You can move again! person wear off!").

| Role | `MsgStyle` bit 0 = 0 | bit 0 = 1 |
|---|---|---|
| Cast line 1 (`Self`) | `{spell}`, `{target}`, `{dmg}` | `{target}`, `{dmg}` |
| Cast line 2 (`Target`) | `{caster}`, `{spell}`, `{dmg}` | `{dmg}` |
| DescMsg line 1 (`EndMsg`) | `{spell}` (stock passes the spell name; no sampled line uses it) | same |
| DescMsg line 3 (`Status`) | none (no sampled line has a placeholder) | same |
| ConfuseMsg line 1 (`Fail`) | none | same |
| ShockMsg line 1 (`ShieldOwner`) | `{attacker}`, `{dmg}` | same |
| ShockMsg line 2 (`Shield`) | `{dmg}` | same |
| Monster hit line 1 (`Hit`) | `{monster}`, `{dmg}` | n/a |
| Monster hit line 2 (`HitOther`) | `{monster}`, `{target}`, `{dmg}` (the damage arrives as `%s` here; the third placeholder is always mapped to `{dmg}`) | n/a |
| Death line 3 | none | n/a |
| Trap lines | `{dmg}` (stock passes damage for line 1; sampled texts have none) | n/a |

Rules: `%d` always maps to `{dmg}` regardless of position (the engines only ever pass one number; on room-perspective lines such as hit line 2 it arrives as the last `%s`, which the role table maps to `{dmg}`). A `%s` beyond the role's list becomes `{?}` and is logged. Monster-cast spells use the same cast-line table (the monster name fills `{caster}`; the data already contains "The " where needed). 462 sampled spells have `MsgStyle` bit 0 set, so both tables are exercised. Area/room spells pass `""` for `{target}`; the token stays in the text and the doc says it may be empty. Tokens are literal `{name}` so they survive Jet and read naturally in MegaMud-style templates.

Unmatched or odd lines are written to `NMR-Log_MMEMessages.txt` beside the MDB (one line each: spell/monster number, role, raw text, reason) and the completion dialog reports the count. Nothing is silently dropped: a flagged line is still exported with `{?}`.

### 2.3 Effects vocabulary (computed from the spell's ability slots, duration and target)

| Effect | From | Evidence |
|---|---|---|
| `Poisoned` | 19 | ticks "You feel ill." in stock, DescMsg L3 in Paradigm |
| `Confused` | 71 | `check_confusion`; `Fail` row carries ConfuseMsg |
| `Blinded` | 107 | "You are blind!" hard-coded on actions |
| `Held` | 74 or 75 | move attempts fail; Freedom (81) ends it |
| `Fear` | 60 | random flee, "You are too afraid!" |
| `Mute` | 76 | |
| `Sleep` | 170 | |
| `Damage` | 1 or 17 with duration 0 | |
| `DamageOverTime` | 1 or 17 with duration > 0 (73 spells) | silent ticks every 3 s |
| `Drain` | 8, 175 | |
| `Heal` | 18 with duration 0; `HealOverTime` with duration > 0 (23 spells) | |
| `HPRegen` | 123 | |
| `ManaRegen` | 145 | |
| `ManaHeal` | 150 | |
| `ManaSteal` | 174, 176 | |
| `DamageShield` | 72 | ShockMsg rows |
| `Cure` | 20, 73, 81, 84, 122 | |
| `Timed` | duration > 0 | |
| `RoomSpell` | spell number appears in any room's `Spell` field (collected during the room pass, so the spell pass runs after rooms) | stock prints only cast line 2 with "The room" as caster |
| `Trap` | trap rows | |
| `Death` | death rows | |

Ambiguities found in the sample and how they are handled: 182 timed spells with a DescMsg have none of the abilities above (pure stat buffs such as bless, magic armour, way of the owl) → `Timed` only; the ability columns already in `Spells` give the detail. 7 spells have 71 without a ConfuseMsg → `Confused` with no `Fail` row. No spell combines 74 and 60. Charm (6), stat modifiers, light, teleport are not effects a client acts on and get no identifier. "Diseased" and "can't attack" have no engine ability; the doc tells clients to map `DamageOverTime` + stat drains, and `Sleep`/`Held`, respectively.

Monster `Hit`/`HitOther` rows get `Damage`; `Death` rows `Death`; trap rows `Damage,Trap`; `Shield` rows `Damage,DamageShield`.

### 2.4 Dedupe

Key = `Kind|Name|Msg|EndMsg|Effects` (case-sensitive, after normalization). First occurrence wins. `Hit`, `HitOther` and `Trap`/`TrapFail` rows use `Name = Chr(0)` so identical lines from different monsters/rooms collapse (the `{monster}` token already carries the identity); `Death` rows keep the monster name. Expected total ≈ 2,100 rows in the sample.

### 2.5 Exclusion patterns (lines covered by client hard-coded parsing; applied after normalization)

- Cast line 1: `^You cast \{spell\} (on|at|upon) \{target\}(,| for| and)? .*\{dmg\} (damage|healing|hit points)!?$` — 25 sampled lines.
- Cast line 2: `^\{caster\} casts \{spell\} (on|at|upon) you(,| for| and)? .*\{dmg\} damage!?$` — 24 sampled lines.
- Monster hit line 1: `^(The |An? )?\{monster\} [a-z-]+ you for \{dmg\} damage!$` (exactly one verb word) — 860 attacks / 60 distinct lines. Custom single-word verbs ("chomps", "whomps", "headbutts") are excluded by this rule although MegaMud's verb list may not know them; if that proves to matter, the rule drops to "verb in a fixed stock list" in a follow-up. Lines with "all-out", "critically" etc. are multi-word and stay exported.
- Everything else is exported. `You take {dmg} damage ...` (hard-coded in MegaMud) stays exported because it is cheap and other clients may not have the rule.

---

## 3. File-by-file changes (execution order)

1. **`modMMEMessages.bas` (new module; registered in `Nightmare Redux.vbp` as `Module=modMMEMessages; modMMEMessages.bas`)** — all logic lives here so `frmMME_Export.frm` grows by a few lines only:
   - `Public Sub MME_ExportMessages(tabMessages As Recordset, ByRef bStop As Boolean, sLogPath As String)` — driver: room pass (collect `RoomSpell` numbers in a `Dictionary`, emit trap rows), spell pass (BGETFIRST/BGETNEXT on `SpellPosBlock`; `GetMessages` on `MessagePosBlock` is safe to call inside because it uses a different position block; **never** call `GetSpellName` inside the spell loop, it repositions `SpellPosBlock`), monster pass. Progress via a callback-free pattern: the form passes a label and calls happen through `frmMME_Export.lblPanel` as the other scans do, respecting `bUseCPU`/`DoEvents` and `bStopExport`.
   - `Private Function NormalizeLine(sLine, sTokens() As String) As String` (2.2), `Private Function SpellEffects(...) As String` (2.3), `Private Function IsStandardCastLine1/2`, `IsStandardHitLine` (2.5), `Private Sub AddRow(...)` with the dedupe `Dictionary`, `Private Sub LogLine(...)`.
   - Message reads go through `GetMessages(n, line)`; treat return values `"none"` and `"MSG NOT IN DATABASE!"` as blank (number ≤ 1 or missing record).
   - `Option Explicit`, `On Error GoTo error:` + `HandleError` in every procedure.
2. **`frmMME_Export.frm`**
   - Declarations (≈605-616): `Dim tabMessages As Recordset`.
   - `CreateTables` (6363-6886): `tabNewMessages` with the columns of 1.1 and `pkMessages` on `ID`; three `Items` columns appended after `References` (1.2); object cleanup in both the normal and error paths.
   - `OpenTables` (7015) / `CloseDB` (7034): open/close `Messages`.
   - `cmdGo_Click` (1444): after `Call OpenTables` and the existing `CheckVersion` block, when `bUpdateExistingADB` verify `DB.TableDefs("Messages")` and `DB.TableDefs("Items").Fields("HitVerbs")` exist (error-trapped); if either is missing: `MsgBox` "This export was made by an older version and has no Messages table. Create a new export instead." then `CloseDB(True)` and `GoTo ReEnable`. Add `Call MME_ExportMessages(...)` after `ExportMonsters` and before `ExportVersionInfo`, gated like the others: `If (chkOnly(0).Value = 0) Or (chkOnly(0).Value = 1 And chkOnly(8).Value = 1)`. Show the log count in the completion `MsgBox` when > 0.
   - `ExportItems` (5309): fill the three verb columns from `GetMessages(Itemrec.HitMsg, 1/2)` and `GetMessages(Itemrec.MissMsg, 1)`; blank/`none`/not-found → `Chr(0)`.
   - `CalcTotalRecords` (6935): add one spell-count and one monster-count unit for the message pass so the progress bar scales.
   - "Export Only" group: new `chkOnly(8)` "Messages" in the form layout (same frame, below "Shops"), `chkOnly_Click` loop bound `1 To 7` → `1 To 8`. Not persisted to the config file, matching the other `chkOnly` boxes.
   - `VerifyOneRecordInDBs`: no filler row for `Messages` (no consumer requires a non-empty table).
3. **`modMMUDFunctions.bas` `LookupAbility` (≈899)** and **`frmSpell.frm` (≈2074)**: add `137` beside `101, 115, 120`.
4. **`docs/mme_export_notes.txt`**: append the consumer section (section 5 below).
5. **`README.md`** "Unreleased": `-NEW: MME export: Messages table with the game text clients need for status effects, custom damage lines, monster death text and trap text (normalized {tokens}, Effects CSV); weapon verb columns on Items. Older MME versions ignore the additions; updating an export made by an older NMR is refused.`

### 3.1 Subagent work packages (Opus 5.5, one each, no shared procedures)

- **WP-A — `modMMEMessages.bas` + `.vbp` entry.** Brief carries sections 2.1-2.5 verbatim, the record-type field names (`Spellrec.CastMsgB`, `AbilityA/B`, `MsgStyle`, `duration`; `Monsterrec.AttackType/AttackHitMsg/DeathMsg`; `Roomrec.RoomType/Para3/Para4/Spell`), the Btrieve loop idiom copied from `ExportSpells`, and the `GetMessages` contract. Output: the module, no form edits.
- **WP-B — `frmMME_Export.frm` plumbing** (items 2 above) plus `LookupAbility`/`frmSpell` (item 3). Brief carries the exact column list of 1.1-1.2, the call signature of `MME_ExportMessages` fixed in advance so A and B do not depend on each other's output, and the `.frm` control-layout snippet for `chkOnly(7)` to clone.
- **WP-C — docs** (items 4-5) after A and B are reviewed, so the doc text matches the final column names.

Review (me): read every diff against this plan; check `Option Explicit`/error handlers; check no existing line in `CreateTables` moved; check CRLF preserved (`git diff --stat` should show only additions in the form, and `file` reports CRLF).

---

## 4. Edge cases

- Message number 0 or 1: blank record in every sampled file → no row. `GetMessages` returns `"none"` for 0 and the record's blank lines for 1.
- Missing record: `"MSG NOT IN DATABASE!"` → no row, logged once per source.
- 74-char fields without a terminator: `ClipNull` stops at `Chr(0)`; lines of exactly 74 characters are kept whole.
- `%s` holding a number on room lines: not exported (room lines are excluded), but `NormalizeLine` maps `%d` → `{dmg}` and `%s` by position, so if a room line is ever added the table in 2.2 extends.
- `MsgStyle` bit 0: both token tables implemented; other bits ignored (stock reads only bit 0).
- Monster `DeathMsg` equals the hit-message record (stock convention): `Death` reads line 3 of `DeathMsg`; if `DeathMsg` ≤ 1 fall back to attack 0's hit record line 3; identical texts dedupe by `Name|Text`.
- Monster-cast spells with no caster line and "The %s" written into the text: `{caster}` token replaces the `%s`, leaving "The {caster} casts {spell} on you!" — documented.
- Paradigm differences: type-24 Para3/Para4 swap (both exported), poison ticks print `Status` text repeatedly, room spells print the `Target` line with an empty caster — all documented, none branched on.
- `EndCast`/`CastOnEnd%`/`KillSpell` chains: chained spells are ordinary spell records and get their own rows; no chain walking.
- Spells with the same name but different texts (five "fear"s with two DescMsgs): separate rows, same `Name`; the doc tells clients a name can map to several `Status` rows.
- Blank `Name` (unnamed spells such as number 2): row kept, `Name` = `Chr(0)`, logged.
- Excluded/hidden rooms: trap rows are still exported (inclusion is everything); buffer rooms skipped as in `ExportRooms`.
- "Export Only → Messages" with an existing MDB: rows are appended after clearing the table (`tabMessages` delete-all first, as `ExportLairs` does), never merged.

---

## 5. Consumer documentation (to append to `docs/mme_export_notes.txt`)

```
-= Messages (NMR 1.8.4+) =-
One row per game line a client may need to recognise. Not a dump of the realm's message file:
message numbers, caster-only lines, room lines and flavor text are not exported.

Columns: ID (row id), Name (spell or monster name; empty for Hit/HitOther/Trap rows), Kind, Msg,
EndMsg, Effects, Duration (spell duration, 0 otherwise).

Kind:
  Status      Text = line printed to the affected player when the effect starts and shown by STAT;
              EndText = line printed when it wears off. (GreaterMUD also reprints Text on poison ticks.)
  Target      what the target sees when the spell hits them (damage/heal amount in {dmg})
  Self        what the caster sees for their own damage/heal spell or item
  Fail        line printed when a confused/afraid player's action fails
  Shield      "you are shocked" line when you hit a damage-shielded target
  ShieldOwner the shield owner's line
  Hit         monster melee hit line that does not follow "{monster} <verb> you for {dmg} damage!"
  HitOther    the same hit as others in the room see it ("{monster} ... {target} for {dmg} damage!")
  Death       monster death text (the monster's Name is set)
  Trap        exit trap trigger line; TrapFail = failed disarm line (both do damage;
              on GreaterMUD the two may be swapped for spell traps)

Tokens: {caster} {spell} {target} {dmg} {monster} {attacker}. Match them as wildcards; {dmg} is an
integer. {target} may be empty for area spells. "{?}" marks a placeholder NMR could not identify.
Lines that the standard client formats already cover are omitted:
  You cast {spell} on {target} for {dmg} damage!  /  {caster} casts {spell} on you for {dmg} damage!
  {monster} <single verb> you for {dmg} damage!
Effects (CSV): Poisoned Confused Blinded Held Fear Mute Sleep Damage DamageOverTime Drain Heal
  HealOverTime HPRegen ManaRegen ManaHeal ManaSteal DamageShield Cure Timed RoomSpell Trap Death.
  Disease = DamageOverTime plus stat drains; "cannot attack" = Sleep or Held.
A spell name can appear in several Status rows when the realm has variants with different text.

-= Items (NMR 1.8.4+) =-
HitVerbs / HitVerbsOther / MissVerbs: "|"-separated verb alternatives used in
"You <HitVerbs> X for N damage!", "<player> <HitVerbsOther> X for N damage!" and misses.
```

(Version label to be whatever the release ends up as; no bump is made by this change.)

---

## 6. Verification

**Scripted (me, after the build):** a 32-bit Jet PowerShell script run via `C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe -File`:
1. Schema diff: every table/column/index of `data-Paradigm-1.9.1x.mdb` exists in the new MDB with the same type; the only additions are `Messages` (+`pkMessages`) and `Items.HitVerbs/HitVerbsOther/MissVerbs`.
2. Row checks: `bless` → `Status` "You feel lucky!" / "The effects of bless wear off!" / `Timed`; `acid rain` → `Status` "You are covered in acid!" / "The acid covering you dries up." / effects contain `DamageOverTime` and `Timed`; `poison cloud` and `bites` → `Poisoned` with "You feel ill."; `magic missile` → `Self` "You fire a {spell} at {target} for {dmg} damage!" and `Target` "{caster} fires a {spell} at you for {dmg} damage!"; `giant rat` → no `Hit` row (standard verb) but `Death` "The giant rat falls to the ground with a tortured squeak."; `lashworm` → `Hit` "{monster} darts forward and bites you for {dmg} damage!" and `HitOther` "{monster} darts forward and bites {target} for {dmg} damage!"; a type-9 trap row "An arrow shoots out of the wall and strikes you!" with `Damage,Trap`; `longsword` → `HitVerbs` "slash|impale|hack".
3. Negative checks: no `Msg` contains `%s`/`%d`; no row matches the exclusion regexes; no `Kind` outside the list; `Name` non-empty for `Status/Target/Self/Fail/Death`.
4. MegaMud spot check: 10 `MESSAGES.md` records (acid rain, bless, confusion, hold person, poison cloud, magic missile, fireball, blind end, arrow trap, giant rat death) each derivable from a row.

**Manual (you):** build in the IDE; fresh export; update-existing run against a pre-change MDB (expect the refusal dialog, MDB untouched); open the new MDB in the current MMUD Explorer (no missing-field warnings); open `NMR-Log_MMEMessages.txt` and send me its line count and a sample.

---

## 7. Decisions taken with the author

- `Hit` rows drop the monster name and dedupe by text.
- Hit line 2 is exported as `HitOther` when unique.
- The single-verb exclusion rule stays as proposed.
- Table name `Messages`; columns reduced to `ID, Name, Kind, Msg, EndMsg, Effects, Duration` (no source, record number or attack slot).

---

# Revision 2 (after the first test export, `messages-test.mdb`, GreaterMUD realm, 3,939 rows)

Status: **proposal, awaiting approval**. Supersedes sections 1.1, 2.1-2.5 and 5 where they differ. Everything not mentioned stays as implemented.

## R2.1 What the test export showed

- Kinds `Self`/`Target` mirrored the engine's caster/target lines, which reads backwards from a player's seat: for a monster-only spell such as "dark force", line 1 ("{target} is struck by a dark force...") is never shown to any player, while line 2 ("You are struck by a dark force for {dmg} damage!") is what hits me.
- 67 `Fail` rows are 20 distinct texts; "You fumble in confusion!" appears 15 times under different names. 10 of them duplicate the spell's own status text ("You are stunned!").
- 511 of 528 status rows carry `Timed`, which `EndMsg` already implies. `Duration` is a base value that casters' stats alter.
- Area/party spells pass an empty target, producing "on your {target}party".
- 227 rows still contain `{spell}`; the engine prints the spell's name there, so clients can match the literal text.
- The realm runs the GreaterMUD engine (`Info.Legit = 2`). Paradigm passes caster+spell to line 2 even when `MsgStyle` bit 0 is set, which is why "ray of petrification" line 2 got `{?}`.
- Player-castable spells are identifiable without the cross-reference scan: 458 spells have a magery type; the 5 textblock-taught Kai forms are the only learnable spells without one, and their cast lines carry no damage anyway. 312 magery-less spells are cast by items (`Casted By` contains `Item #`); 1,335 are monster-only.

## R2.2 Schema (table `Messages`)

| Column | Jet type | Size | Meaning |
|---|---|---|---|
| `ID` | adInteger | | row id, `pkMessages` |
| `Name` | adVarWChar | 50 | spell name, item name (item-cast spells) or monster name (`Death`); `Chr(0)` for rows a client matches by text alone |
| `Kind` | adVarWChar | 12 | `Cast`, `Self`, `Hit`, `HitOther`, `Death`, `Trap`, `TrapFail` |
| `Msg` | adVarWChar | 100 | the line, literal except for tokens |
| `EndMsg` | adVarWChar | 100 | wear-off line (`Self` rows only); its presence means the effect is tracked until it ends |
| `Effects` | adVarWChar | 255 | CSV |

Removed: `Duration` column, `Timed` effect, kinds `Target`, `Fail`, `Shield`, `ShieldOwner`.

## R2.3 Kinds, from the client's seat

| Kind | Meaning for a client | Built from |
|---|---|---|
| `Cast` | confirmation that **my** spell/item worked, with the amount | cast line 1 of a player-castable or item-cast spell, when it carries `{dmg}` and is not a hard-coded form |
| `Self` | something happened **to me**: an effect started (with `EndMsg` when it ends), a failed action, incoming non-standard damage | DescMsg line 3 (+ line 1 as `EndMsg`); ConfuseMsg line 1 (effect `Fail`); cast line 2 when it carries `{dmg}` and is not a hard-coded form, or when the spell has a status ability and no DescMsg |
| `Hit` | a monster hit me with a non-standard verb phrase | monster hit message line 1 |
| `HitOther` | a monster hit someone else, non-standard | monster hit message line 2 |
| `Death` | a monster died (name set) | death message line 3 |
| `Trap`, `TrapFail` | a trap hurt me | exit Para3/Para4 line 1 |

Cast line 1 of a **monster-only** spell (no magery type, not learnable from an item, not cast by an item) is never exported: no player ever sees it. Line 3 (room) is never exported.

Player-castable := `Spellrec.MageryA > 0` **or** some item teaches it (ability 42). Item-cast := some item has ability 43 pointing at it (alone, or after 114 `%Spell`). Both come from a pass over the item file inside the module, so the message pass keeps no dependency on `LocateRecords` and works in "Export Only" mode.

## R2.4 Names

- `Cast`/`Self` rows from a player-castable spell: the spell's name.
- `Cast`/`Self` rows from an item-cast spell: **one row per casting item, named after the item** (a client knows which item it is using; MegaMud links by item name). If the same spell is also player-castable, the spell-name row is emitted as well.
- `Self` rows that only mean "my last action failed" (ConfuseMsg text that is not also the spell's status text): no name; one row per distinct text across the whole realm, `Effects = Fail`.
- `Hit`, `HitOther`, `Trap`, `TrapFail`: no name. `Death`: monster name.

## R2.5 Tokens and substitution

- `{source}` replaces `{caster}` (the caster or attacking monster, as printed).
- `{spell}` is gone: the spell's name is substituted literally, so "You fire a magic missile at {target} for {dmg} damage!" matches the game text.
- `{target}` is substituted with **nothing** when the spell's target type is an area/room/party type (stock: 3, 9-13; "greater healing rain" becomes "You cast greater healing rain on your party, healing {dmg} damage!"). It stays `{target}` for single-target spells.
- `{dmg}`, `{monster}`, `{attacker}` unchanged. `Death` lines map a stray `%s` to `{monster}`.
- Argument order follows the engine selected for the export: stock order as in 2.2 when "For GreaterMUD Engine" is off; when it is on, line 2 is always `{source}`, spell, `{dmg}` and line 1 with `MsgStyle` bit 0 set is `{target}`, `{dmg}` (Paradigm `Spell.cs:1242-1300`). Remaining `{?}` cases are data bugs and stay logged.

## R2.6 Effects

Vocabulary: `Poisoned Confused Blinded Held Fear Mute Sleep Damage DamageOverTime Drain Heal HealOverTime HPRegen ManaRegen ManaHeal ManaSteal DamageShield Cure Fail RoomSpell Trap Death` (no `Timed`). `Fail` is added to a `Self` row whose text is the spell's ConfuseMsg line 1; when that text equals the status text (stunned), the status row simply gains `Fail` and no second row is written.

## R2.7 Hard-coded (never exported) formats, applied after substitution

1. `^You cast <spell> (on|at|upon) ... {dmg} (damage|healing|hit points)` - your own standard cast line.
2. `^{source} casts <spell> (on|at|upon) you ... {dmg} damage` - standard incoming cast line.
3. `^You are ... for {dmg} damage!$` and `^You take {dmg} damage` - standard incoming damage lines.
4. `^{target} ...{dmg}... damage!?$` - third-party observation of damage/heal in any wording ("{target} takes {dmg} fire damage!", "{target} is struck by a dark force for {dmg} damage!"); likewise `^{attacker} ...{dmg}... damage` (shield owner line).
5. `^(The |An? )?{monster} <one word> you for {dmg} damage!$` - standard monster hit on me.
6. `^(The |An? )?{monster} ... {target} for {dmg} damage!$` - monster hit on someone else in the standard "... for N damage" shape, any verb phrase (proposed; see question 2).
7. Cast lines without `{dmg}` (the status line carries the information).

The consumer doc gets a new section listing the formats clients must implement themselves: everything in `C:\Users\synta\Downloads\message details from megamud.txt` (damage, misses, outgoing damage, backstab, engagement, death/exp, cast success/fail, healing cast line, poison flags, wear-off keywords, rest/meditate, light levels) plus the seven patterns above.

## R2.8 Dedupe

Key `Kind|Name|Msg|EndMsg|Effects`; nameless rows collapse across the realm by `Kind|Msg|EndMsg|Effects`. Expected effect on the test realm: the 67 `Fail` rows become about 20, the 433 `Target` + 239 `Self` rows shrink to the non-standard remainder (rough estimate 250-300 `Cast`/`Self` damage lines), status rows stay at ~520, `Hit`/`HitOther` drop to the multi-word-verb lines that are not in the "... for N damage" shape.

## R2.9 Code changes

- `modMMEMessages.bas`: item pass (abilities 42/43/114 -> two dictionaries: spell->item names, spell->learnable); spell pass uses `MageryA`, `Target`, the engine flag and the dictionaries; new kind/name/effect rules; `{spell}` substitution by name; `Fail` merge; drop Duration; `{source}`; Paradigm argument order when the GreaterMUD checkbox is on (`frmMME_Export.chkLegit(1).Value`).
- `frmMME_Export.frm`: `CreateTables` drops the `Duration` column; nothing else.
- `docs/mme_export_notes.txt`: rewrite the Messages section for the new kinds/tokens, add the hard-coded formats section. `docs/verify-mme-messages.ps1`: new column set, new spot checks ("dark force" has no `Cast` row and its "You are struck..." line is absent because it is standard; "greater healing rain" -> "on your party"; "You fumble in confusion!" exactly once, nameless, `Fail`).
- `PLAN`/`README` updated.

## R2.10 Questions before implementing

1. Kinds `Cast / Self / Hit / HitOther / Death / Trap / TrapFail` as above, or fold `Hit`/`HitOther`/`Trap` into `Self`/`Other` with the monster/trap nature carried only by `Effects`?
2. Pattern 6: treat any "{monster} ... {target} for {dmg} damage!" as standard (export only odd shapes such as "{target} takes {dmg} damage from the venom!"), or keep the single-verb rule for `HitOther` too?
3. Item-cast spells: rows named after each casting item, plus a spell-name row when the spell is also castable by players - correct? (Alternative: item names only.)
4. Line 2 without `{dmg}` and with a DescMsg (e.g. "Poison burns through your veins!" for "bites", whose status line is "You feel ill.") is currently skipped because the status line follows it. Keep that, or export both?
5. `Death` rows: 1,481 on this realm. Keep all, or only monsters whose death text is not "<name> ..." boilerplate?
6. Argument order by engine checkbox (R2.5) - acceptable, or always use Paradigm order for your exports?

## R2.11 Answers (2026-10-18)

1. Kinds reduce to `Cast`, `Self`, `Other`. Monster hits on me become `Self` with `Effects = Damage,Monster`; hits on others become `Other` with `Damage,Monster`; death texts become `Other` with `Death`; trap trigger and disarm-fail lines become `Self` with `Damage,Trap`.
2. Any "{source} ... {target} for {dmg} damage!" line is standard and not exported (any verb phrase).
3. Item-cast spells: one row per casting item name, plus the spell-name row when players can also cast the spell, except when the item and spell names are identical (then one row).
4. A line 2 without `{dmg}` stays skipped when the spell has a DescMsg.
5. Death texts only for monsters with `RegenTime > 0` or `GameLimit > 0`.
6. Pending; see below.
7. `{monster}` is also replaced by `{source}`. Token set: `{source} {target} {dmg} {attacker}`.

Question 6, evidence: the data is identical for both engines, but the engines render it differently for one field. Stock tests `MsgStyle And 1` and, when set, passes only (target, value) to line 1 and only (value) to line 2. Paradigm tests `MessageStyle != 1` (`Spell.cs:1242, 1266`), so only the exact value 1 selects the short form, and even then line 2 still receives (caster, spell, value). On this realm `MsgStyle` is 0 for 857 spells, 1 for 442, 32 for 109, 33 for 20 and 114 for 1. The 130 spells with 32/33/114 are the ones that differ: stock would print "%s fires a %s at you" with missing arguments for value 33; Paradigm prints it normally. With the GreaterMUD checkbox on, the export follows Paradigm's rendering; off, the stock rendering.

## R2.12 Second test export (2026-10-18)

- Colour codes embedded in message text (`ESC[1;31m` ... `ESC[0m`) are stripped before normalization (`StripControl`); other control characters are dropped.
- `Self` rows are named only when the player can be the one affected by their own spell or item: target types 0 User, 1 Self, 2 SelfOrUser, 6 Any, 13 FullPartyArea (Paradigm `SpellTargetType`), and the spell is player-castable or item-cast. Status and incoming lines of enemy-targeted spells (4, 8, 11, 12 and the rest) are realm-wide lines: nameless, one row per distinct text ("You are flat on your back!" once instead of 13 weapon rows; "Lightning strikes you for {dmg} damage!" once instead of 8).
- `Cast` rows keep their names (they confirm the player's own action).
- Verification script: Jet rejects `AS N`; aliases are `Cnt`; the duplicate check runs in PowerShell; spot checks updated for nameless hostile-spell rows.

## R2.13 Third round of feedback (2026-10-18)

- Every `Self` and `Other` row is unique by `Kind|Msg|EndMsg|Effects`; the first name found is kept (spell names before item names). `Cast` rows stay unique per name because they confirm the player's own action.
- Any incoming line containing "you for {dmg} damage" is a standard damage attack and is not exported (spell line 2, shield lines and monster hit lines alike).

## R2.14 Fourth round of feedback (2026-10-18)

- Rows are accumulated in memory and written by a finalize pass. Key = kind + Msg + EndMsg (Cast rows also by name); the same line from several sources is one row with the union of their Effects.
- A row with no source name (realm-wide line, or a line shared by differently named sources) takes its own Msg text as its Name; Name is Text 100 and never empty.
- A Self line that is the "you"/"your" form of a Cast or Other line containing {target} is dropped; its effects merge into the {target} row. Clients accept "you"/"your" for {target} and treat such a line as being about themselves.
- Death text requires regen time or game limit **and** at least 101 experience (raised from "more than 1" on request).

## R2.15 Spell-name association (2026-10-19, branch 261018-messages-fix1)

Reported: on a stock v1.11p export, the row "You feel resistant to cold!" / "The effects of resist cold wear off!" was named after its text, so a client casting resist cold (spell 6, learnable) had no row to look up by spell name.

Cause: the R2.13/R2.14 collapse was implemented as one row per Kind|Msg|EndMsg and blanked the name when a second, differently named source printed the same line. DescMsg 8526 is shared by resist cold (6, 29) and ice shield (1269, 1379). Ice shield has a magery type but nobody can learn it, and "magery type" was the player-castable test. Realm-wide, 41 status texts of learnable spells were shared with a differently named spell: bless/chant, speed, regeneration, frenzy/mass frenzy, every song pair, holy aura/protection from evil and others. Self rows that a spell and its casting items both printed lost their names for the same reason.

Changes:
- Every player-castable spell and every item that casts a spell gets its own Self rows under its own name. Rows collapse only when Kind, Name, Msg and EndMsg are all the same (effects merged); this is the rule the user meant in R2.13. Nameless lines (monster-only or hostile-spell sources, hits, traps) still collapse by text. A first attempt joined names with "|" into one row; the user rejected that, and Name stays a single name in Text 100.
- Player-castable = marked Learnable by the export's cross-referencing (books, trainers, textblocks, NPC greets, items), or taught by an item (ability 42). The magery-type test is only the fallback when no spell is marked Learnable, which happens in an "Export Only" run that re-exported spells without cross-referencing. The messages pass now runs after LocateRecords so the flags exist.
- A nameless line with the same text as a named row (a monster-only spell sharing a player spell's status text) stays a separate, text-named row. The user confirmed this on 2026-10-19.
- Death rows keep the old rule: one row per text, the name dropped when monsters differ.
- The you-form drop applies only to nameless Self rows, so it never removes a spell's name.
- verify-mme-messages.ps1 checks that every learnable friendly spell with an "effects of <name> wear" line has a row with exactly that Name, that no Name holds a "|" list, and spot-checks resist cold, bless and the absence of an "ice shield" row.

## R2.16 Stock MegaMud audit gaps (2026-10-19)

Audit: every record of the stock MegaMud MESSAGES.md was matched against a v1.11p export, and each miss traced to its message number and referrer in the stock dat files. The full report is docs/megamud-stock-audit.txt, which is not committed. The user approved all four fixes.

- **Cast lines without an amount.** A player or item spell's CastMsgB line 1 is now a Cast row even without {dmg}. Standard "You cast/invoke/sing ..." lines are still skipped. Examples: "A cool wind blows throughout the room!" (black wind), "You rub your jade amulet!". This replaces R2.7 rule 7. About 200 rows on stock.
- **Start lines.** StartMsg (ability 120) line 1 is printed to the caster once the spell lands (Paradigm Spell.cs), with every %s = the target. It becomes a Cast row only when the cast line is empty or standard: annointed hands "You lay hands on {target}.", mass frenzy, rejuvinating field, burning aura and others. 15 rows on stock.
- **Item damage shields.** Item ability 137 (ShockMsg) gets a Self row per item name for line 1 only, with Damage,DamageShield, e.g. "The shield spike stabs {attacker} for {dmg} damage!". Line 2 is what the wearer's attacker sees, so it is not exported. 8 rows on stock.
- **Textblock, cast-exit and spell-trap spells.** The player is the caster (Paradigm TextBlockPart "cast", CastExit, SpellTrapExit), so the player sees CastMsgB line 1. For spells not cast by players or items, that line is a nameless Self row with the spell's effects, plus Trap for spell traps. It is written only when the spell has an effect (RoomSpell alone does not count), the line is not standard, and the target type is not monster (4) or item (7). Examples: "You suffer in the desert heat... you need water, soon!", "A gout of flame belches from the pipe, scorching you with fire!", "The healer casts minor healing on you!". 35 rows on stock. Textblock casts come from the Spells table's "Casted By" (passed in by the form). Exit spells come from the room pass: type 22 Para1/Para2 and type 24 Para1.
- **Left out on purpose:** chase, room sounds and monster entrances (flavor); standard forms; incoming poison lines whose status line follows (R2.10 Q4: Paradigm prints DescMsg line 3 right after line 2); monster-only and unused spells; leftover unreferenced messages; and MegaMud typos.
- A simulation of these rules on the stock data, re-run through the audit, leaves no player or item spell line missing.

## R2.17 Review of the missing-message list (2026-10-19)

The user annotated docs/megamud-missing-from-export.txt (not committed). Decisions:

- **Player and item cast lines are always exported.** Every player-castable spell and casting item gets its CastMsgB line 1 as a Cast row under its own name, even in a standard form ("You cast agony on {target} for {dmg} damage!", "{target} takes {dmg} damage from the venom!"). The start-line fallback (R2.16) still applies when that line is empty or in a standard form, so such spells get both rows. About 170 more rows on stock. The verification script exempts Cast rows from the standard-form checks.
- **Incoming line 2 without an amount** stays out when the spell's status message has both a status text (line 3, printed right after line 2) and a wear-off text (line 1). The user's rule: keep excluding where a means of detecting application and wear-off already exists. When either text is missing, line 2 is exported like the no-DescMsg case. That is 12 spells on stock, e.g. bane dart "{source} hurls a bane dart at you!". Bites, flay, freezing blizzard and way of the cobra keep their status and wear-off rows and stay excluded.
- **Static rows (realm-independent, from the stock MegaMud file, in the stock game's exact wording):** 78 chase lines (Kind Other, Effects Chase, no follow command, per the user) and 29 monster entrances (Kind Other, Effects CheckRoom), de-duplicated.
- **Engine strings** "You have N lives left.", "You feel your life-force ebbing." and "You look around stupidly and do nothing!" are hard-coded in the engine (wcc-dll check_kill_user, load_player, check_confusion). Per the user, they go only in the notes' standard-formats list.
- **Verified "not used" lines.** Spell 795 (constriction) prints "You are caught in the snakes coils." (exported as a Fail row) and "You are caught in the snake's coils." / "You break free of the coils!" (status row). MegaMud's "a snakes coils" and "The constrictor releases its grasp." are not in the stock data. Textblocks reference 544 messages through message, checkitem, failitem, minlevel, maxlevel, needmonster, nomonsters, price, addlife and checklives. Of the "unused" list, only the winch (1983) and pyramid doors (2083) lines are textblock messages. The rest are referenced by nothing. Lines with only small wording differences from MegaMud are in the export under the game's wording: illusionary attackers, ice storm, net, death dog.
- Simulated on stock and re-audited: 502 of 612 MegaMud records match, up from 369. What remains is room sounds, standard incoming lines, room-view lines, monster-only spells, unused messages, MegaMud-only text and the user-accepted monster death texts.

## R2.18 Review of PRs 24-26 (2026-10-19, branch 261019-export-review)

- **Weapon verbs were gated on the weapon class.** `Itemrec.Weapon` is the weapon class (0 = 1H Blunt, 1 = 2H Blunt, 2 = 1H Sharp, 3 = 2H Sharp), so `Weapon > 0` dropped the verbs of every one-handed blunt weapon (86 on the stock-ish sample: mace, club, warhammer, whip...) and gave verbs to 4 non-weapons with a non-zero class. The gate is now the item type (`Itemrec.Type = 1`, Weapon). The verify script's non-weapon check used the same wrong column (`WeaponType=0`); it now tests `ItemType<>1` and also requires verbs on some 1H blunt weapon. Verb text is passed through `StripControl` like the Messages lines.
- **Death-text gate used the base experience.** On v1.11j+ data a monster gives `Experience * ExpMulti`; the gate now uses that product (a multiplier of 0 or 1 leaves the base). Stock v1.11p uses multipliers: healer and ferryman (5 x 100), cave bear (100 x 3), Jorah (5 x 23) and huge gruesome creation (50 x 4) now pass the gate, and the stock export grows from 1,409 to 1,412 rows (death texts 210 -> 213).
- **Verify script vs Titles.** The optional schema diff (`-Old`) now allows both `Messages` and `Titles` as new tables (the old test joined hashtable keys, whose order is arbitrary) and skips their indexes; a new section checks the Titles columns, `pkTitles`, one row per class, and that every Titles string is contiguous `<first>-<last>:` ranges from level 1 with no colour codes.
- **Textblock-cast spells no longer depend on a truncated field alone.** `Casted By` is cut at 250 characters, and monsters, rooms and items append to it before textblocks do, so a spell cast by many monsters could lose its `Textblock #` entry and its self-cast row. The cross-referencing now also records every textblock `cast` in a dictionary that `TextblockCastSpells` merges with the `Casted By` scan (the scan still covers "Export Only" updates, which do not cross-reference).
- **Item editor message filter** now also matches item abilities 101/115/120/137 (137 = item damage shields, exported since R2.16), as the spell editor's filter does.
- `docs/megamud-messages-attribution.ps1` takes its paths as parameters instead of hard-coded local paths.

## R2.19 MegaMMUD findings (2026-12-09, branch 261209-messages-work)

Source: `MME_MESSAGES_NMR_FINDINGS.md` in the MegaMud2 repo (2026-12-06 to 12-09), written while MegaMMUD imported exports of stock v1.11p, Paradigm 1.9.1 and Euphoria MudRev. Finding numbers below are that file's.

Changed:

- **Realm-wide rows keep only the effects every source shares (1.1).** A nameless row that several spells print used to carry the union of their effects: "You feel unlucky!" (curse) carried Held and Mute because wrathful curse prints the same line. Such a row now keeps the effects common to all its sources, plus the markers of any of them (`Fail`, `Trap`, `Disarm`, `Monster`, `Death`: what kind of line it is, not what it does; `Chase` and `CheckRoom` too until their rows were dropped, below). Rows with a spell or an item name still combine their own effects. The "you" duplicates of FinalizeRows still merge by union.
- **The sign of an ability counts (1.2).** As GreaterMUD applies them (`Spell.cs`, `Player.cs`, values of all slots added up): Heal (18) below 0 is `Damage`/`DamageOverTime`; Damage (1, 17) below 0 is `Heal`/`HealOverTime` (a negative fixed damage heals); HPRegen (123) and ManaRgn (145) give their word only above 0; HealMana (150) below 0 gets no word. BlindUser (107) blinds at any value, 0 included (`ActionFigure.Blind`), so it is unchanged.
- **A `%s` never prints a number (1.3).** `{dmg}` in an argument list is the amount as a number, which only a `%d` prints; a `%s` in its place is now `{?}` (logged) instead of `{dmg}`: "{dmg} raises their necklace and invokes its power!" was a short-form line 2 whose `%s` took the amount. Monster hit line 2, which receives the amount as text, passes the internal token `{dmg:s}`, written as `{dmg}`.
- **Lines with no text of their own are skipped (1.3).** A raw line of placeholders and punctuation only ("%s %s %d", spell #988's "evil random {target} {dmg}") gives no row.
- **Monster hit line 2 is read whatever line 1 was (1.8)**, and a hit whose two lines are the same text (no `{target}`) is one `Other` row instead of a `Self` and an `Other` row with the same text (1.4); none when the text is standard as a line 1.
- **`Disarm` on failed-disarm trap lines (6.3, 7.1 item 1).** Para4 on exit type 9; on type 24 Para3 for the stock engine and Para4 for GreaterMUD (`TrapExit` / `SpellTrapExit`: Para3 `messages`, Para4 `failMessages`), chosen by the "For GreaterMUD Engine" box. Effects `Damage,Trap,Disarm`.
- **Kai spells (2.1).** Like MME, a spell with magery 5 and a level counts as player-castable unless "Disable Kai Auto-Learning" is checked, so stock's way of the swan (#36) to #40 get their Cast rows.
- **Cuts (1.9).** A value cut to 100 characters moves back before a token instead of ending in "{dm". A line break inside a message line keeps the first part with text (logged once).
- **Weapon verbs (6.1 item 3).** An alternative written with its target placeholder ("shoot an arrow at %s but miss", Paradigm items 1907 and 1913) is cut before it.
- **Docs.** `UseCode` is stable only within one export file (new exports make codes afresh); trap line 1 `%d` is `{dmg}`; GreaterMUD prints a poison's status line on each tick; an EndCast of 0 casts the spell numbered by the rolled value, which NMR does not follow (2.1); the MegaMud handoff maps only `Disarm` trap rows to `ME_FAILED`. The verify script checks the new rules and allows kai rows.

Not changed:

- **Rows with only a wear-off line (1.5)**: they still tell a client an effect ended.
- **1.9 "you" duplicates**: the merge into the first `{target}` twin was not seen to go wrong.
- **Data, not export**: Paradigm verbs without the third-person "s" (6.1 item 2), the MudRev fail line that reads like a cast line (6.6), `rotten eye` / `bubbling blue potion` (6.5). `AttName` is cut at 49 characters to fit its 50-character column (6.1 item 4). Part 6.7 is about other tables and was observation only.

Owner decisions (2026-12-10), implemented the same day:

- **One `UseCode` per item (6.2, 7.1 item 2).** Items with the same name get different codes; codes are owned by item number, the lower-numbered item keeps the natural code, and updating an export keeps an item's code while its name is unchanged. Details: `PLAN-mme-item-uses.md` R2.11.
- **P3 and P6 anchored to the one-verb shape (1.7; replaces R2.11 answer 2; undone by R2.20).** P3's third form is now `^(The |An? )?\{source\} [a-z-]+ you for \{dmg\} damage!?$` and P6 is `^(The |An? )?\{source\} [a-z-]+ \{target\} for \{dmg\} damage!?$`, so a line a client cannot split into source, verb and target is exported: "Lightning strikes you for {dmg} damage!", "The {source} darts forward and bites {target} for {dmg} damage!".
- **Removals of 7.2, all three.** (a) A player or item spell's cast line 1 without `{dmg}` that matches P7 and names the spell itself anywhere after the verb (case-insensitive) gets no Cast row; it still counts as standard, so the start line is exported (`SpellCastRow`). (b) The 107 static rows (78 chase, 29 monster entrances, `ExportStaticRows`) are gone, and `Chase` / `CheckRoom` with them. (c) `Items.UseSpells` / `HitSpells` are no longer created or filled; updating an export that has them blanks them.
- **Format additions offered** (a role column, Part 3 item 1 / findings 1.6 and 1.4; Monster numbers on Death rows and the death gate, 2.2 item 5; room lines, 2.2 items 1-4; `MissVerbsOther`, 6.1 item 1; the one-target line of area spells, 6.4): none for now.
- **Finding 1.8** is covered by the `MonsterHitRows` change above (line 2 read whatever line 1 was).
- **A `{dmg}` in a line's first or second word is logged (1.3, `LogDmgAsName`).** There the game usually prints a name. The lines 1.3 lists came from a `%s` and are now `{?}`, which is logged already, so this catches a `%d` a realm put where a name belongs. One log line per text, with the source and the raw line. On the exports MegaMMUD measured (made before the `%s` change) the rule matched 7 v1.11p rows, 8 MudRev rows and none on Paradigm, with no line where `{dmg}` was the amount; a name later in a line ("...scorching {dmg} with fire!") is not caught.
- Docs updated: both handoffs, `docs/mme_export_notes.txt`, `PLAN-mme-item-uses.md`, and the verify script. Not run yet: a build and export with these changes, and the verify script against it.

## R2.20 MegaMMUD findings Part 8 (2026-12-10, branch 261209-messages-work)

Source: Part 8 of `MME_MESSAGES_NMR_FINDINGS.md` (MegaMud2 repo), written after MegaMMUD imported the three samples exported on 2026-12-10 (stock v1.11p, Paradigm 1.9.1 for GreaterMUD, Euphoria MudRev). Item numbers are Part 8.2's.

Changed:

- **P3 and P6 back as they were before 2026-12-10 (item 1; owner decision).** `you for {dmg} damage` and `{target} for {dmg} damage` anywhere in a line are standard again (`mReP3`, `mReP6`), which takes R2.11 answer 2 back. The anchored forms exported 205 / 471 / 249 rows (MegaMMUD's count) that a client reads by the names it knows and MegaMMUD never read. The 2026-12-09 `MonsterHitRows` change stays: a monster's line 2 is read whatever its line 1 was, so the odd-shaped lines with no `{target}` right before "for" ("The {source} leaps on {target} and chomps him for {dmg} damage!", 11 / 36 / 11) are still exported. Rows per Kind, worked out from the 2026-12-10 exports by applying the old filters where the export applies them, and matched exactly by the exports made with this change:

  | Kind | v1.11p before / after | Paradigm before / after | MudRev before / after |
  |---|---|---|---|
  | Cast | 314 / 314 | 396 / 396 | 571 / 571 |
  | Self | 606 / 464 | 917 / 670 | 843 / 659 |
  | Other | 387 / 321 | 907 / 677 | 496 / 426 |
  | Total | 1,307 / 1,099 | 2,220 / 1,743 | 1,910 / 1,656 |

  Dropped from Self: spell lines on me 130 / 203 / 169, monster hits on me 11 / 42 / 11, shield lines 1 / 2 / 4; from Other: monster hits on another 66 / 230 / 70. No start line comes back with the revert, and the regeneration change below adds no row. An incoming line whose spell has a status ability but no status line of its own is still kept when it matches P3 (`SpellIncomingRow`); none of the dropped lines was one (ray of petrification #1373, below, has its own status line).
- **HPRegen (123) / ManaRgn (145) of 0 on the stock engine (item 2).** The stock engine (`syntax53/wccmmud-decompile`, `analysis/decomp/decomp_0043cd0a.c`) gives a slot with value 0 the spell's rolled value. `update_dynamic_stats` adds `AbilityB` when it is not 0 and otherwise the value stored when the spell was cast (`update_dynamic_with_ability(param_1, AbilityA, *(short *)(param_1 + 0x54 + iVar6 * 2))`), `add_cast_spell_to_user` stores the rolled value there (`pUVar1->SpellValue[iVar2] = (short)param_4;`), and `update_dynamic_with_ability` adds it for 0x7b (123) and 0x91 (145). `cast_user_target` rolls it as `Min + MinIncrease * lvl / LVLSMinIncr` to `Max + MaxIncrease * lvl / LVLSMaxIncr`, the level capped by `LevelCap` when it is 1 or more. `get_user_ability_value` and `perform_routine_spell_player_upkeep` do the same for a 0. So on an export made without "For GreaterMUD Engine" a 0 now counts the range: new `SpellRegenGives` gives the word when the summed value is above 0, or when a slot is 0 and the top of the range with its level increase (no cap: unbounded) is above 0. A range that reaches from below 0 to above 0 (mana flux #406, -100 to 150) gets the word: owner's choice, "any chance of a gain". GreaterMUD exports keep 0 = nothing. Spells with a value of 0 on 123 / 145: v1.11p 123 positive 4, negative 2; 145 positive 5, negative 5, both ways 7; MudRev 123 positive 7, negative 2; 145 positive 8, negative 7, both ways 8.
- **`docs/MEGAMUD_MME_MESSAGES_HANDOFF.md` cut down (item 5)** to what is still true and particular to MegaMud: what MegaMMUD reported it uses (8.2 item 5, nothing more), detecting the export, the NMR facts an import depends on, the dated changes, and checks. MegaMMUD's `MME_MESSAGES_PLAN.md` and `ITEMUSE_HANDOFF.md` are the authority for the rest; the proposal to copy a spell's rows under item names is gone.
- **No `Disarm` on a line that is also a trigger line (item 3; owner decision, 2026-12-10).** A failed-disarm row whose text some trap also prints when it fires on the mover loses `Disarm` (`TrapRow` notes the trigger texts in `mdictTrapTrigger`, `DropTriggerDisarm` runs after the room pass), because the row alone cannot tell the two apart and a client that just sent a disarm reads the failure from its own command. Counted on raw data with each exit's own rule (types 9 and 24; type 24 swapped on the stock engine). v1.11p: 38 trap texts, 17 `Disarm`, 3 also a trigger line. MudRev: the same 3 of 17. Paradigm (GreaterMUD rule): 7 of 22. The three on every realm: "An arrow shoots out of the wall and strikes you!" (messages 1739 trigger / 1740 fail, same text, on the same exits), "Spikes jut out and stab you as you trigger the trap!" (1088: trigger on 4 exits, fail on 2), "You trip a hidden wire, and a huge spear shoots out and stabs you!" (1089: trigger on 36 exits, fail on 4). Paradigm adds "As you fiddle with the wire, large stones pound down on you from above!" (763) and "You trip on a wire, and a shower of large rocks pound down on you!" (762), because exit 17/3429 holds them the other way round from the 10 other exits; and "You try and disarm the trap, but trigger it!" (546) and "Blow darts shoot out from the walls, piercing you!" (2618), because Paradigm's 21 spell traps keep the stock Para3 / Para4 order while GreaterMUD reads Para3 as the trigger. `Disarm` rows after it: 14 / 15 / 14. Trap rows stay 38 / 46 / 39. No new word for "either": that would add content.
- **Verify script.** The standard-form check had never run: its query aliased `[Msg]` as `Text`, a Jet reserved word, so it failed silently and checked nothing. Now `MsgText`, with a failure when the rows cannot be read. It takes the old P3 / P6 back, exempts Self rows with a status word (the rule above), and the magic missile, lightning and lashworm checks expect no row again. The sign check follows `SpellRegenGives` (`Info.Legit` = 2 for GreaterMUD). The arrow trap check expects `Damage,Trap` without `Disarm` (its trigger and fail lines are the same text, item 3).

Not changed:

- **Placeholders that look wrong (item 4): all realm data, NMR's argument lists match both engines.** The stock engine's `display_spell_success` passes, long form, line 1 (spell, target, value), line 2 (caster, spell, value), line 3 (caster, spell, target, value); short form, line 1 (target, value), line 2 (value), line 3 (target, value); a DescMsg line 3 is printed with no arguments (monster casts, `decomp_00424361.c`, the same). GreaterMUD's `Spell.cs` fills the same order and sends `DescMessage.Line3` as it is. Case by case:
  - "{?} fires a {?} at you for {dmg} damage!": message line 2 "%s fires a %s at you for %d damage!" on short-form spells (v1.11p ray of petrification #1373, message 3242; MudRev energy beam #1063 and acid jet #1433, message 8499). Short line 2 passes only the value. Data. Now standard: drops on both.
  - "You fire a {target} at {?} for {dmg} damage!" (MudRev #1063, #1433, message 8499 line 1): short line 1 is (target, value). Data; a Cast row, stays.
  - Not in Part 8's list, the same kind: MudRev "{?} laughs raucously at you, causing your ears to bleed for {dmg} damage!" (message 10234 line 2 of raucous laughter #1713, short form: line 2 gets only the value). Data; not standard ("bleed for"), stays.
  - "An {source} shoots out and rots you for {dmg} damage!": message 2869 line 2 of unholy light #1010 (long form). Long line 2 starts with the caster, so the game prints "An <caster> shoots out..."; the wording is the realm's. Now standard: drops.
  - "A blazing inferno sears {?}you for {dmg} damage!" (MudRev message 124 line 2, blazing inferno #159, ruby-encrusted fire #1265, short form): line 2 gets only the value. Data. Now standard: drops.
  - "{?} pulls their cloak tight about themself, blinding you!" (MudRev message 2522 line 3, the DescMsg of inquisitor's cloak #860): printed with no arguments. Data.
  - Paradigm "A haunting, mournful song fills {?} with despair!" (message 4139 line 3, DescMsg of despair #5273) and "{?}'s dissolve flesh leaves them in agony!" (message 10255 line 3, DescMsg of dissolve #5824): printed with no arguments. Data.
  - "Ths {source} rips {target} for {dmg} damage!" (message 8352 line 2, wild dog monsters): the realm's typo, and the arguments fit. Now standard (P6): drops, as does "Ths {source} crushes {target} with its incredible bulk for {dmg} damage!".
- **Outside Part 8, not changed:** Damage (1, 17), Heal (18) and HealMana (150) with a value of 0 also take the rolled range on the stock engine, while the export reads 0 as positive (`ManaHeal` on bane dart #846, mana dead #1138, magebind #69, whose range is negative). Left for the owner.
- Docs updated: both handoffs, `docs/mme_export_notes.txt`, the verify script.

Checked on the exports made with this change (2026-12-10, `MegaMud2\mme_dats`): rows per Kind exactly as in the table above; `Disarm` 14 / 15 / 14, trap rows 38 / 46 / 39 (MudRev's 39th is the self-cast line of sawblade trap #626, a spell trap, which carries `Trap` as all spell-trap self-cast rows do); `{?}` rows 0 / 2 / 4, all listed above; on v1.11p the regeneration change gives `HPRegen` / `ManaRegen` to 13 more spells (song of life #269, mana flux #406, arcane tome incantation #449, rosewood rod #674, nature tap #854, heros tabard #859, folds of worship #862, leafwoven cloak #868, peasant cloak #870, earthbind #1112, bone necklace #1249, serenity #1377, profane link #1378) and to the realm-wide "You are affected by a mana flux!". The verify script passes on v1.11p. Its standard-form check applied P5 / P6 to every row and flagged MudRev's sawblade trap line ("... rips {target} for {dmg} damage!"); it now applies them only to `Monster` rows, as the export does. The remaining failures are stock spot checks that do not hold on those realms (Paradigm: bane dart; MudRev: ice shield, black wind, class 1 titles).

Closed by MegaMMUD's Part 9 (2026-12-10, sections 9.1 to 9.4 of `MME_MESSAGES_NMR_FINDINGS.md`), with nothing asked of the export: no row, column or word. It confirmed every count above in the three exports, and that the 208 / 477 / 254 rows gone since the morning's export are all "you for {dmg} damage" or "{target} for {dmg} damage" lines it does not read. MegaMMUD now treats any `Trap` row seen in answer to its own disarm command as a failed disarm, and a `Trap` row without `Disarm` as nothing at any other time. Its notes for NMR, and what was done with them:

- The "Trap rows stay 38 / 46 / 38" slip in the `Disarm` paragraph above is corrected to 39.
- `AvgDmg`, `AvgDmgPhys`, `AvgDmgSpell`, `AttTrue%-n` and `ScriptValue` in `Monsters` differ between two exports of the same data (825 / 1,547 / 1,193 monsters; monster 1 5.9 then 6). Expected, not changed. They come from `clsMonsterAttackSim`, a combat simulation with random rolls: it calls `Randomize` (seeded from the clock) and `Rnd` for every attack, hit, dodge, damage and resist roll. With `bDynamicCalc` set, as `CalculateMonsterAvgDmg` sets it, the simulation stops once the average moves by less than 1% between checks, so two runs give slightly different figures. `AttTrue%-n` is the share of the simulated attacks each attack got, and `ScriptValue` is worked out from `AvgDmg`, so both move with it. An importer should not count a change in these columns alone as a changed monster.
- Damage (1, 17), Heal (18) and HealMana (150) of 0: MegaMMUD reads none of those words and does not need them. Left as they are unless the owner says otherwise.
- `docs/MEGAMUD_MME_MESSAGES_HANDOFF.md`: the "Last action failed" line now includes `Trap` rows in answer to MegaMMUD's own disarm (9.3).

## R2.21 MegaMMUD's status-line review (2026-12-11, branch 261209-messages-work)

Input: `MegaMud2/MegaMudSource/MME_MESSAGES_NMR_STATUS_LINES.md`, the 277 stock MegaMud lines that carry a status, checked against the three exports of 2026-12-10 (14 supplied). Every line was traced to the spells that print it, in the raw message and spell records of v1.11p, Paradigm 1.9.1 and Euphoria-MudRev. The verdict for each line, with spell numbers, is in `docs/MME_MESSAGES_STATUS_LINES_REVIEW.md`.

- **Change: a status row of one spell carries its number (section 2).** A Self row with an `EndMsg` that no friendly player or item spell owns is realm-wide (`Spell` 0, named by its text). When exactly one named spell prints it, it now carries that spell's number and name, whatever the spell's target type and whether or not players learn or cast it. A row that several spells print stays realm-wide; its words are the ones all those spells share, so a client may trust them (R2.19 1.1). `SpellStatusRow` passes the spell to `AddRow` as the row's source; `AddRow` marks a realm-wide row whose second source differs; `FinalizeRows` gives the number and name to a row with a single source. A blank-named spell counts as a source but gives no number. In the exports made with this change, 85 / 145 / 102 of the 132 / 205 / 159 realm-wide status rows on v1.11p / Paradigm / MudRev get a number; 47 / 60 / 57 stay realm-wide. **This changes what `Spell` means on those rows**: before, only Cast rows and the rows of friendly player or item spells had one. Such a spell need not be learnable or item-cast. A hostile spell's status row is still never the caster's: the victim sees it.
- **The 39 to 14 drop (item 2) is R2.19 1.1** (commit e4871b4, at MegaMMUD's request): a realm-wide row keeps only the words all its spells share. Intended. "You are enveloped in darkness!" is printed by globe of darkness #440 and darkness #933 (Illuminate -9999, no BlindUser) and blind globe #1033 (BlindUser), so no Blinded under the old reading; with Illuminate -999 or less read as `Blinded` (below) the row has it again. "You are transformed into stone!" keeps Confused,DamageOverTime on v1.11p / Paradigm (four petrification spells, all Confusion 100 and damage); on MudRev #392 has no damage and only flesh to stone #2247 has HoldPerson, so Confused only.
- **Section 1 (55):** no export fault. Most lines pair a status with spells that do something else: the "stunned / paralyzed / unconscious / stone / asleep" spells use Confusion 100, not HoldPerson or Sleep (GreaterMUD: a Confusion roll of 1-100 against the value blocks every command, attack and cast and prints the ConfuseMsg, so 100 is a full stun); darkness spells use Illuminate, not BlindUser (now `Blinded` or `Darkness`, below); "You are fast asleep", "You are too afraid to do that!", "You fumble in confusion!", "You struggle for breath!" and "You are caught in the snakes coils." are ConfuseMsg (fumble) lines, correctly `Fail`; "You are regenerating quickly!" is Heal with a duration, `HealOverTime`. No spell in the three realms has Paralyze (75) or Sleep (170), so `Sleep` is never written. 42 rows behind these lines (over the three realms) get a spell number from the change above.
- **Section 2 (57 entries, 50 lines):** 33 lines get a spell number on at least one realm; 16 are several spells that all carry the word on every realm; "You are freezing" is the same on v1.11p / Paradigm. MudRev "You are freezing cold!" has no shared word: fingers of ice #2241 has duration 0 (and min 472 > max 270), so it is `Damage`, not `DamageOverTime`.
- **Section 3 (1):** "Poison burns through your veins!" is dart poison #694's cast line; its status row is "You feel ill." (Poisoned).
- **Section 4 (113):** 89 are room, exit, textblock or monster text no spell prints (or text not in the data at all); 23 are in the export under the game's wording or left out by an existing rule (incoming lines followed by a status line, R2.10 Q4; standard forms; monster entrances, 7.2; spells nothing casts: ship teleport #1089, Paradigm winch fail #5280); 1 is a gap (decision 3 below).
- **Owner's decisions (2026-12-11), done:**
  1. **`Stunned`**: Confusion (71) of 100 or more, or, with a value of 0, a lowest roll of the base range of 100 or more. Every command, attack and cast fails while it lasts; always with `Confused` (`SpellEffects`, new helper `SpellAbilityRoll`). Status rows that get it, by the 2026-12-10 data: v1.11p 8 ("You are paralyzed!" #249, #327; "You are surrounded by a mirrored sphere!" #308; "You are lulled into a magical slumber!" #372/#1110; "You are transformed into stone!"; "You are afflicted by teleportation sickness!" #435; "You are unconscious." #633; "You are lulled to sleep by a toxic fragerance!" #961), Paradigm 9 (no slumber row; adds "Dark coils constrict your body!" #5777, "You are trapped in temporal stasis!" #5835), MudRev 8 (no mirrored sphere; adds "You are caught in a cocoon!" #1141). "You are stunned!" does not get it: thunderstun #774 rolls 50-60 (also MudRev serenade stun #1725 20, Paradigm song of stunning #274 50-60).
  2. **Illuminate** (13 Illu, 14 RoomIllu, 54 TargetIllu; not Illusion): -999 or less, or with a value of 0 a brightest roll of -999 or less, is `Blinded` (too dark to see is the same end as blind); -998 to -1, or any roll below 0, is the new word **`Darkness`**; a positive value adds light and gets no word. A realm-wide row whose sources are each `Blinded` or `Darkness`, mixed, gets `Darkness` (`CommonEffects`). New `Blinded`: "You are enveloped in darkness!" (all realms; the 39-to-14 line), "An unnatural darkness surrounds you!" (v1.11p, MudRev), "You are caught in a cocoon!" (web #1093/#1141, -999), "A sandstorm surrounds you!" #1310, mirrored sphere #308, Paradigm "You feel wrathfully cursed!" #853 and "You are enveloped in inky darkness!" #5252. New `Darkness`: "You are blind!" / "You can see again!" (blinding spells plus black beam / wave #1066, #1071, #1190), sickly green potion #1131 ("You feel dizzy and weak!", v1.11p, MudRev); on Paradigm also "An unnatural darkness surrounds you!" (nightfall #5114 -500 and gloom #5666 -200 join the two -999 spells), spores #5505, fog #5600, umbral chains #5667, ink blast #5700. Status rows gaining a word in all: 14 / 20 / 13. Not added to `SpellHasStatusAbility`, so no incoming line is newly exported for them.
  3. **EndCast chains of player spells**: `ExpandItemChains` also runs on the learnable spells (those the export marks `Learnable` and those items teach), so a spell they reach through EndCast is player-castable and gets its Cast rows: up to 15 / 15 / 28 spells not otherwise learnable (some already item-cast), e.g. freezing #1015 from blizzard #771, "Icy hail pelts everyone in the room.". Kai spells and the magery-type fallback ("Export Only" without Learnable data) are not followed.
- **Shared rows keep only the words all their spells have (owner, 2026-12-11).** 12 / 15 / 20 shared status rows (26 distinct lines) drop a word some of their spells give, about 15 of them a status word (mostly MudRev spells reusing stock text: mirrored sphere, manacles, petrification, lion's roar; and wrathful curse in "You feel unlucky!"). One row per spell, with each spell's full effects, was considered and rejected: a client cannot tell reliably which spell hit it, and gaze of luck's cards are random. A missed hold or stun shows up anyway as the failure line of the next command.
- **Left as they are (explained to the owner):** MudRev data that leaves shared rows without a word (plague #1056 duration -10, hideous plague #2207 Dmg -10, #143 / #2227 Dmg 0, fingers of ice #2241 duration 0, #5001 duration 1 with damage 0-0); Paradigm's spell traps in the stock Para3/Para4 order (R2.20).
- Docs updated: both handoffs, `docs/mme_export_notes.txt`, the verify script (a status row of one spell may carry a spell no player learns or casts; sand blind's row has its number, "Your legs are paralyzed!" stays realm-wide; `Stunned` on "You are unconscious.", not on "You are deathly afraid!"; `Blinded` on "You are enveloped in darkness!"; no row both `Blinded` and `Darkness`; chains of learnable spells count as learnable).

Checked on the exports made with R2.21 (2026-12-12, `MegaMud2\mme_dats`), against those of 2026-12-10: rows 1,109 / 1,753 / 1,680 on v1.11p / Paradigm / MudRev (Cast 324 / 406 / 594, Self 464 / 670 / 660, Other 321 / 677 / 426). Nothing gone; the only new rows are Cast rows of spells chained from learnable spells, 10 / 10 / 23 (v1.11p and Paradigm: ember #210, elemental lightning / fire / ice #718-#720, thunderstun #774, exalted word #1007, freezing #1015, tainted word #1080, balanced word #1097, nebo secondary #1246; MudRev also earthquake hold #927, drenched in acid #934, suck the life force #1501, serenade stun #1725, #2071, deafening blast stun #2075, elemental #2114-#2117, shockwave stun #2193, #2254, #2256), plus on MudRev the named status row of lunar beam blind #1049 (target self or single, chained from lunar beam #1042). Status rows with a spell number 143 / 194 / 262 before, 228 / 339 / 365 now. `Stunned` on 10 / 12 / 15 rows (8 / 9 / 8 status rows, the rest Cast rows), `Darkness` on 3 / 8 / 3 (2 / 6 / 2 status rows), `Blinded` on 24 / 26 / 31 (was 17 / 17 / 24). Every status row came out as the scan predicted except "You are silenced!" on v1.11p, which keeps `Spell` 0: mute #68 prints it too (#68's record was unreadable in the scan's own dump of the dats, not in the export). The verify script passes every R2.21 check on all three; the remaining failures are the stock spot checks known not to hold on those realms (Paradigm: bane dart; MudRev: ice shield, black wind, class 1 titles).

## R2.22 Codex review of PR #49 (2026-12-12)

Codex reviewed PR #49 (`261209-messages-work` into `v184`) and left five comments. All five were checked against the code and the raw data of the three realms and are fixed; only the second changes the exports made so far.

- **A shared status line keeps `Spell` 0 when a spell's own row prints it too.** R2.21 counted only the spells behind the realm-wide row. A friendly player or item spell has its own row (`Self#spell`), so when it and one monster or hostile spell print the same status and wear-off lines, the realm-wide row seemed to have one source and took the monster spell's number: "You feel lucky!" is bless's and chant's row, yet the realm-wide row became dark blessing #759. `FinalizeRows` now notes the `Msg` / `EndMsg` of every status row that has a spell and gives no number to a realm-wide row with the same lines. On the 2026-12-12 exports 7 / 11 / 18 rows go back to `Spell` 0 on v1.11p / Paradigm / MudRev, so 78 / 134 / 84 numbered rows and 54 / 71 / 75 at 0. None of them is a line of MegaMMUD's status-line review.
- **A standard cast line names the spell only as a whole word.** `SpellCastRow` dropped a "You cast/invoke/sing ..." line holding `" " & name` anywhere, so a spell named "heal" would lose "You invoke healing energy!". New `HasWord` requires no letter or digit on either side. Codex suggested matching the name right after the verb; that would also drop lines such as "You sing the song of ..." from the check, so the whole-word test is the smaller change. No line in the three realms changes: in every standard cast line the name comes through `%s`.
- **Regeneration of 0 is counted net.** On the stock engine each slot of 0 adds the rolled value to the fixed slots, so `SpellRegenGives` now tests the fixed sum plus the top of the range once per slot of 0 (no level cap: still a gain). Before, a fixed -10 and a slot of 0 rolling 1-5 got `HPRegen` though it always drains, and a fixed +5 with a slot of 0 rolling below -5 got it too. GreaterMUD is unchanged (0 adds nothing). No spell in the three realms mixes a slot of 0 with a fixed slot of the same ability, so no row changes.
- **The incoming-line fallback reads the status lines as the status row does.** `SpellIncomingRow` keeps the amount-free incoming line when the status message lacks a status or a wear-off text; it tested the raw lines, so a line of placeholders only (`%s`), which normalizes to nothing, counted as text and the line was dropped. It now tests the normalized lines. No such line in the three realms.
- **Item use codes**: see `PLAN-mme-item-uses.md` (retained rows of deleted items no longer share a code).
