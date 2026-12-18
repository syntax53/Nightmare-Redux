# MME Messages and item columns: notes for MegaMud (from Nightmare Redux)

Status: rewritten 2026-12-10 (NMR 1.8.4, `PLAN-mme-messages-export.md` R2.20), after MegaMMUD's
`MME_MESSAGES_NMR_FINDINGS.md` Part 8; R2.21 added 2026-12-11. The earlier version described a MegaMud that imported none of this
and proposed copying a spell's rows under item names; MegaMMUD has had its own import since 2026-12-07, and
that version is gone.

What the export holds, row by row, is in `docs/MME_MESSAGES_HANDOFF.md` (the generic handoff, "generic n.n"
below). How MegaMMUD imports it is MegaMMUD's own: `MME_MESSAGES_PLAN.md` and `ITEMUSE_HANDOFF.md` in the
MegaMud2 repository are the authority. This file keeps only what is particular to MegaMud and still true.

---

## 1. What MegaMMUD uses (as MegaMMUD reported it, 2026-12-10)

- The import merges the `Messages` table into `Default\Messages.db`. A stored message keeps its text,
  reply, action and effects and is only marked with the spell number; the rows the import adds are marked
  as made by it. Each message has four more fields: the spell number, the Kind, who made it, and the
  export's effect words as bits.
- A line is credited by `Messages.Spell`, through the abilities of the item or spell that was used:
  CastsSp (43), %Spell (114) and EndCast (151), the random range of an EndCast of 0 included. No row is
  copied under an item's name: NMR's one row per spell (generic 3.4) is what it needs.
- A row with no spell number, no effect and no action is stored and not read (the Other rows, the
  realm-wide Self rows). Status effects come only from a Self row with an `EndMsg` and a spell number.
  "Last action failed" comes from `Fail` and `Disarm`, and from any `Trap` row seen in answer to
  MegaMMUD's own disarm command. A `Trap` row without `Disarm` otherwise does nothing, and a stock
  message the export marks `Trap` without `Disarm` acts as failed only in answer to that disarm.
  `HPRegen` and `ManaRegen` are not read.
- `HitVerbs`, `HitVerbsOther` and `MissVerbs` are read as the realm's set of phrases. `UseCode` and the
  item's use spell (decoded from `Abil-n`, generic 5.2) become a use option keyed by the item's number.

## 2. Detecting the export

- `Info.[NMR Version]` is `v1.8.4` or newer.
- Probe for the `Messages` table before selecting from it: an older export has none.
- An export made by a 1.8.4 test build before 2026-12-10 can still have `Items.UseSpells` / `HitSpells`
  (blanked when such an export was updated since). Nothing needs them.

## 3. NMR facts a MegaMud import depends on

- **Not exported**: the engine's standard forms (generic 3.6; since R2.20 again every hit or spell line
  with "you for {dmg} damage" or "{target} for {dmg} damage" anywhere in it, a player or item spell's cast
  line excepted), "You cast / invoke / sing <the spell's own
  name> ..." lines without an amount (MegaMud reads those by the spell name), chase and monster-entrance
  lines (none since 2026-12-10), and the engine strings that are not in the data ("You have N lives left.",
  "You feel your life-force ebbing.", "You look around stupidly and do nothing!"). Keep MegaMud's own
  records for all of these.
- **`Spell` 0** marks a realm-wide row: one text, several possible sources, effects only those every
  source shares (generic 3.8). It names no spell. Since R2.21 a status row (`Self` with an `EndMsg`) that
  only one spell prints carries that spell, monster-only and hostile spells included (78 / 134 / 84 rows
  on v1.11p / Paradigm / MudRev, counted on the 2026-12-12 exports with the PR #49 review fix). A line that
  a player or item spell's own row also holds counts as printed by two spells and keeps `Spell` 0. A status row that still has `Spell` 0 is printed by two or more spells,
  and its words are ones all of them have.
- **Tokens**: `{attacker}` appears only on damage-shield rows (the creature your shield hit). `{?}` is a
  placeholder whose text NMR cannot know; a few lines have it because the realm's message does not fit the
  arguments the engine passes (R2.20 lists the cases on the three samples). All are in
  `NMR-Log_MMEMessages.txt`.
- **`Disarm`** marks a line only a failed disarm prints. A failed-disarm line that is also the line some
  trap prints when it fires on someone walking through has no `Disarm` (R2.20): 3 / 7 / 3 lines on
  v1.11p / Paradigm 1.9.1 / MudRev, so 14 / 15 / 14 `Disarm` rows remain (R2.20 lists them). After a
  disarm command, such a line still means the disarm failed.
- **GreaterMUD exports** ("For GreaterMUD Engine" checked): spell-trap exits (type 24) take their trigger
  line from Para3 and their failed-disarm line from Para4, as GreaterMUD reads them; the stock engine
  swaps the two. Paradigm's data keeps the stock order on its 21 spell traps, so on Paradigm "You try and
  disarm the trap, but trigger it!" is the line printed when walking into one of them, and that is what
  the export says.
- **`UseCode`** is one item's alone, also for items with the same name (since 2026-12-10). It stays the
  same when an export is updated in place while the item's name is unchanged; a fresh export makes codes
  afresh (generic 5.3). Key by `Items.Number`.

## 4. Changes MegaMMUD has seen, by date

- **2026-12-09**: realm-wide rows keep shared effects only; effect signs; `Disarm` on failed-disarm trap
  rows; kai spells; a monster's hit line 2 read whatever its line 1 was; `%s` given an amount becomes `{?}`;
  lines with no text of their own skipped; cuts at a token boundary.
- **2026-12-10**: one `UseCode` per item; own-name cast lines, chase / entrance rows and `UseSpells` /
  `HitSpells` dropped; P3 / P6 anchored (undone by R2.20).
- **R2.20 (2026-12-10, after Part 8)**: P3 and P6 match anywhere in the line again, which drops the 205 /
  471 / 249 rows MegaMMUD found it never reads (the odd-shaped monster lines of 2026-12-09 stay); on a
  stock-engine export an `HPRegen` / `ManaRgn` of 0 counts the spell's own range, as the engine does; a
  failed-disarm line that is also a trap's trigger line loses `Disarm`.
- **Part 9 (2026-12-10)**: MegaMMUD confirmed R2.20 in the three exports and asked for nothing more.
  The monster figures `AvgDmg`, `AvgDmgPhys`, `AvgDmgSpell`, `AttTrue%-n` and `ScriptValue` come from
  a simulation with random rolls, so they differ a little between two exports of the same data.
- **R2.21 (2026-12-11, after `MME_MESSAGES_NMR_STATUS_LINES.md`)**: a status row that exactly one spell
  prints gets that spell's number and name, so its status words reach MegaMMUD. Every line of the review
  has a verdict and its spell numbers in `docs/MME_MESSAGES_STATUS_LINES_REVIEW.md`. Most section 1 lines
  pair a status with spells that do something else (Confusion 100 stuns rather than holds; darkness spells
  use Illusion, not blindness; several start lines are fumble or cast lines); "You are regenerating
  quickly!" is `HealOverTime`. No spell in the three realms has Paralyze (75) or Sleep (170), so `Sleep`
  never appears. Two new words, decided by the owner the same day: `Stunned` (Confusion 100 or more:
  every command, attack and cast fails; always with `Confused`), on 8 / 9 / 8 status rows ("You are
  paralyzed!", "You are transformed into stone!", "You are unconscious.", the sleep lines, ...); and
  `Darkness` (Illuminate -998 to -1: darker, not blind), on 2 / 6 / 2. Illuminate -999 or less now gives
  `Blinded`: "You are enveloped in darkness!", "An unnatural darkness surrounds you!" (not Paradigm, where
  it is `Darkness`), "You are caught in a cocoon!", "A sandstorm surrounds you!". Spells a learnable spell
  chains to through EndCast now count as player-cast, so they get Cast rows ("Icy hail pelts everyone in
  the room.").

## 5. Checking

- NMR's own check of an export is `docs/verify-mme-messages.ps1` (32-bit PowerShell, Jet).
- Spot checks on stock v1.11p (more in generic 4.9): `resist cold` Self "You feel resistant to cold!" /
  "The effects of resist cold wear off!"; `black wind` Cast "A cool wind blows throughout the room!";
  `agony` Cast "You cast agony on {target} for {dmg} damage!"; `jade amulet` Cast, `Spell` 156, "You rub
  your jade amulet!"; `spiked shield` Self "The shield spike stabs {attacker} for {dmg} damage!".
