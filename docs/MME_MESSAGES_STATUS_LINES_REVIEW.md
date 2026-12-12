# Review of MegaMMUD's status-line findings (2026-12-11)

Input: `MegaMud2/MegaMudSource/MME_MESSAGES_NMR_STATUS_LINES.md` (277 stock lines; 14 supplied). Checked against the raw message and spell
records of v1.11p, Paradigm 1.9.1 and Euphoria-MudRev and the Messages tables of the 2026-12-10 exports. The only code change is R2.21 in
`PLAN-mme-messages-export.md`: a realm-wide status row that exactly one named spell prints carries that spell's number and name. "Now spell N"
below is what the next export gives; the exports were not rebuilt.

Verdicts: **export fixed** (R2.21, including the owner's three decisions), **export already right**, **MegaMMUD's setting is wrong** (the status MegaMMUD wants does not match
what the spells do, or the line is not the status line), or the realm's own data, left as is. "Decision n" refers to the owner's decisions in R2.21 (Stunned, Illuminate as Blinded / Darkness, EndCast chains).

## Section 1: the text is in the export, the status word is not

| Line | Verdict | Spells | Why |
|---|---|---|---|
| An unnatural darkness surrounds you | export fixed | 443, 1102 (+ Paradigm 5114, 5666) | Illuminate -999 / -9999: Blinded on v1.11p / MudRev (decision 2). Paradigm adds nightfall 5114 (-500) and gloom 5666 (-200), so Darkness there. |
| You are caught in a cocoon | export fixed | 1093, 1141 (MudRev: 1141 only) | Both webs have Illuminate -999: now Blinded,Held,Fail (decision 2). Confused only on 1141, so only on MudRev, where the row also gets Stunned and spell 1141. |
| You are unconscious | export fixed | 633 (+ MudRev 2048, its fumble line) | Mistweed trap: Confusion 100 = no command, attack or cast works. Row now Confused,Stunned,Fail with spell 633 (decision 1). |
| You are paralyzed | export fixed | 249, 327 (+ Paradigm 5110 with 327; 5601 HoldPerson, own ending) | 249 and 327 are Confusion 100: Stunned (decision 1). Rows now carry 249 and 327 (Paradigm: 249; 327 + 5110 share a row; 5601's Held row now carries 5601). |
| You are transformed into stone | export fixed | 392, 769, 1364, 1373 (+ MudRev 2247) | All Confusion 100 (+ Dmg 5 except MudRev 392): now Stunned too. Confused,DamageOverTime; MudRev Confused only (2247 has HoldPerson, no Dmg; 392 no Dmg). See The 39 to 14 drop, below. |
| You are fast asleep | MegaMMUD's setting is wrong | 372, 961, 1110 (+ Paradigm 5494, 5589; MudRev 1500) | This is the ConfuseMsg (fumble) line: Fail is right. The sleep status lines are 'You are lulled into a magical slumber!' and 'You are lulled to sleep by a toxic fragerance!' (now Confused,Stunned; 961's row carries 961). |
| You are stunned | export already right; zaps row export fixed | 128, 274, 425, 774, 777, 786, 1244, 1248, 1266, 1312 (+ realm spells); 479 | 10-15 spells: Confused,Fail, realm-wide; no Stunned, because thunderstun 774 rolls only 50-60. 'You are stunned!' / 'The shock wears off!' is zaps 479 alone: Held,DamageOverTime, now carries 479. |
| You have gone mad | MegaMMUD's setting is wrong; export fixed | 822 | Fear (60) only. Row Fear now carries 822. |
| You are deathly afraid | MegaMMUD's setting is wrong | 202, 821, 932, 1180 (+ MudRev 2069) | Confusion 10-40: Confused is right; nothing holds the player. |
| You are caught in the snakes coils | MegaMMUD's setting is wrong | 795 | Constriction's cast line 1 and ConfuseMsg line 1: Fail. Its status line is "You are caught in the snake's coils." (section 2: Confused,Held, now spell 795). Paradigm spells the fumble line with the apostrophe, so it merges into the status row. |
| You are enveloped in darkness | export fixed | 440, 933, 1033 | 440 and 933 are Illuminate -9999 (-1499 on MudRev 440), 1033 is BlindUser: all three now Blinded (decision 2). See The 39 to 14 drop, below. |
| Your mind is muddled | MegaMMUD's setting is wrong; Paradigm export fixed | Paradigm 1225, 5853; v1.11p / MudRev none | Confusion: Confused, rows now carry 1225 and 5853. On v1.11p / MudRev messages 530/531 are used by no spell. |
| You feel weak and powerless | MegaMMUD's setting is wrong | 424, 949, 956, 1067, 1072, 1191 (+ Paradigm 5445) | No movement or status ability in any of them. |
| You feel dizzy and weak | MegaMMUD's setting is wrong; export fixed | 238 (1129, 1131 have their own rows; + 1163, MudRev 1512) | CheckRoom does not apply to a status line. Row Poisoned,DamageOverTime now carries 238 on v1.11p / Paradigm; MudRev 238 + 1512 share DamageOverTime. |
| You are too afraid to do that | MegaMMUD's setting is wrong | 202, 821, 932, 1180 (+ MudRev 2069) | ConfuseMsg of the deathly-afraid spells: Fail is right; Confused is on 'You are deathly afraid!'. |
| You struggle for breath | MegaMMUD's setting is wrong | Paradigm 5101 | ConfuseMsg line 1: Fail. Its status line is 'Suffocating fumes overwhelm you!' (Confused). |
| You are plagued by horrible hallucinations | MegaMMUD's setting is wrong; export fixed | 521 | Fear only; row now carries 521. |
| You are afraid | MegaMMUD's setting is wrong | 60, 397, 430, 836, 930, 940, 957, 1178, 1230 (+ realm spells) | All Fear: Fear is right, Confused is not. |
| You fumble in confusion | MegaMMUD's setting is wrong | 53, 63, 83, 191, 199, 214, 264, 286, 328, ... (15-18 spells) | The fumble (ConfuseMsg) line: Fail is right; Confused belongs on the status lines. |
| You are drugged | MegaMMUD's setting is wrong | 188 (Paradigm: none) | White potion: BlindUser only, row Blinded with spell 188 already. |
| Your energies are bound to the earth | export already right | 1112 (+ Paradigm 1056) | ManaRegen on v1.11p / MudRev; Paradigm none (ManaRgn 0 gives nothing on GreaterMUD, R2.20). 'Fluxing' is MegaMMUD's own status. |
| You pull your cloak tight about you | MegaMMUD's setting is wrong | 859-864, 872, 1220 (+ realm spells) | Cast line 1 of the cloak item spells, not a status line. |
| You feel at one with the gods | export already right | 862 | ManaRegen on v1.11p / MudRev; Paradigm none (R2.20 rule). |
| The energy of the earth flows through you | export already right | 868 | As above. |
| You are affected by a mana flux | export already right; realm-wide row export fixed | 406, 1249 (own rows), 833 (+ MudRev 1455) | As above; the realm-wide row now carries 833. |
| You feel the power of a nature tap | export already right | 854 (+ MudRev 1547) | As above. |
| Your mind is at peace | export already right | 870 | As above. |
| You try and disarm the trap, but trigger it | export already right; Paradigm Paradigm's trap data, left as is | trap exits (no spell) | Disarm on v1.11p / MudRev. Paradigm: GreaterMUD reads Para3 as the trigger line and Paradigm keeps the stock order on its 21 spell traps (R2.20). |
| Spikes jut out and stab you as you trigger the trap | export already right | trap exits | Also a trigger line, so no Disarm (owner's R2.20 decision); MegaMMUD reads any Trap row after its own disarm as failed (Part 9). |
| As you fiddle with the wire | export already right; Paradigm Paradigm's trap data, left as is | trap exits | As 'You try and disarm the trap'. |
| An arrow shoots out of the wall and strikes you | export already right | trap exits | As 'Spikes jut out'. |
| A plague is consuming your flesh | export already right; MudRev the realm's data, left as is | 1024, 1056, 1113 (Paradigm 1024, 1113, 5001; MudRev all four) | Several spells, all DamageOverTime on v1.11p / Paradigm. MudRev: 1056 has duration -10 and 5001 duration 1 with damage 0-0, so no word is shared. |
| You feel oblivious | export already right | 137, 813 | 137 has no damage; 813 does: nothing shared. |
| You are rotting | export fixed; MudRev the realm's data, left as is | 143 (+ MudRev 2207, 2227) | v1.11p / Paradigm: DamageOverTime, now spell 143. MudRev: 2207 has Dmg -10 (a heal) and 143 / 2227 Dmg 0, so nothing shared. |
| You are in agony | MegaMMUD's setting is wrong; export fixed | 260 (+ MudRev 1637) | Confusion only, no damage. Row now carries 260 (MudRev: two spells, both Confused). |
| You are afflicted by teleportation sickness | MegaMMUD's setting is wrong; export fixed | 435 | Banish: Confusion 100, Dmg 2, ManaRgn -100: Confused,DamageOverTime, now spell 435. No poison. |
| You are dizzy and disoriented from poison | export fixed | 331 | Poisoned,DamageOverTime (MudRev's 331 has no Poison: DamageOverTime). Now spell 331. |
| You are drowsy and disoriented | MegaMMUD's setting is wrong; export fixed | 634 | No abilities at all, so no word; row now carries 634. |
| You are regenerating quickly | MegaMMUD's setting is wrong | 349, 350, 675, 1012 (+ realm spells) | Heal (18) with a duration: HealOverTime, on rows with a Spell. Map HealOverTime, not HPRegen. Paradigm 5111's realm-wide row now carries 5111. |
| The spirit of the dragon inhabits your body | export fixed (v1.11p / MudRev) | 858 | HPRegen; v1.11p / MudRev row now carries 858. Paradigm: spell 858 already, no word (HPRegen 0 gives nothing on GreaterMUD). |

## Section 2: the word is there, on a row with no spell number

"Several spells, all X" rows stay realm-wide (Spell 0): every spell behind them has the word, since a realm-wide row keeps only the words all
its spells share.

| Line | Verdict | v1.11p | Paradigm | MudRev |
|---|---|---|---|---|
| A black curse is upon you | export fixed | now spell 196 (Blinded) | now spell 196 (Blinded) | now spell 196 (Blinded) |
| You are blind | export fixed; export already right (several spells agree) | now spell 84 (Blinded); now spell 214 (Confused,Blinded); now spell 539 (Blinded); now spell 860 (Blinded) | now spell 84 (Blinded); now spell 214 (Confused,Blinded); now spell 539 (Blinded); now spell 860 (Blinded); now spell 5545 (Blinded); now spell 5855 (Blinded) | now spell 84 (Blinded); 2 spells, all Blinded: 214,2120; now spell 539 (Blinded) |
| You are blind! | export fixed | now spell 84 (Blinded); now spell 860 (Blinded) | now spell 84 (Blinded); now spell 860 (Blinded) | now spell 84 (Blinded) |
| You are blinded by the sand | export fixed | now spell 539 (Blinded) | now spell 539 (Blinded) | now spell 539 (Blinded) |
| You are covered in a burning violet fluid! | export already right (several spells agree) | 2 spells, all Blinded/DamageOverTime: 330,339 | 2 spells, all Blinded/DamageOverTime: 330,339 | 2 spells, all Blinded/DamageOverTime: 330,339 |
| Your legs are entangled by a bola! | export fixed | no spell prints it | now spell 5408 (Held) | no spell prints it |
| You are caught in a chain! | export fixed | now spell 848 (Held) | now spell 848 (Held) | now spell 848 (Held) |
| You are caught in the snake's coils. | export fixed | now spell 795 (Confused,Held) | now spell 795 (Confused,Held,Fail) | now spell 795 (Confused,Held) |
| You are being constricted by a magical serpent | export fixed | now spell 409 (Held,DamageOverTime) | now spell 409 (Held,DamageOverTime) | now spell 409 (Held,DamageOverTime) |
| You struggle to reach the surface! | export fixed | no spell prints it | now spell 5498 (Held,DamageOverTime) | no spell prints it |
| You are engulfed | export fixed | now spell 234 (Held,DamageOverTime) | now spell 234 (Held,DamageOverTime) | now spell 234 (Held,DamageOverTime) |
| Your feet are incased in coral! | export fixed | now spell 837 (Held) | now spell 837 (Held) | now spell 837 (Held) |
| You are entangled! | export already right (several spells agree) | 5 spells, all Held: 93,374,811,960,1176 | 5 spells, all Held: 93,374,811,960,1176 | 7 spells, all Held: 93,374,811,960,1176,1402,2222 |
| You are frozen to the ground | export already right (several spells agree) | 2 spells, all Held: 194,900 | 2 spells, all Held: 194,900 | 2 spells, all Held: 194,900 |
| You are too scared to flee! | export already right (several spells agree) | 4 spells, all Held: 193,770,1179,1250 | 5 spells, all Held: 193,770,1179,1250,5825 | 4 spells, all Held: 193,770,1179,1250 |
| You are held by the queen's spit | export fixed | now spell 594 (Held) | now spell 594 (Held) | now spell 594 (Held) |
| Your legs are paralyzed | export already right (several spells agree) | 5 spells, all Held: 66,125,251,395,939 | 5 spells, all Held: 66,125,251,395,939 | 8 spells, all Held: 66,125,251,395,939,1467,1495,2219 |
| You are flat on your back | export already right (several spells agree) | 5 spells, all Held: 318,927,1169,1245,1255 | 9 spells, all Held: 318,927,1169,1245,1255,5126,5514,5765,5795 | 5 spells, all Held: 318,1169,1245,1255,2081 |
| You are entangled in a net! | export already right (several spells agree) | 2 spells, all Held: 762,847 | 3 spells, all Held: 762,847,5411 | 2 spells, all Held: 762,847 |
| You are too scared to flee | export already right (several spells agree) | 4 spells, all Held: 193,770,1179,1250 | 5 spells, all Held: 193,770,1179,1250,5825 | 4 spells, all Held: 193,770,1179,1250 |
| You are restrained by silvery manacles! | export fixed; export already right (several spells agree) | now spell 309 (Held) | now spell 309 (Held) | 2 spells, all Held: 309,1620 |
| You are trapped in webbing | export fixed | now spell 237 (Held) | now spell 237 (Held) | now spell 237 (Held) |
| You are bound by sticky threads | export already right (several spells agree) | 2 spells, all Held: 329,340 | 2 spells, all Held: 329,340 | 2 spells, all Held: 329,340 |
| You are restrained by umbral chains! | export fixed | no spell prints it | now spell 5667 (Held) | no spell prints it |
| You are caught in a cocoon! | export fixed; export already right (several spells agree) | 2 spells, all Held: 1093,1141 | 2 spells, all Held: 1093,1141 | now spell 1141 (Confused,Held,Fail) |
| You feel wrathfully cursed! | export fixed | no spell prints it | now spell 853 (Held,Mute,DamageOverTime) | no spell prints it |
| You are stunned by electrical shock | export fixed | now spell 479 (Held,DamageOverTime) | now spell 479 (Held,DamageOverTime) | now spell 479 (Held,DamageOverTime) |
| You are deathly afraid | export already right (several spells agree) | 4 spells, all Confused: 202,821,932,1180 | 4 spells, all Confused: 202,821,932,1180 | 5 spells, all Confused: 202,821,932,1180,2069 |
| You are confused | export fixed; export already right (several spells agree) | 12 spells, all Confused: 53,63,191,199,264,286,328,381,1065,1070,1189,1242; now spell 300 (Confused) | 13 spells, all Confused: 53,63,191,199,264,286,328,381,1065,1070,1189,1242,5098; now spell 300 (Confused) | 13 spells, all Confused: 53,63,191,199,264,286,328,381,1065,1070,1189,1242,2130; now spell 300 (Confused); now spell 1718 (Confused) |
| You are in convulsions! | export fixed; export already right (several spells agree) | now spell 951 (Confused) | now spell 951 (Confused) | 2 spells, all Confused: 951,2229 |
| You are distracted by illusionary attackers | export fixed | now spell 380 (Confused) | now spell 380 (Confused) | now spell 380 (Confused) |
| You feel confused | export fixed | now spell 83 (Confused) | now spell 83 (Confused) | now spell 83 (Confused) |
| You are mesmerized! | export fixed | now spell 1109 (Confused); now spell 1391 (Confused) | now spell 1109 (Confused); now spell 1391 (Confused) | now spell 1109 (Confused); now spell 1391 (Confused) |
| Your mind is muddled | export fixed | no spell prints it | now spell 1225 (Confused); now spell 5853 (Confused) | no spell prints it |
| You are covered in acid | export already right (several spells agree) | 4 spells, all DamageOverTime: 139,934,1132,1234 | 3 spells, all DamageOverTime: 139,934,1234 | 4 spells, all DamageOverTime: 139,934,1132,1234 |
| You are bleeding from an unholy wound | export fixed; export already right (several spells agree) | now spell 402 (DamageOverTime) | now spell 402 (DamageOverTime) | 2 spells, all DamageOverTime: 402,1435 |
| You are on fire | export fixed | now spell 414 (DamageOverTime) | now spell 414 (DamageOverTime) | now spell 414 (DamageOverTime) |
| You are covered in deadly insects | export fixed | now spell 291 (DamageOverTime) | now spell 291 (DamageOverTime) | now spell 291 (DamageOverTime) |
| You are diseased | export already right (several spells agree) | 4 spells, all DamageOverTime: 323,445,952,986 | 5 spells, all DamageOverTime: 323,445,952,986,5120 | 5 spells, all DamageOverTime: 323,445,952,986,2111 |
| You are engulfed in flames | export fixed; export already right (several spells agree) | now spell 262 (DamageOverTime) | 2 spells, all DamageOverTime: 262,5805; now spell 5709 (DamageOverTime) | now spell 262 (DamageOverTime) |
| You are chilled | export fixed | now spell 176 (DamageOverTime) | now spell 176 (DamageOverTime) | now spell 176 (DamageOverTime) |
| You are affected by hand of death | export fixed | now spell 303 (DamageOverTime) | now spell 303 (DamageOverTime) | now spell 303 (DamageOverTime) |
| You are freezing | export already right (several spells agree); MudRev the realm's data, left as is MudRev "You are freezing cold!": fingers of ice 2241 has duration 0 (Damage, not DamageOverTime), so no word is shared (the realm's data, left as is). | 5 spells, all DamageOverTime: 135,1015,1042,1336,1363 | 6 spells, all DamageOverTime: 135,1015,1042,1336,1363,5027 | no common word (9 spells: 135,1015,1336,1363,1640,1692,1705,2241,5027) |
| You are covered in festering wounds | export already right (several spells agree) | 2 spells, all DamageOverTime: 362,1134 | 2 spells, all DamageOverTime: 362,1134 | 2 spells, all DamageOverTime: 362,1134 |
| You are plagued | export already right (several spells agree) | 2 spells, all DamageOverTime: 294,992 | 3 spells, all DamageOverTime: 294,992,5091 | 3 spells, all DamageOverTime: 294,992,1497 |
| You are afflicted with a hideous plague | export fixed | now spell 446 (DamageOverTime) | now spell 446 (DamageOverTime) | now spell 446 (DamageOverTime) |
| You are bleeding all over the place | export already right (several spells agree) | 3 spells, all DamageOverTime: 201,953,985 | 4 spells, all DamageOverTime: 201,953,985,5409 | 5 spells, all DamageOverTime: 201,953,985,2228,2231 |
| You are bleeding from a jagged, painful wound | export fixed | now spell 353 (DamageOverTime) | now spell 353 (DamageOverTime) | now spell 353 (DamageOverTime) |
| You bleed from a deep gash! | export fixed; export already right (several spells agree) | now spell 799 (DamageOverTime) | 2 spells, all DamageOverTime: 799,5407 | now spell 799 (DamageOverTime) |
| Boils fester all over your body! | export already right (several spells agree) | 4 spells, all DamageOverTime: 938,1162,1237,1355 | 4 spells, all DamageOverTime: 938,1162,1237,1355 | 4 spells, all DamageOverTime: 938,1162,1237,1355 |

## Section 3: the word is on a row that cannot carry it

| Line | Verdict | Spells | Why |
|---|---|---|---|
| Poison burns through your veins | MegaMMUD's setting is wrong | 694 dart poison (cast line 1); 80, 794, 797, 798, 820 (+ MudRev 845) incoming line 2; poison traps 628, 630, 636 | A cast line, not a status line. The poison's status row is "You feel ill." / "The effects of the poison wear off!" (Poisoned): spell 694 dart poison on v1.11p / Paradigm, 184 yellow potion, 845 fangblade poison, and a realm-wide row. MudRev has no dart poison row because no player learns or casts 694 there. |

## Section 4: the export has no row with this text

| Line | Verdict | Source | Why |
|---|---|---|---|
| blinding light: You are struck blind | no spell prints it | message 1149 line 3 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| petrification: You struggle, but you are solid stone | export already right | 392, 769, 1364, 1373 (+ MudRev 2247) ConfuseMsg line 1 | In the export as "You struggle, but you are solid stone and do not move." (Self, Fail). |
| sleep: You are lulled to sleep by the willow's magical song | no spell prints it | not in the data | Not in any of the three realms' message records in this wording (MegaMud's own or an engine string). |
| constriction: You are caught in a snakes coils. | no spell prints it | not in the data | Not in any of the three realms' message records in this wording (MegaMud's own or an engine string). |
| Azrandinom transformation (+): The withered tree erupts into a pillar of flame, and a figure appears! | no spell prints it | message 3284 line 1, 3284 line 2 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| boulder fail (+): The boulder is suddenly surrounded by an aura of flame! | no spell prints it | message 3309 line 1, 3309 line 2 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| boulder open (+): The massive boulder rolls out of the way | no spell prints it | message 1246 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| buccaneer entrance (+): A buccaneer walks into the room. | export already right | Paradigm 5460 calls for aid (monster-cast) | Cast line 1 is what the casting monster sees. Players see line 3, a monster entrance; entrances are not exported (owner's 7.2 decision). |
| clear passage (+): Sufficient rock is cleared away, opening a passage | no spell prints it | message 9654 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| darkwood forest sounds (+): The leaves begin to rustle, as if some beast were about to spring forth! | no spell prints it | message 2654 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| darkwood forest sounds (+): A dry twig snaps loudly behind you. | no spell prints it | message 2655 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| death chicken (+): A deathly shriek announces an evil prescence! | no spell prints it | message 2758 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| fall into pit (+): A gaping pit suddenly opens, and you fall into the depths! | no spell prints it | message 3264 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| galleon transport (+): You suddenly find your self aboard an ancient sea vessel! | export already right | 1089 ship teleport | No textblock, item, monster or trainer casts 1089 in any of the three realms ("Casted By" is empty), so it gets no rows. |
| Gazmuldduhaz (+): A concealed stone door swings open! | no spell prints it | message 1945 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| go hatch (+): You climb through the hole in the ceiling. | no spell prints it | message 2544 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): A monster! | no spell prints it | message 2913 line 1, 2913 line 2 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): A sudden gust of wind surrounds you! | no spell prints it | message 9628 line 1, 9628 line 3 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): The abomination falls apart as a bone snake emerges from the corpse! | no spell prints it | message 8755 line 3 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): {target} shambles into the room | no spell prints it | not in the data | Monster entrance text (messages 8246, 2197-2209, 204-240, ...); entrances are not exported (7.2). |
| monster entry (+): The trees creak towards you, almost with an awful yearning. | no spell prints it | message 2964 line 1, 2964 line 3 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: The storm giant king stands here in his throne room | no spell prints it | message 2189 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: The king crab burrows up through the sand | no spell prints it | message 2369 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: The hydra strains against its icy bond, breaks it, and comes to life! | no spell prints it | message 1072 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: The giant shrugs off his glacial prison, and bellows in rage | no spell prints it | message 2656 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: The feline form of a grall emerges from the shadows | no spell prints it | message 2314 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: The dark phoenix hatches from its volcanic nest | no spell prints it | message 2399 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): stomps into the room! | no spell prints it | not in the data | Monster entrance text (messages 8246, 2197-2209, 204-240, ...); entrances are not exported (7.2). |
| monster entry (+): stomps in from | no spell prints it | not in the data | Monster entrance text (messages 8246, 2197-2209, 204-240, ...); entrances are not exported (7.2). |
| monster entry (+): Something sinister seems to tickle your senses. | no spell prints it | message 3259 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): Something crawls out of a nearby grave! | no spell prints it | message 2959 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: Out of nothingness a hundred scarab beetles appear to feast on you | no spell prints it | message 2743 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: Hundreds of insects rise from the ground forming a large swarm | no spell prints it | message 2281 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): From the fresh corpse arises a vampire! | export already right | 994 vampire summon (monster-cast), 1083 library summon | Lines 2/3 of a monster's summon, seen by the room: a monster entrance, not exported (7.2). |
| monster entry: Dark smoke and the smell of burning flesh flood the room | no spell prints it | message 3368 line 1, 3368 line 2 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: As the Champion of Blood falls, a tower of fire whirls about his body | no spell prints it | message 494 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: An unholy idol animates | no spell prints it | message 1104 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): An eerie mist seeps up from the ground. | no spell prints it | message 2960 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A whipvine breaks through the ground | no spell prints it | message 2285 line 1, 2318 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A tentacled abomination slithers out of the dark pool | no spell prints it | message 8324 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A swirling red mist forms nearby | no spell prints it | message 1036 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): A snake slithers into the area! | no spell prints it | message 2289 line 1, 2290 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A small gibbering horror crawls out of the gibbering horror's corpse | no spell prints it | message 1024 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A skeleton arises from its place of rest | no spell prints it | message 2406 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A silvery skull materializes with a metallic shriek | no spell prints it | message 927 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A moss zombie rises from the ground | no spell prints it | message 2316 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A mocking female laugh announces an evil prescence | no spell prints it | message 3090 line 1, 3090 line 2 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A laughter filled with ancient evil sounds behind you | no spell prints it | message 3347 line 1, 3347 line 2 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): A horde of severed heads descend upon you! | no spell prints it | message 2909 line 1, 2909 line 2 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A head sprouts from the hydra's shoulders | no spell prints it | message 3380 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): A golem stomps in from | no spell prints it | message 2932 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A gibbering horror crawls out of the large gibbering horror's corpse | no spell prints it | message 1027 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): A giant crab scurries into the room. | no spell prints it | message 2162 line 1, 2162 line 3 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A deathly shriek announces an evil prescence | no spell prints it | message 2758 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A dark storm approaches | no spell prints it | message 1193 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A coral lobster rises from its rest | no spell prints it | message 2435 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): A chill runs down your spine. Something is with you! | no spell prints it | message 2956 line 1, 2956 line 2 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry: A barrow wight steps out of the shadows | no spell prints it | message 1518 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): A monster inside! | no spell prints it | message 2913 line 1, 2913 line 2 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): A figure materializes from within the swirling mana! | no spell prints it | message 9022 line 1, 9022 line 2 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| monster entry (+): A yellow cloud billows through the room! | no spell prints it | message 3032 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| move boulder (+): The massive boulder rolls out of the way, revealing an exit | no spell prints it | message 1246 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| move boulder (+): The massive boulder rolls out of the way, revealing an exit to the {1} | no spell prints it | not in the data | Exit text, message 1246 line 1; no spell prints it. |
| no effect (+): Your spell has no effect in this room! | no spell prints it | not in the data | Not in any of the three realms' message records in this wording (MegaMud's own or an engine string). |
| obsidian statue death (+): The obisidan statue shatters into a thousand pieces. | no spell prints it | message 1324 line 3 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| open passage (+): With a loud grinding noise, a concealed passage opens in the ceiling! | no spell prints it | message 1967 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| panel tansport (+): Your sucked through a hole and find yourself somewhere else | no spell prints it | message 2638 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| portal (+): You step into the dark portal, and a wrenching sensation envelops you! | no spell prints it | message 1375 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| portcullis (+): You get a good grip on the portcullis, and heave with all your might! | no spell prints it | message 1359 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| pyramid doors (+): Doors on this level creak and thump! | no spell prints it | message 2083 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| Statue death (+): The obisidan statue shatters into a thousand pieces | no spell prints it | message 1324 line 3 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| teleport (+): You find yourself...elsewhere. | no spell prints it | message 837 line 1, 10321 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| touch altar (+): You touch the altar and are transported into another location! | no spell prints it | message 9900 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| trap disarmed (+): The trap is already disarmed. | no spell prints it | not in the data | Not in any of the three realms' message records in this wording (MegaMud's own or an engine string). |
| vortex entry (+): You step into the swirling vortex, and find yourself... elsewhere. | no spell prints it | message 1205 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| warehouse door (+): You force your crowbar between the chains, and heave mightily! | no spell prints it | message 54 line 1 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| brain eater: and a small creature leaps out! | no spell prints it | not in the data | Monster text (messages 1644 / 1645 line 3); no spell prints it. |
| floating key death (+): floating key for {dmg} damage! | no spell prints it | not in the data | Not in any of the three realms' message records in this wording (MegaMud's own or an engine string). |
| monster entry (+): The woman suddenly shrieks, and an aura of power surrounds her! | export already right | monster death text | An Other / Death row with this text (v1.11p, Paradigm). |
| Rakshasha: The illusion vanishes in a flash! | no spell prints it | message 1996 line 3 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| shapeshifter: and changes into an amorphous beast! | no spell prints it | not in the data | Monster text (messages 1644 / 1645 line 3); no spell prints it. |
| breath attack (+): The dried husk breathes on you! | no spell prints it | not in the data | Not in any of the three realms' message records in this wording (MegaMud's own or an engine string). |
| 2 lives left (+): You have 2 lives left. | no spell prints it | not in the data | Not in any of the three realms' message records in this wording (MegaMud's own or an engine string). |
| breathes (+): You struggle for breath! | export already right | Paradigm 5101 ConfuseMsg | Self, Fail on Paradigm. |
| convulsions (+): You look around stupidly and do nothing! | export already right | Paradigm 300 ConfuseMsg | Self, Fail on Paradigm (MegaMud's engine string elsewhere). |
| trap disarm: Spikes jut out and stab you! | export already right | trap exits | The game's text is "Spikes jut out and stab you as you trigger the trap!" (Damage,Trap). |
| Winch failed (+): You heave mightily on the winch, but it does not budge. | export already right | Paradigm 5280 winch fail | No textblock, item or monster casts 5280 in Paradigm's data ("Casted By" empty), so it gets no rows. If a script casts it outside the data NMR reads, the export cannot see that. |
| freezing blizzard: Icy hail pelts {target}, freezing your bones! | export already right | 813, 1015 line 2 ("Icy hail pelts you, ...") | Incoming line followed by the spell's status line ("You are freezing!" for 1015, "You feel oblivious!" for 813): left out (R2.10 Q4). |
| freezing blizzard: Icy hail pelts everyone in the room | export fixed | MudRev 1015 freezing (EndCast of blizzard 771), 813 | Cast line 1 of a spell reached only through the EndCast of a learnable spell. Now followed from learnable spells too (decision 3), so freezing 1015 gets its Cast row. |
| bee poison: You feel VERY sick | export already right | 81, 365, 760, 761 (+ Paradigm 5456, 5512, 5677, 5826) line 2 | Incoming poison line followed by the status line "You feel ill.": left out (R2.10 Q4). |
| flay: flays you viciously | export already right | 177 flay line 2 ("{source} flays you viciously!") | Incoming poison line followed by "You feel ill.": left out (R2.10 Q4). Flay's own line is the Cast row "You flay {target} viciously!" (spell 177). |
| jade amulet: You are poisoned! | export already right | 299 way of the cobra line 2; 588 poison hits line 2 | 299: followed by "You feel ill." (R2.10 Q4). 588: "You are poisoned for {dmg} damage!", a standard form (P3). For the jade amulet entry: its use line is "You rub your jade amulet!" (Cast, Cure, spell 156). |
| poison bolt: casts poison bolt upon you | export already right | none in the data | "<caster> casts <spell> upon you" is the engine's standard incoming form, not in the message records. |
| poison cloud: casts poison cloud on you | export already right | none in the data | As above. |
| poison cloud: A noxious cloud of poison fills the room | no spell prints it | message 281 line 2 | Room, exit, textblock or monster text; no spell prints it, so the spell export has nothing to add. Monster entrances and room checks were dropped with the static rows (7.2). |
| spits a stream of venom: spits a stream of venom at you | export already right | none in the data | Not in any of the three realms' records. |
| way of the cobra: You are poisoned | export already right | 299, 588 line 2 | As above. |
| desert damage: You suffer in the desert heat... | export already right | 712 desert damage (textblock cast) | "You suffer in the desert heat... you need water, soon!" (Self, Damage). |
| constriction: You are caught in the snakes coils. | export already right | 795 | Self, Fail on v1.11p / MudRev; on Paradigm the line is spelled "snake's" and is part of the status row. |
| dragged under (+): You struggle to reach the surface! | export already right | Paradigm 5498 | Self, Held,DamageOverTime; now spell 5498. |
| umbral chains (+): You are restrained by umbral chains! | export already right | Paradigm 5667 | Self, Held; now spell 5667. |

## The 39 to 14 drop

Caused by R2.19 finding 1.1 (commit e4871b4, 2026-12-09, asked for by MegaMMUD's Part 1): a realm-wide row used to carry every word any of its
spells had (the union) and now carries only the words all of them share. Intended, and the two lines show why:

- "You are enveloped in darkness!": globe of darkness 440 and darkness 933 have Illuminate -9999; blind globe 1033 blinds. Under
  the old reading only 1033 blinded. Since the owner's decision 2, Illuminate -999 or less is Blinded too, so the row has Blinded again.
- "You are transformed into stone!": on v1.11p and Paradigm all four petrification spells have Confusion 100 and damage, so the row keeps
  Confused,DamageOverTime. On MudRev, petrification 392 has no damage and flesh to stone 2247 is the only one with HoldPerson, so the row keeps
  Confused only. Held came from 2247 alone.
