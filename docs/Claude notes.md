# Claude notes

## Deciphering the active volume problem
qc_averages.py now runs on FHF-0094 Forvaltningsplan_t10_v10.xlsx with no warnings, and all 118 unit tests pass with both pandas 2.3.3 and pandas 3.1.2. Nothing is committed yet.

Cause: FHF-0094 uses a newer template, where the Forvaltning sheet's columns were moved and renamed. I checked the Excel formulas behind the new columns, and they mean the same as the old ones. So the fix only adds alternative
header names to utils/definitions.py; the calculations are unchanged:

┌──────────────────────────────────────────────────┬───────────────────────────────────────────────────────────────────────┬────────────────────────────────────────────────────────────┐
│              Old name (FHF23-0007)               │                          New name (FHF-0094)                          │               What the new column calculates               │
├──────────────────────────────────────────────────┼───────────────────────────────────────────────────────────────────────┼────────────────────────────────────────────────────────────┤
│ Total                                            │ Prod.vol                                                              │ standing volume                                            │
├──────────────────────────────────────────────────┼───────────────────────────────────────────────────────────────────────┼────────────────────────────────────────────────────────────┤
│ Total hogst                                      │ Active.vol                                                            │ species volume × hogst%, only when Hogstår > 0             │
├──────────────────────────────────────────────────┼───────────────────────────────────────────────────────────────────────┼────────────────────────────────────────────────────────────┤
│ Proj vol                                         │ i                                                                     │ 1 when Hogstår > 0 and Proj areal = 1                      │
├──────────────────────────────────────────────────┼───────────────────────────────────────────────────────────────────────┼────────────────────────────────────────────────────────────┤
│ Fossagrim ID                                     │ GBTBestand                                                            │ stand id, the same values as the data sheet's Fossagrim ID │
├──────────────────────────────────────────────────┼───────────────────────────────────────────────────────────────────────┼────────────────────────────────────────────────────────────┤
│ Trees pr mål                                     │ Trees pr daa                                                          │ trees per daa                                              │
├──────────────────────────────────────────────────┼───────────────────────────────────────────────────────────────────────┼────────────────────────────────────────────────────────────┤
│ Excel totals Active / Gran, Furu, Bjørk / Active │ Active.areal / Act.area.gran, Act.areal.furu, Act.area.lauv / Act.vol │ active area, area per species, active volume               │
└──────────────────────────────────────────────────┴───────────────────────────────────────────────────────────────────────┴────────────────────────────────────────────────────────────┘

The i column is the one to sanity-check. I treat it as the same thing as the old Proj vol, because Excel multiplies by it in the same way: Active.areal = Proj areal × i × Prod.areal.

Results on FHF-0094:
- Excel totals match exactly: active area 469.3 daa (Gran 312.01, Furu 60.06, Bjørk 97.23), active volume 8639.5 m³, the volume per bonitet, and the volume-weighted bonitet G14.
- Data sheet vs Forvaltning sheet: both have the same 22 active stands, with the same parameters.
- Harvest share: 21 of the 22 stands are only partly harvested, so with the Forvaltning sheet the active area drops from 469.3 to 365.15 daa (−22.2 %).
- Independent recalculation: all 486 values are the same.
- Output: the log and the QC workbook are in C:\Users\LOCAL_~1.BLI\Temp\claude\b9540a48643fb920\43bc22d1-9736-473a-9e13-b851d823213f\scratchpad\qc_averages FHF-0094 run1.

About the data sheet: your commit message says the data sheet has wrong data. The QC found no difference in the active stands' parameters. So the problem is either the missing harvest share (the −22 % above) or columns the QC
doesn't compare. If you tell me what is wrong, I can add a check for it.

Other changes:
- core/forvaltning.py now reads Excel's totals under either template's names.
- conftest.py and test_real_data.py: 8 new tests on FHF-0094 that check the Excel totals, the harvest-adjusted area and all 6 weighting × mean options.
- docs/core_design.md describes the new template. CLAUDE.md now has the test count, a rule not to  Jump to bottom (ctrl+End) ↓ andle the next new template

> What was wrong that the create_heureka_input_files.py  used the Total volume from from data sheet, that doesn't take the partial harvest into account. The proper way is to use the Active volume in the Forvaltnings sheet       
(column AC in FHF-0094 Forvaltningsplan_t10_v10) which takes the partial harvest into account. What do you mean with "The i column is the one to sanity-check"?

Searched for 2 patterns, read 1 file, ran 1 shell command

● Let me quantify how the volume currently exported to Heureka differs from the active volume, for FHF-0094:

Ran 1 shell command

● The i column

This wasn't a warning about your file. i is the only new column whose name says nothing about what it holds, so I worked out its meaning from its formula: =IF(AND(X9>0,AI9=1),1,0), meaning "Hogstår > 0 and Proj areal = 1". I
then used it in place of the old Proj vol as the flag for an active stand. The numbers support t

There are two small caveats, both about future files:
- In the old template, Proj vol was typed in by hand. Now it is calculated, so any stand with a Hogstår becomes active.
- The code finds columns by their header text, so a future column that is also headed i could be picked up by mistake. If you can give it a descriptive header in the template, such as Proj vol, that would be safer.

Volume: you're right, and the --sheet forvaltning option only half fixes it

Heureka gets the volume as V (volume per daa, averaged over the stands) × ProdArea. Here is what that gives on FHF-0094 with the default settings (area weighting, arithmetic mean):

┌─────────┬──────────────────────┬─────────────────────────────────┬────────────────────┐
│ Species │ Data sheet: V × area │ Forvaltning sheet now: V × area │ Active volume (AC) │
├─────────┼──────────────────────┼─────────────────────────────────┼────────────────────┤
│ Spruce  │ 7829                 │ 6283 (+2.8 %)                   │ 6111               │
├─────────┼──────────────────────┼─────────────────────────────────┼────────────────────┤
│ Pine    │ 1295                 │ 669 (−8.3 %)                    │ 729                │
├─────────┼──────────────────────┼─────────────────────────────────┼────────────────────┤
│ Birch   │ 2203                 │ 1761 (−2.2 %)                   │ 1800               │
├─────────┼──────────────────────┼─────────────────────────────────┼────────────────────┤
│ Total   │ 11326 (+31 %)        │ 8713 (+0.9 %)                   │ 8639.5             │

───────┴──────────────────────┴─────────────────────────────────┴────────────────────┘

- The data sheet uses the full productive area and the full standing volume, so the partial harvest is ignored completely: 31 % too much volume in total.
- The Forvaltning sheet, as implemented now, only reduces the area, using the hogst% of the stand's dominant species. The volume per daa and the species proportions (PropPine, PropSpruce, PropBirch) still come from the
  standing volume. The total ends up close, but each species is off because each species in a stand has its own hogst%. Active volume is currently used only as a weight for --weighting volume, and never reaches the export.

My proposal (only for --sheet forvaltning; the data sheet default stays byte-identical)

- Volume per daa: for each stand, V = Active volume (AC) / active area. Then V × ProdArea equals the active volume exactly, per stand and per species.
- Species proportions: take them from the harvested volumes of each species. In the 2026 template that is Act.vol.gran/furu/lauv (AD–AF); in the old template it is Gran/Furu/Lauv hogst (W–Y).
- Active area: stays as agreed, Prod.areal × the dominant species' hogst%. I'd keep it, because the volume per daa then stays close to the real stand density, which is what Heureka's growth model needs.
- QC and tests: qc_averages.py gets a new check, exported V × ProdArea = Excel's active volume per species, with a test for both files.

The other way would be to keep the standing volume per daa and derive the area from the volume instead: area = active volume / volume per daa. That changes the area decision we agreed on earlier, so I don't recommend it.
  
>  But there must some other error here. Most likely in create_heureka_input_files.py. Because the volume (V, "Volym (m3sk/ha. produktiv areal)") in the output .csv file should be affected if the volume is lowered when we take   
the clearence percentage for each species into account

● Let me write the csv for FHF-0094 with both sheets (output to the scratchpad) and compare V and ProdArea:

Ran 1 shell command

● I don't think there's a bug in create_heureka_input_files.py. What you're seeing follows from V being a density (m³ per ha of productive area), and here is what the csv actually contains.

I wrote the csv for FHF-0094 with both sheets, using the defaults --weighting area --mean arithmetic:

┌─────────┬─────────────┬───────────────┬─────────────┬─────────────────────┐
│ Species │    Sheet    │ ProdArea (ha) │ V (m³sk/ha) │ V × ProdArea (m³sk) │
├─────────┼─────────────┼───────────────┼─────────────┼─────────────────────┤
│ Spruce  │ data        │ 31.20         │ 298.6       │ 9316                │
├─────────┼─────────────┼───────────────┼─────────────┼─────────────────────┤
│         │ forvaltning │ 25.47         │ 293.6       │ 7477 (−20 %)        │
├─────────┼─────────────┼───────────────┼─────────────┼─────────────────────┤
│ Pine    │ data        │ 6.01          │ 256.5       │ 1542                │
├─────────┼─────────────┼───────────────┼─────────────┼─────────────────────┤
│         │ forvaltning │ 3.27          │ 243.7       │ 797 (−48 %)         │
├─────────┼─────────────┼───────────────┼─────────────┼─────────────────────┤
│ Birch   │ data        │ 9.72          │ 269.6       │ 2621                │
├─────────┼─────────────┼───────────────┼─────────────┼─────────────────────┤
│         │ forvaltning │ 7.78          │ 269.4       │ 2096 (−20 %)        │
└─────────┴─────────────┴───────────────┴─────────────┴─────────────────────┘

So with --sheet forvaltning the volume is lowered, but through ProdArea, not V.

A single stand shows why V barely moves. Take 100 daa with 2000 m³ and 90 % harvested:
- The active part is 90 daa with 1800 m³.
- Its volume per daa is still 1800 / 90 = 20 m³/daa, the same as before.

Reducing the volume and the area by the same share leaves the density unchanged. The small changes Jump to bottom (ctrl+End) ↓ e stands getting different weights in the average.

Two other points:
- The default is still the data sheet. If the csv you looked at was made without --sheet forvaltning, nothing is harvest-adjusted at all.
- Only the total volume can be lowered, not the density. Each species' own hogst% (AD–AF) lowers the volume you send to Heureka, V × ProdArea, but hardly the density V. That is the per-species refinement I proposed: it changes
  V by a few percent at most.

If you expect V itself to be lowered, there are two ways to do it:

1. Lower the area, keep the density (what the code does now, plus my refinement): ProdArea = harvested area, V = AC / harvested area. Heureka then simulates a smaller forest at its real density.
2. Keep the area, lower the density: ProdArea = full productive area, V = AC / Prod.areal. V drops, e.g. Spruce to about 196 m³sk/ha. The total volume is the same as in option 1, but Heureka would simulate a thinner forest,
   which changes its growth.

You can't have both: a lowered V together with a lowered ProdArea would count the harvest share twice. I recommend option 1, which is also what we agreed for the area earlier. Which one matches how you want Heureka to see the
forest?

Option 1 is in place. With --sheet forvaltning, the csv now gets the active volume from the Forvaltning sheet, per species and in total. On FHF23-0007 that holds exactly: 47835.9 m³ ub for all species, the same as Excel. On
FHF-0094 it holds for Spruce and Birch, but one stand loses its volume, and that needs a decision from you (below). All 118 tests pass. Nothing is committed yet.

What changed (only with --sheet forvaltning; the data sheet default is unchanged, and its tests still confirm identical output):
- Volume per daa: each stand's volume per daa is now active volume (AC) / active area. So V × ProdArea in the csv equals the active volume.
- Species proportions: PropSpruce/PropPine/PropBirch now come from the harvested volumes of each species. In FHF-0094 those are Act.vol.gran/furu/lauv (AD–AF); in the older template, Gran/Furu/Lauv hogst (W–Y).
- Standing volumes: still read, under their own names, so qc_averages.py can keep comparing them with the data sheet.
- New checks in qc_averages.py:
    - the species' harvested volumes add up to AC for every stand;
    - the volume sent to Heureka equals the active volume, per species and in total;
    - a warning for active stands that have volume but no active area.

FHF-0094 with --sheet forvaltning, after the change: 

┌─────────┬───────────────┬────────────────────────────┬───────────────────────────────────┐
│ Species │ ProdArea (ha) │ V before → after (m³sk/ha) │ PropSpruce / PropPine / PropBirch │
├─────────┼───────────────┼────────────────────────────┼───────────────────────────────────┤
│ Spruce  │ 25.47         │ 293.6 → 285.5              │ 0.86 / 0.03 / 0.11                │
├─────────┼───────────────┼────────────────────────────┼───────────────────────────────────┤
│ Pine    │ 3.27          │ 243.7 → 246.7              │ 0.17 / 0.83 / 0.00                │
├─────────┼───────────────┼────────────────────────────┼───────────────────────────────────┤
│ Birch   │ 7.78          │ 269.4 → 275.4              │ 0.20 / 0.01 / 0.79                │
└─────────┴───────────────┴────────────────────────────┴───────────────────────────────────┘

The stand that needs a decision: 620-3-1-14. It is dominated by Pine, but only its Spruce is harvested:

┌────────────┬─────────────────┬───────────────────────────┬─────────────────────┐
│ Prod.areal │ Standing volume │ Gran / Furu / Lauv hogst% │     Active.vol      │
├────────────┼─────────────────┼───────────────────────────┼─────────────────────┤
│ 19.24 daa  │ 457 m³          │ 1 / empty / empty         │ 52 m³ (Spruce only) │
└────────────┴─────────────────┴───────────────────────────┴─────────────────────
We agreed that the active area uses the hogst% of the dominant species. Here that is Furu, which is 0, so the stand gets no area and its 52 m³ can't be sent to Heureka. The exported volume therefore comes out at 8587.5 m³ ub
where Excel has 8639.5, and the QC writes a WARNING file.

There are three ways to handle it:
1. Keep it as it is. The QC warning flags such stands, and you fix the hogst% in the Forvaltningsplan.
2. Fall back to the stand's Total hogst% when the dominant species' hogst% is 0. Here that gives 52/457 = 11.4 % of the area, 2.19 daa.
3. Always use Total hogst% (active volume / standing volume) as the area share, instead of the dominant species' hogst%. Then V × ProdArea = AC for every stand, and V stays the real stand density. It does change the area rule
   we agreed earlier, so the areas and the species' shares of the area would change a little for all projects.

I'd choose 2: it fixes this case and leaves every other stand as agreed. 3 is the most consistent, if you're happy to change the area rule. Which do you want?
> I choose 2


