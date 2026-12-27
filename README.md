# SQUEAK report: TA001 trap map

An interactive map of the TA001 live-trapping grid (Subash Colony, paddy), drawn over a drone image of the field. Each of the 81 trap locations is labelled and coloured by its outcome each night:

| Outcome | Meaning |
|---|---|
| Capture (success) | an animal was in the trap |
| Bait taken, no capture | bait eaten, trap empty |
| Triggered, empty | door shut, nothing inside |
| No interaction | trap untouched |

The coral rings mark traps where droppings were noted. Below the map there are summaries for trap success, each night and each bund line, plus data-quality flags.

Open `index.html` in a browser. It is one self-contained file.

## Updating with a new export

1. Download the newest `Traps_TA001_*.xlsx` from the project Drive folder into this folder. Excel files are git-ignored and stay out of the repo.
2. Run:
   ```
   pip install openpyxl pillow numpy
   python build_trap_map.py
   ```
   With no arguments it picks the export with the highest SO number. It prints warnings for anything odd in the sheet.
3. Commit the new `index.html` and push.

## Files

- `build_trap_map.py`: reads the Traps sheet by header names, works out the outcome for each trap-night, rotates and crops the drone image to the grid, and writes `index.html`.
- `template.html`: the page layout and scripts. Data and image are filled in by the build.
- `drone_TA001.webp`: the drone orthomosaic used as the base map.

Trap positions come from `TA001_TrapLocationMap.pdf`. They are projected onto the drone image with a homography fitted on the bund network, so expect a few metres of error.
