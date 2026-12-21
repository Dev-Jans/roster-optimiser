# Roster Allocator for Excel

An Excel add-in that allocates guest bookings to guides and vehicles and builds the driver roster.

* Open `setup.html` on this site to download the install file (manifest.xml) and follow the Mac install steps.
* The add-in runs inside Excel. Roster data stays in the workbook; only the program files are served from here.

Files: `taskpane.html` (the panel), `engine.js` (allocation rules and model), `worker.js` + `highs.js` + `highs.wasm` (the HiGHS optimisation solver, MIT licence), `commands.html` (required by Excel), icons.

## Allocation rules (in the add-in panel)

Six rule tabs, ordered by importance (drag to reorder; top is most important). Every guest is allocated first; if they cannot all fit, the bottom rule is broken first. Settings are saved on the workbook's "Allocator Rules" sheet.

1. **Priority Rating** - every guide rated 1 (chosen first) to 4 (absolute last resort). Tauck groups ignore ratings.
2. **Earth Lodge Ranger** - Bush Lodge guides allowed at Earth Lodge bookings; Earth Lodge work is shared evenly between them.
3. **Non group guides** - guides who come last for groups needing 2 or more vehicles.
4. **Special Languages Guides** - languages each guide speaks (French, Spanish, Afrikaans, Russian, German, Portuguese); matched to the Bookings sheet's Language column.
5. **Photographic** - guides with priority for bookings marked Photographic (Y).
6. **Tauck Counter** - Tauck groups spread evenly over the Bush Lodge team, one count per group; earlier counts kept on the Guides sheet.

## Workbook updates

Design changes reach an existing workbook as small, targeted patches (`patches.js`). When the panel opens it checks
the workbook; if a patch applies it shows "Workbook update available" with a list of what will change. Each patch checks
the exact formulas it expects and skips anything that differs, so the user's own changes are never overwritten. The
applied version is stored as the workbook property `RosterAllocatorVersion`.

