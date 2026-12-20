# Roster optimiser for Excel

An Excel add-in that allocates guest bookings to guides and vehicles and builds the driver roster.

* Open `setup.html` on this site to download the install file (manifest.xml) and follow the Mac install steps.
* The add-in runs inside Excel. Roster data stays in the workbook; only the program files are served from here.

Files: `taskpane.html` (the panel), `engine.js` (allocation rules and model), `worker.js` + `highs.js` + `highs.wasm` (the HiGHS optimisation solver, MIT licence), `commands.html` (required by Excel), icons.
