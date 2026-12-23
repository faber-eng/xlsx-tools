# Comparison with other libraries

Run `npm ci` and then `npm run compare` in this folder.

**`exceljs` uses a newer `unzipper` here than its users get.** `package.json` sets `unzipper` 0.12.5 because of CVE-2026-59972. `exceljs` 4.4.0 asks for an older version. This can change the results of `exceljs`, most of all when it reads. If you publish new results of `exceljs` from this folder, write this note beside them.
