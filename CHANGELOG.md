# Changelog

Each section lists only the changes that a user can see. The Release workflow uses the section of a version as its release notes.

## 1.8.0

### Added

- Browse reads the Excel file at once and shows the eMedical No. list and the Flagged list, with their counts, before you log in.
- A fourth list, "Flagged (manual)", shows the Flagged Cases: cells with a font that is not black or with a fill. The app never processes them; a human must.
- Each batch writes a Run Log (`run_logs\run_<date>_<time>.jsonl` next to `log.txt`) with the result and the failed step of each case, and no patient data.
- The app ships as a portable zip: unzip it and start `autoemed.bat`. No installation is necessary. Chrome must be installed.

### Changed

- You log in to eMedical yourself in the browser, with email 2FA. The User ID, Password and Headless fields are gone.
- The app adds the missing space in an eMedical No. (`HAP47994319` becomes `HAP 47994319`).

### Fixed

- Cases in the default Excel font colour (theme "Text 1") were skipped. The app now reads each colour as Excel shows it.
