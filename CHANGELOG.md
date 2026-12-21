# Changelog

## Unreleased

### Added

- Results and Excel workbook properties retain the app version and exact Master GitHub commit. Downloads use `StoreID_YYYY-MM-DD.xlsx`.

- Standalone Streamlit upload and download workflow for AMS `.xls` and `.xlsx` exports, with Checklist sheets and `AllNow`.
- Admin-only Master Management to validate and replace the accessory workbook on GitHub. The workbook and its metadata are saved in a single commit.
- Local workbook support for filtering when GitHub settings are absent.

### Fixed

- Checklist images resolve from the packaged Master assets when the workbook is downloaded from GitHub.
- Master upload validation accepts the legacy `Sheet1` and newer `Lookup` layouts using the processor’s supported accessory column names. Uploads missing the accessory column are rejected.
- Replacing the AMS upload clears the previous download. Both tabs share a single Master metadata lookup per app run.

### Verified

- On 2026-12-18, the admin update saved the specified accessory Master on `Arthit1/WWHFilter` branch `main`. The subsequent Filter run produced two Checklist sheets with 37 and 1 rows, 38 `AllNow` rows, 30 Master matches, and four embedded images. [Live Master commit](https://github.com/Arthit1/WWHFilter/commit/7fcfe8c4509a204fec7597ddeb063adfc5efe7e9)
- The Master commit identifies the data used in the test. The app changes are recorded here under **Unreleased** pending an app version tag.
