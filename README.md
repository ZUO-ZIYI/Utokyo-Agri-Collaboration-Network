# UTokyo Agri Collaboration Network · ORCID v1.0

This standalone Google Apps Script imports public ORCID profiles, affiliations, funding and works into Google Sheets. It offers an alternative to the researchmap collection step in [publication-v1.4](https://github.com/ZUO-ZIYI/utokyo-agri-collaboration-network/tree/publication-v1.4). Collaboration analysis is outside this release.

## Quick start

1. Add [ORCID_Import.gs](ORCID_Import.gs) to the spreadsheet’s Apps Script project and run `initializeOrcid`.
2. Enter `orcid-link` and `english-name` in `orcid-test`.
3. Run `updateOrcidData` until `remaining` reaches zero. Check `orcid-import_log` for errors and the execution log for skipped rows.

[Usage](USAGE.md) · [Data format](DATA_FORMAT.md) · [Changelog](CHANGELOG.md)
