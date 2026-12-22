# UTokyo Agricultural Collaboration Network

**publication-v1.4** is a Google Apps Script for Google Sheets. It summarizes overseas coauthorship from researchmap publications by researcher, year, collaborator, country and institution. The default window covers the current year through today and the four preceding calendar years.

## New in v1.4

Two reports show how each researcher’s papers connect to the Japan International Cooperation Agency (JICA) and the Japan International Research Center for Agricultural Sciences (JIRCAS).

| Metric | What counts for each institution |
| --- | --- |
| Affiliation Papers | A coauthor lists the institution, including its offices in Japan or abroad. |
| Funding Papers | Crossref or OpenAlex lists the institution as a funder. |
| Combined Papers | Either or both conditions apply. Each DOI counts once. |

Open `Collaboration_Target_Institutions` for five-year and annual counts. Use `Collaboration_Target_Evidence` to check the DOI, evidence type and source links. A paper supported only through funding counts toward Funding and Combined. Overseas coauthorship still depends on author affiliations.

## Quick start

1. Prepare the `test` roster and `published_papers` tabs. For a new spreadsheet, see [setup](USAGE.md).
2. Open **Extensions → Apps Script**. Add or replace [Collaboration.gs](Collaboration.gs) and save. Keep one copy of the module.
3. Run `checkOverseasCollaborationInput`, then `updateOverseasCollaborations`.
4. If the final `pending` count is positive, rerun the update after any service backoff. The script reuses cached results. Review `Collaboration_Checks` for gaps even when `pending` reaches zero.

[Input columns and counting rules](DATA_FORMAT.md) · [Changelog](CHANGELOG.md)
