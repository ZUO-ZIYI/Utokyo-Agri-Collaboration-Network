# Utokyo-Agri-Collaboration-Network — V1

**Initial version: V1**  
**Release date: 2026-12-01**

A Google Apps Script add-on that organizes overseas coauthors and their institutions from paper metadata. It reads a member list and publication records in Google Sheets, then uses Crossref, PubMed and ROR to build results for each listed researcher.

## Background

This add-on extends the researchmap data workflow used in the ARC-BRES SNS project. The original researchmap importer prepares the member and publication sheets. This repository contains the collaboration analysis module; it does not include the original SNS program. The module can also run with equivalent input sheets prepared by the user, without the full SNS program. Collaboration analysis runs separately and does not publish social media posts. It does not require Meta, Gemini or GitHub credentials.

## Workflow

researchmap → Google Sheets (`test` + `published_papers`) → DOI / PMID → Crossref + PubMed → author affiliations → ROR institution and country matching → results and review items

## Main features

- Analyze papers published in the rolling last five years.
- Group results by the listed researcher and sort newly inserted records by paper date.
- Exclude an author on a paper if any reported affiliation is in Japan.
- Save each author's institution in a separate row.
- Reuse cached queries and insert missing records without duplicating saved results.
- Keep missing, conflicting or unclear records in a checks sheet.

The analysis describes affiliations reported for each paper, not nationality, current residence or a complete record of all appointments. A result row is a researcher–paper–author–institution record, not one unique collaborator.

## Quick start

1. Prepare populated `test` and `published_papers` sheets with the required headers.
2. Open the target spreadsheet, then choose **Extensions → Apps Script**.
3. Add `Collaboration.gs` as a new script file and save it.
4. Run `checkOverseasCollaborationInput` to check the input.
5. Run `updateOverseasCollaborations`; complete Google authorization if prompted.
6. Read `Collaboration` and `Collaboration_Checks`. If a status contains `PENDING`, run the analysis again later.

No API key is required by this module. It does not install a timer; importing new papers does not itself run collaboration analysis.

- [Detailed use](docs/USAGE.md)
- [Input, output and status fields](docs/DATA_FORMAT.md)
- [Version history](CHANGELOG.md)

## Limitations of V1

**V1 cannot retrieve complete author and affiliation information for every paper using Crossref, PubMed and ROR alone.** In tests of the current dataset, some author affiliations were still missing or could not be matched with enough confidence.

- **Source coverage:** Crossref and PubMed may lack a paper or its author-level affiliations.
- **Different roles:** ROR helps identify institutions and countries; it does not supply missing author-to-institution links.
- **Matching uncertainty:** Names, ORCIDs, institution text and author lists may be incomplete or inconsistent.
- **Corrections:** Linked corrections or retractions require review. V1 does not automatically apply a corrigendum to the original record.
- **Classification limits:** No usable affiliation does not mean no overseas cooperation. Reported affiliations may omit appointments.
- **Execution limits:** Google Apps Script execution limits and provider rate limits may require several manual runs.

Unresolved cases remain in `Collaboration_Checks` and are not automatically added as confirmed overseas results. If new evidence conflicts with a saved result, its review status can be marked `REVIEW_REQUIRED_PUBMED` while the original data are retained. Review flagged rows before using them in statistics.

## Next steps

Evaluate additional metadata sources and permitted publisher or full-text sources to recover missing affiliations. Check DOI identity and author-to-institution links, keep source evidence, and retain manual review where the evidence is incomplete. Adding a new source is planned work, not a V1 feature or a guarantee of full coverage.

## Validation and privacy

The underlying analysis logic passed 31 synthetic tests and separate live GAS checks on 2026-11-30. A repeat live run added no duplicate rows. These checks do not prove complete metadata coverage or error-free institution matching. V1 changes the release label and documentation, not the analysis logic.

This release contains no real member list, account credentials or Script Properties export. Users prepare and authorize their own spreadsheet. Do not include private input sheets or credentials when sharing a copy.

## Data source documentation

- [Crossref REST API](https://www.crossref.org/documentation/retrieve-metadata/rest-api/)
- [NLM E-utilities](https://www.nlm.nih.gov/dataguide/eutilities/how_eutilities_works.html)
- [PubMed author affiliation XML](https://dtd.nlm.nih.gov/ncbi/pubmed/doc/out/230101/el-AffiliationInfo.html)
- [ROR affiliation matching](https://ror.readme.io/docs/api-affiliation)

## Feedback

When reporting a problem, provide the V1 version label, function name, error or status, and a non-sensitive DOI example if available. Do not post credentials or a private member list.
