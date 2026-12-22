# Changelog

## publication-v1.4

- Added `Collaboration_Target_Institutions` with separate JICA and JIRCAS totals for each researcher and year. Affiliation and funding counts share a combined total that counts each DOI once.
- Added `Collaboration_Target_Evidence` with DOI-level funding records, coauthor affiliations and source links.
- Added structured funder matching from Crossref and OpenAlex. Existing cache entries without funding fields refresh in batches.
- Added coverage counts and review statuses for pending or incomplete target evidence. The original overseas reports continue to use author affiliations.

## v1.3

Based on v1.2. The release adds geographic, annual, and shared-collaborator reporting to the existing overseas coauthor workflow.

- Added per-researcher summaries by overseas affiliation country and institution. Each group counts distinct papers and distinct collaborator identities.
- Added institution name normalization, ROR identifiers when available, and a name-based institution type. An affiliation with a confirmed country and a pending institution name can still count in the country summary.
- Kept the five-year totals at the front of `Collaboration_Summary` and added annual total papers, international papers, coauthorship rate, and unique international collaborators.
- Aligned the reporting period to the current calendar year through the run date and the four preceding calendar years by default. Historical affiliation rows remain available in `Collaboration`.
- Added `Collaboration_Shared_Collaborators` for overseas collaborators who jointly published with at least two distinct roster members. The table lists the paper count for each researcher and deduplicates the overall paper count by DOI.
- Kept the researchmap importer as a separate source file.

## v1.2 — 2026-12-07

Published the collaboration script finalized on 2026-12-03.

- Integrated DOI-based OpenAlex supplementation into the collaboration script and kept the researchmap importer as a separate source file.
- Added per-researcher collaboration metrics and a sorted collaborator breakdown with distinct shared-paper counts, reported affiliations, and identity evidence.
- Allowed usable source evidence to support a result when another lookup is incomplete or has a DOI mismatch. Kept review flags for conflicting evidence.
- Expanded recognition of countries in affiliation text and reused verified institution names. A report can count when an overseas country is verified even if the institution name is still pending.
- Updated the setup and data-format instructions for the four generated result and review tabs.

Regression checks included DOI mismatch handling, repeated affiliations, and unpunctuated affiliation addresses.

## V1 — 2026-12-01

Initial version for sharing the overseas collaboration analysis add-on.

### Included

- Google Sheets member and publication input from the existing researchmap data workflow.
- Crossref metadata plus PubMed DOI/PMID lookup and per-author affiliations.
- ROR institution and country matching, with Japan-affiliation exclusion.
- Per-researcher results, separate rows for multiple institutions, incremental inserts and duplicate prevention.
- English result headers, review diagnostics, caching and request limits.
- English introduction, installation guide and input/output documentation.

### Limitations of V1

V1's data sources and lookup flow do not provide complete author affiliations for every paper. Missing and ambiguous records remain under review. Further metadata or permitted publisher/full-text sources must be evaluated before extending coverage.

### Validation

Underlying logic: 31 synthetic tests and separate live GAS verification on 2026-11-30, including a repeat run without new duplicate rows. V1 changes the release label and documentation only; it does not add another metadata source or change the analysis behavior.
