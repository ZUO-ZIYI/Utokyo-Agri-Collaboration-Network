# Data format for publication-v1.4

Match the header names and case shown below. The script locates columns by header name. The default input tab names are `test` and `published_papers`.

## Member input (`test`)

The existing seven-column layout is supported:

| 研究部門 | 研究室 | 職名 | 氏名 | ふりがな | rm_id | rm_link |
| --- | --- | --- | --- | --- | --- | --- |

The analysis uses `氏名` and `rm_id` / `rm_link`. Each row needs a name and a researchmap ID or profile URL. IDs are case-sensitive. An ID and URL must point to the same researcher. Each member ID must be unique.

Legacy `researcher_name` / `researcher_id` headers are also supported. No real member entries are included in this release.

## Paper input (`published_papers`)

| Header | Requirement |
| --- | --- |
| `researcher_id` | Required header. It identifies the listed researcher. |
| `publication_date` | Required. It supplies the paper date. |
| `identifiers.doi` | Required header. A single valid DOI is needed for author and funder lookups. Cells support a DOI string or a JSON string array. |
| `paper_title.en` or `paper_title.ja` | At least one title header is required. English is preferred when present. |
| `publication_name.en`, `publication_name.ja` | Optional journal names. |
| `identifiers.pm_id` | Optional PMID, used for PubMed lookup when available. A returned record must match the requested DOI. |
| `@id` | Optional official researchmap paper URL used for conservative member matching or conflict detection. |

Supported dates include Google Sheets date cells, valid Sheets date serials, and text in year, year-month, or year-month-day format. Year- or month-only dates that straddle the end of the analysis period require review. Papers dated after the run date are outside the period. Multiple or invalid DOIs and conflicting source dates appear in the checks tab.

## Output

`Collaboration` uses these English headers:

1. Researcher
2. researchmap ID
3. Overseas Coauthor
4. ORCID
5. Institution / University
6. Country / Region
7. Country Code
8. Original Affiliation
9. ROR
10. Publication Date
11. Paper Title
12. Journal
13. DOI
14. Paper URL
15. Assessment Basis
16. Review Status
17. Metadata Retrieved At
18. Author Position

`Collaboration_Checks` headers are Researcher, researchmap ID, Publication Date, Paper Title, DOI, Author, ORCID, Status, Notes, Original Affiliations, Source URL, Metadata Retrieved At.

`_Collaboration_Cache` stores metadata and retry state in a hidden tab.

## Reporting period

The default period starts on January 1 of the fourth preceding calendar year and ends on the run date in the spreadsheet's time zone. A 2026 run, for example, reports 2022 through 2026, with the 2026 columns covering the year through the run date. The same period applies across the summary and breakdown tabs. Historical rows may remain in `Collaboration`.

Known correction notices are excluded from the metrics. An eligible international coauthor has a reported overseas affiliation, with no reported Japanese affiliation on that paper. Where the metadata confirms the overseas country and the institution name is pending, the paper and collaborator still count in the relevant non-institution metrics. Reported countries describe affiliation locations.

## Researcher summary and annual metrics

`Collaboration_Summary` has one row per roster researcher. The first nine columns are ordered as follows.

| Researcher | researchmap ID | Period Start | Period End | Total Papers | Internationally Coauthored Papers | International Coauthorship Rate | Unique International Collaborators | Provisional Collaborator Identities |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |

Four columns are appended for each calendar year in chronological order. For example, the first group in a 2026 run is `2022 Total Papers`, `2022 Internationally Coauthored Papers`, `2022 International Coauthorship Rate`, and `2022 Unique International Collaborators`.

| Metric | Counting rule |
| --- | --- |
| `Total Papers` | Counts distinct in-period papers from the input, including records without a usable DOI. Researchmap record keys help deduplicate these records. |
| `Internationally Coauthored Papers` | Counts each distinct DOI with at least one eligible international coauthor. |
| `International Coauthorship Rate` | Divides international papers by total papers over the same period or year. A zero denominator yields a blank rate. |
| `Unique International Collaborators` | Counts eligible identities once per period or year. A collaborator may appear in several annual groups and counts once in the five-year overview. |
| `Provisional Collaborator Identities` | Counts provisionally grouped identities for the entire reporting period. |

A deduplicated paper with conflicting publication years can count in the period total without a year assignment. Such records can make the period total larger than the sum of the annual counts.

## Collaborator, country, and institution breakdowns

These tabs share the first four columns `Researcher`, `researchmap ID`, `Period Start`, and `Period End`.

| Sheet | Additional columns in order |
| --- | --- |
| `Collaboration_By_Collaborator` | `International Collaborator`, `ORCID`, `Count`, `Affiliation Country / Region`, `Institutions Reported in Papers`, `Identity Basis` |
| `Collaboration_By_Country` | `Affiliation Country / Region`, `Country Code`, `Internationally Coauthored Papers`, `Unique International Collaborators` |
| `Collaboration_By_Institution` | `Institution / University`, `Institution Type`, `Affiliation Country / Region`, `Country Code`, `ROR`, `Internationally Coauthored Papers`, `Unique International Collaborators` |

- `Count` is the number of distinct joint DOIs for the researcher and the collaborator.
- Country and institution groups each count a DOI and a collaborator identity once. If one paper includes two eligible collaborators at the same institution, that institution receives one paper and two collaborators. A paper or person can belong to several groups, so adding group counts can exceed the five-year total.
- The institution table uses ROR where available and normalizes recognized names and aliases. Clearly identified academic subunits can be grouped under their parent university. Pending or ambiguous institution labels are omitted. `Institution Type` is inferred from the name and uses `Unclassified` where the name is inconclusive.
- The breakdowns are ranked by joint papers within each roster researcher. Names and country labels refer to affiliations in the included papers.

## Shared collaborators across the roster

`Collaboration_Shared_Collaborators` has one row per overseas identity linked to at least two distinct roster members in the analysis period.

| International Collaborator | ORCID | Institutions Reported in Papers | Affiliation Country / Region | Connected Researcher Count | Connected Researchers (Joint Papers) | Distinct Joint Papers | Identity Basis |
| --- | --- | --- | --- | --- | --- | --- | --- |

`Connected Researchers (Joint Papers)` shows each roster member together with their distinct DOI count for that collaborator. `Distinct Joint Papers` deduplicates those DOIs across all the connected researchers. For example, counts of 3 and 2 with one shared DOI give 2 connected researchers and 4 distinct joint papers. Rows are ordered by connected researcher count, then by distinct joint papers, both descending.

Identity matching prefers ORCID. Grouping or links supported by a normalized name are provisional. Conflicting identities are kept separate. Check `Identity Basis` before using provisional shared-collaborator links.

## JICA and JIRCAS reports

The script evaluates each in-period researcher–DOI pair separately for the Japan International Cooperation Agency (JICA) and the Japan International Research Center for Agricultural Sciences (JIRCAS). These reports include Japanese affiliations. The overseas coauthorship tables retain their country-based eligibility rules.

### `Collaboration_Target_Institutions`

Each researcher has one row per institution, including institutions with zero matches. The first seven fields are `Researcher`, `researchmap ID`, `Period Start`, `Period End`, `Institution`, `Institution Name` and `ROR`.

| Field | Counting rule |
| --- | --- |
| `Affiliation Papers` | Distinct DOIs with a qualifying coauthor affiliation. The script checks Crossref and PubMed author records and matched OpenAlex authorships. Roster-name matches and authors flagged for review are excluded from this count. |
| `Funding Papers` | Distinct DOIs with a matching Crossref `funder` or OpenAlex `funders` record. A match can come from a recognized name, ROR ID, funder DOI or OpenAlex funder ID. Funding can count even when no coauthor affiliation matches. |
| `Combined Papers` | Distinct DOIs in the union of the two sets. A DOI appearing in both counts once. |
| `Unique Coauthors` | Distinct identities from affiliation matches, using ORCID or provisional name matching. |
| `Pending DOIs` | Researcher DOIs waiting for another batch or a service retry. |
| `DOIs With Incomplete Evidence` | Researcher DOIs with incomplete, stale or unresolved evidence after excluding pending DOIs. |

Three columns per calendar year follow in chronological order, repeating the affiliation, funding and combined counts. The two coverage fields apply to the researcher’s whole set of queried DOIs and repeat on both institution rows. A pending or incomplete DOI can already have a match from another source.

For example, if JICA appears in the author affiliations of two papers and funds three papers, with one paper in both sets, the combined count is four. The same DOI may count separately for JIRCAS or for a second roster researcher.

### `Collaboration_Target_Evidence`

Filter by `Researcher`, `researchmap ID`, `Institution` and `DOI`. Each row includes the publication date, title, `Evidence Type`, `Evidence Sources` and `Source URLs`.

- **Affiliation** rows identify the coauthor, ORCID when available, author position and affiliation evidence. Multiple coauthors may produce several rows for a single DOI.
- **Funding** rows consolidate the matching funder records from both sources into one row per researcher, DOI and institution. The coauthor fields are blank. `Funding Evidence` contains the reported funder names and identifiers when available.

The script reads structured funding metadata. A mention confined to acknowledgments can be absent from both databases. Funding evidence alone contributes only to the funding and combined counts. Neither a grant amount nor a specific award number is required.

## Common statuses

| Status | Meaning |
| --- | --- |
| `OVERSEAS_REPORTED` | Available paper affiliations were resolved outside Japan. This does not prove completeness. |
| `OVERSEAS_REPORTED_STALE` | Uses previously successful cached metadata after a refresh could not complete. |
| `REVIEW_REQUIRED_PUBMED` / `REVIEW_REQUIRED_OPENALEX` | New metadata flagged a saved row for review. |
| `EXCLUDED_JAPAN` | A Japanese affiliation excludes this author from the overseas metrics for that paper. The JICA and JIRCAS reports can still count the affiliation. |
| `MISSING_AFFILIATIONS` | No usable author affiliation in the available metadata. |
| `AFFILIATION_REVIEW` | Available evidence is insufficient to classify the author confidently. |
| `INSTITUTION_NAME_REVIEW` | The overseas country is confirmed and counts in the statistics. The institution name still needs review. |
| `SUPERSEDED_INSTITUTION_LABEL` | A historical country-only row has a corresponding named affiliation and is no longer counted separately. |
| `PUBMED_NOT_INDEXED` | No corresponding PubMed record was found by the implemented DOI search. |
| `PUBMED_LOOKUP_REVIEW` | PubMed lookup or record validation needs review. Read Notes. |
| `PUBMED_AUTHOR_MATCH_REVIEW` | Author identity evidence conflicts across sources. |
| `PUBMED_AUTHOR_LIST_DIFFERENCE` | Author counts differ across sources. The script evaluates usable author-level evidence separately. |
| `PUBMED_CORRECTION_NOTICE` / `PUBMED_CORRECTION_REVIEW` | A linked correction, retraction or relevant notice requires review. |
| `SAVED_RESULT_REVIEW` | A checks entry explaining why a saved row was flagged. |
| `PENDING_TARGET_EVIDENCE` | The target report has a lookup waiting for a later batch or service retry. |
| `TARGET_EVIDENCE_REVIEW` | Review incomplete or stale metadata, author matching or correction notices for the target reports. |
| `PENDING_*` | A query is waiting for another batch or service backoff. |
| `RESEARCHER_SUMMARY` | Current per-member paper, result and diagnostic counts. |
| `ROSTER_NAME_MATCH` | A name matches the member roster and is excluded pending identity verification. |
| `NO_DOI` / `MULTIPLE_DOIS` / `INVALID_DOI` | No single usable DOI is available. |
| `DATE_BOUNDARY_REVIEW` | The date lacks the precision needed to place the paper within the period. |
| `SOURCE_DATE_CONFLICT` | Input records for the same roster member and DOI report conflicting publication dates. |

See the Notes and source links for the specific record. `Collaboration_Summary` counts confirmed overseas results, including accepted cached results marked stale.
