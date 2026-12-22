# Using publication-v1.4

## Upgrade from v1.3

1. Open the spreadsheet containing `test` and `published_papers`. Select **Extensions → Apps Script**.
2. Replace the contents of the existing collaboration file with [Collaboration.gs](Collaboration.gs). Save the project. Keep the existing researchmap importer and a single copy of the collaboration module.
3. Run `checkOverseasCollaborationInput` to check the roster, eligible paper count and date range. This step reads the spreadsheet locally within Apps Script.
4. Run `updateOverseasCollaborations` and complete any Google authorization prompts. The **Social media → Update collaborations** menu runs the same function when the bundled importer is installed.

The update creates the two JICA and JIRCAS reports automatically. It refreshes older Crossref and OpenAlex cache records that lack funder fields in batches. Leave `_Collaboration_Cache` in place between runs. Historical overseas affiliation rows stay in `Collaboration`.

## Start with a new spreadsheet

Use a spreadsheet-bound Apps Script project with the V8 runtime. Choose one way to prepare the inputs.

- **Existing data** — Populate the two tabs using the [required headers](DATA_FORMAT.md). Add [Collaboration.gs](Collaboration.gs) to the project.
- **researchmap import** — Add [code_v1.1.gs](code_v1.1.gs) and [Collaboration.gs](Collaboration.gs) as separate files in the same project. Save and reload the spreadsheet. Choose **Social media → Initialize this spreadsheet**, populate the `test` roster, then choose **Social media → Update researchmap**.

Run the input check and update described above. The collaboration module uses spreadsheet access and external requests. If you use an OpenAlex key, store it under **Project Settings → Script properties** as `OPENALEX_API_KEY`.

## Read the results

| Tab | What to look for |
| --- | --- |
| `Collaboration_Target_Institutions` | Two rows per researcher, one each for JICA and JIRCAS. Read the three period totals first, then the yearly columns. |
| `Collaboration_Target_Evidence` | Filter by researcher, institution and DOI. The evidence type identifies a coauthor affiliation or a funding record. |
| `Collaboration_Summary` | Overseas coauthorship totals, rates and annual metrics by researcher. |
| `Collaboration_By_Collaborator`, `Collaboration_By_Country`, `Collaboration_By_Institution` | Overseas collaboration breakdowns for each researcher. |
| `Collaboration_Shared_Collaborators` | Overseas coauthors connected to at least two roster members. Check `Identity Basis` for provisional links. |
| `Collaboration` | Saved overseas coauthor records and source evidence. |
| `Collaboration_Checks` | Pending queries, exclusions and evidence requiring review. |

## Continue a batch

Read the final, project-wide `pending` field in the execution log. It counts pending check entries. One DOI can generate several entries. If the count is positive, rerun `updateOverseasCollaborations`. When a service reports a rate limit, wait for the retry window shown in the checks or cache.

At `pending = 0`, review `TARGET_EVIDENCE_REVIEW` and other unresolved statuses. A zero count for an institution means the available metadata yielded no match. Funding mentioned only in full-text acknowledgments can be missed.

The log field `targetEvidenceRows` counts evidence rows. Use `Combined Papers` for distinct papers per researcher and institution. Keep annotations in a separate tab because the script regenerates the reports and checks.
