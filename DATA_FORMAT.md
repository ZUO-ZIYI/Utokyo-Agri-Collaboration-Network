# Data format

## Input

Keep the first row of `orcid-test` as generated.

| Column | Required value |
| --- | --- |
| `orcid-link` | ORCID profile URL or hyphenated iD with a valid check digit |
| `english-name` | Researcher name used in every output tab |

## Output

Each row begins with `researcher_id`, `researcher_name`, `record_key`, `orcid_put_code`, `last_sync` and `orcid`. Both ID columns contain the bare ORCID iD. The name comes from the roster. The record key combines the iD, section and item code or position. The log uses the iD followed by `|log`. Sync times are UTC timestamps.

| Tab | Additional columns in order |
| --- | --- |
| `orcid-profiles` | `public_name`, `given_names`, `family_name`, `profile_url`, `biography` |
| `orcid-research_interests` | `keyword` |
| `orcid-research_experience` | `organization`, `department`, `role`, `start_date`, `end_date`, `city`, `country` |
| `orcid-education` | `organization`, `department`, `role`, `start_date`, `end_date`, `city`, `country` |
| `orcid-awards` | `organization`, `department`, `role`, `start_date`, `end_date`, `city`, `country` |
| `orcid-association_memberships` | `organization`, `department`, `role`, `start_date`, `end_date`, `city`, `country` |
| `orcid-research_projects` | `project_title`, `funding_body`, `funding_type`, `start_date`, `end_date`, `external_ids` |
| `orcid-published_papers` | `@id`, `paper_title.en`, `paper_title.ja`, `identifiers.doi`, `publication_date`, `publication_name.en`, `publication_name.ja`, `published_paper_type`, `display`, `orcid_work_type`, `identifiers.pm_id` |
| `orcid-misc` | `@id`, `title`, `work_type`, `publication_date`, `identifiers.doi`, `journal` |
| `orcid-import_log` | `status`, `papers`, `other_works`, `message` |

## Interpretation

- The importer selects the summary with the highest display index in each group. Dates retain the available precision, from year to full date.
- Employment, education, distinctions and memberships use the organization’s country. This field cannot establish nationality.
- Papers include `journal-article`, `conference-paper`, `review` and `research-article`. Other work types go to `orcid-misc`. The original type is preserved. Journal articles also receive the label `scientific_journal`.
- Titles marked Japanese or containing kana go to `paper_title.ja`. Other titles go to `paper_title.en` without translation. Journal titles use `publication_name.en` regardless of language.
- DOI and PMID columns hold JSON arrays of unique identifiers per work group. Funding external IDs are stored as JSON. Empty arrays indicate no matching identifiers.
- The import log records the latest attempt for each queried iD. Status is `OK` or `ERROR`. Counts refer to that researcher’s work groups.
