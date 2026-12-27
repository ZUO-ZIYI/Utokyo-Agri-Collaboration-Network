# Using the ORCID importer

## First run

1. Open your Google Sheet and select **Extensions → Apps Script**.
2. Paste [ORCID_Import.gs](ORCID_Import.gs) into one script file and save. Replace any previous copy of this importer to avoid duplicate functions.
3. Run `initializeOrcid` and authorize the script when prompted. It creates one roster and ten output tabs under the `orcid-` prefix.
4. In `orcid-test`, add one researcher per row below the headers. Use a full ORCID profile URL or a hyphenated iD and the English name you want to display. Verify that the link belongs to the researcher. The script does not match names to profiles.
5. Run `updateOrcidData`. No separate researchmap script is required.

The script requests public records from `https://pub.orcid.org/v3.0/{id}/record`. It sends a bearer token only if you set the optional script property `ORCID_READ_PUBLIC_TOKEN`. Keep credentials out of the source and spreadsheet.

## Continue or refresh

Each run processes up to 30 researchers and stops starting new requests after about 160 seconds. Rerun the same function while `remaining` is positive. Changing the valid roster or its order resets the starting position. Running again after completion starts a fresh cycle.

A successful lookup replaces that researcher’s output. Failed lookups retain previous data and update the log. Removing a researcher from the roster does not delete past results. Keep manual notes in separate tabs.

## Check results

- **Skipped rows** appear in the Apps Script execution log. Check for empty or invalid links, conflicting hyperlink targets, missing names and duplicate iDs. The first valid entry for each iD is used.
- **Failed requests** appear in `orcid-import_log`. Zero remaining means the cycle ended. Check for errors before using the data.
- **Paused batch** means a request returned HTTP 401, 403, 429 or 503. Check access for 401 or 403, or wait before retrying for 429 or 503. The next run retries that researcher.

Public profiles may be incomplete. An empty output does not establish that a researcher has no publications or grants. The original collaboration script expects different input tabs and needs adaptation before use.
