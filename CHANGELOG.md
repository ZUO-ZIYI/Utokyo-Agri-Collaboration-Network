# Grant v1.0

First public release of the Grant add-on for Google Sheets, based on the internal `grant-v1.5` revision.

- Match Researchmap grants against KAKEN, JST Project DB, and SATREPS and retain the source links and available official project text.
- Analyze overseas fieldwork, collaboration, and institutional or resource contributions with Gemini 3.5 Flash-Lite. Use Researchmap descriptions or titles when official summaries are unavailable.
- Validate quotes against the source material, record evidence provenance, and correct rejected evidence through bounded follow-up requests.
- Generate FY2022–FY2026 PI and Co-I summaries plus country, institution, and project details. Apply matching styles from Collaboration tabs when available.
- Include a fictional workbook, CSV inputs, and offline smoke checks. Each installation uses its own Gemini API key stored in Apps Script Script properties.
