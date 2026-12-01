# Anita Work Assistant

Local application for preparing the December 2026 utilization reports.

## Run locally

Requirements: Java 17+, Maven, Node.js 20+, and LibreOffice (for spreadsheet formula recalculation).

In one terminal:

```powershell
cd backend
mvn spring-boot:run
```

In another terminal:

```powershell
cd frontend
npm install
npm run dev
```

Open the Vite URL (usually `http://localhost:5173`). Upload the DRM `.xlsx` workbook. The two sanitized December report templates are bundled with the backend, so no sample workbook upload is needed. The app previews PDU counts and compares column headings before enabling generation. The result is a ZIP containing:

- `December_2026_ADU3_Jyotir_Integration.xlsx`
- `December_2026_CloudOps.xlsx`

The API keeps uploads in memory and uses temporary files only while LibreOffice recalculates the reports.

## Workbook expectations

The supplied report examples currently contain a `Data` tab, both December summaries, and an auxiliary `DRM Data` tab. Data-free template copies are bundled in `src/main/resources/templates`. Generated reports retain the three report worksheets, rename `Data` to `Data(Dec'26)`, and drop the auxiliary tab. The data sheet and source export must have a `Pdu Name` heading; casing, punctuation, spacing, and small spelling variations are accepted. Other columns are matched by normalized heading text. Any source or destination headings without a match are surfaced in pre-flight and block generation rather than being silently dropped. Constant Days is set to 22. Each report uses its own formula template with row references adjusted for its filtered rows.

Formula compatibility depends on LibreOffice's support. The CloudOps example's formulas currently point at original DRM row numbers after filtering; the generator uses the row-aligned December formulas from the Integration example for both reports. Generation stops if LibreOffice is absent or reports formula errors.
