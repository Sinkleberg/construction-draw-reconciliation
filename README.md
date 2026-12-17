# Construction draw reconciliation

Local portfolio example for the fictional Willow Annex fit-out, project CT-027. The workbook turns two monthly invoice batches into a draw summary, an exception list and a cost-code reconciliation.

![Draw summary and same-total allocation test](outputs/construction-draw/draw-summary.png)

## Results

| Intake | Net source invoices | Held | Draw requested |
| --- | ---: | ---: | ---: |
| March 2026 | $4,030.25 | $0.00 | $4,030.25 |
| April 2026 | $6,779.75 | $1,685.00 | $5,094.75 |
| Total | $10,810.00 | $1,685.00 | $9,125.00 |

The April draw includes a **$185.50 credit**. It excludes the repeated $1,260.00 invoice and the $425.00 invoice with a missing cost code. Seven of nine packet pages enter the draw. Each code stays below its March and April approval ceilings. The April cumulative ceiling is $10,300.00, with $1,175.00 remaining across the three codes.

**Buyer-facing example.** My portfolio includes a tested two-month Excel draw package with fictional invoice PDFs, page-level traceability and checks that catch misallocated costs even when the draw total ties.

## Files

- [Draw workbook](outputs/construction-draw/willow-annex-draw.xlsx) with the draw summary, approved schedule, invoice register, allocations and PDF reconciliation.
- [Invoice packet](output/pdf/invoice-packet.pdf) with all nine source pages, including the credit, repeat and missing-code examples.
- [Approved schedule](output/pdf/approved-schedule.pdf) with the cumulative cap by code at each month-end.
- [Verification results](evidence/verification.json) with the clean workbook and corrupted-copy results in integer cents.

## Five-minute walkthrough

1. Open **Draw**. Check that E8 is $5,094.75 and E9 is $9,125.00. In row 14, add the $930.00 March draw to the $1,190.00 April draw for electrical. The $2,120.00 result leaves $380.00 under its $2,500.00 April cap.
2. Open **Allocation** and the invoice packet. Page 6 carries the $185.50 credit in row 12. Pages 2 and 8 carry invoice PI-0184 with the same contents. Row 14 holds the April repeat. Page 9 and row 15 show the missing code. Both held rows contribute $0.00 to the request.
3. In a disposable workbook copy, set **Allocation!C10** (page 4) to `26-050` and **Allocation!C13** (page 7) to `03-100`. The requested amount still ties to $9,125.00. Look at **Checks!H12:H14** for the offsetting $1,114.75 code variances and **Checks!I22** and **Checks!I25** for the failing pages. **Draw!J14** flags electrical over its April ceiling by $734.75. Close the copy without saving.

## Rules and limits

- Intake month assigns the draw period. Invoice date stays available as a separate field. The March draw serves as the prior draw in this example. April contains only the net amount requested this month.
- The source register preserves document order. The first occurrence of the project, vendor and invoice ID is eligible. A repeat is held, and a credit memo has its own invoice ID and signed value. Missing and unrecognized source codes and invalid proposed codes are held. Codes must match an approved value literally. A wildcard such as 03-* is not a match for 03-100.
- Charge code is an editable field for the reviewer. A valid but incorrect code can enter the calculation and change its ceiling check. The PDF comparisons identify those cases for review before use.
- This is a fixed nine-page, two-period template. Regenerate and reverify if the packet order, page count, periods or schedule change. The fixture uses text-layer PDFs and USD. Retainage, tax, prior disbursements and lender forms are outside its scope.
- The saved XLSX was reopened and recalculated in Artifact Tool. An independent Python check parsed both PDFs and the saved XLSX. Native desktop Excel behavior was not exercised.

## Reproduce locally

The Python steps require ReportLab, pypdf and Pillow. The workbook builder imports `@oai/artifact-tool` from the local runtime. If using the Codex bundle on Windows, point a junction named `node_modules` in this directory to the bundle's Node packages, and run the commands with the bundle's Python and Node executables.

~~~powershell
python -B make_sources.py
python -B verify.py --prepare
node build_draw.mjs
python -B verify.py --swapped .qa/allocation-swap-control.xlsx |
  Set-Content -LiteralPath .qa/verification.json -Encoding utf8
python -B make_visual.py
~~~

The builder runs its controls on a reopened in-memory workbook, writes the corrupted copy under `.qa`, and preserves the delivered workbook. The verifier reads the saved PDF and XLSX files directly, with no dependency on the fixture file or builder calculations. The visual uses rendered workbook ranges.
