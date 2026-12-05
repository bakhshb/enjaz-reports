# Report acceptance

## Acceptance checks before delivery

- Verify actual PDF coordinates: numbering (`#`, `م`, or transaction number) is on the right of every rendered table. Reject visibly LTR output even when the PPTX contains `rtl=1`. Use the shared renderer for LibreOffice exports; never change the editable source's column storage to compensate for an exporter that ignores table direction.

- Every PowerPoint table has native RTL direction enabled, including support requests, transactions, digital details/challenges, and continuation tables. Reject a deliberately disabled RTL property even if Arabic text is right-aligned. Confirm numbering at the right, intact merges, unchanged field/value associations and widths, and readable Latin task codes after native rendering.

- `إجمالي المهام = مكتملة + على المخطط + متأخر + معلق`; each status total across sectors must equal the summary, and the sum of all task-detail sections must equal the total.
- `إجمالي مشاريع سهيل = مكتملة + على المخطط + متأخر + لم تبدأ`; sector totals and the number of project-detail records must match the summary.
- `إجمالي المعاملات = مكتملة + على المخطط + متأخر`; sector totals must match the summary, and the number of records in the delayed-transactions table must match the `متأخرة` indicator. `لم تبدأ` must not appear in transaction indicators, chart data, or acceptance arithmetic.
- Verify that completed and delayed summary tables contain the corresponding detail records, that `المعلقة` comes from task details, and that `طلبات الدعم` comes from its own source table. Never auto-fix source conflicts; report the conflicting cells.
- Every required source record must appear once in its destination table, except for intentional appearances in both summary and details. No empty table may remain, and no stale update text may remain where the source field is blank.
- Verify every detail-table status cell against the status-style map after all row copies, splits, and slide moves. The same normalized status must never appear with different fills, and `مكتملة` must not retain the green `على المخطط` fill.
- On every slide containing multiple tables, inspect all visible inter-table gaps together at full size. They must be consistently small; no pair may touch, overlap, or leave a noticeably larger blank band than the other pairs.
- Summary table title and header rows must have explicit positive heights in generated slides. The validator rejects unresolved auto-height rows and overlapping table frames; PowerPoint rendering confirms the visible rows and gaps, especially on «ملخص المهام» in both models.
- All displayed numbers, including chart data labels, must match their source. Embedded workbook data and chart caches must be consistent.
- Every bar segment in the tasks, Suhail and transactions summary charts shows its value. The masters hide labels on individual sample points and on the delayed/suspended series; the builder clears those overrides and `validate_report.py` rejects any that remain.
- Open the generated file and recheck PowerPoint integrity and relationships. It must open directly without `Repair`, `Found a problem with content`, or any repair prompt, and it must contain no external or missing Excel links. Verify that `Edit Data` for every chart uses the workbook embedded inside PowerPoint. Render the slides and compare them visually against the PDF/template for fonts, sizes, positions, RTL behavior, clipping, overlaps, and table boundaries. Each summary is one slide. The only accepted exception is the appendix slide of business rule 9, and only together with its `space` notice; any other summary continuation slide is a failure. A shrunk summary table uses one size throughout, not below 8 pt, and must stay readable in the render.
- Verify that the template fonts are actually available, including `Abar Mid` and `Abar Mid SemiBold`. If the runtime substitutes fonts or cannot edit the template while preserving formatting, explain the specific limitation before producing a differently formatted report.
- Do not claim that the report was tested in PowerPoint or visually validated unless those checks were actually performed. Creating or updating this skill alone is not a full population test.

## Updated template acceptance

- Use the user-approved current master and matching PDF reference. Preserve Abar typography when populating empty cells and duplicating rows or slides. Verify the generated PowerPoint and exported PDF, especially transaction bodies and ملاحظات columns.
- Omit a sector from charts only when every plotted status is blank or zero. Retain any sector with a positive count in any plotted status. Apply this to chart caches and embedded workbook categories, without changing source workbooks, totals, or detail records. For entirely empty data, show no named sector or bar and retain zero KPI indicators.
- Acceptance requires normal, empty, new-sector and overflow cases to reconcile with source records, open without PowerPoint repair, and pass final visual inspection for Abar, readable text, no clipping, no overlap and correct pagination.

- Verify actual font usage in the exported PDF, not just font declarations in PowerPoint. On the validated Windows host, PowerPoint SaveAs PDF substituted Calibri even for the unchanged approved master; Adobe PDFMaker preserved Abar and matches the supplied reference export route. If an exporter substitutes fonts, use a verified available exporter and repeat the visual check. Never mark font acceptance passed from successful export alone.

## Suhail update rich-text acceptance

- Leading `تاريخ التحديث` and its date are bold; all following prose remains regular, including same-line text and other dates.
- Two or more source paragraphs after the date become native bullets in source order, including unmarked items like the supplied 08 October report. Explicit lists also qualify, without duplicate typed markers. A single paragraph/item receives no bullets.
- Reconcile source wording allowing only conversion of source list markers to native bullets; preserve all substantive text; leading/trailing empty paragraphs may be trimmed.
- Final visual review must confirm Abar, Arabic direction, readable bullet alignment and no clipping after formatting. These checks remain pending until run on the changed implementation.

## Table font size acceptance

Every visible table run must be 11 pt, including title/header rows, blank-cell defaults, statuses, notes and the Monday agenda. Verify generated PPTX content, not only the template or instructions. The weekly read-only gate rejects a 10 pt run; the Monday gate normalizes ordinary cells and validates status cells against 11 pt approved styles. Preserve other formatting and recheck rendered row heights, clipping and pagination at 11 pt. Previous 10 pt layout measurements must be regenerated. The one exception is the summary tables, which look the same on all summary slides. Their body cells may carry the compact margins (and no other margin change is accepted). All summary tables must agree on margins, and a summary table below 11 pt must have the compact margins. The three non-digital summary slides (tasks, Suhail, transactions) use one size, down to 10 pt by default, and the digital summary table is at most that size (down to 8 pt). Detail tables and appendix slides stay at 11 pt with the template margins.

## Table column alignment

Check every summary and detail table, headers and body, against the per-column alignment in [business rules](business-rules.md#table-column-alignment).

## Suhail summaries and details regression

Generate both report types with a dated multi-item update and a dated single paragraph in Suhail summary and detail cells. Confirm the supplied date label/date alone are bold, body text is regular, multiple source list items have native RTL bullets without duplicate markers, and prose has none. Remove bold or a bullet from a summary output deliberately: the delivery gate must reject it. Reconcile each summary against its own input. Render final bytes in PowerPoint and inspect summary and detail cells at 11 pt for clipping, overlaps and readable Arabic. Repeat the build using the installed skills and verify installed code hashes match the tested repository files.


## Detail artwork acceptance

- Normal, empty, new-sector and overflow builds must pass data checks. Every generated detail/continuation slide must retain the approved layout/master artwork and visible inherited graphics.
- All four header buttons (text and background) must target their correct current sections, including transactions.
- Reject deliberately hidden slide/layout graphics, deleted logo/footer/button, wrong layout, missing/wrong navigation links, moved artwork and table IDs colliding with grouped shapes. Validation must not repair the damaged input.
- Open the output in native PowerPoint without repair. Compare header/footer regions on every detail/continuation page against an unchanged-master export, including two consecutive exports of identical PPTX bytes. Inspect content/layout separately; artwork checks do not replace font, table and source reconciliation checks.
- Preserve input/template hashes; verify that the installed generator and validator match the tested repository files.

## Two-model acceptance

- When only the three Excel files arrive and no model is specified, the agent asks once which approved model to use. An explicit choice is honored without asking again. With no reply it builds the digital model when the digital PDF is among the inputs and the current model otherwise, and names the model in the final reply. Choosing the current model retains its original master and three-input workflow.
- Choosing the digital-experience model requires the current landscape PDF. Verify the bundled second-master hash, render every PDF page, inspect the extractor's JSON (summary and merged `detail_sectors`) against those pages, correct text-layer errors, and reject unreviewed JSON, a PDF hash mismatch, or a JSON that still carries source page suffixes or «(تتمة)» rows.
- The digital slide contains the PDF's four independent percentages, sector rows (including blanks and `قيد الدراسة` notes), and one «أبرز التحديثات» table (`# | المنظور | التحديث`) with the reviewed, rewritten page-one notes in source order; a two-point row shows native bullets. No numerical or note sample from the master remains. Card labels, doughnuts, progress bars, sector data labels, chart caches, embedded workbooks, and update cells agree with the reviewed source.
- The digital summary retains the approved fixed «آلية الاحتساب» note between the indicators and sector chart: 10% for readiness (requirements, meetings and coordination), 5% for target dates, and the remainder for actual completion of guide requirements. Its Arabic wording and bold label remain legible, with no overlap or clipping.
- The new slide is in the approved position; five header destinations work for the digital model, including grouped buttons. Existing summary/detail reconciliation, typography, status, layout-artwork and visual checks pass for both models. A source with more sectors or page-one notes than the master's sample rows builds without stopping: the chart takes every sector, the summary table gets more rows of the same style, and the summary shrinks on its slide if needed. No amount of data stops the build for lack of space; what was done instead is in the notices.
- Open each model's generated PPTX in PowerPoint without repair. Compare the digital slide to page one of the supplied PDF and the approved second master at full size; verify Arabic, 11 pt table text, no clipping or overlap, correct sector-note placement, and intact footer/logo. Final visual acceptance follows the last edit and validation.
- The digital detail block follows the detail divider's Suhail details, stays contiguous before the thank-you slide, and the divider's digital-details button opens its first slide. Every slide retains the approved header/footer artwork, the four cards and 11 pt tables; no master sample row, card or challenge survives. A missing source page (a broken «(k/n)» sequence) or an unreadable table fails clearly.

## Digital detail pagination acceptance

The landscape source PDF never dictates the slide layout. Reject any digital output that reproduces it:

- **Sector, not page.** One sector = one contiguous run of slides. The slide count follows the data; it must not equal the number of source pages by construction, and no slide may hold only update or challenge tables. Sectors appear in source order.
- **No premature page break.** A detail slide whose last table ends while the next record of the same sector would still fit above the footer clearance fails (the validator checks this with the approved row heights; the rendered slide confirms it). A slide that ends around mid-page while the sector continues is the last-week failure and is rejected.
- **Output-only suffixes.** «(k/n)» in a detail title must reflect the output slides of that sector (n = its slide count, k sequential); a single-slide sector has no suffix. No source suffix survives in a title, and the reviewed JSON titles carry none.
- **Continuation headings.** «(تتمة)» appears only as the first row of a continuation slide, repeating the section heading that is still open; it never appears mid-slide and is never copied from the source. A continuation slide whose first record belongs to an open section without that heading fails.
- **Rows reconcile per sector.** Concatenating a sector's slides (continuation headings removed) equals the reviewed `rows` exactly: same count, same order, no duplicate at slide boundaries, every section heading styled with its perspective fill (a new heading that names no perspective takes the previous heading's fill, or the sector's first perspective with a percentage).
- **Updates, then challenges, once per sector.** «أبرز التحديثات / التحديث» and then «التحديات / التحدي» sit on the sector's last slide, below the last records with the same small gap as other detail tables, numbered from 1 each. An empty list has no table. Together they cover every source note of the sector (a mixed note may be split in two); none is dropped or invented. Each item reads as formal government Arabic in short declarative sentences with no colloquial word; an update is the statement itself with no title, a challenge reads «عنوان قصير: النص»; every number and date of the source is kept and no task code remains.
- **Cards.** All four cards on every slide of a sector show the sector's reviewed values (percentages, «معلق» or «لا ينطبق»).
- **Codes readable.** Latin task codes (`INF-01`, `U-01..09`, `CS-06/13/21/77`, `SIP Trunk`, `FCR`) read left-to-right in the rendered PDF; a reversed code such as «U-09..01» or «knurT PIS» fails visual acceptance.
- **Extractor failures block.** If `digital_maturity.py` rejects the PDF, the required source cannot be read and the report stops with that error; building the digital slides by hand from the PDF pages is not an accepted workaround.

## Notices and manual edits

- Every build leaves `<report>.pptx.notices.json` when it made a best assumption (unknown status, unreadable source value, tight space, estimated heights, a layout finding of the gate). The delivery reply repeats each notice. A delivered report with a notice the reply does not mention fails acceptance.
- A report is final only from a `measured build`. A `PROVISIONAL build` is a draft: a stale or malformed `--measurements` file, or a failed LibreOffice measurement under `--measure`, gives one with a `layout` notice. A provisional deck is delivered only as a draft with that notice repeated to the user. Notices are in Arabic and are repeated as written.
- After the typography pass every table paragraph has a fixed line spacing of 1.2 times its font size as the first element of its paragraph properties (before any bullet element), and a measured row is its line count times that spacing plus the cell margins and the 0.06 in safety padding of the measure step. LibreOffice and PowerPoint place the baseline of such a line differently (LibreOffice's place depends on its version), so the PDF preview (`report_common/render.py`) moves table text to where PowerPoint draws it, using a baseline position measured once for the installed LibreOffice; the measure step reads baseline distances and does not use that shift. A layout file measured before this spacing is rejected as stale.
- After the typography pass every table paragraph ends with 11 pt Abar end-of-paragraph properties and every row has its own row ID, so a row the user inserts in PowerPoint and text typed into an emptied cell keep the table's look.
- `report_common/reflow.py` on a hand-edited report restores row heights, «#» numbering and table stacking in a new file, leaves the edited file unchanged, and names any slide whose tables pass the footer.
