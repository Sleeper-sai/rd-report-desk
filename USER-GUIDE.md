# RD Report PDF for Excel — User Guide

Version 1.1.0

## 1. Install or update the add-in

RD Report PDF runs in **Microsoft Excel desktop for Windows**. To install it on another computer, get the signed VSTO deployment from your administrator or the person who built the add-in.

1. Close Excel after saving your work.
2. Run the deployment's `setup.exe` if supplied. Otherwise, open the signed `.vsto` file from its published folder. Keep the accompanying files in that folder.
3. Open Excel and look for the **RD Report** tab. If your organization manages add-ins and the installer is blocked, contact your administrator.

If you built the add-in locally, the development build registers it for your Windows account. Restart Excel after each rebuild to load the updated version.

### Uninstall the published add-in

Close Excel, then open **Windows Settings → Apps → Installed apps**. Find **RD Report PDF** and choose **Uninstall**. If the add-in was registered by a Visual Studio development build, remove it using that project's **Build → Clean Solution** command. Reopen Excel afterward.

## 2. Set your export folder

1. In Excel, open **RD Report → Set Export Folder**.
2. Select the folder where you want PDFs saved.
3. Click **OK**. Excel remembers the folder for your Windows account.

Use **RD Report → Open Export Folder** to open it in File Explorer. To change it later, use **Set Export Folder** again.

## 3. Prepare the Excel report

Open the exported **RD Installment Report** workbook. For a single-report export or monthly analytics, select the worksheet containing the report detail table.

The add-in uses the standard RD export layout, including **E-Banking Ref No**, **RD Account Number**, and **RD Total Deposit Amount**. Monthly analytics also reads **Last Created Date & Time**, **RD Denomination**, **No of Installments**, **Rebate**, and **Default fee**. Keep the original report headers and values. The comparison window shows the account name when the workbook includes **Account Name**.

## 4. Export detailed reports

### Export the active worksheet

1. Open the report and select its worksheet.
2. Click **RD Report → Active Sheet to PDF**.
3. Find the PDF in the configured export folder. This command saves directly without a Save As dialog.

Each E-Banking reference starts on a fresh page. A long reference group may span multiple pages. The filename counts reference groups. For example, two groups from `Example RD Report.xls` produce `Example RD Report - 2 reports.pdf`. If the name already exists, the add-in adds a suffix such as `(2)`.

### Export several workbooks

1. Click **RD Report → Report Files to PDFs**.
2. Select the report workbooks. Use **Ctrl** to select individual files.
3. Excel creates one PDF per workbook and displays a summary of successes and errors.

If the saved folder is unavailable, batch export asks for a folder for that run. If a workbook has several eligible report worksheets, open it and export the intended sheet with **Active Sheet to PDF**. Excel opens closed workbooks read-only with VBA macros disabled during batch export.

## 5. Export monthly analytics

1. Select the report worksheet with the period you want to analyze.
2. Click **RD Report → Analyze Active Sheet**.
3. Review the first and last record dates for each available month. All months start checked. Use the checkboxes to keep one or several months, or **Select All** to keep every month. Click **Continue**.
4. Complete the exact-match review if it opens. If the add-in flags near matches, compare the highlighted payment fields and click **Continue**.
5. Review the original, excluded, and final record counts and deposit totals. When you select multiple months, the dialog also shows combined totals.
6. Choose **PDF** or **Excel workbook (.xlsx)**. For PDF, check **Include PDF reference audit appendix** if you want a reason for every included or excluded reference. Click the save button to export, or **Cancel** to exit without saving.

The **Last Created Date & Time** assigns each record to a calendar month. Each month starts with a daily summary showing the number of records, distinct E-Banking references, and deposit totals. Only dates with records included in the export appear. The next page groups references by their monthly deposit total and counts how many references have each amount. For instance, if three references each total INR 20,000, the table shows INR 20,000 with a count of three.

The analytics PDF uses portrait A4. Excel exports contain filterable daily totals, deposit amount groups, and a **Reference Audit** worksheet. The optional PDF appendix shows the same audit decisions and reasons. A workbook spanning several months includes a section for each month. The filename includes the month or month range, such as `Example RD Report - Monthly Analytics - 2026-10.pdf`.

### Combine multiple report files

1. Choose **RD Report → Analyze Report Files**.
2. Select the Excel reports you want to combine. Use **Ctrl** to select individual files, then click **Open**.
3. Choose which months to include, then review any exact or near matches across their records. Confirm the totals, choose **PDF** or **Excel workbook (.xlsx)**, and save.

The add-in saves one output file for all selected reports, with a section for each calendar month. Identical occurrences under the same reference and creation timestamp are counted once across overlapping files. If a file contains multiple identical rows, the combined report preserves the highest occurrence count found in any selected file. The reconciliation window shows any overlaps removed before duplicate review.

The final **Source Files** section lists workbooks with records in the exported months, along with their rows read, overlapping rows, and rows included in the final totals for those months. If a workbook cannot be read or has multiple eligible report sheets, correct the source selection and retry to ensure the combined export covers the intended files.

## 6. Review matching references

The review opens when different E-Banking references within the same calendar month contain the same complete set of installment records. The comparison uses RD account number, denomination, deposit amount, installment count, rebate, and default fee. The row order and timestamps within the month do not affect the match. Repeated rows count in the comparison.

1. In the upper table, read the matching references, each reference's record date or range, its record count, and total deposit.
2. Search by E-Banking reference or RD account to find a group. Click a reference row to see the group's installment records in the lower table. The references are stacked vertically and shown in different background colors. Compare the same **Row** number between references. The view includes account names, account numbers, and payment details.
3. Check the references you intend to include. Choose at least one per group. Use **Select All References** only when every matching reference should count, including references hidden by the current search.
4. Click **Review Totals**. Only checked references from the matching groups count toward daily and monthly totals. To abandon the export, click **Cancel**.

The **Duplicate Reference Review** section beneath the deposit amount groups marks each matching reference **Included** or **Excluded**, with its date and total deposit. Excluded reference numbers are struck through. Longer sections can continue onto additional pages. Identical installment details can occur under different references, so use the dates and supporting records to decide what belongs in the totals.

Near matches have the same RD account entries in the same month, but at least one payment detail differs. Repeated entries for an account count when comparing account lists. Click a reference to compare aligned installment rows. The window highlights differences in denomination, installment count, deposit, rebate, or default fee. Near-match review is informational. Only the exact-match checkboxes affect totals.

## 7. Troubleshooting

| What you see | What to do |
|---|---|
| The **RD Report** tab is missing | Restart Excel. Go to **File → Options → Add-ins**, choose **COM Add-ins** in the Manage list, and click **Go**. Check that **RD Report PDF** is listed and enabled. |
| The add-in asks for an available folder | Open **Set Export Folder** and choose a folder you can write to. **Open Export Folder** confirms the location. |
| Excel cannot find a report sheet or column | Open the original RD Installment Report, select its detail worksheet, and check that the original headers are present. |
| Monthly export names a row with an invalid date or amount | Check the specified row in **Last Created Date & Time** or **RD Total Deposit Amount**. Correct the source value or re-export the report. |
| The duplicate review will not continue | Check at least one reference in every matching group, or use **Select All** if each should count. |
| Excel reports a failure during export | Note the error code and the export step reported by the add-in, if shown. Check that the destination is writable, and retry with the report worksheet active. |

Reports and exported PDFs may contain account information. Use an approved storage location and follow your organization's handling rules when sharing them.
