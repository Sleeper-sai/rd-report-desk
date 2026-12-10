# RD Report PDF for Excel — User Guide

Version 1.0.0

## 1. Install or update the add-in

RD Report PDF runs in **Microsoft Excel desktop for Windows**. To install it on another computer, get the signed VSTO deployment from your administrator or the person who built the add-in.

1. Close Excel after saving your work.
2. Run the deployment's `setup.exe` if supplied. Otherwise, open the signed `.vsto` file from its published folder. Keep the accompanying files in that folder.
3. Open Excel and look for the **RD Report** tab. If your organization manages add-ins and the installer is blocked, contact your administrator.

If you built the add-in locally, the development build registers it for your Windows account. Restart Excel after each rebuild to load the updated version.

## 2. Set your export folder

1. In Excel, open **RD Report → Export Settings**.
2. Select the folder where you want PDFs saved.
3. Click **OK**. Excel remembers the folder for your Windows account.

Use **RD Report → Open Export Folder** to open it in File Explorer. To change it later, use **Export Settings** again.

## 3. Prepare the Excel report

Open the exported **RD Installment Report** workbook. For a single-report export or monthly analytics, select the worksheet containing the report detail table.

The add-in uses the standard RD export layout, including **E-Banking Ref No**, **RD Account Number**, and **RD Total Deposit Amount**. Monthly analytics also reads **Last Created Date & Time**, **RD Denomination**, **No of Installments**, **Rebate**, and **Default fee**. Keep the original report headers and values. The comparison window shows the account name when the workbook includes **Account Name**.

## 4. Export detailed reports

### Export the active worksheet

1. Open the report and select its worksheet.
2. Click **RD Report → Export Active Report**.
3. Find the PDF in the configured export folder. This command saves directly without a Save As dialog.

Each E-Banking reference starts on a fresh page. A long reference group may span multiple pages. The filename counts reference groups. For example, two groups from `Example RD Report.xls` produce `Example RD Report - 2 reports.pdf`. If the name already exists, the add-in adds a suffix such as `(2)`.

### Export several workbooks

1. Click **RD Report → Export Report Files**.
2. Select the report workbooks. Use **Ctrl** to select individual files.
3. Excel creates one PDF per workbook and displays a summary of successes and errors.

If the saved folder is unavailable, batch export asks for a folder for that run. If a workbook has several eligible report worksheets, open it and export the intended sheet with **Export Active Report**. Excel opens closed workbooks read-only with VBA macros disabled during batch export.

## 5. Export monthly analytics

1. Select the report worksheet with the period you want to analyze.
2. Click **RD Report → Export Monthly Analytics**.
3. Complete the duplicate review if it opens, then find the PDF in your configured folder.

The **Last Created Date & Time** assigns each record to a calendar month. Each month starts with a daily summary showing the number of records, distinct E-Banking references, and deposit totals. Only dates with records included in the export appear. The next page groups references by their monthly deposit total and counts how many references have each amount. For instance, if three references each total INR 20,000, the table shows INR 20,000 with a count of three.

The analytics PDF uses portrait A4. A workbook spanning several months includes a section for each month. The filename includes the month or month range, such as `Example RD Report - Monthly Analytics - 2026-10.pdf`.

## 6. Review matching references

The review opens when different E-Banking references within the same calendar month contain the same complete set of installment records. The comparison uses RD account number, denomination, deposit amount, installment count, rebate, and default fee. The row order and timestamps within the month do not affect the match. Repeated rows count in the comparison.

1. In the upper table, read the matching references, each reference's record date or range, its record count, and total deposit.
2. Click a reference row to see the group's installment records in the lower table. The references are stacked vertically and shown in different background colors. Compare the same **Row** number between references. The view includes account names, account numbers, and payment details.
3. Check the references you intend to include. Choose at least one per group. Use **Select All** only when every matching reference should count toward the report.
4. Click **Export PDF**. Only checked references count toward daily and monthly totals. To abandon the export, click **Cancel**.

The **Duplicate Reference Review** section beneath the deposit amount groups marks each matching reference **Included** or **Excluded**, with its date and total deposit. Longer sections can continue onto additional pages. Identical installment details can occur under different references, so use the dates and supporting records to decide what belongs in the totals.

## 7. Troubleshooting

| What you see | What to do |
|---|---|
| The **RD Report** tab is missing | Restart Excel. Go to **File → Options → Add-ins**, choose **COM Add-ins** in the Manage list, and click **Go**. Check that **RD Report PDF** is listed and enabled. |
| The add-in asks for an available folder | Open **Export Settings** and choose a folder you can write to. **Open Export Folder** confirms the location. |
| Excel cannot find a report sheet or column | Open the original RD Installment Report, select its detail worksheet, and check that the original headers are present. |
| Monthly export names a row with an invalid date or amount | Check the specified row in **Last Created Date & Time** or **RD Total Deposit Amount**. Correct the source value or re-export the report. |
| The duplicate review will not continue | Check at least one reference in every matching group, or use **Select All** if each should count. |
| Excel reports a failure during export | Note the error code and the export step reported by the add-in, if shown. Check that the destination is writable, and retry with the report worksheet active. |

Reports and exported PDFs may contain account information. Use an approved storage location and follow your organization's handling rules when sharing them.
