# RD Report Desk

**An Excel add-in for recurring deposit reports.** Turn RD Installment Reports into print-ready PDFs, combine multiple workbooks for monthly analytics, and review matching installment records before they count toward your totals.

The ribbon tab is called **RD Report**. The v1.1.0 installer and Windows app list use the name **RD Report PDF**.

## Install on Windows

You need **Microsoft Excel desktop for Windows**, **.NET Framework 4.8**, and the **Visual Studio Tools for Office (VSTO) Runtime**. The installer can download missing prerequisites from Microsoft.

1. Open the [v1.1.0 release](https://github.com/Sleeper-sai/rd-report-desk/releases/tag/v1.1.0) and find **Setup.exe** under **Assets**.
2. Close Excel, run the installer, then reopen Excel and look for the **RD Report** tab.
3. Open **RD Report → Set Export Folder** to choose where detailed PDFs are saved. Use **Open Export Folder** to find them in File Explorer.

The current v1.1.0 package uses a development certificate for ClickOnce. Windows or Office may show a trust prompt. The SignPath application is pending. See the [user guide](USER-GUIDE.md#1-install-or-update-the-add-in) and [code signing policy](CODE-SIGNING-POLICY.md).

## Export and review reports

| In the RD Report tab | What it does |
| --- | --- |
| **Active Sheet to PDF** | Saves a detailed PDF directly to your export folder. Each E-Banking reference starts a fresh page. The filename includes the source workbook name and the number of reference groups. |
| **Report Files to PDFs** | Creates one detailed PDF per selected workbook. |
| **Analyze Active Sheet** | Lets you choose one or more months from the active report and export monthly analytics. |
| **Analyze Report Files** | Combines records from selected workbooks, checks for overlap across files, and lists the contributing files in one analytics export. |

Monthly analytics show daily totals for dates with included records and count how many references share each total deposit amount. Export as a **portrait A4 PDF** or a **filterable Excel workbook**.

When different references in the same month contain identical installment records, compare the records in a stacked view with account names, dates, and deposit totals. Search by reference number or RD account, then choose which references to include. Near matches highlight differing payment fields. Before saving, reconcile the original totals, exclusions, and final totals. The PDF can include a reference audit appendix with the reasons for inclusion or exclusion.

Use a standard **RD Installment Report** with its original column headers. The [user guide](USER-GUIDE.md) covers the full workflow and troubleshooting.

## Build from source

Open [the VSTO project](Vsto/RdReportVsto.csproj) in Visual Studio with the **Office/SharePoint development** workload and the **.NET Framework 4.8 targeting pack**. See the [build and deployment instructions](Vsto/README.md) and [single-file installer instructions](Installer/README.md).

The [GitHub Actions workflow](.github/workflows/build-installer.yml) builds and verifies the ClickOnce ZIP and single-file installer on a Windows runner.

## Privacy and license

The add-in processes reports locally. Source workbooks, exported reports, local settings, and private signing keys are excluded from the repository.

The source and documentation are available under the [MIT License](LICENSE). Bundled dependencies retain their own license terms.
