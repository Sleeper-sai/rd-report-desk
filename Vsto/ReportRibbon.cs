using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace RdReportVsto
{
    [ComVisible(true)]
    public sealed class ReportRibbon : Office.IRibbonExtensibility
    {
        private const string SettingsKey = @"HKEY_CURRENT_USER\Software\RdReportVsto";
        private const string ExportFolderSetting = "ExportFolder";
        private readonly Func<Excel.Application> getApplication;

        internal ReportRibbon(Func<Excel.Application> getApplication)
        {
            // Excel can request the ribbon before VSTO initializes the host application.
            this.getApplication = getApplication;
        }

        private Excel.Application GetApplication() =>
            getApplication() ?? throw new InvalidOperationException("Excel is still loading the RD Report add-in. Try again after Excel finishes opening.");

        public string GetCustomUI(string ribbonId) => @"
<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'>
  <ribbon><tabs><tab id='rdReportTab' label='RD Report'>
    <group id='rdPdfGroup' label='Export PDF'>
      <button id='rdActive' label='Export Active Report' size='large'
        imageMso='FilePrintPreview' onAction='ExportActive'/>
      <button id='rdBatch' label='Export Report Files' size='large'
        imageMso='FileOpen' onAction='ExportFiles'/>
      <button id='rdMonthly' label='Export Monthly Analytics' size='large'
        imageMso='FilePrintPreview' onAction='ExportMonthly'
        screentip='Report monthly totals and daily deposit trends'/>
    </group>
    <group id='rdSettingsGroup' label='Settings'>
      <button id='rdExportSettings' label='Export Settings' size='large'
        imageMso='FileProperties' onAction='ConfigureExportFolder'
        screentip='Set the default PDF export folder'/>
      <button id='rdOpenExportFolder' label='Open Export Folder' size='large'
        imageMso='FileOpen' onAction='OpenExportFolder'
        screentip='Open the configured export folder in File Explorer'/>
    </group>
  </tab></tabs></ribbon>
</customUI>";

        public void ConfigureExportFolder(Office.IRibbonControl control)
        {
            try
            {
                string folder = ChooseFolder("Choose the default folder for RD report PDFs.", GetExportFolder());
                if (folder == null) return;
                Registry.SetValue(SettingsKey, ExportFolderSetting, folder, RegistryValueKind.String);
                MessageBox.Show($"Default export folder:\n{folder}", "RD Report");
            }
            catch (Exception error)
            {
                MessageBox.Show(error.Message, "RD Report", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public void OpenExportFolder(Office.IRibbonControl control)
        {
            try
            {
                string folder = GetExportFolder();
                if (folder == null)
                    throw new InvalidOperationException("Choose an available folder in RD Report > Export Settings first.");

                Process.Start(new ProcessStartInfo(folder) { UseShellExecute = true, Verb = "open" })?.Dispose();
            }
            catch (Exception error)
            {
                MessageBox.Show(error.Message, "RD Report", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private static string GetExportFolder()
        {
            var folder = Registry.GetValue(SettingsKey, ExportFolderSetting, null) as string;
            return Directory.Exists(folder) ? folder : null;
        }

        private static string ChooseFolder(string description, string initialFolder = null)
        {
            using (var dialog = new FolderBrowserDialog { Description = description })
            {
                if (initialFolder != null) dialog.SelectedPath = initialFolder;
                return dialog.ShowDialog() == DialogResult.OK ? dialog.SelectedPath : null;
            }
        }

        public void ExportActive(Office.IRibbonControl control)
        {
            try
            {
                var application = GetApplication();
                var sheet = application.ActiveSheet as Excel.Worksheet;
                if (sheet == null)
                    throw new InvalidOperationException("Open and select an RD Installment Report worksheet.");
                string destination = ExportWorksheet(sheet, GetExportFolder());
                MessageBox.Show($"Saved PDF:\n{destination}", "RD Report");
            }
            catch (Exception error)
            {
                MessageBox.Show(error.Message, "RD Report", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public void ExportFiles(Office.IRibbonControl control)
        {
            try
            {
                ExportSelectedFiles(GetApplication());
            }
            catch (Exception error)
            {
                MessageBox.Show(error.Message, "RD Report", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public void ExportMonthly(Office.IRibbonControl control)
        {
            try
            {
                var sheet = GetApplication().ActiveSheet as Excel.Worksheet;
                if (sheet == null)
                    throw new InvalidOperationException("Open and select an RD Installment Report worksheet.");
                string folder = GetExportFolder();
                if (folder == null)
                    throw new InvalidOperationException("Choose an available folder in RD Report > Export Settings first.");

                string destination = MonthlyReport.ExportWithReview(sheet, folder, ReviewDuplicates);
                if (destination != null)
                    MessageBox.Show($"Saved monthly analytics:\n{destination}", "RD Report");
            }
            catch (Exception error)
            {
                MessageBox.Show(error.Message, "RD Report", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private static IReadOnlyList<IReadOnlyList<string>> ReviewDuplicates(IReadOnlyList<MonthlyReport.DuplicateGroup> groups)
        {
            using (var dialog = new Form
            {
                Text = "Review Matching RD References", StartPosition = FormStartPosition.CenterScreen,
                Width = 1000, Height = 660, MinimizeBox = false, ShowInTaskbar = false
            })
            {
                var instructions = new Label
                {
                    Text = "Check the references to include. Click a row to compare its matching group. Include at least one per group.",
                    Dock = DockStyle.Top, Height = 38, TextAlign = System.Drawing.ContentAlignment.MiddleLeft
                };
                var table = new DataGridView
                {
                    Dock = DockStyle.Fill, AllowUserToAddRows = false, AllowUserToDeleteRows = false,
                    AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                    RowHeadersVisible = false, MultiSelect = false,
                    SelectionMode = DataGridViewSelectionMode.FullRowSelect
                };
                table.Columns.Add(new DataGridViewCheckBoxColumn { HeaderText = "Include", FillWeight = 13 });
                table.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Month", ReadOnly = true, FillWeight = 20 });
                table.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Group", ReadOnly = true, FillWeight = 12 });
                table.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "E-Banking reference", ReadOnly = true, FillWeight = 26 });
                table.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Date / range", ReadOnly = true, FillWeight = 24 });
                table.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Records", ReadOnly = true, FillWeight = 12 });
                table.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Total deposit (INR)", ReadOnly = true, FillWeight = 24 });
                foreach (DataGridViewColumn column in table.Columns)
                    column.SortMode = DataGridViewColumnSortMode.NotSortable;
                var candidates = groups.SelectMany((group, index) => group.References.Select(reference =>
                    (GroupIndex: index, Reference: reference))).ToArray();
                var culture = System.Globalization.CultureInfo.GetCultureInfo("en-IN");
                foreach (var candidate in candidates)
                {
                    var group = groups[candidate.GroupIndex];
                    var reference = candidate.Reference;
                    int monthGroup = groups.Take(candidate.GroupIndex + 1).Count(item => item.Month == group.Month);
                    table.Rows.Add(false, group.Month.ToString("MMM yyyy", culture), monthGroup, reference.Number,
                        reference.DateLabel, group.RecordCount, reference.TotalDeposit.ToString("N2", culture));
                }

                var details = new DataGridView
                {
                    Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false,
                    AllowUserToDeleteRows = false, RowHeadersVisible = false,
                    AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, ColumnHeadersHeight = 34,
                    ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                    AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.DisplayedCellsExceptHeaders
                };
                details.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True;
                void AddComparisonColumn(string label, int weight, bool wrap = false)
                {
                    details.Columns.Add(new DataGridViewTextBoxColumn
                    {
                        FillWeight = weight, SortMode = DataGridViewColumnSortMode.NotSortable, HeaderText = label,
                        DefaultCellStyle = new DataGridViewCellStyle
                        {
                            WrapMode = wrap ? DataGridViewTriState.True : DataGridViewTriState.False
                        }
                    });
                }
                AddComparisonColumn("Row", 6);
                AddComparisonColumn("E-Banking reference", 15);
                AddComparisonColumn("Date", 11);
                AddComparisonColumn("RD account", 13);
                AddComparisonColumn("Account name", 21, wrap: true);
                AddComparisonColumn("Denomination", 12);
                AddComparisonColumn("Installments", 10);
                AddComparisonColumn("Deposit (INR)", 13);
                AddComparisonColumn("Rebate", 8);
                AddComparisonColumn("Default fee", 10);

                var detailTitle = new Label { Dock = DockStyle.Top, Height = 27, TextAlign = System.Drawing.ContentAlignment.MiddleLeft };
                int displayedGroup = -1;
                void ShowRecords()
                {
                    if (table.CurrentRow == null) return;
                    int groupIndex = candidates[table.CurrentRow.Index].GroupIndex;
                    if (displayedGroup == groupIndex) return;
                    displayedGroup = groupIndex;
                    var group = groups[groupIndex];
                    details.Rows.Clear();
                    detailTitle.Text = $"Matching installments ({group.RecordCount} per reference). Compare the same row number across references.";
                    for (int index = 0; index < group.References.Count; index++)
                    {
                        var reference = group.References[index];
                        var color = index % 2 == 0 ? System.Drawing.Color.Honeydew : System.Drawing.Color.AliceBlue;
                        for (int row = 0; row < reference.Records.Count; row++)
                        {
                            var record = reference.Records[row];
                            int position = details.Rows.Add(row + 1, reference.Number,
                                record.Date.ToString("dd MMM yy", culture), record.Account, record.AccountName,
                                record.Denomination, record.Installments, record.Deposit.ToString("N2", culture),
                                record.Rebate, record.DefaultFee);
                            details.Rows[position].DefaultCellStyle.BackColor = color;
                        }
                    }
                    details.ClearSelection();
                }
                table.SelectionChanged += (sender, args) => ShowRecords();
                table.CurrentCellDirtyStateChanged += (sender, args) =>
                {
                    if (table.IsCurrentCellDirty) table.CommitEdit(DataGridViewDataErrorContexts.Commit);
                };

                var actions = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 48, FlowDirection = FlowDirection.RightToLeft };
                var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true };
                var export = new Button { Text = "Export PDF", AutoSize = true };
                var selectAll = new Button { Text = "Select All", AutoSize = true };
                selectAll.Click += (sender, args) =>
                {
                    table.EndEdit();
                    foreach (DataGridViewRow row in table.Rows) row.Cells[0].Value = true;
                };
                actions.Controls.Add(export);
                actions.Controls.Add(cancel);
                actions.Controls.Add(selectAll);

                var split = new SplitContainer { Dock = DockStyle.Fill, Orientation = Orientation.Horizontal };
                split.Panel1.Controls.Add(table);
                split.Panel2.Controls.Add(details);
                split.Panel2.Controls.Add(detailTitle);
                dialog.Controls.Add(split);
                dialog.Controls.Add(instructions);
                dialog.Controls.Add(actions);
                dialog.Shown += (sender, args) =>
                {
                    split.SplitterDistance = split.Height / 3;
                    ShowRecords();
                };
                dialog.CancelButton = cancel;
                IReadOnlyList<IReadOnlyList<string>> result = null;
                export.Click += (sender, args) =>
                {
                    table.EndEdit();
                    var selected = groups.Select(group => new List<string>()).ToArray();
                    for (int index = 0; index < candidates.Length; index++)
                    {
                        if (table.Rows[index].Cells[0].Value is bool included && included)
                            selected[candidates[index].GroupIndex].Add(candidates[index].Reference.Number);
                    }
                    int missing = Array.FindIndex(selected, group => group.Count == 0);
                    if (missing >= 0)
                    {
                        int row = Array.FindIndex(candidates, candidate => candidate.GroupIndex == missing);
                        table.CurrentCell = table.Rows[row].Cells[0];
                        MessageBox.Show(dialog, "Choose at least one reference to include in each group.", "RD Report");
                        return;
                    }
                    result = selected;
                    dialog.DialogResult = DialogResult.OK;
                };
                return dialog.ShowDialog() == DialogResult.OK ? result : null;
            }
        }

        private static void ExportSelectedFiles(Excel.Application application)
        {
            using (var input = new OpenFileDialog
            {
                Filter = "Excel reports (*.xls;*.xlsx;*.xlsm;*.xlsb)|*.xls;*.xlsx;*.xlsm;*.xlsb",
                Multiselect = true, Title = "Select RD Installment Reports"
            })
            {
                if (input.ShowDialog() != DialogResult.OK) return;
                string folder = GetExportFolder() ?? ChooseFolder("Choose a folder for these PDFs.");
                if (folder == null) return;
                var results = new List<string>();
                int succeeded = 0;
                foreach (string path in input.FileNames)
                {
                    try
                    {
                        string pdf = ExportFile(application, path, folder);
                        results.Add(Path.GetFileName(pdf));
                        succeeded++;
                    }
                    catch (Exception error)
                    {
                        results.Add($"{Path.GetFileName(path)} — {error.Message}");
                    }
                }
                MessageBox.Show($"Exported {succeeded} of {input.FileNames.Length} reports.\n{folder}\n\n" +
                    string.Join("\n", results), "RD Report");
            }
        }

        public static string ExportFile(Excel.Application application, string path, string folder)
        {
            Excel.Workbook workbook = null;
            bool openedHere = false;
            foreach (Excel.Workbook open in application.Workbooks)
            {
                if (string.Equals(open.FullName, path, StringComparison.OrdinalIgnoreCase))
                {
                    workbook = open;
                    break;
                }
            }
            try
            {
                if (workbook == null)
                {
                    var security = application.AutomationSecurity;
                    try
                    {
                        application.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        workbook = application.Workbooks.Open(path, UpdateLinks: 0, ReadOnly: true,
                            IgnoreReadOnlyRecommended: true, AddToMru: false);
                        openedHere = true;
                    }
                    finally { application.AutomationSecurity = security; }
                }

                Excel.Worksheet report = null;
                foreach (Excel.Worksheet sheet in workbook.Worksheets)
                {
                    if (!ReportExporter.IsReport(sheet)) continue;
                    if (report != null)
                        throw new InvalidOperationException("Multiple report sheets found. Open the file and use Export Active Report.");
                    report = sheet;
                }
                if (report == null) throw new InvalidOperationException("No RD Installment Report sheet found.");
                return ExportWorksheet(report, folder);
            }
            finally
            {
                if (openedHere) workbook.Close(SaveChanges: false);
            }
        }

        internal static string ExportWorksheet(Excel.Worksheet report, string folder)
        {
            if (!Directory.Exists(folder))
                throw new InvalidOperationException("Choose an available folder in RD Report > Export Settings, then export again.");

            var workbook = (Excel.Workbook)report.Parent;
            string sourceName = Path.GetFileNameWithoutExtension(workbook.Name);
            string pdf = null;
            ReportExporter.Export(report, splitCount =>
            {
                string stem = $"{sourceName} - {splitCount} {(splitCount == 1 ? "report" : "reports")}";
                pdf = AvailablePdfPath(folder, stem);
                return pdf;
            }, overwrite: false);
            return pdf;
        }

        internal static string AvailablePdfPath(string folder, string stem)
        {
            string pdf = Path.Combine(folder, stem + ".pdf");
            for (int suffix = 2; File.Exists(pdf); suffix++)
                pdf = Path.Combine(folder, $"{stem} ({suffix}).pdf");
            return pdf;
        }
    }
}
