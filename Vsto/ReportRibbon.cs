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
    <group id='rdPdfGroup' label='Split Reports'>
      <button id='rdActive' label='Active Sheet to PDF' size='large'
        imageMso='FileSaveAsPdfOrXps' onAction='ExportActive'/>
      <button id='rdBatch' label='Report Files to PDFs' size='large'
        imageMso='FileOpen' onAction='ExportFiles'/>
    </group>
    <group id='rdAnalyticsGroup' label='Monthly Analytics'>
      <button id='rdMonthly' label='Analyze Active Sheet' size='large'
        imageMso='PivotTableInsert' onAction='ExportMonthly'
        screentip='Analyze the active report and export PDF or Excel'/>
      <button id='rdMonthlyFiles' label='Analyze Report Files' size='large'
        imageMso='TableInsertExcel' onAction='ExportMonthlyFiles'
        screentip='Combine selected RD workbooks into one analytics export'/>
    </group>
    <group id='rdSettingsGroup' label='Settings'>
      <button id='rdExportSettings' label='Set Export Folder' size='large'
        imageMso='FileSaveAs' onAction='ConfigureExportFolder'
        screentip='Set the default folder for PDF and Excel exports'/>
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
                string folder = ChooseFolder("Choose the default folder for RD report exports.", GetExportFolder());
                if (folder == null) return;
                Registry.SetValue(SettingsKey, ExportFolderSetting, folder, RegistryValueKind.String);
                MessageBox.Show($"Default export folder:\n{folder}", "RD Report");
            }
            catch (Exception error)
            {
                MessageBox.Show(error.Message, "RD Report", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public void ExportMonthlyFiles(Office.IRibbonControl control)
        {
            try
            {
                var application = GetApplication();
                string folder = GetExportFolder();
                if (folder == null)
                    throw new InvalidOperationException("Choose an available folder in RD Report > Set Export Folder first.");
                var files = ChooseReportFiles();
                if (files == null) return;

                string destination = MonthlyReport.ExportFilesWithOptions(application, files, folder, ReviewDuplicates,
                    ConfirmMonthlyTotals, groups => ReviewMatches(groups, nearMatches: true) != null, ChooseMonthlyPeriods);
                if (destination != null)
                    MessageBox.Show($"Saved combined monthly analytics:\n{destination}", "RD Report");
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
                    throw new InvalidOperationException("Choose an available folder in RD Report > Set Export Folder first.");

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
                    throw new InvalidOperationException("Choose an available folder in RD Report > Set Export Folder first.");

                string destination = MonthlyReport.ExportWithOptions(sheet, folder, ReviewDuplicates,
                    ConfirmMonthlyTotals, groups => ReviewMatches(groups, nearMatches: true) != null, ChooseMonthlyPeriods);
                if (destination != null)
                    MessageBox.Show($"Saved monthly analytics:\n{destination}", "RD Report");
            }
            catch (Exception error)
            {
                MessageBox.Show(error.Message, "RD Report", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private static IReadOnlyList<DateTime> ChooseMonthlyPeriods(IReadOnlyList<MonthlyReport.AvailableMonth> months)
        {
            using (var dialog = new Form
            {
                Text = "Choose Months for Analytics", StartPosition = FormStartPosition.CenterScreen,
                Width = 690, Height = 390, MinimizeBox = false, ShowInTaskbar = false
            })
            {
                var instructions = new Label
                {
                    Text = "Check the months to include. The dates show the first and last records found in each month.",
                    Dock = DockStyle.Top, Height = 38, TextAlign = System.Drawing.ContentAlignment.MiddleLeft
                };
                var periods = new ListView
                {
                    Dock = DockStyle.Fill, View = View.Details, CheckBoxes = true, FullRowSelect = true,
                    HeaderStyle = ColumnHeaderStyle.Nonclickable
                };
                periods.Columns.Add("Month", 175);
                periods.Columns.Add("First record date", 147);
                periods.Columns.Add("Last record date", 147);
                periods.Columns.Add("Records", 105, HorizontalAlignment.Right);
                var culture = System.Globalization.CultureInfo.GetCultureInfo("en-IN");
                foreach (var month in months)
                {
                    periods.Items.Add(new ListViewItem(new[] { month.Month.ToString("MMMM yyyy", culture),
                        month.FirstDate.ToString("dd MMM yyyy", culture), month.LastDate.ToString("dd MMM yyyy", culture),
                        month.Records.ToString("N0", culture) }) { Checked = true, Tag = month.Month });
                }

                var actions = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 48, FlowDirection = FlowDirection.RightToLeft };
                var next = new Button { Text = "Continue", AutoSize = true };
                var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true };
                var selectAll = new Button { Text = "Select All", AutoSize = true };
                var clear = new Button { Text = "Clear All", AutoSize = true };
                selectAll.Click += (sender, args) =>
                {
                    foreach (ListViewItem item in periods.Items) item.Checked = true;
                };
                clear.Click += (sender, args) =>
                {
                    foreach (ListViewItem item in periods.Items) item.Checked = false;
                };
                next.Click += (sender, args) =>
                {
                    if (periods.CheckedItems.Count == 0)
                        MessageBox.Show(dialog, "Choose at least one month to continue.", "RD Report");
                    else
                        dialog.DialogResult = DialogResult.OK;
                };
                actions.Controls.AddRange(new Control[] { next, cancel, clear, selectAll });
                dialog.Controls.Add(periods);
                dialog.Controls.Add(instructions);
                dialog.Controls.Add(actions);
                dialog.CancelButton = cancel;
                return dialog.ShowDialog() == DialogResult.OK
                    ? periods.CheckedItems.Cast<ListViewItem>().Select(item => (DateTime)item.Tag).ToArray()
                    : null;
            }
        }

        private static MonthlyReport.ExportOptions ConfirmMonthlyTotals(IReadOnlyList<MonthlyReport.ReconciliationRow> totals)
        {
            using (var dialog = new Form
            {
                Text = "Confirm Monthly Analytics Totals", StartPosition = FormStartPosition.CenterScreen,
                Width = 940, Height = 390, MinimizeBox = false, ShowInTaskbar = false
            })
            {
                var instructions = new Label
                {
                    Text = "Review the totals and choose an output format. The export uses the final figures. All amounts are in INR.",
                    Dock = DockStyle.Top, Height = 38, TextAlign = System.Drawing.ContentAlignment.MiddleLeft
                };
                int overlap = totals.Sum(month => month.OverlapRecords);
                if (overlap > 0)
                {
                    var currency = System.Globalization.CultureInfo.GetCultureInfo("en-IN");
                    instructions.Text += Environment.NewLine +
                        $"File overlap removed before original totals: {overlap.ToString("N0", currency)} records, INR {totals.Sum(month => month.OverlapDeposits).ToString("N2", currency)}.";
                    instructions.Height = 54;
                }
                var table = new DataGridView
                {
                    Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false, AllowUserToDeleteRows = false,
                    RowHeadersVisible = false, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                    ColumnHeadersHeight = 42,
                    ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
                };
                table.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True;
                var culture = System.Globalization.CultureInfo.GetCultureInfo("en-IN");
                table.Columns.Add(new DataGridViewTextBoxColumn
                {
                    HeaderText = "Month", SortMode = DataGridViewColumnSortMode.NotSortable, FillWeight = 110
                });
                foreach (string heading in new[] { "Original records", "Original deposits", "Excluded records",
                    "Excluded deposits", "Final records", "Final deposits" })
                {
                    bool deposits = heading.EndsWith("deposits", StringComparison.Ordinal);
                    table.Columns.Add(new DataGridViewTextBoxColumn
                    {
                        HeaderText = heading, SortMode = DataGridViewColumnSortMode.NotSortable,
                        FillWeight = deposits ? 115 : 85,
                        DefaultCellStyle = new DataGridViewCellStyle
                        {
                            Alignment = DataGridViewContentAlignment.MiddleRight,
                            Format = deposits ? "N2" : "N0", FormatProvider = culture
                        }
                    });
                }
                table.Columns[5].DefaultCellStyle.BackColor = System.Drawing.Color.Honeydew;
                table.Columns[6].DefaultCellStyle.BackColor = System.Drawing.Color.Honeydew;
                foreach (var month in totals)
                {
                    table.Rows.Add(month.Month.ToString("MMM yyyy", culture), month.OriginalRecords,
                        month.OriginalDeposits, month.ExcludedRecords, month.ExcludedDeposits,
                        month.FinalRecords, month.FinalDeposits);
                }
                if (totals.Count > 1)
                {
                    int index = table.Rows.Add("All months", totals.Sum(month => month.OriginalRecords),
                        totals.Sum(month => month.OriginalDeposits), totals.Sum(month => month.ExcludedRecords),
                        totals.Sum(month => month.ExcludedDeposits), totals.Sum(month => month.FinalRecords),
                        totals.Sum(month => month.FinalDeposits));
                    table.Rows[index].DefaultCellStyle.BackColor = System.Drawing.Color.Gainsboro;
                }
                dialog.Shown += (sender, args) => table.ClearSelection();

                var settings = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 41, Padding = new Padding(4, 6, 0, 0) };
                var format = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 190 };
                format.Items.AddRange(new object[] { "PDF", "Excel workbook (.xlsx)" });
                format.SelectedIndex = 0;
                var audit = new CheckBox { Text = "Include PDF reference audit appendix", AutoSize = true };
                settings.Controls.Add(new Label { Text = "Format", AutoSize = true, Padding = new Padding(0, 4, 0, 0) });
                settings.Controls.Add(format);
                settings.Controls.Add(audit);
                var actions = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 48, FlowDirection = FlowDirection.RightToLeft };
                var save = new Button { Text = "Save PDF", DialogResult = DialogResult.OK, AutoSize = true };
                var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true };
                format.SelectedIndexChanged += (sender, args) =>
                {
                    audit.Enabled = format.SelectedIndex == 0;
                    save.Text = format.SelectedIndex == 0 ? "Save PDF" : "Save Excel Workbook";
                };
                actions.Controls.Add(save);
                actions.Controls.Add(cancel);
                dialog.Controls.Add(table);
                dialog.Controls.Add(instructions);
                dialog.Controls.Add(settings);
                dialog.Controls.Add(actions);
                dialog.CancelButton = cancel;
                return dialog.ShowDialog() == DialogResult.OK
                    ? new MonthlyReport.ExportOptions(format.SelectedIndex == 1, format.SelectedIndex == 0 && audit.Checked)
                    : null;
            }
        }

        private static IReadOnlyList<IReadOnlyList<string>> ReviewDuplicates(IReadOnlyList<MonthlyReport.DuplicateGroup> groups) =>
            ReviewMatches(groups, nearMatches: false);

        private static IReadOnlyList<IReadOnlyList<string>> ReviewMatches(
            IReadOnlyList<MonthlyReport.DuplicateGroup> groups, bool nearMatches)
        {
            using (var dialog = new Form
            {
                Text = nearMatches ? "Review Near-Duplicate RD References" : "Review Matching RD References",
                StartPosition = FormStartPosition.CenterScreen,
                Width = 1000, Height = 660, MinimizeBox = false, ShowInTaskbar = false
            })
            {
                var instructions = new Label
                {
                    Text = nearMatches
                        ? "These groups have the same RD account entries with different payment details. Click a row to compare. This review does not change which references are included."
                        : "Check the references to include. Click a row to compare its matching group. Include at least one per group.",
                    Dock = DockStyle.Top, Height = 38, TextAlign = System.Drawing.ContentAlignment.MiddleLeft
                };
                var table = new DataGridView
                {
                    Dock = DockStyle.Fill, AllowUserToAddRows = false, AllowUserToDeleteRows = false,
                    AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                    RowHeadersVisible = false, MultiSelect = false,
                    SelectionMode = DataGridViewSelectionMode.FullRowSelect
                };
                table.Columns.Add(new DataGridViewCheckBoxColumn { HeaderText = "Include", FillWeight = 13, Visible = !nearMatches });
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
                bool filtering = false;
                object[] PaymentValues(MonthlyReport.InstallmentRecord record) =>
                    new object[] { record.Denomination, record.Installments, record.Deposit, record.Rebate, record.DefaultFee };

                void ShowRecords()
                {
                    if (filtering || table.CurrentRow == null) return;
                    int groupIndex = candidates[table.CurrentRow.Index].GroupIndex;
                    if (displayedGroup == groupIndex) return;
                    displayedGroup = groupIndex;
                    var group = groups[groupIndex];
                    details.Rows.Clear();
                    detailTitle.Text = nearMatches
                        ? $"Installments ({group.RecordCount} per reference). Compare the same row number. Highlighted cells differ."
                        : $"Matching installments ({group.RecordCount} per reference). Compare the same row number across references.";
                    var differences = new bool[group.RecordCount, 5];
                    if (nearMatches)
                    {
                        for (int row = 0; row < group.RecordCount; row++)
                        {
                            var first = PaymentValues(group.References[0].Records[row]);
                            foreach (var reference in group.References.Skip(1))
                            {
                                var current = PaymentValues(reference.Records[row]);
                                for (int field = 0; field < first.Length; field++)
                                    differences[row, field] |= !Equals(first[field], current[field]);
                            }
                        }
                    }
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
                            for (int field = 0; field < differences.GetLength(1); field++)
                                if (differences[row, field])
                                    details.Rows[position].Cells[5 + field].Style.BackColor = System.Drawing.Color.Moccasin;
                        }
                    }
                    details.ClearSelection();
                }
                table.SelectionChanged += (sender, args) => ShowRecords();
                table.CurrentCellDirtyStateChanged += (sender, args) =>
                {
                    if (table.IsCurrentCellDirty) table.CommitEdit(DataGridViewDataErrorContexts.Commit);
                };

                var searchBar = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 37, Padding = new Padding(4, 3, 0, 0) };
                var search = new TextBox { Width = 255, AccessibleName = "Search by reference or RD account" };
                var searchStatus = new Label { AutoSize = true, Padding = new Padding(4, 5, 0, 0) };
                searchBar.Controls.Add(new Label { Text = "Reference or RD account", AutoSize = true, Padding = new Padding(0, 5, 0, 0) });
                searchBar.Controls.Add(search);
                searchBar.Controls.Add(searchStatus);
                search.TextChanged += (sender, args) =>
                {
                    string query = search.Text.Trim();
                    int first = -1;
                    int count = 0;
                    filtering = true;
                    try
                    {
                        table.EndEdit();
                        table.CurrentCell = null;
                        for (int index = 0; index < candidates.Length; index++)
                        {
                            var reference = candidates[index].Reference;
                            bool visible = query.Length == 0 ||
                                reference.Number.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0 ||
                                reference.Records.Any(record => record.Account.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0);
                            table.Rows[index].Visible = visible;
                            if (!visible) continue;
                            if (first < 0) first = index;
                            count++;
                        }
                        if (first >= 0) table.CurrentCell = table.Rows[first].Cells[3];
                    }
                    finally { filtering = false; }
                    displayedGroup = -1;
                    details.Rows.Clear();
                    detailTitle.Text = "No matching references.";
                    searchStatus.Text = query.Length == 0 ? "" : $"{count} of {candidates.Length} references";
                    ShowRecords();
                };

                var actions = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 48, FlowDirection = FlowDirection.RightToLeft };
                var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, AutoSize = true };
                var export = new Button { Text = nearMatches ? "Continue" : "Review Totals", AutoSize = true };
                var selectAll = new Button { Text = "Select All References", AutoSize = true };
                selectAll.Click += (sender, args) =>
                {
                    table.EndEdit();
                    foreach (DataGridViewRow row in table.Rows) row.Cells[0].Value = true;
                };
                actions.Controls.Add(export);
                actions.Controls.Add(cancel);
                if (!nearMatches) actions.Controls.Add(selectAll);
                else selectAll.Dispose();

                var split = new SplitContainer { Dock = DockStyle.Fill, Orientation = Orientation.Horizontal };
                split.Panel1.Controls.Add(table);
                split.Panel2.Controls.Add(details);
                split.Panel2.Controls.Add(detailTitle);
                dialog.Controls.Add(split);
                dialog.Controls.Add(searchBar);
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
                    if (nearMatches)
                    {
                        result = Array.Empty<IReadOnlyList<string>>();
                        dialog.DialogResult = DialogResult.OK;
                        return;
                    }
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
                        if (!table.Rows[row].Visible) search.Clear();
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

        private static string[] ChooseReportFiles()
        {
            using (var input = new OpenFileDialog
            {
                Filter = "Excel reports (*.xls;*.xlsx;*.xlsm;*.xlsb)|*.xls;*.xlsx;*.xlsm;*.xlsb",
                Multiselect = true, Title = "Select RD Installment Reports"
            })
            {
                return input.ShowDialog() == DialogResult.OK ? input.FileNames : null;
            }
        }

        private static void ExportSelectedFiles(Excel.Application application)
        {
            var files = ChooseReportFiles();
            if (files == null) return;
            string folder = GetExportFolder() ?? ChooseFolder("Choose a folder for these PDFs.");
            if (folder == null) return;
            var results = new List<string>();
            int succeeded = 0;
            foreach (string path in files)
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
            MessageBox.Show($"Exported {succeeded} of {files.Length} reports.\n{folder}\n\n" +
                string.Join("\n", results), "RD Report");
        }

        public static string ExportFile(Excel.Application application, string path, string folder) =>
            WithReportFile(application, path, report => ExportWorksheet(report, folder));

        internal static T WithReportFile<T>(Excel.Application application, string path, Func<Excel.Worksheet, T> useReport)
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
                        throw new InvalidOperationException("Multiple report sheets found. Open the file and use the appropriate active-sheet command.");
                    report = sheet;
                }
                if (report == null) throw new InvalidOperationException("No RD Installment Report sheet found.");
                return useReport(report);
            }
            finally
            {
                if (openedHere) workbook.Close(SaveChanges: false);
            }
        }

        internal static string ExportWorksheet(Excel.Worksheet report, string folder)
        {
            if (!Directory.Exists(folder))
                throw new InvalidOperationException("Choose an available folder in RD Report > Set Export Folder, then export again.");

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
            => AvailableExportPath(folder, stem, ".pdf");

        internal static string AvailableExportPath(string folder, string stem, string extension)
        {
            string path = Path.Combine(folder, stem + extension);
            for (int suffix = 2; File.Exists(path); suffix++)
                path = Path.Combine(folder, $"{stem} ({suffix}){extension}");
            return path;
        }
    }
}
