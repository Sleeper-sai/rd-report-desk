using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace RdReportVsto
{
    public static class ReportExporter
    {
        private const string Heading = "E-Banking Ref No";

        public static bool IsReport(Excel.Worksheet sheet) => FindHeader(sheet) != null;

        internal static Excel.Range FindHeader(Excel.Worksheet sheet)
        {
            var header = Find(sheet.Range["D:D"], Heading);
            return header != null && Find(sheet.Rows[header.Row], "RD Account Number") != null ? header : null;
        }

        public static int Export(Excel.Worksheet source, string destination, bool overwrite) =>
            Export(source, _ => destination, overwrite);

        internal static int Export(Excel.Worksheet source, Func<int, string> selectDestination, bool overwrite)
        {
            var header = FindHeader(source);
            if (header == null)
                throw new InvalidOperationException("Select an RD Installment Report worksheet with E-Banking Ref No and RD Account Number headings.");

            var summary = Find(source.Range["C:C"], Heading);
            if (summary != null && summary.Row <= header.Row) summary = null;
            var lastCell = source.Range["D:W"].Find("*", After: source.Range["D1"],
                LookIn: Excel.XlFindLookIn.xlValues, LookAt: Excel.XlLookAt.xlPart,
                SearchOrder: Excel.XlSearchOrder.xlByRows, SearchDirection: Excel.XlSearchDirection.xlPrevious,
                SearchFormat: false);
            int lastDetail = summary == null ? lastCell.Row : summary.Row - 1;
            var references = new List<string>();
            var groups = new Dictionary<string, List<int>>(StringComparer.Ordinal);
            for (int row = header.Row + 1; row <= lastDetail; row++)
            {
                string key = Key(source.Range["D" + row]);
                if (key.Length == 0)
                {
                    if (source.Application.WorksheetFunction.CountA(source.Range[$"F{row}:W{row}"]) > 0)
                        throw new InvalidOperationException($"Detail row {row} has no E-Banking reference number.");
                    continue;
                }
                if (!groups.TryGetValue(key, out var rows))
                {
                    rows = new List<int>();
                    groups.Add(key, rows);
                    references.Add(key);
                }
                rows.Add(row);
            }
            if (references.Count == 0) throw new InvalidOperationException("No reference groups were found.");

            var totals = new Dictionary<string, int>(StringComparer.Ordinal);
            if (summary != null)
            {
                int lastSummary = source.Range["C" + source.Rows.Count].End[Excel.XlDirection.xlUp].Row;
                for (int row = summary.Row + 1; row <= lastSummary; row++)
                {
                    string key = Key(source.Range["C" + row]);
                    if (!groups.ContainsKey(key)) continue;
                    if (totals.ContainsKey(key))
                        throw new InvalidOperationException($"The summary contains a duplicate reference at row {row}.");
                    totals.Add(key, row);
                }
            }

            string destination = selectDestination(references.Count);
            if (destination == null) return 0;

            var app = source.Application;
            bool updateScreen = app.ScreenUpdating;
            Excel.Workbook output = null;
            string temporary = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(destination)),
                ".rd-" + Guid.NewGuid().ToString("N") + ".pdf");
            string step = "creating the temporary report workbook";
            try
            {
                app.ScreenUpdating = false;
                output = app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
                Excel.Worksheet page = output.Worksheets[1];
                for (int index = 0; index < references.Count; index++)
                {
                    if (index > 0) page = (Excel.Worksheet)output.Worksheets.Add(After: page);
                    page.Name = "Reference " + (index + 1);
                    string key = references[index];
                    step = $"copying the layout and rows for reference group {index + 1}";
                    int nextRow = WriteGroup(source, page, header.Row, key, groups[key], summary, totals);
                    step = $"setting up the printed page for reference group {index + 1}";
                    ConfigurePage(page, header.Row, nextRow - 1);
                }
                step = "rendering the PDF";
                output.ExportAsFixedFormat(Excel.XlFixedFormatType.xlTypePDF, temporary, IgnorePrintAreas: false);
                if (overwrite && File.Exists(destination))
                    File.Replace(temporary, destination, null);
                else
                    File.Move(temporary, destination);
                return references.Count;
            }
            catch (COMException error)
            {
                throw new InvalidOperationException(
                    $"Excel failed while {step} (0x{error.HResult:X8}).\nOutput: {destination}", error);
            }
            finally
            {
                try { output?.Close(SaveChanges: false); }
                finally
                {
                    app.ScreenUpdating = updateScreen;
                    if (File.Exists(temporary)) File.Delete(temporary);
                }
            }
        }

        private static int WriteGroup(Excel.Worksheet source, Excel.Worksheet page, int header,
            string key, List<int> rows, Excel.Range summary, Dictionary<string, int> totals)
        {
            for (int column = 2; column <= 25; column++)
                page.Columns[column].ColumnWidth = source.Columns[column].ColumnWidth;
            CopyRows(source, 1, page, 1, header);
            page.Range["B1:Y1"].Borders.LineStyle = Excel.XlLineStyle.xlLineStyleNone;
            int headerShapes = page.Shapes.Count;
            for (int index = 1; index <= headerShapes; index++)
            {
                var picture = page.Shapes.Item(index);
                if (picture.Type == Office.MsoShapeType.msoPicture && picture.TopLeftCell.Row == 1)
                {
                    picture.Line.Visible = Office.MsoTriState.msoFalse;
                    // The source banner has a thin rule at the right edge of the image.
                    var edge = page.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle,
                        picture.Left + picture.Width - 2f, picture.Top, 3f, picture.Height);
                    edge.Fill.ForeColor.RGB = 0xFFFFFF;
                    edge.Line.Visible = Office.MsoTriState.msoFalse;
                }
            }

            var referenceLabel = Find(page.Range[$"B1:H{header}"], "List Reference No:");
            if (referenceLabel != null)
            {
                int row = referenceLabel.Row;
                var value = page.Range["I" + row];
                if (page.Application.WorksheetFunction.CountA(page.Range[$"J{row}:X{row}"]) == 0)
                    page.Range[$"I{row}:X{row}"].Merge();
                SetValue(value, key);
                EmphasizeValue(value);
            }
            EmphasizeField(page, header, "Agent Id:");
            SetField(page, header, "Total No Of Records:", rows.Count);
            int nextRow = header + 1;
            foreach (int row in rows)
                CopyRow(source, row, page, nextRow++);

            if (totals.TryGetValue(key, out int totalRow))
            {
                SetField(page, header, "Total Amount:", source.Range["J" + totalRow].Value2);
                CopyRow(source, summary.Row, page, nextRow++);
                CopyRow(source, totalRow, page, nextRow);
                EmphasizeValue(page.Range["C" + nextRow++]);
            }
            else
            {
                SetField(page, header, "Total Amount:", null);
            }
            page.Range[$"B2:Y{nextRow - 1}"].Font.Color = 0x181818;
            return nextRow;
        }

        private static void ConfigurePage(Excel.Worksheet page, int header, int lastRow)
        {
            var settings = page.PageSetup;
            settings.PrintArea = $"$B$1:$Y${lastRow}";
            settings.PrintTitleRows = $"$2:${header}";
            settings.PaperSize = Excel.XlPaperSize.xlPaperLetter;
            settings.Orientation = Excel.XlPageOrientation.xlPortrait;
            settings.Zoom = false;
            settings.FitToPagesWide = 1;
            settings.FitToPagesTall = false;
            settings.LeftMargin = page.Application.CentimetersToPoints(0.35);
            settings.RightMargin = settings.LeftMargin;
            settings.TopMargin = page.Application.CentimetersToPoints(0.6);
            settings.BottomMargin = page.Application.CentimetersToPoints(0.6);
            settings.CenterHorizontally = true;
        }

        internal static Excel.Range Find(Excel.Range range, string label) =>
            range.Find(label, LookIn: Excel.XlFindLookIn.xlValues, LookAt: Excel.XlLookAt.xlWhole,
                SearchOrder: Excel.XlSearchOrder.xlByRows, SearchDirection: Excel.XlSearchDirection.xlNext,
                MatchCase: false, SearchFormat: false);

        internal static string Key(Excel.Range cell)
        {
            object value = cell.Value2;
            if (value is int)
                throw new InvalidOperationException($"Invalid reference at {cell.Address[false, false]}.");
            if (value == null) return "";
            if (value is string text) return text.Trim();
            string display = Convert.ToString(cell.Text, CultureInfo.InvariantCulture).Trim();
            return display.Trim('#').Length > 0 ? display : Convert.ToString(value, CultureInfo.InvariantCulture);
        }

        private static void CopyRow(Excel.Worksheet source, int row, Excel.Worksheet page, int target) =>
            CopyRows(source, row, page, target, 1);

        private static void CopyRows(Excel.Worksheet source, int row, Excel.Worksheet page, int target, int count)
        {
            for (int offset = 0; offset < count; offset++)
                page.Rows[target + offset].RowHeight = source.Rows[row + offset].RowHeight;
            var original = source.Range[$"B{row}:Y{row + count - 1}"];
            original.Copy(page.Range[$"B{target}:Y{target + count - 1}"]);

            object hasFormula = original.HasFormula;
            if (hasFormula is bool any && !any) return;
            foreach (Excel.Range cell in original.Cells)
            {
                if ((bool)cell.HasFormula)
                    SetValue(page.Cells[target + cell.Row - row, cell.Column], cell.Value2);
            }
        }

        private static void SetField(Excel.Worksheet page, int header, string label, object value)
        {
            var field = Find(page.Range[$"B1:H{header}"], label);
            if (field != null) SetValue(page.Range["I" + field.Row], value);
        }

        private static void EmphasizeField(Excel.Worksheet page, int header, string label)
        {
            var field = Find(page.Range[$"B1:H{header}"], label);
            if (field != null) EmphasizeValue(page.Range["I" + field.Row]);
        }

        private static void EmphasizeValue(Excel.Range cell)
        {
            double size = Math.Max(14, (double)cell.Font.Size + 2);
            cell.MergeArea.Font.Size = size;
            cell.MergeArea.Font.Bold = true;
            cell.EntireRow.RowHeight = Math.Max((double)cell.EntireRow.RowHeight, size + 5);
        }

        private static void SetValue(Excel.Range cell, object value)
        {
            if (value is string) cell.NumberFormat = "@";
            cell.Value2 = value;
        }
    }
}
