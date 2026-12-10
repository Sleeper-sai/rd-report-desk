using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using PdfSharp;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using Excel = Microsoft.Office.Interop.Excel;

namespace RdReportVsto
{
    public static class MonthlyReport
    {
        private static readonly CultureInfo ReportCulture = CultureInfo.GetCultureInfo("en-IN");
        private const int Teal = 0x685813;

        private class Totals
        {
            public int Records;
            public decimal Deposits;
        }

        private sealed class Activity : Totals
        {
            public readonly Dictionary<string, Totals> References =
                new Dictionary<string, Totals>(StringComparer.Ordinal);
        }

        private sealed class Installment
        {
            public DateTime Date;
            public string Reference;
            public decimal Deposit;
            public string Signature;
            public InstallmentRecord Detail;
        }

        public sealed class InstallmentRecord
        {
            internal InstallmentRecord(DateTime date, string account, string accountName, decimal deposit,
                IReadOnlyList<string> paymentFields)
            {
                Date = date;
                Account = account;
                AccountName = accountName;
                Deposit = deposit;
                Denomination = paymentFields[0];
                Installments = paymentFields[1];
                Rebate = paymentFields[2];
                DefaultFee = paymentFields[3];
            }

            public DateTime Date { get; }
            public string Account { get; }
            public string AccountName { get; }
            public decimal Deposit { get; }
            public string Denomination { get; }
            public string Installments { get; }
            public string Rebate { get; }
            public string DefaultFee { get; }
        }

        public sealed class DuplicateGroup
        {
            internal DuplicateGroup(DateTime month, int recordCount, MatchingReference[] references)
            {
                Month = month;
                RecordCount = recordCount;
                References = Array.AsReadOnly(references);
            }

            public DateTime Month { get; }
            public int RecordCount { get; }
            public IReadOnlyList<MatchingReference> References { get; }
        }

        public sealed class MatchingReference
        {
            internal MatchingReference(string number, DateTime firstDate, DateTime lastDate, decimal totalDeposit,
                InstallmentRecord[] records)
            {
                Number = number;
                FirstDate = firstDate;
                LastDate = lastDate;
                TotalDeposit = totalDeposit;
                Records = Array.AsReadOnly(records);
            }

            public string Number { get; }
            public DateTime FirstDate { get; }
            public DateTime LastDate { get; }
            public decimal TotalDeposit { get; }
            public IReadOnlyList<InstallmentRecord> Records { get; }
            internal string DateLabel => FirstDate == LastDate
                ? FirstDate.ToString("dd MMM", ReportCulture)
                : FirstDate.ToString("dd MMM", ReportCulture) + " to " + LastDate.ToString("dd MMM", ReportCulture);

        }

        public static string Export(Excel.Worksheet source, string folder) => ExportWithReview(source, folder, null);

        public static string Export(Excel.Worksheet source, string folder,
            Func<IReadOnlyList<DuplicateGroup>, IReadOnlyList<string>> reviewDuplicates) =>
            ExportWithReview(source, folder, reviewDuplicates == null ? null :
                (Func<IReadOnlyList<DuplicateGroup>, IReadOnlyList<IReadOnlyList<string>>>)(groups =>
                    reviewDuplicates(groups)?.Select(reference => (IReadOnlyList<string>)new[] { reference }).ToArray()));

        public static string ExportWithReview(Excel.Worksheet source, string folder,
            Func<IReadOnlyList<DuplicateGroup>, IReadOnlyList<IReadOnlyList<string>>> reviewDuplicates)
        {
            if (!Directory.Exists(folder))
                throw new InvalidOperationException("Choose an available folder in RD Report > Export Settings first.");

            var sourceBook = (Excel.Workbook)source.Parent;
            var installments = ReadInstallments(source, sourceBook.Date1904);
            var duplicates = FindDuplicates(installments);
            IReadOnlyList<IReadOnlyList<string>> selected = Array.Empty<IReadOnlyList<string>>();
            if (duplicates.Count > 0)
            {
                if (reviewDuplicates == null)
                    throw new InvalidOperationException("Matching references need review. Use Export Monthly Analytics to choose which references to include.");
                selected = reviewDuplicates(duplicates.AsReadOnly());
                if (selected == null) return null;
                if (selected.Count != duplicates.Count || duplicates.Where((group, index) =>
                    selected[index] == null || selected[index].Count == 0 ||
                    selected[index].Any(number => !group.References.Any(reference => reference.Number == number))).Any())
                    throw new InvalidOperationException("Choose at least one reference from every matching group before exporting.");
            }

            var excluded = new HashSet<(DateTime Month, string Reference)>();
            for (int index = 0; index < duplicates.Count; index++)
            {
                var group = duplicates[index];
                foreach (var reference in group.References)
                    if (!selected[index].Contains(reference.Number, StringComparer.Ordinal))
                        excluded.Add((group.Month, reference.Number));
            }
            var days = Summarize(installments.Where(row => !excluded.Contains((MonthOf(row.Date), row.Reference))));
            var months = days.GroupBy(day => new DateTime(day.Key.Year, day.Key.Month, 1)).ToList();
            string period = months.First().Key.ToString("yyyy-MM", CultureInfo.InvariantCulture);
            if (months.Count > 1)
                period += " to " + months.Last().Key.ToString("yyyy-MM", CultureInfo.InvariantCulture);
            string stem = Path.GetFileNameWithoutExtension(sourceBook.Name) + " - Monthly Analytics - " + period;
            string destination = ReportRibbon.AvailablePdfPath(folder, stem);
            string temporary = Path.Combine(folder, ".rd-" + Guid.NewGuid().ToString("N") + ".pdf");
            string a4 = Path.Combine(folder, ".rd-" + Guid.NewGuid().ToString("N") + ".pdf");
            var app = source.Application;
            bool screenUpdating = app.ScreenUpdating;
            Excel.Workbook output = null;
            string step = "creating the workbook";
            try
            {
                app.ScreenUpdating = false;
                output = app.Workbooks.Add(Excel.XlWBATemplate.xlWBATWorksheet);
                Excel.Worksheet sheet = output.Worksheets[1];
                foreach (var month in months)
                {
                    if (month.Key != months[0].Key)
                        sheet = (Excel.Worksheet)output.Worksheets.Add(After: sheet);
                    step = "building the analytics for " + month.Key.ToString("MMMM yyyy", ReportCulture);
                    var entries = month.ToDictionary(day => day.Key, day => day.Value);
                    var references = entries.Values.SelectMany(day => day.References)
                        .GroupBy(reference => reference.Key, StringComparer.Ordinal)
                        .OrderBy(reference => reference.Key, StringComparer.Ordinal)
                        .ToList();
                    var reviewed = duplicates.Select((group, index) => (Group: group, Selected: selected[index]))
                        .Where(entry => entry.Group.Month == month.Key).ToList();
                    WriteMonth(sheet, month.Key, entries, references.Count, reviewed.Count);
                    sheet = (Excel.Worksheet)output.Worksheets.Add(After: sheet);
                    WriteAmountGroups(sheet, month.Key, references.Select(reference => reference.Sum(day => day.Value.Deposits)), reviewed);
                }
                step = "rendering the PDF";
                output.ExportAsFixedFormat(Excel.XlFixedFormatType.xlTypePDF, temporary, IgnorePrintAreas: false);
                SaveAsA4(temporary, a4);
                File.Move(a4, destination);
                return destination;
            }
            catch (COMException error)
            {
                throw new InvalidOperationException($"Excel failed while {step} (0x{error.HResult:X8}).", error);
            }
            finally
            {
                try { output?.Close(SaveChanges: false); }
                finally
                {
                    app.ScreenUpdating = screenUpdating;
                    if (File.Exists(temporary)) File.Delete(temporary);
                    if (File.Exists(a4)) File.Delete(a4);
                }
            }
        }

        private static void SaveAsA4(string source, string destination)
        {
            using (var form = XPdfForm.FromFile(source))
            using (var document = new PdfDocument())
            {
                for (int pageNumber = 1; pageNumber <= form.PageCount; pageNumber++)
                {
                    form.PageNumber = pageNumber;
                    var page = document.AddPage();
                    page.Size = PageSize.A4;
                    double scale = Math.Min(page.Width.Point / form.PointWidth, page.Height.Point / form.PointHeight);
                    double width = form.PointWidth * scale;
                    double height = form.PointHeight * scale;
                    using (var graphics = XGraphics.FromPdfPage(page))
                        graphics.DrawImage(form, (page.Width.Point - width) / 2, (page.Height.Point - height) / 2, width, height);
                }
                document.Save(destination);
            }
        }

        private static DateTime MonthOf(DateTime date) => new DateTime(date.Year, date.Month, 1);

        private static List<DuplicateGroup> FindDuplicates(List<Installment> rows)
        {
            var matches = new List<DuplicateGroup>();
            foreach (var month in rows.GroupBy(row => MonthOf(row.Date)).OrderBy(month => month.Key))
            {
                var referenceSets = month.GroupBy(row => row.Reference, StringComparer.Ordinal)
                    .Select(reference => new
                    {
                        Reference = new MatchingReference(reference.Key, reference.Min(row => row.Date),
                            reference.Max(row => row.Date), reference.Sum(row => row.Deposit),
                            reference.OrderBy(row => row.Signature, StringComparer.Ordinal).ThenBy(row => row.Date)
                                .Select(row => row.Detail).ToArray()),
                        Count = reference.Count(),
                        Signature = Encode(reference.Select(row => row.Signature).OrderBy(value => value, StringComparer.Ordinal))
                    });
                foreach (var group in referenceSets.GroupBy(reference => reference.Signature, StringComparer.Ordinal)
                    .Where(group => group.Count() > 1).OrderBy(group => group.Min(reference => reference.Reference.Number), StringComparer.Ordinal))
                {
                    matches.Add(new DuplicateGroup(month.Key, group.First().Count,
                        group.Select(reference => reference.Reference).OrderBy(value => value.Number, StringComparer.Ordinal).ToArray()));
                }
            }
            return matches;
        }

        // Length prefixes preserve field boundaries and repeated records in the comparison.
        private static string Encode(IEnumerable<string> values) =>
            string.Concat(values.Select(value => value.Length.ToString(CultureInfo.InvariantCulture) + ":" + value));

        private static List<Installment> ReadInstallments(Excel.Worksheet sheet, bool date1904)
        {
            var header = ReportExporter.FindHeader(sheet);
            if (header == null)
                throw new InvalidOperationException("Select an RD Installment Report worksheet.");

            var headings = (Excel.Range)sheet.Rows[header.Row];
            var dateHeader = ReportExporter.Find(headings, "Last Created Date & Time");
            var amountHeader = ReportExporter.Find(headings, "RD Total Deposit Amount");
            var accountHeader = ReportExporter.Find(headings, "RD Account Number");
            var nameHeader = ReportExporter.Find(headings, "Account Name");
            var paymentHeaders = new[] { "RD Denomination", "No of Installments", "Rebate", "Default fee" };
            var paymentColumns = new List<int>();
            foreach (string label in paymentHeaders)
            {
                var column = ReportExporter.Find(headings, label);
                if (column == null)
                    throw new InvalidOperationException($"The report needs the {label} column to compare installment records.");
                paymentColumns.Add(column.Column);
            }
            if (dateHeader == null || amountHeader == null || accountHeader == null)
                throw new InvalidOperationException("The report needs RD Account Number, Last Created Date & Time, and RD Total Deposit Amount columns.");

            var summary = ReportExporter.Find(sheet.Range["C:C"], "E-Banking Ref No");
            int lastReference = sheet.Cells[sheet.Rows.Count, header.Column].End[Excel.XlDirection.xlUp].Row;
            int lastDate = sheet.Cells[sheet.Rows.Count, dateHeader.Column].End[Excel.XlDirection.xlUp].Row;
            int lastAmount = sheet.Cells[sheet.Rows.Count, amountHeader.Column].End[Excel.XlDirection.xlUp].Row;
            int lastRow = Math.Max(lastReference, Math.Max(lastDate, lastAmount));
            if (summary != null && summary.Row > header.Row) lastRow = Math.Min(lastRow, summary.Row - 1);

            var installments = new List<Installment>();
            for (int row = header.Row + 1; row <= lastRow; row++)
            {
                string reference = ReportExporter.Key(sheet.Cells[row, header.Column]);
                object rawDate = sheet.Cells[row, dateHeader.Column].Value2;
                object rawAmount = sheet.Cells[row, amountHeader.Column].Value2;
                if (reference.Length == 0 && IsBlank(rawDate) && IsBlank(rawAmount)) continue;
                if (reference.Length == 0)
                    throw new InvalidOperationException($"Row {row} is missing its E-Banking reference.");
                DateTime date = ReadDate(rawDate, date1904, row);
                decimal deposits = ReadAmount(rawAmount, row);
                string account = ReportExporter.Key(sheet.Cells[row, accountHeader.Column]);
                if (account.Length == 0)
                    throw new InvalidOperationException($"Row {row} is missing its RD account number.");
                string name = nameHeader == null ? "" :
                    Convert.ToString((object)sheet.Cells[row, nameHeader.Column].Value2, CultureInfo.InvariantCulture).Trim();
                var paymentFields = paymentColumns.Select(column =>
                    NormalizePaymentField((object)sheet.Cells[row, column].Value2)).ToArray();
                var fields = new[] { account, deposits.ToString("G29", CultureInfo.InvariantCulture) };
                installments.Add(new Installment
                {
                    Date = date, Reference = reference, Deposit = deposits,
                    Signature = Encode(fields.Concat(paymentFields)),
                    Detail = new InstallmentRecord(date, account, name, deposits, paymentFields)
                });
            }
            if (installments.Count == 0) throw new InvalidOperationException("There are no installment records to summarize.");
            return installments;
        }

        private static SortedDictionary<DateTime, Activity> Summarize(IEnumerable<Installment> installments)
        {
            var days = new SortedDictionary<DateTime, Activity>();
            foreach (var row in installments)
            {
                if (!days.TryGetValue(row.Date, out var activity))
                {
                    activity = new Activity();
                    days.Add(row.Date, activity);
                }
                activity.Records++;
                activity.Deposits += row.Deposit;
                if (!activity.References.TryGetValue(row.Reference, out var totals))
                {
                    totals = new Totals();
                    activity.References.Add(row.Reference, totals);
                }
                totals.Records++;
                totals.Deposits += row.Deposit;
            }
            return days;
        }

        private static bool IsBlank(object value) => value == null || value is string text && string.IsNullOrWhiteSpace(text);

        private static DateTime ReadDate(object value, bool date1904, int row)
        {
            if (value is double serial && serial >= 0 && serial < (date1904 ? 2957004 : 2958466))
                return DateTime.FromOADate(serial + (date1904 ? 1462 : 0)).Date;
            if (value is string text)
            {
                string[] formats = { "d-MMM-yyyy h:mm:ss tt", "d-MMM-yyyy H:mm:ss", "d-MMM-yyyy",
                    "d-M-yyyy H:mm:ss", "d-M-yyyy", "d/M/yyyy H:mm:ss", "d/M/yyyy",
                    "yyyy-MM-dd HH:mm:ss", "yyyy-MM-dd" };
                if (DateTime.TryParseExact(text, formats, ReportCulture, DateTimeStyles.AllowWhiteSpaces, out var parsed))
                    return parsed.Date;
            }
            throw new InvalidOperationException($"Row {row} has a missing or invalid Last Created Date & Time.");
        }

        private static decimal ReadAmount(object value, int row)
        {
            if (TryReadAmount(value, out var amount)) return amount;
            throw new InvalidOperationException($"Row {row} has a missing or invalid RD Total Deposit Amount.");
        }

        private static string NormalizePaymentField(object value) =>
            TryReadAmount(value, out var amount)
                ? amount.ToString("G29", CultureInfo.InvariantCulture)
                : Convert.ToString(value, CultureInfo.InvariantCulture).Trim();

        private static bool TryReadAmount(object value, out decimal amount)
        {
            if (value is double number)
            {
                amount = (decimal)number;
                return true;
            }
            if (value is string text)
            {
                text = text.Trim().TrimEnd('.');
                bool debit = text.EndsWith("Dr", StringComparison.OrdinalIgnoreCase);
                if (debit || text.EndsWith("Cr", StringComparison.OrdinalIgnoreCase))
                    text = text.Substring(0, text.Length - 2).TrimEnd();
                if (decimal.TryParse(text, NumberStyles.Number | NumberStyles.AllowCurrencySymbol, ReportCulture, out amount))
                {
                    if (debit) amount = -Math.Abs(amount);
                    return true;
                }
            }
            amount = 0;
            return false;
        }

        private static void WriteMonth(Excel.Worksheet sheet, DateTime month,
            Dictionary<DateTime, Activity> days, int referenceCount, int duplicateCount)
        {
            const int firstRow = 7;
            sheet.Name = month.ToString("yyyy-MM", CultureInfo.InvariantCulture);
            var activeDates = days.Keys.OrderBy(date => date).ToArray();
            int lastRow = firstRow + activeDates.Length - 1;
            var area = sheet.Range[$"A1:D{lastRow}"];
            area.Font.Name = "Calibri";
            area.Font.Size = 10;
            area.RowHeight = 15;
            sheet.Range["A:A"].ColumnWidth = 16;
            sheet.Range["B:C"].ColumnWidth = 19;
            sheet.Range["D:D"].ColumnWidth = 22;

            var title = sheet.Range["A1:D1"];
            title.Merge();
            sheet.Range["A1"].Value2 = "RD Installment Analytics | " + month.ToString("MMMM yyyy", ReportCulture);
            title.Font.Size = 20;
            title.Font.Bold = true;
            title.RowHeight = 30;
            title.Font.Color = Teal;

            var coverage = sheet.Range["A2:D2"];
            coverage.Merge();
            sheet.Range["A2"].Value2 = $"Included dates: {days.Keys.Min():dd MMM yyyy} to {days.Keys.Max():dd MMM yyyy}";
            sheet.Range["A3:D3"].Merge();
            sheet.Range["A3"].Value2 = duplicateCount == 0
                ? "Duplicate check: no matching record sets across different references."
                : $"Duplicate check: {duplicateCount} matching group(s) reviewed. See Duplicate Reference Review.";
            sheet.Range["A4"].Value2 = "Records";
            sheet.Range["B4"].Value2 = "References";
            sheet.Range["D4"].Value2 = "Deposits (INR)";
            sheet.Range["A5"].Value2 = days.Values.Sum(day => day.Records);
            sheet.Range["B5"].Value2 = referenceCount;
            sheet.Range["D5"].Value2 = (double)days.Values.Sum(day => day.Deposits);
            sheet.Range["D5"].NumberFormat = "#,##0.00";
            sheet.Range["A4:D5"].Interior.Color = 0xE7F2EC;
            sheet.Range["A5:D5"].Font.Bold = true;
            sheet.Range["A5:D5"].Font.Size = 14;
            sheet.Rows[5].RowHeight = 21;

            sheet.Range["A6:D6"].Value2 = new object[,] { { "Date", "Records", "References", "Deposits (INR)" } };
            sheet.Range["A6:D6"].Interior.Color = Teal;
            sheet.Range["A6:D6"].Font.Color = 0xFFFFFF;
            sheet.Range["A6:D6"].Font.Bold = true;

            var values = new object[activeDates.Length, 4];
            for (int index = 0; index < activeDates.Length; index++)
            {
                var date = activeDates[index];
                var activity = days[date];
                values[index, 0] = date.ToString("dd MMM", ReportCulture);
                values[index, 1] = activity.Records;
                values[index, 2] = activity.References.Count;
                values[index, 3] = (double)activity.Deposits;
            }
            sheet.Range[$"A{firstRow}:A{lastRow}"].NumberFormat = "@";
            sheet.Range[$"A{firstRow}:D{lastRow}"].Value2 = values;
            sheet.Range[$"D{firstRow}:D{lastRow}"].NumberFormat = "#,##0.00";
            for (int row = firstRow + 1; row <= lastRow; row += 2)
                sheet.Range[$"A{row}:D{row}"].Interior.Color = 0xF4F7F6;

            ConfigurePage(sheet, area, fitOnePage: true);
        }

        private static void WriteAmountGroups(Excel.Worksheet sheet, DateTime month,
            IEnumerable<decimal> referenceTotals, List<(DuplicateGroup Group, IReadOnlyList<string> Selected)> reviewed)
        {
            const int firstRow = 5;
            var amountCounts = referenceTotals.GroupBy(amount => amount).OrderBy(group => group.Key).ToList();
            int lastRow = firstRow + amountCounts.Count - 1;
            bool hasReview = reviewed.Count > 0;
            int reviewTitleRow = lastRow + 2;
            int finalRow = hasReview ? reviewTitleRow + 4 + reviewed.Sum(entry => entry.Group.References.Count) : lastRow;
            string firstColumn = hasReview ? "B" : "A";
            string secondColumn = hasReview ? "C" : "B";
            string finalColumn = hasReview ? "F" : "B";
            sheet.Name = month.ToString("yyyy-MM", CultureInfo.InvariantCulture) + " Amount Groups";
            var area = sheet.Range[$"A1:{finalColumn}{finalRow}"];
            area.Font.Name = "Calibri";
            area.Font.Size = 11;
            area.RowHeight = 17;
            sheet.Range["A:A"].ColumnWidth = hasReview ? 8 : 42;
            sheet.Range["B:B"].ColumnWidth = hasReview ? 21 : 33;
            if (hasReview)
            {
                sheet.Range["C:C"].ColumnWidth = 19;
                sheet.Range["D:D"].ColumnWidth = 10;
                sheet.Range["E:E"].ColumnWidth = 18;
                sheet.Range["F:F"].ColumnWidth = 16;
            }

            var title = sheet.Range[$"A1:{finalColumn}1"];
            title.Merge();
            title.RowHeight = 30;
            title.Font.Size = 20;
            title.Font.Bold = true;
            title.Font.Color = Teal;
            sheet.Range["A1"].Value2 = "References by Deposit Amount | " + month.ToString("MMMM yyyy", ReportCulture);
            var headings = sheet.Range[$"{firstColumn}4:{secondColumn}4"];
            headings.Value2 = new object[,] { { "Deposit Amount (INR)", "Reference Count" } };
            headings.Interior.Color = Teal;
            headings.Font.Bold = true;
            headings.Font.Color = 0xFFFFFF;

            var grouped = new object[amountCounts.Count, 2];
            int groupIndex = 0;
            foreach (var amount in amountCounts)
            {
                grouped[groupIndex, 0] = (double)amount.Key;
                grouped[groupIndex, 1] = amount.Count();
                groupIndex++;
            }
            sheet.Range[$"{firstColumn}{firstRow}:{secondColumn}{lastRow}"].Value2 = grouped;
            sheet.Range[$"{firstColumn}{firstRow}:{firstColumn}{lastRow}"].NumberFormat = "#,##0.00";
            for (int row = firstRow + 1; row <= lastRow; row += 2)
                sheet.Range[$"{firstColumn}{row}:{secondColumn}{row}"].Interior.Color = 0xF4F7F6;

            if (hasReview) WriteDuplicateReview(sheet, reviewTitleRow, finalRow, reviewed);
            ConfigurePage(sheet, area, fitOnePage: false);
            sheet.PageSetup.PrintTitleRows = hasReview ? "$1:$2" : "$1:$4";
        }

        private static void ConfigurePage(Excel.Worksheet sheet, Excel.Range area, bool fitOnePage)
        {
            var settings = sheet.PageSetup;
            settings.PrintArea = area.Address;
            settings.PaperSize = Excel.XlPaperSize.xlPaperA4;
            settings.Orientation = Excel.XlPageOrientation.xlPortrait;
            settings.Zoom = false;
            settings.FitToPagesWide = 1;
            settings.FitToPagesTall = fitOnePage ? (object)1 : false;
            settings.CenterHorizontally = true;
        }

        private static void WriteDuplicateReview(Excel.Worksheet sheet, int titleRow, int lastRow,
            List<(DuplicateGroup Group, IReadOnlyList<string> Selected)> reviewed)
        {
            int firstRow = titleRow + 5;
            var title = sheet.Range[$"A{titleRow}:F{titleRow}"];
            title.Merge();
            title.Font.Size = 18;
            title.Font.Bold = true;
            title.Font.Color = Teal;
            title.RowHeight = 28;
            sheet.Range["A" + titleRow].Value2 = "Duplicate Reference Review";
            var note = sheet.Range[$"A{titleRow + 1}:F{titleRow + 3}"];
            note.Merge();
            note.WrapText = true;
            sheet.Range["A" + (titleRow + 1)].Value2 = "Matches use RD accounts, denominations, deposits, installment counts, rebates, and default fees. All references marked Included count toward the totals.";
            var headings = sheet.Range[$"A{titleRow + 4}:F{titleRow + 4}"];
            headings.Value2 = new object[,] { { "Group", "E-Banking Reference", "Record date / range", "Records", "Deposit (INR)", "Monthly report" } };
            headings.Interior.Color = Teal;
            headings.Font.Bold = true;
            headings.Font.Color = 0xFFFFFF;

            var values = new object[lastRow - firstRow + 1, 6];
            int index = 0;
            for (int groupIndex = 0; groupIndex < reviewed.Count; groupIndex++)
            {
                var entry = reviewed[groupIndex];
                foreach (var reference in entry.Group.References)
                {
                    values[index, 0] = groupIndex + 1;
                    values[index, 1] = reference.Number;
                    values[index, 2] = reference.DateLabel;
                    values[index, 3] = entry.Group.RecordCount;
                    values[index, 4] = (double)reference.TotalDeposit;
                    values[index, 5] = entry.Selected.Contains(reference.Number, StringComparer.Ordinal) ? "Included" : "Excluded";
                    if (groupIndex % 2 == 1)
                        sheet.Range[$"A{firstRow + index}:F{firstRow + index}"].Interior.Color = 0xF4F7F6;
                    index++;
                }
            }
            sheet.Range[$"B{firstRow}:C{lastRow}"].NumberFormat = "@";
            sheet.Range[$"A{firstRow}:F{lastRow}"].Value2 = values;
            sheet.Range[$"E{firstRow}:E{lastRow}"].NumberFormat = "#,##0.00";
        }
    }
}
