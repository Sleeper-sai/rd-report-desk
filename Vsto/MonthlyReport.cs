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
            public DateTime CreatedAt;
            public DateTime Date => CreatedAt.Date;
            public string Reference;
            public decimal Deposit;
            public string Signature => Detail.Signature;
            public InstallmentRecord Detail;
            public SourceFile Source;
        }

        private sealed class SourceFile
        {
            public string Name;
            public int IncludedRows;
            public readonly Dictionary<DateTime, SourceMonth> Months = new Dictionary<DateTime, SourceMonth>();
        }

        private sealed class SourceMonth
        {
            public int RowsRead;
            public int OverlappingRows;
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
            internal string Signature => Encode(new[] { Account, Deposit.ToString("G29", CultureInfo.InvariantCulture),
                Denomination, Installments, Rebate, DefaultFee });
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

        public sealed class ReconciliationRow
        {
            internal ReconciliationRow(DateTime month, int originalRecords, decimal originalDeposits,
                int finalRecords, decimal finalDeposits, int overlapRecords = 0, decimal overlapDeposits = 0)
            {
                Month = month;
                OriginalRecords = originalRecords;
                OriginalDeposits = originalDeposits;
                FinalRecords = finalRecords;
                FinalDeposits = finalDeposits;
                OverlapRecords = overlapRecords;
                OverlapDeposits = overlapDeposits;
            }

            public DateTime Month { get; }
            public int OriginalRecords { get; }
            public decimal OriginalDeposits { get; }
            public int ExcludedRecords => OriginalRecords - FinalRecords;
            public decimal ExcludedDeposits => OriginalDeposits - FinalDeposits;
            public int FinalRecords { get; }
            public decimal FinalDeposits { get; }
            public int OverlapRecords { get; }
            public decimal OverlapDeposits { get; }
        }

        public sealed class AvailableMonth
        {
            internal AvailableMonth(DateTime month, DateTime firstDate, DateTime lastDate, int records)
            {
                Month = month;
                FirstDate = firstDate;
                LastDate = lastDate;
                Records = records;
            }

            public DateTime Month { get; }
            public DateTime FirstDate { get; }
            public DateTime LastDate { get; }
            public int Records { get; }
        }

        public sealed class ExportOptions
        {
            public ExportOptions(bool asWorkbook, bool includePdfAudit)
            {
                AsWorkbook = asWorkbook;
                IncludePdfAudit = includePdfAudit;
            }

            public bool AsWorkbook { get; }
            public bool IncludePdfAudit { get; }
        }

        public static string Export(Excel.Worksheet source, string folder) => ExportWithReview(source, folder, null);

        public static string Export(Excel.Worksheet source, string folder,
            Func<IReadOnlyList<DuplicateGroup>, IReadOnlyList<string>> reviewDuplicates) =>
            ExportWithReview(source, folder, reviewDuplicates == null ? null :
                (Func<IReadOnlyList<DuplicateGroup>, IReadOnlyList<IReadOnlyList<string>>>)(groups =>
                    reviewDuplicates(groups)?.Select(reference => (IReadOnlyList<string>)new[] { reference }).ToArray()));

        public static string ExportWithReview(Excel.Worksheet source, string folder,
            Func<IReadOnlyList<DuplicateGroup>, IReadOnlyList<IReadOnlyList<string>>> reviewDuplicates) =>
            ExportWithReview(source, folder, reviewDuplicates, null);

        public static string ExportWithReview(Excel.Worksheet source, string folder,
            Func<IReadOnlyList<DuplicateGroup>, IReadOnlyList<IReadOnlyList<string>>> reviewDuplicates,
            Func<IReadOnlyList<ReconciliationRow>, bool> confirmTotals) =>
            ExportWithReview(source, folder, reviewDuplicates, confirmTotals, null);

        public static string ExportWithReview(Excel.Worksheet source, string folder,
            Func<IReadOnlyList<DuplicateGroup>, IReadOnlyList<IReadOnlyList<string>>> reviewDuplicates,
            Func<IReadOnlyList<ReconciliationRow>, bool> confirmTotals,
            Func<IReadOnlyList<DuplicateGroup>, bool> reviewNearMatches) =>
            ExportWithReview(source, folder, reviewDuplicates, confirmTotals, reviewNearMatches, null);

        public static string ExportWithReview(Excel.Worksheet source, string folder,
            Func<IReadOnlyList<DuplicateGroup>, IReadOnlyList<IReadOnlyList<string>>> reviewDuplicates,
            Func<IReadOnlyList<ReconciliationRow>, bool> confirmTotals,
            Func<IReadOnlyList<DuplicateGroup>, bool> reviewNearMatches,
            Func<IReadOnlyList<AvailableMonth>, IReadOnlyList<DateTime>> chooseMonths) =>
            ExportWithOptions(source, folder, reviewDuplicates, DefaultExport(confirmTotals), reviewNearMatches, chooseMonths);

        public static string ExportWithOptions(Excel.Worksheet source, string folder,
            Func<IReadOnlyList<DuplicateGroup>, IReadOnlyList<IReadOnlyList<string>>> reviewDuplicates,
            Func<IReadOnlyList<ReconciliationRow>, ExportOptions> chooseOutput,
            Func<IReadOnlyList<DuplicateGroup>, bool> reviewNearMatches,
            Func<IReadOnlyList<AvailableMonth>, IReadOnlyList<DateTime>> chooseMonths)
        {
            if (!Directory.Exists(folder))
                throw new InvalidOperationException("Choose an available folder in RD Report > Set Export Folder first.");

            var sourceBook = (Excel.Workbook)source.Parent;
            var installments = ReadInstallments(source, sourceBook.Date1904);
            return ExportLoaded(source.Application, folder, Path.GetFileNameWithoutExtension(sourceBook.Name),
                installments, Array.Empty<SourceFile>(), new Dictionary<DateTime, Totals>(),
                reviewDuplicates, chooseOutput, reviewNearMatches, chooseMonths);
        }

        public static string ExportFiles(Excel.Application app, IReadOnlyList<string> paths, string folder,
            Func<IReadOnlyList<DuplicateGroup>, IReadOnlyList<IReadOnlyList<string>>> reviewDuplicates,
            Func<IReadOnlyList<ReconciliationRow>, bool> confirmTotals,
            Func<IReadOnlyList<DuplicateGroup>, bool> reviewNearMatches) =>
            ExportFiles(app, paths, folder, reviewDuplicates, confirmTotals, reviewNearMatches, null);

        public static string ExportFiles(Excel.Application app, IReadOnlyList<string> paths, string folder,
            Func<IReadOnlyList<DuplicateGroup>, IReadOnlyList<IReadOnlyList<string>>> reviewDuplicates,
            Func<IReadOnlyList<ReconciliationRow>, bool> confirmTotals,
            Func<IReadOnlyList<DuplicateGroup>, bool> reviewNearMatches,
            Func<IReadOnlyList<AvailableMonth>, IReadOnlyList<DateTime>> chooseMonths) =>
            ExportFilesWithOptions(app, paths, folder, reviewDuplicates, DefaultExport(confirmTotals), reviewNearMatches, chooseMonths);

        public static string ExportFilesWithOptions(Excel.Application app, IReadOnlyList<string> paths, string folder,
            Func<IReadOnlyList<DuplicateGroup>, IReadOnlyList<IReadOnlyList<string>>> reviewDuplicates,
            Func<IReadOnlyList<ReconciliationRow>, ExportOptions> chooseOutput,
            Func<IReadOnlyList<DuplicateGroup>, bool> reviewNearMatches,
            Func<IReadOnlyList<AvailableMonth>, IReadOnlyList<DateTime>> chooseMonths)
        {
            if (!Directory.Exists(folder))
                throw new InvalidOperationException("Choose an available folder in RD Report > Set Export Folder first.");
            if (paths.Count == 0) throw new InvalidOperationException("Select at least one RD Installment Report.");

            var sources = new List<SourceFile>();
            var installments = new List<Installment>();
            var overlapsByMonth = new Dictionary<DateTime, Totals>();
            var largestCopies = new Dictionary<(string Reference, DateTime CreatedAt, string Signature), int>();
            foreach (string path in paths.Select(Path.GetFullPath).Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(value => value, StringComparer.OrdinalIgnoreCase))
            {
                var source = new SourceFile { Name = Path.GetFileName(path) };
                List<Installment> rows;
                try
                {
                    rows = ReportRibbon.WithReportFile(app, path, sheet =>
                    {
                        var book = (Excel.Workbook)sheet.Parent;
                        return ReadInstallments(sheet, book.Date1904);
                    });
                }
                catch (Exception error)
                {
                    throw new InvalidOperationException($"Could not include {source.Name}. {error.Message}", error);
                }

                sources.Add(source);
                // Preserve repeated rows within one file, while counting overlapping snapshots only once.
                var copiesInFile = new Dictionary<(string Reference, DateTime CreatedAt, string Signature), int>();
                foreach (var row in rows)
                {
                    var month = MonthOf(row.Date);
                    if (!source.Months.TryGetValue(month, out var sourceMonth))
                    {
                        sourceMonth = new SourceMonth();
                        source.Months.Add(month, sourceMonth);
                    }
                    sourceMonth.RowsRead++;
                    var key = (row.Reference, row.CreatedAt, row.Signature);
                    copiesInFile.TryGetValue(key, out int count);
                    copiesInFile[key] = ++count;
                    if (largestCopies.TryGetValue(key, out int previous) && previous >= count)
                    {
                        sourceMonth.OverlappingRows++;
                        if (!overlapsByMonth.TryGetValue(month, out var totals))
                        {
                            totals = new Totals();
                            overlapsByMonth.Add(month, totals);
                        }
                        totals.Records++;
                        totals.Deposits += row.Deposit;
                        continue;
                    }
                    largestCopies[key] = count;
                    row.Source = source;
                    installments.Add(row);
                }
            }

            return ExportLoaded(app, folder, "Combined RD Reports", installments, sources, overlapsByMonth,
                reviewDuplicates, chooseOutput, reviewNearMatches, chooseMonths);
        }

        private static Func<IReadOnlyList<ReconciliationRow>, ExportOptions> DefaultExport(
            Func<IReadOnlyList<ReconciliationRow>, bool> confirmTotals) =>
            totals => confirmTotals == null || confirmTotals(totals) ? new ExportOptions(false, false) : null;

        private static string ExportLoaded(Excel.Application app, string folder, string sourceName,
            List<Installment> installments, IReadOnlyList<SourceFile> sources, Dictionary<DateTime, Totals> overlapsByMonth,
            Func<IReadOnlyList<DuplicateGroup>, IReadOnlyList<IReadOnlyList<string>>> reviewDuplicates,
            Func<IReadOnlyList<ReconciliationRow>, ExportOptions> chooseOutput,
            Func<IReadOnlyList<DuplicateGroup>, bool> reviewNearMatches,
            Func<IReadOnlyList<AvailableMonth>, IReadOnlyList<DateTime>> chooseMonths)
        {
            var available = installments.GroupBy(row => MonthOf(row.Date)).OrderBy(month => month.Key)
                .Select(month => new AvailableMonth(month.Key, month.Min(row => row.Date),
                    month.Max(row => row.Date), month.Count())).ToList();
            var monthOptions = available.Select(month => month.Month).ToArray();
            var choices = chooseMonths == null ? monthOptions : chooseMonths(available.AsReadOnly());
            if (choices == null) return null;
            var chosen = new HashSet<DateTime>(choices);
            if (chosen.Count == 0 || !chosen.IsSubsetOf(monthOptions))
                throw new InvalidOperationException("Choose at least one of the available months before exporting.");
            installments = installments.Where(row => chosen.Contains(MonthOf(row.Date))).ToList();

            var matches = FindReferenceMatches(installments, reviewNearMatches != null || chooseOutput != null);
            var duplicates = matches.Exact;
            IReadOnlyList<IReadOnlyList<string>> selected = Array.Empty<IReadOnlyList<string>>();
            if (duplicates.Count > 0)
            {
                if (reviewDuplicates == null)
                    throw new InvalidOperationException("Matching references need review. Open Monthly Analytics from the RD Report tab to choose which references to include.");
                selected = reviewDuplicates(duplicates.AsReadOnly());
                if (selected == null) return null;
                if (selected.Count != duplicates.Count || duplicates.Where((group, index) =>
                    selected[index] == null || selected[index].Count == 0 ||
                    selected[index].Any(number => !group.References.Any(reference => reference.Number == number))).Any())
                    throw new InvalidOperationException("Choose at least one reference from every matching group before exporting.");
            }

            if (matches.Near.Count > 0 && reviewNearMatches != null && !reviewNearMatches(matches.Near.AsReadOnly())) return null;

            var excluded = new HashSet<(DateTime Month, string Reference)>();
            for (int index = 0; index < duplicates.Count; index++)
            {
                var group = duplicates[index];
                foreach (var reference in group.References)
                    if (!selected[index].Contains(reference.Number, StringComparer.Ordinal))
                        excluded.Add((group.Month, reference.Number));
            }
            var included = installments.Where(row => !excluded.Contains((MonthOf(row.Date), row.Reference))).ToList();
            foreach (var row in included)
                if (row.Source != null) row.Source.IncludedRows++;
            var days = Summarize(included);
            var months = days.GroupBy(day => MonthOf(day.Key)).ToList();
            var options = new ExportOptions(false, false);
            if (chooseOutput != null)
            {
                var originals = installments.ToLookup(row => MonthOf(row.Date));
                var reconciliation = months.Select(month =>
                {
                    overlapsByMonth.TryGetValue(month.Key, out var overlaps);
                    return new ReconciliationRow(month.Key, originals[month.Key].Count(),
                        originals[month.Key].Sum(row => row.Deposit), month.Sum(day => day.Value.Records),
                        month.Sum(day => day.Value.Deposits), overlaps?.Records ?? 0, overlaps?.Deposits ?? 0m);
                }).ToList();
                options = chooseOutput(reconciliation.AsReadOnly());
                if (options == null) return null;
            }

            string period = months.First().Key.ToString("yyyy-MM", CultureInfo.InvariantCulture);
            if (months.Count > 1)
            {
                period += " to " + months.Last().Key.ToString("yyyy-MM", CultureInfo.InvariantCulture);
                if (months[0].Key.AddMonths(months.Count - 1) != months.Last().Key)
                    period += $" ({months.Count} selected months)";
            }
            string stem = sourceName + " - Monthly Analytics - " + period;
            string extension = options.AsWorkbook ? ".xlsx" : ".pdf";
            string destination = ReportRibbon.AvailableExportPath(folder, stem, extension);
            string temporary = Path.Combine(folder, ".rd-" + Guid.NewGuid().ToString("N") + extension);
            string a4 = Path.Combine(folder, ".rd-" + Guid.NewGuid().ToString("N") + ".pdf");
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
                    WriteMonth(sheet, month.Key, entries, references.Count, reviewed.Count, options.AsWorkbook);
                    sheet = (Excel.Worksheet)output.Worksheets.Add(After: sheet);
                    WriteAmountGroups(sheet, month.Key,
                        references.Select(reference => reference.Sum(day => day.Value.Deposits)), reviewed, options.AsWorkbook);
                }
                if (sources.Count > 0)
                {
                    step = "listing the source files";
                    sheet = (Excel.Worksheet)output.Worksheets.Add(After: sheet);
                    WriteSourceFiles(sheet, sources, chosen, options.AsWorkbook);
                }
                if (options.AsWorkbook || options.IncludePdfAudit)
                {
                    step = "writing the reference audit";
                    sheet = (Excel.Worksheet)output.Worksheets.Add(After: sheet);
                    WriteReferenceAudit(sheet, installments, matches.Exact, matches.Near, excluded, options.AsWorkbook);
                }
                if (options.AsWorkbook)
                {
                    step = "saving the Excel workbook";
                    output.SaveAs(temporary, Excel.XlFileFormat.xlOpenXMLWorkbook);
                    output.Close(SaveChanges: false);
                    output = null;
                    File.Move(temporary, destination);
                }
                else
                {
                    step = "rendering the PDF";
                    output.ExportAsFixedFormat(Excel.XlFixedFormatType.xlTypePDF, temporary, IgnorePrintAreas: false);
                    SaveAsA4(temporary, a4);
                    File.Move(a4, destination);
                }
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

        private static (List<DuplicateGroup> Exact, List<DuplicateGroup> Near) FindReferenceMatches(
            List<Installment> rows, bool findNear)
        {
            var exact = new List<DuplicateGroup>();
            var near = new List<DuplicateGroup>();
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
                        Signature = Encode(reference.Select(row => row.Signature).OrderBy(value => value, StringComparer.Ordinal)),
                        Accounts = findNear ? Encode(reference.Select(row => row.Detail.Account).OrderBy(value => value, StringComparer.Ordinal)) : null
                    }).OrderBy(reference => reference.Reference.Number, StringComparer.Ordinal).ToList();
                foreach (var group in referenceSets.GroupBy(reference => reference.Signature, StringComparer.Ordinal)
                    .Where(group => group.Count() > 1))
                {
                    exact.Add(new DuplicateGroup(month.Key, group.First().Count,
                        group.Select(reference => reference.Reference).ToArray()));
                }
                if (!findNear) continue;
                foreach (var group in referenceSets.GroupBy(reference => reference.Accounts, StringComparer.Ordinal)
                    .Where(group => group.Select(reference => reference.Signature).Distinct(StringComparer.Ordinal).Skip(1).Any()))
                {
                    var references = group.Select(reference => reference.Reference).ToArray();
                    var baseline = references[0].Records;
                    for (int index = 1; index < references.Length; index++)
                        references[index] = AlignToBaseline(baseline, references[index]);
                    near.Add(new DuplicateGroup(month.Key, group.First().Count, references));
                }
            }
            return (exact, near);
        }

        private static MatchingReference AlignToBaseline(IReadOnlyList<InstallmentRecord> baseline, MatchingReference reference)
        {
            var bySignature = reference.Records.GroupBy(record => record.Signature, StringComparer.Ordinal)
                .ToDictionary(group => group.Key, group => new Queue<InstallmentRecord>(group), StringComparer.Ordinal);
            var aligned = new InstallmentRecord[baseline.Count];
            for (int index = 0; index < baseline.Count; index++)
            {
                if (bySignature.TryGetValue(baseline[index].Signature, out var queue) && queue.Count > 0)
                    aligned[index] = queue.Dequeue();
            }
            // Pair changed rows only after the identical rows for each repeated account have been aligned.
            var remaining = bySignature.Values.SelectMany(queue => queue)
                .GroupBy(record => record.Account, StringComparer.Ordinal)
                .ToDictionary(group => group.Key, group => new Queue<InstallmentRecord>(group), StringComparer.Ordinal);
            for (int index = 0; index < baseline.Count; index++)
            {
                if (aligned[index] == null) aligned[index] = remaining[baseline[index].Account].Dequeue();
            }
            return new MatchingReference(reference.Number, reference.FirstDate, reference.LastDate, reference.TotalDeposit, aligned);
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
                DateTime createdAt = ReadTimestamp(rawDate, date1904, row);
                decimal deposits = ReadAmount(rawAmount, row);
                string account = ReportExporter.Key(sheet.Cells[row, accountHeader.Column]);
                if (account.Length == 0)
                    throw new InvalidOperationException($"Row {row} is missing its RD account number.");
                string name = nameHeader == null ? "" :
                    Convert.ToString((object)sheet.Cells[row, nameHeader.Column].Value2, CultureInfo.InvariantCulture).Trim();
                var paymentFields = paymentColumns.Select(column =>
                    NormalizePaymentField((object)sheet.Cells[row, column].Value2)).ToArray();
                installments.Add(new Installment
                {
                    CreatedAt = createdAt, Reference = reference, Deposit = deposits,
                    Detail = new InstallmentRecord(createdAt.Date, account, name, deposits, paymentFields)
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

        private static DateTime ReadTimestamp(object value, bool date1904, int row)
        {
            if (value is double serial && serial >= 0 && serial < (date1904 ? 2957004 : 2958466))
                return DateTime.FromOADate(serial + (date1904 ? 1462 : 0));
            if (value is string text)
            {
                string[] formats = { "d-MMM-yyyy h:mm:ss tt", "d-MMM-yyyy H:mm:ss", "d-MMM-yyyy",
                    "d-M-yyyy H:mm:ss", "d-M-yyyy", "d/M/yyyy H:mm:ss", "d/M/yyyy",
                    "yyyy-MM-dd HH:mm:ss", "yyyy-MM-dd" };
                if (DateTime.TryParseExact(text, formats, ReportCulture, DateTimeStyles.AllowWhiteSpaces, out var parsed))
                    return parsed;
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
            Dictionary<DateTime, Activity> days, int referenceCount, int duplicateCount, bool filterable)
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

            if (filterable) AddFilterTable(sheet, sheet.Range[$"A6:D{lastRow}"]);
            ConfigurePage(sheet, area, fitOnePage: true);
        }

        private static void WriteAmountGroups(Excel.Worksheet sheet, DateTime month,
            IEnumerable<decimal> referenceTotals, List<(DuplicateGroup Group, IReadOnlyList<string> Selected)> reviewed,
            bool filterable)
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

            if (filterable) AddFilterTable(sheet, sheet.Range[$"{firstColumn}4:{secondColumn}{lastRow}"]);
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

        private static void WriteSourceFiles(Excel.Worksheet sheet, IReadOnlyList<SourceFile> sources,
            HashSet<DateTime> chosen, bool filterable)
        {
            const int firstRow = 6;
            var selectedSources = sources.Select(source =>
                (Source: source, Months: source.Months.Where(month => chosen.Contains(month.Key)).Select(month => month.Value).ToList()))
                .Where(entry => entry.Months.Count > 0).ToList();
            int lastRow = firstRow + selectedSources.Count - 1;
            sheet.Name = "Source Files";
            var area = sheet.Range[$"A1:D{lastRow}"];
            area.Font.Name = "Calibri";
            area.Font.Size = 11;
            area.RowHeight = 17;
            sheet.Range["A:A"].ColumnWidth = 43;
            sheet.Range["B:B"].ColumnWidth = 12;
            sheet.Range["C:C"].ColumnWidth = 14;
            sheet.Range["D:D"].ColumnWidth = 14;
            var title = sheet.Range["A1:D1"];
            title.Merge();
            title.Font.Size = 20;
            title.Font.Bold = true;
            title.Font.Color = Teal;
            title.RowHeight = 30;
            sheet.Range["A1"].Value2 = "Source Files";
            var note = sheet.Range["A2:D4"];
            note.Merge();
            note.WrapText = true;
            sheet.Range["A2"].Value2 = "Counts cover the exported months. Overlap is the number of rows already present in an earlier file. Included is the number of rows this file contributed after overlap removal and duplicate review.";
            var headings = sheet.Range["A5:D5"];
            headings.Value2 = new object[,] { { "Report file", "Rows read", "Overlap", "Included" } };
            headings.Interior.Color = Teal;
            headings.Font.Bold = true;
            headings.Font.Color = 0xFFFFFF;

            var values = new object[selectedSources.Count, 4];
            for (int index = 0; index < selectedSources.Count; index++)
            {
                var entry = selectedSources[index];
                values[index, 0] = entry.Source.Name;
                values[index, 1] = entry.Months.Sum(month => month.RowsRead);
                values[index, 2] = entry.Months.Sum(month => month.OverlappingRows);
                values[index, 3] = entry.Source.IncludedRows;
            }
            var filenames = sheet.Range[$"A{firstRow}:A{lastRow}"];
            filenames.NumberFormat = "@";
            filenames.WrapText = true;
            sheet.Range[$"A{firstRow}:D{lastRow}"].Value2 = values;
            filenames.EntireRow.AutoFit();
            for (int row = firstRow + 1; row <= lastRow; row += 2)
                sheet.Range[$"A{row}:D{row}"].Interior.Color = 0xF4F7F6;
            if (filterable) AddFilterTable(sheet, sheet.Range[$"A5:D{lastRow}"]);
            ConfigurePage(sheet, area, fitOnePage: false);
            sheet.PageSetup.PrintTitleRows = "$1:$5";
        }

        private static void WriteReferenceAudit(Excel.Worksheet sheet, List<Installment> installments,
            List<DuplicateGroup> exact, List<DuplicateGroup> near, HashSet<(DateTime Month, string Reference)> excluded,
            bool filterable)
        {
            const int firstRow = 5;
            var exactKeys = new HashSet<(DateTime, string)>(exact.SelectMany(group =>
                group.References.Select(reference => (group.Month, reference.Number))));
            var nearKeys = new HashSet<(DateTime, string)>(near.SelectMany(group =>
                group.References.Select(reference => (group.Month, reference.Number))));
            var references = installments.GroupBy(row => (Month: MonthOf(row.Date), row.Reference))
                .OrderBy(group => group.Key.Month).ThenBy(group => group.Key.Reference, StringComparer.Ordinal).ToList();
            int lastRow = firstRow + references.Count - 1;
            sheet.Name = "Reference Audit";
            var area = sheet.Range[$"A1:F{lastRow}"];
            area.Font.Name = "Calibri";
            area.Font.Size = 11;
            area.RowHeight = 17;
            sheet.Range["A:A"].ColumnWidth = 13;
            sheet.Range["B:B"].ColumnWidth = 21;
            sheet.Range["C:C"].ColumnWidth = 13;
            sheet.Range["D:D"].ColumnWidth = 11;
            sheet.Range["E:E"].ColumnWidth = 18;
            sheet.Range["F:F"].ColumnWidth = 35;
            var title = sheet.Range["A1:F1"];
            title.Merge();
            title.RowHeight = 30;
            title.Font.Size = 20;
            title.Font.Bold = true;
            title.Font.Color = Teal;
            sheet.Range["A1"].Value2 = "Reference Audit";
            sheet.Range["A2:F2"].Merge();
            sheet.Range["A2"].Value2 = "Decisions are listed for every reference in the exported months.";
            var headings = sheet.Range["A4:F4"];
            headings.Value2 = new object[,] { { "Month", "E-Banking Reference", "Decision", "Records", "Deposit (INR)", "Reason" } };
            headings.Interior.Color = Teal;
            headings.Font.Bold = true;
            headings.Font.Color = 0xFFFFFF;

            var values = new object[references.Count, 6];
            for (int index = 0; index < references.Count; index++)
            {
                var group = references[index];
                bool omitted = excluded.Contains(group.Key);
                values[index, 0] = group.Key.Month.ToString("yyyy-MM", CultureInfo.InvariantCulture);
                values[index, 1] = group.Key.Reference;
                values[index, 2] = omitted ? "Excluded" : "Included";
                values[index, 3] = group.Count();
                values[index, 4] = (double)group.Sum(row => row.Deposit);
                values[index, 5] = omitted ? "Left unchecked in exact-match review." :
                    exactKeys.Contains(group.Key) ? "Selected in exact-match review." :
                    nearKeys.Contains(group.Key) ? "Near match only. Payment details differ." :
                    "No matching reference found.";
                if (omitted) sheet.Range["B" + (firstRow + index)].Font.Strikethrough = true;
            }
            sheet.Range[$"A{firstRow}:B{lastRow}"].NumberFormat = "@";
            sheet.Range[$"A{firstRow}:F{lastRow}"].Value2 = values;
            sheet.Range[$"E{firstRow}:E{lastRow}"].NumberFormat = "#,##0.00";
            var reasons = sheet.Range[$"F{firstRow}:F{lastRow}"];
            reasons.WrapText = true;
            reasons.EntireRow.AutoFit();
            if (filterable) AddFilterTable(sheet, sheet.Range[$"A4:F{lastRow}"]);
            ConfigurePage(sheet, area, fitOnePage: false);
            sheet.PageSetup.PrintTitleRows = "$1:$4";
        }

        private static void AddFilterTable(Excel.Worksheet sheet, Excel.Range range)
        {
            var table = sheet.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, range,
                Type.Missing, Excel.XlYesNoGuess.xlYes);
            table.TableStyle = "TableStyleLight1";
            table.ShowAutoFilter = true;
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
                    bool included = entry.Selected.Contains(reference.Number, StringComparer.Ordinal);
                    values[index, 5] = included ? "Included" : "Excluded";
                    if (!included)
                        sheet.Range["B" + (firstRow + index)].Font.Strikethrough = true;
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
