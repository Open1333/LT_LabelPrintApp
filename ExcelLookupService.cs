using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using ClosedXML.Excel;

namespace RickyLabelPrintApp
{
    public class ExcelLookupService
    {
        public DataTable DfMonthFd { get; private set; } = new DataTable();
        public DataTable DfCompany { get; private set; } = new DataTable();
        public Dictionary<string, string> SapOrderReleaseDates { get; private set; } = new(StringComparer.OrdinalIgnoreCase);

        public bool IsUsingCustomMonthFd { get; private set; } = false;
        public bool IsUsingCustomCompany { get; private set; } = false;

        public ExcelLookupService()
        {
            LoadEmbeddedDefaults();
        }

        /// <summary>
        /// Loads the embedded Excel files compiled inside the .exe (with in-memory table fallback).
        /// </summary>
        public void LoadEmbeddedDefaults()
        {
            LoadEmbeddedMonthFd();
            LoadEmbeddedCompany();
        }

        public void LoadEmbeddedMonthFd()
        {
            IsUsingCustomMonthFd = false;
            using var stream = GetEmbeddedResourceStream("Month FD.xlsx");
            if (stream != null)
            {
                var dt = ParseMonthFdStream(stream);
                if (dt != null)
                {
                    DfMonthFd = dt;
                    return;
                }
            }
            // Fallback in case the file wasn't marked as Embedded Resource yet
            DfMonthFd = CreateFallbackMonthFdTable();
        }

        public void LoadEmbeddedCompany()
        {
            IsUsingCustomCompany = false;
            using var stream = GetEmbeddedResourceStream("Company_Name_Short_Format.xlsx");
            if (stream != null)
            {
                var dt = ParseCompanyStream(stream);
                if (dt != null)
                {
                    DfCompany = dt;
                    return;
                }
            }
            // Fallback in case the file wasn't marked as Embedded Resource yet
            DfCompany = CreateFallbackCompanyTable();
        }

        private Stream? GetEmbeddedResourceStream(string fileNameSuffix)
        {
            var asm = Assembly.GetExecutingAssembly();
            string? resName = asm.GetManifestResourceNames()
                .FirstOrDefault(n => n.EndsWith(fileNameSuffix, StringComparison.OrdinalIgnoreCase) ||
                                     n.EndsWith(fileNameSuffix.Replace(" ", "_"), StringComparison.OrdinalIgnoreCase));

            return resName != null ? asm.GetManifestResourceStream(resName) : null;
        }

        private DataTable? ParseMonthFdStream(Stream stream)
        {
            try
            {
                using var wb = new XLWorkbook(stream);
                var ws = wb.Worksheet(1);
                var dt = new DataTable();

                int headerRowIdx = 1;
                foreach (var row in ws.RowsUsed())
                {
                    if (row.Cells().Any(c => c.GetValue<string>().Trim().Equals("Jan", StringComparison.OrdinalIgnoreCase)))
                    {
                        headerRowIdx = row.RowNumber();
                        break;
                    }
                }

                var headerRow = ws.Row(headerRowIdx);
                var colIndices = headerRow.CellsUsed().Select(c => c.Address.ColumnNumber).ToList();
                foreach (int colIdx in colIndices)
                {
                    string colName = headerRow.Cell(colIdx).GetValue<string>().Trim();
                    if (!dt.Columns.Contains(colName))
                        dt.Columns.Add(colName);
                }

                foreach (var row in ws.RowsUsed().Where(r => r.RowNumber() > headerRowIdx))
                {
                    var dr = dt.NewRow();
                    for (int i = 0; i < colIndices.Count; i++)
                    {
                        dr[i] = row.Cell(colIndices[i]).Value.ToString().Trim();
                    }
                    dt.Rows.Add(dr);
                }
                return dt;
            }
            catch
            {
                return null;
            }
        }

        private DataTable? ParseCompanyStream(Stream stream)
        {
            try
            {
                using var wb = new XLWorkbook(stream);
                var ws = wb.Worksheet(1);
                var dt = new DataTable();
                bool first = true;
                foreach (var row in ws.RowsUsed())
                {
                    if (first)
                    {
                        foreach (var cell in row.CellsUsed())
                            dt.Columns.Add(cell.GetValue<string>().Trim());
                        first = false;
                    }
                    else
                    {
                        var dr = dt.NewRow();
                        for (int i = 0; i < dt.Columns.Count; i++)
                            dr[i] = row.Cell(i + 1).Value.ToString().Trim();
                        dt.Rows.Add(dr);
                    }
                }
                return dt;
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// Loads a user-selected external Month FD.xlsx to override the embedded default.
        /// </summary>
        public bool LoadMonthFd(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath)) return false;
            try
            {
                using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                var dt = ParseMonthFdStream(fs);
                if (dt != null)
                {
                    DfMonthFd = dt;
                    IsUsingCustomMonthFd = true;
                    return true;
                }
            }
            catch { }
            return false;
        }

        /// <summary>
        /// Loads a user-selected external Company_Name_Short_Format.xlsx to override the embedded default.
        /// </summary>
        public bool LoadCompanyShort(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath)) return false;
            try
            {
                using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                var dt = ParseCompanyStream(fs);
                if (dt != null)
                {
                    DfCompany = dt;
                    IsUsingCustomCompany = true;
                    return true;
                }
            }
            catch { }
            return false;
        }

        /// <summary>
        /// Loads the SAP Export Orders Excel sheet and maps Prod Order (Col B / "Order") -> Release Date (Col K / "Release").
        /// </summary>
        /// <summary>
        /// Loads the SAP Export Orders Excel sheet and maps Prod Order (Col B / "Order") -> Release Date (Col K / "Release").
        /// </summary>
        public bool LoadSapExportReleaseDates(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                return false;

            try
            {
                var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                using var wb = new XLWorkbook(fs);
                var ws = wb.Worksheet(1);

                var headerRow = ws.FirstRowUsed();
                if (headerRow == null) return false;

                // Default to Column B (2) for Order and Column K (11) for Release, or match by header name
                int orderCol = 2;
                int releaseCol = 11;

                foreach (var cell in headerRow.CellsUsed())
                {
                    string header = cell.GetValue<string>().Trim();
                    if (header.Equals("Order", StringComparison.OrdinalIgnoreCase) ||
                        header.Equals("Prod Order", StringComparison.OrdinalIgnoreCase))
                    {
                        orderCol = cell.Address.ColumnNumber;
                    }
                    else if (header.Equals("Release", StringComparison.OrdinalIgnoreCase))
                    {
                        releaseCol = cell.Address.ColumnNumber;
                    }
                }

                foreach (var row in ws.RowsUsed().Where(r => r.RowNumber() > headerRow.RowNumber()))
                {
                    string prodOrder = row.Cell(orderCol).GetValue<string>().Trim();
                    if (string.IsNullOrEmpty(prodOrder)) continue;

                    var relCell = row.Cell(releaseCol);
                    string releaseDate;
                    if (relCell.DataType == XLDataType.DateTime)
                    {
                        releaseDate = relCell.GetDateTime().ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture);
                    }
                    else
                    {
                        string raw = relCell.GetValue<string>().Trim();
                        releaseDate = DateTime.TryParse(raw, out DateTime parsedDt)
                            ? parsedDt.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture)
                            : raw;
                    }

                    map[prodOrder] = releaseDate;
                }

                SapOrderReleaseDates = map;
                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// Looks up the Release Date for a given Production Order from the loaded SAP export.
        /// </summary>
        public string LookupReleaseDate(string prodOrder)
        {
            if (string.IsNullOrWhiteSpace(prodOrder)) return "";
            string key = prodOrder.Trim();
            if (SapOrderReleaseDates.TryGetValue(key, out string? date))
                return date;

            string trimmedKey = key.TrimStart('0');
            return !string.IsNullOrEmpty(trimmedKey) && SapOrderReleaseDates.TryGetValue(trimmedKey, out date)
                ? date
                : "";
        }

        public string LookupCompanyShort(string customerNameOrNo)
        {
            if (string.IsNullOrWhiteSpace(customerNameOrNo)) return "";
            string custUpper = customerNameOrNo.ToUpperInvariant().Trim();

            if (DfCompany != null && DfCompany.Columns.Count >= 2)
            {
                // 1. Exact match first
                foreach (DataRow row in DfCompany.Rows)
                {
                    string fullPattern = (row[0]?.ToString() ?? "").ToUpperInvariant().Trim();
                    string shortCode = (row[1]?.ToString() ?? "").Trim();
                    if (!string.IsNullOrEmpty(fullPattern) && custUpper == fullPattern)
                        return shortCode;
                }

                // 2. Pattern contained in customer name (avoiding tiny accidental matches)
                foreach (DataRow row in DfCompany.Rows)
                {
                    string fullPattern = (row[0]?.ToString() ?? "").ToUpperInvariant().Trim();
                    string shortCode = (row[1]?.ToString() ?? "").Trim();
                    if (fullPattern.Length >= 3 && custUpper.Contains(fullPattern))
                        return shortCode;
                }

                // 3. Fallback: customer name contained in pattern
                foreach (DataRow row in DfCompany.Rows)
                {
                    string fullPattern = (row[0]?.ToString() ?? "").ToUpperInvariant().Trim();
                    string shortCode = (row[1]?.ToString() ?? "").Trim();
                    if (!string.IsNullOrEmpty(fullPattern) && fullPattern.Contains(custUpper))
                        return shortCode;
                }
            }

            if (custUpper.Contains("NUTEK")) return "MIT";
            if (custUpper.Contains("SEMICONDUCTOR") || custUpper.Contains("SMT")) return "STI";

            return custUpper.Length >= 4 ? custUpper.Substring(0, 4) : custUpper;
        }

        /// <summary>
        /// Exports the embedded Month FD.xlsx (or fallback table) to disk when the user clicks Download.
        /// </summary>
        public void GenerateDefaultMonthFd(string savePath)
        {
            using var stream = GetEmbeddedResourceStream("Month FD.xlsx");
            if (stream != null)
            {
                using var fs = File.Create(savePath);
                stream.CopyTo(fs);
                return;
            }
            using var wb = new XLWorkbook();
            wb.Worksheets.Add(CreateFallbackMonthFdTable(), "Sheet1");
            wb.SaveAs(savePath);
        }

        /// <summary>
        /// Exports the embedded Company_Name_Short_Format.xlsx (or fallback table) to disk when the user clicks Download.
        /// </summary>
        public void GenerateDefaultCompany(string savePath)
        {
            using var stream = GetEmbeddedResourceStream("Company_Name_Short_Format.xlsx");
            if (stream != null)
            {
                using var fs = File.Create(savePath);
                stream.CopyTo(fs);
                return;
            }
            using var wb = new XLWorkbook();
            wb.Worksheets.Add(CreateFallbackCompanyTable(), "Sheet1");
            wb.SaveAs(savePath);
        }

        private DataTable CreateFallbackMonthFdTable()
        {
            var dt = new DataTable();
            string[] cols = { "Year", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec" };
            foreach (var c in cols) dt.Columns.Add(c, typeof(int));

            int[][] rows = new int[][]
            {
                new[] { 2024, 437, 438, 439, 440, 473, 474, 475, 476, 477, 478, 479, 480 },
                new[] { 2025, 537, 538, 539, 540, 573, 574, 575, 576, 577, 578, 579, 580 },
                new[] { 2026, 637, 638, 639, 640, 673, 674, 675, 676, 677, 678, 679, 680 },
                new[] { 2027, 737, 738, 739, 740, 773, 774, 775, 776, 777, 778, 779, 780 },
                new[] { 2028, 837, 838, 839, 840, 873, 874, 875, 876, 877, 878, 879, 880 },
                new[] { 2029, 937, 938, 939, 940, 973, 974, 975, 976, 977, 978, 979, 980 }
            };

            foreach (var r in rows)
                dt.Rows.Add(r.Cast<object>().ToArray());
            return dt;
        }

        private DataTable CreateFallbackCompanyTable()
        {
            var dt = new DataTable();
            dt.Columns.Add("Customer Name / Number", typeof(string));
            dt.Columns.Add("Short Code", typeof(string));

            dt.Rows.Add("NUTEK PTE LTD", "MIT");
            dt.Rows.Add("SEMICONDUCTOR TECHNOLOGIES &", "STI");
            dt.Rows.Add("SMT", "STI");
            return dt;
        }

        public string GetCurrentFdMonth(DateTime? refDate = null)
        {
            DateTime dt = refDate ?? DateTime.Now;
            string yearStr = dt.Year.ToString();
            string monthAbbr = dt.ToString("MMM", CultureInfo.InvariantCulture);

            if (DfMonthFd != null && DfMonthFd.Columns.Contains(monthAbbr))
            {
                try
                {
                    foreach (DataRow row in DfMonthFd.Rows)
                    {
                        if (row[0]?.ToString()?.Contains(yearStr) == true)
                        {
                            if (double.TryParse(row[monthAbbr]?.ToString(), out double val))
                                return ((int)val).ToString("D3");
                        }
                    }
                }
                catch { }
            }

            int month = dt.Month;
            int monthOffset = month <= 4 ? (36 + month) : (72 + (month - 4));
            int yearDigit = dt.Year % 10;
            int fdCalc = yearDigit * 100 + monthOffset;
            return fdCalc.ToString("D3");
        }
    }
}
