using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;

namespace RickyLabelPrintApp
{
    public record PrintLogEntry(
        DateTime Timestamp,
        string ProdOrder,
        string Template,
        int Copies,
        string Machine);

    public record AnalyticsChartBucket(
        string Label,
        DateTime PeriodStart,
        DateTime PeriodEnd,
        int UniqueCount,
        double HoursSaved);

    public record AnalyticsHistoryRow(
        PrintLogEntry Entry,
        bool IsUniqueFirstPrint);

    public record AnalyticsSlice(
        string Label,
        int Count,
        double Percentage);

    public record AnalyticsDashboardData(
        int UniqueOrders,
        int TotalPrintEvents,
        int ReprintCount,
        double HoursSaved,
        List<AnalyticsChartBucket> Buckets,
        List<AnalyticsHistoryRow> HistoryRows,
        List<AnalyticsSlice> TemplateBreakdown,
        List<AnalyticsSlice> PrintTypeBreakdown,
        List<AnalyticsSlice> MachineBreakdown);

    public static class PrintAnalyticsService
    {
        public const string DefaultAnalyticsDir =
            @"\\bosch.com\Dfsrb\DfsSG\DIV\DC\DCSG\SHARED_FA\Workshop\DCL-LT\label-LT\LabelApp\Analytics";

        public const double SecondsSavedPerOrder = 70.0; // 80s manual -> 10s automated

        public static void LogPrint(string prodOrder, string template, int copies, string? analyticsDir = null)
        {
            if (string.IsNullOrWhiteSpace(prodOrder)) return;
            try
            {
                string dir = string.IsNullOrWhiteSpace(analyticsDir) ? DefaultAnalyticsDir : analyticsDir;
                Directory.CreateDirectory(dir);

                string safeMachine = string.Concat(Environment.MachineName.Where(c => !Path.GetInvalidFileNameChars().Contains(c)));
                string monthTag = DateTime.Now.ToString("MMM-yyyy", CultureInfo.InvariantCulture);
                string filePath = Path.Combine(dir, $"prints_{safeMachine}_{monthTag}.jsonl");

                var entry = new PrintLogEntry(
                    DateTime.Now,
                    prodOrder.Trim(),
                    string.IsNullOrWhiteSpace(template) ? "UNKNOWN" : template.Trim(),
                    Math.Max(copies, 1),
                    Environment.MachineName);

                File.AppendAllText(filePath, JsonSerializer.Serialize(entry) + Environment.NewLine);
            }
            catch
            {
                // Never block label printing if network share is temporarily offline
            }
        }

        public static List<PrintLogEntry> LoadAll(string? analyticsDir = null)
        {
            var results = new List<PrintLogEntry>();
            string dir = string.IsNullOrWhiteSpace(analyticsDir) ? DefaultAnalyticsDir : analyticsDir;
            if (!Directory.Exists(dir)) return results;

            foreach (string file in Directory.GetFiles(dir, "prints_*.jsonl"))
            {
                try
                {
                    foreach (string line in File.ReadLines(file))
                    {
                        if (string.IsNullOrWhiteSpace(line)) continue;
                        try
                        {
                            var item = JsonSerializer.Deserialize<PrintLogEntry>(line);
                            if (item != null && !string.IsNullOrWhiteSpace(item.ProdOrder))
                                results.Add(item);
                        }
                        catch { }
                    }
                }
                catch { }
            }
            return results;
        }

        public static AnalyticsDashboardData BuildDashboard(
    List<PrintLogEntry> allEntries,
    DateTime? fromDate,
    DateTime? toDate,
    string? templateFilter,
    bool groupByMonth,
    DateTime? bucketStart = null,
    DateTime? bucketEnd = null,
    string? printTypeFilter = null,
    string? searchFilter = null)
        {
            // Determine the all-time first print for each ProdOrder so reprints never double-count
            var firstPrintPerOrder = allEntries
                .GroupBy(e => e.ProdOrder.Trim(), StringComparer.OrdinalIgnoreCase)
                .ToDictionary(
                    g => g.Key,
                    g => g.OrderBy(x => x.Timestamp).First(),
                    StringComparer.OrdinalIgnoreCase);

            var filtered = allEntries.Where(e =>
            {
                if (fromDate.HasValue && e.Timestamp.Date < fromDate.Value.Date) return false;
                if (toDate.HasValue && e.Timestamp.Date > toDate.Value.Date) return false;
                if (bucketStart.HasValue && e.Timestamp.Date < bucketStart.Value.Date) return false;
                if (bucketEnd.HasValue && e.Timestamp.Date > bucketEnd.Value.Date) return false;
                if (!string.IsNullOrWhiteSpace(templateFilter) &&
                    !templateFilter.Equals("All Templates", StringComparison.OrdinalIgnoreCase) &&
                    !e.Template.Equals(templateFilter, StringComparison.OrdinalIgnoreCase))
                    return false;
                if (!string.IsNullOrWhiteSpace(searchFilter) &&
                    !e.ProdOrder.Contains(searchFilter, StringComparison.OrdinalIgnoreCase) &&
                    !e.Machine.Contains(searchFilter, StringComparison.OrdinalIgnoreCase) &&
                    !e.Template.Contains(searchFilter, StringComparison.OrdinalIgnoreCase))
                    return false;
                return true;
            }).ToList();

            var historyRows = filtered
                .OrderByDescending(e => e.Timestamp)
                .Select(e =>
                {
                    bool isFirst = firstPrintPerOrder.TryGetValue(e.ProdOrder.Trim(), out var first) &&
                                   ReferenceEquals(e, first);
                    return new AnalyticsHistoryRow(e, isFirst);
                })
                .ToList();

            if (!string.IsNullOrWhiteSpace(printTypeFilter))
            {
                bool wantUnique = printTypeFilter.Equals("Unique", StringComparison.OrdinalIgnoreCase);
                historyRows = historyRows.Where(r => r.IsUniqueFirstPrint == wantUnique).ToList();
            }

            var uniqueInRange = historyRows.Where(r => r.IsUniqueFirstPrint).ToList();
            int uniqueCount = uniqueInRange.Count;
            int totalEvents = historyRows.Count;
            int reprints = Math.Max(0, totalEvents - uniqueCount);

            // If filtered specifically to "Reprint", show breakdowns for reprints instead of empty
            var chartSource = string.Equals(printTypeFilter, "Reprint", StringComparison.OrdinalIgnoreCase)
                ? historyRows
                : uniqueInRange;

            List<AnalyticsChartBucket> buckets;
            if (groupByMonth)
            {
                buckets = chartSource
                    .GroupBy(r => new DateTime(r.Entry.Timestamp.Year, r.Entry.Timestamp.Month, 1))
                    .OrderBy(g => g.Key)
                    .Select(g =>
                    {
                        int c = g.Count();
                        return new AnalyticsChartBucket(
                            g.Key.ToString("MMM/yy", CultureInfo.InvariantCulture),
                            g.Key,
                            g.Key.AddMonths(1).AddDays(-1),
                            c,
                            (c * SecondsSavedPerOrder) / 3600.0);
                    })
                    .ToList();
            }
            else
            {
                buckets = chartSource
                    .GroupBy(r => r.Entry.Timestamp.Date)
                    .OrderBy(g => g.Key)
                    .Select(g =>
                    {
                        int c = g.Count();
                        return new AnalyticsChartBucket(
                            g.Key.ToString("dd/MMM/yy", CultureInfo.InvariantCulture),
                            g.Key,
                            g.Key,
                            c,
                            (c * SecondsSavedPerOrder) / 3600.0);
                    })
                    .ToList();
            }

            var templateBreakdown = chartSource
                .GroupBy(r => string.IsNullOrWhiteSpace(r.Entry.Template) ? "UNKNOWN" : r.Entry.Template.Trim(),
                         StringComparer.OrdinalIgnoreCase)
                .OrderByDescending(g => g.Count())
                .Select(g => new AnalyticsSlice(
                    g.Key,
                    g.Count(),
                    chartSource.Count > 0 ? (g.Count() * 100.0 / chartSource.Count) : 0))
                .ToList();

            var printTypeBreakdown = new List<AnalyticsSlice>();
            if (totalEvents > 0)
            {
                if (uniqueCount > 0)
                    printTypeBreakdown.Add(new AnalyticsSlice("Unique", uniqueCount, uniqueCount * 100.0 / totalEvents));
                if (reprints > 0)
                    printTypeBreakdown.Add(new AnalyticsSlice("Reprint", reprints, reprints * 100.0 / totalEvents));
            }

            var machineBreakdown = chartSource
                .GroupBy(r => string.IsNullOrWhiteSpace(r.Entry.Machine) ? "UNKNOWN" : r.Entry.Machine.Trim(),
                         StringComparer.OrdinalIgnoreCase)
                .OrderByDescending(g => g.Count())
                .Select(g => new AnalyticsSlice(
                    g.Key,
                    g.Count(),
                    chartSource.Count > 0 ? (g.Count() * 100.0 / chartSource.Count) : 0))
                .ToList();

            return new AnalyticsDashboardData(
                UniqueOrders: uniqueCount,
                TotalPrintEvents: totalEvents,
                ReprintCount: reprints,
                HoursSaved: (uniqueCount * SecondsSavedPerOrder) / 3600.0,
                Buckets: buckets,
                HistoryRows: historyRows,
                TemplateBreakdown: templateBreakdown,
                PrintTypeBreakdown: printTypeBreakdown,
                MachineBreakdown: machineBreakdown);
        }
        public static void ExportCsv(string filePath, IEnumerable<AnalyticsHistoryRow> rows)
        {
            var sb = new StringBuilder();
            sb.AppendLine("Timestamp,ProdOrder,Template,Copies,Machine,PrintType");
            foreach (var r in rows)
            {
                string type = r.IsUniqueFirstPrint ? "Unique" : "Reprint";
                sb.AppendLine(
                    $"\"{r.Entry.Timestamp:yyyy-MM-dd HH:mm:ss}\",\"{r.Entry.ProdOrder}\",\"{r.Entry.Template}\",{r.Entry.Copies},\"{r.Entry.Machine}\",\"{type}\"");
            }
            File.WriteAllText(filePath, sb.ToString(), Encoding.UTF8);
        }
    }
}
