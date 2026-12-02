using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;

namespace RickyLabelPrintApp
{
    public record PrintLogEntry(
        DateTime Timestamp,
        string ProdOrder,
        string Template,
        int Copies,
        string Machine);

    public record AnalyticsSummary(
        int UniqueOrdersAllTime,
        int UniqueOrdersThisMonth,
        int TotalPrintEvents,
        double HoursSavedAllTime,
        double HoursSavedThisMonth,
        List<(DateTime Date, int UniqueCount)> DailyCounts);

    public static class PrintAnalyticsService
    {
        public const string DefaultAnalyticsDir =
            @"\\bosch.com\Dfsrb\DfsSG\DIV\DC\DCSG\SHARED_FA\Workshop\DCL-LT\label-LT\LabelApp\Analytics";

        public const double SecondsSavedPerOrder = 71.0; // 81s manual -> 10s automated

        public static void LogPrint(string prodOrder, string template, int copies, string? analyticsDir = null)
        {
            if (string.IsNullOrWhiteSpace(prodOrder)) return;
            try
            {
                string dir = string.IsNullOrWhiteSpace(analyticsDir) ? DefaultAnalyticsDir : analyticsDir;
                Directory.CreateDirectory(dir);

                string safeMachine = string.Concat(Environment.MachineName.Where(c => !Path.GetInvalidFileNameChars().Contains(c)));
                string filePath = Path.Combine(dir, $"prints_{safeMachine}.jsonl");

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

        public static AnalyticsSummary ComputeSummary(List<PrintLogEntry> entries)
        {
            var firstPrintPerOrder = entries
                .GroupBy(e => e.ProdOrder.Trim(), StringComparer.OrdinalIgnoreCase)
                .Select(g => g.OrderBy(x => x.Timestamp).First())
                .ToList();

            var now = DateTime.Now;
            int uniqueAll = firstPrintPerOrder.Count;
            int uniqueMonth = firstPrintPerOrder.Count(x => x.Timestamp.Year == now.Year && x.Timestamp.Month == now.Month);

            var daily = firstPrintPerOrder
                .GroupBy(x => x.Timestamp.Date)
                .OrderByDescending(g => g.Key)
                .Take(14)
                .OrderBy(g => g.Key)
                .Select(g => (g.Key, g.Count()))
                .ToList();

            return new AnalyticsSummary(
                UniqueOrdersAllTime: uniqueAll,
                UniqueOrdersThisMonth: uniqueMonth,
                TotalPrintEvents: entries.Count,
                HoursSavedAllTime: (uniqueAll * SecondsSavedPerOrder) / 3600.0,
                HoursSavedThisMonth: (uniqueMonth * SecondsSavedPerOrder) / 3600.0,
                DailyCounts: daily);
        }
    }
}
