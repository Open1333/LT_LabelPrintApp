using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;

namespace RickyLabelPrintApp
{
    /// <summary>
    /// Saves and loads operator-edited label fields per Production Order on the shared network folder
    /// so all PCs see the updated values immediately.
    /// </summary>
    public static class SharedFieldMemoryService
    {
        public const string DefaultNetworkBaseDir =
            @"\\bosch.com\Dfsrb\DfsSG\DIV\DC\DCSG\SHARED_FA\Workshop\DCL-LT\label-LT\LabelApp\FieldMemory";

        // Persistent keys that should be remembered across all PCs when edited
        private static readonly string[] PersistedKeys =
        {
            "template_type",
            "prod_order",
            "mat_no",
            "order_qty",
            "print_copies",
            "sales_order",
            "item_no",
            "customer_short",
            "customer_no",
            "customer_name",
            "customer_po",
            "cust_mat_no",
            "cust_job_no",
            "bs_size",
            "bs_length",
            "runner_blk_qty",
            "rail_length",
            "t1_length",
            "use_cln",
            "cln_text"
        };

        /// <summary>
        /// Resolves the shared FieldMemory directory next to the Production Order folder on the network share.
        /// Falls back to DefaultNetworkBaseDir or a local FieldMemory folder if offline.
        /// </summary>
        public static string GetMemoryDir(string? pdfOrTargetPath = null)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(pdfOrTargetPath))
                {
                    string full = Path.GetFullPath(pdfOrTargetPath);
                    string? dir = File.Exists(full) || full.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)
                        ? Path.GetDirectoryName(full)
                        : full;

                    if (!string.IsNullOrWhiteSpace(dir))
                    {
                        // Place "FieldMemory" alongside "Production Order" & "Analytics" in ...\LabelApp\FieldMemory
                        DirectoryInfo? parent = Directory.GetParent(dir);
                        string candidate = parent != null
                            ? Path.Combine(parent.FullName, "FieldMemory")
                            : Path.Combine(dir, "FieldMemory");

                        Directory.CreateDirectory(candidate);
                        return candidate;
                    }
                }

                Directory.CreateDirectory(DefaultNetworkBaseDir);
                return DefaultNetworkBaseDir;
            }
            catch
            {
                string fallback = Path.Combine(AppContext.BaseDirectory, "FieldMemory");
                try { Directory.CreateDirectory(fallback); } catch { }
                return fallback;
            }
        }

        private static string GetOrderKey(string? prodOrder, string? pdfPath)
        {
            string key = (prodOrder ?? "").Trim();
            if (string.IsNullOrWhiteSpace(key) && !string.IsNullOrWhiteSpace(pdfPath))
            {
                key = Path.GetFileNameWithoutExtension(pdfPath).Replace("Production_Order_", "").Trim();
            }
            return string.Concat(key.Where(c => !Path.GetInvalidFileNameChars().Contains(c)));
        }

        public static string GetMemoryFilePath(string? prodOrder, string? pdfOrTargetPath = null)
        {
            string key = GetOrderKey(prodOrder, pdfOrTargetPath);
            if (string.IsNullOrWhiteSpace(key)) return "";
            string dir = GetMemoryDir(pdfOrTargetPath);
            return Path.Combine(dir, $"{key}.json");
        }

        /// <summary>
        /// Saves edited fields for a Production Order to the shared network folder.
        /// </summary>
        public static void SaveOrderFields(string? prodOrder, Dictionary<string, string> fields, string? pdfOrTargetPath = null)
        {
            string filePath = GetMemoryFilePath(prodOrder, pdfOrTargetPath);
            if (string.IsNullOrWhiteSpace(filePath)) return;

            try
            {
                var toSave = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (string k in PersistedKeys)
                {
                    if (fields.TryGetValue(k, out string? val) && val != null)
                        toSave[k] = val;
                }

                toSave["updated_by"] = Environment.MachineName;
                toSave["updated_at"] = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);

                var options = new JsonSerializerOptions { WriteIndented = true };
                string json = JsonSerializer.Serialize(toSave, options);

                // Write safely with FileShare.ReadWrite
                using var fs = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.ReadWrite);
                using var sw = new StreamWriter(fs, Encoding.UTF8);
                sw.Write(json);
            }
            catch
            {
                // Never crash UI if network share has a momentary hiccup
            }
        }

        /// <summary>
        /// Loads saved field overrides for a Production Order from the shared network folder and overlays them.
        /// </summary>
        public static bool ApplySavedOverrides(Dictionary<string, string> data, string? pdfOrTargetPath = null)
        {
            string prodOrder = data.GetValueOrDefault("prod_order", "");
            string filePath = GetMemoryFilePath(prodOrder, pdfOrTargetPath);
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                return false;

            try
            {
                using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                using var sr = new StreamReader(fs, Encoding.UTF8);
                string json = sr.ReadToEnd();

                var saved = JsonSerializer.Deserialize<Dictionary<string, string>>(json);
                if (saved == null) return false;

                foreach (var kv in saved)
                {
                    if (kv.Key.Equals("updated_by", StringComparison.OrdinalIgnoreCase) ||
                        kv.Key.Equals("updated_at", StringComparison.OrdinalIgnoreCase))
                        continue;

                    data[kv.Key] = kv.Value ?? "";
                }
                return true;
            }
            catch
            {
                return false;
            }
        }
    }

    public static class PDFOrderExtractor
    {
        public static string ExtractRawText(string pdfPath)
        {
            var sb = new StringBuilder();
            using var doc = PdfDocument.Open(pdfPath);

            foreach (var page in doc.GetPages())
            {
                var words = page.GetWords().ToList();
                if (!words.Any())
                {
                    sb.AppendLine(page.Text);
                    continue;
                }

                double tableTopY = 210.0;
                foreach (var w in words)
                {
                    if (w.Text.StartsWith("____") || w.Text == "Component" || w.Text == "Operation")
                    {
                        if (w.BoundingBox.Bottom < 260.0 && w.BoundingBox.Bottom > tableTopY)
                            tableTopY = w.BoundingBox.Bottom + 5.0;
                    }
                }

                if (page.Number == 1)
                {
                    var leftWords = words.Where(w => w.BoundingBox.Bottom > tableTopY && w.BoundingBox.Left < 368.0).ToList();
                    var rightWords = words.Where(w => w.BoundingBox.Bottom > tableTopY && w.BoundingBox.Left >= 368.0).ToList();
                    var bodyWords = words.Where(w => w.BoundingBox.Bottom <= tableTopY).ToList();

                    AppendWordsAsLines(sb, leftWords);
                    sb.AppendLine("===END_LEFT_HEADER===");
                    AppendWordsAsLines(sb, rightWords);
                    AppendWordsAsLines(sb, bodyWords);
                }
                else
                {
                    AppendWordsAsLines(sb, words);
                }
            }

            return sb.ToString();
        }

        private static void AppendWordsAsLines(StringBuilder sb, List<Word> words)
        {
            var lines = new List<List<Word>>();
            foreach (var w in words.OrderByDescending(w => w.BoundingBox.Bottom).ThenBy(w => w.BoundingBox.Left))
            {
                var existingLine = lines.FirstOrDefault(line =>
                    Math.Abs(line[0].BoundingBox.Bottom - w.BoundingBox.Bottom) <= 3.5);

                if (existingLine != null)
                    existingLine.Add(w);
                else
                    lines.Add(new List<Word> { w });
            }

            foreach (var line in lines)
            {
                var sorted = line.OrderBy(w => w.BoundingBox.Left);
                sb.AppendLine(string.Join(" ", sorted.Select(w => w.Text)));
            }
        }

        private static string FormatLen(string valStr)
        {
            if (double.TryParse(valStr.Replace(",", ""), NumberStyles.Any, CultureInfo.InvariantCulture, out double val))
            {
                return (val % 1 == 0) ? ((int)val).ToString() : val.ToString(CultureInfo.InvariantCulture);
            }
            return valStr;
        }

        public static Dictionary<string, string> ExtractOrderData(string pdfPath)
        {
            var data = new Dictionary<string, string>
            {
                ["template_type"] = "UNKNOWN",
                ["prod_order"] = "",
                ["mat_no"] = "",
                ["order_qty"] = "0001",
                ["print_copies"] = "1",
                ["sales_order"] = "",
                ["item_no"] = "",
                ["customer_no"] = "",
                ["customer_name"] = "",
                ["customer_po"] = "",
                ["cust_mat_no"] = "",
                ["cust_job_no"] = "",
                ["bs_size"] = "",
                ["bs_length"] = "",
                ["runner_blk_qty"] = "",
                ["rail_length"] = "",
                ["t1_length"] = "",
                ["raw_text"] = ""
            };

            if (!File.Exists(pdfPath))
            {
                data["error"] = "File does not exist";
                return data;
            }

            string text = ExtractRawText(pdfPath);
            data["raw_text"] = text;

            // 1. Production Order Number
            var ordMatch = Regex.Match(text, @"Ord No\.\s*[\r\n]*\s*:\s*(\d{7,10})");
            if (ordMatch.Success) data["prod_order"] = ordMatch.Groups[1].Value.Trim();

            // 2. Sales Order & Item No
            var soMatch = Regex.Match(text, @"Sales Order No\.?/Item\s*:\s*(\d+)\s*/\s*(\d+)");
            if (soMatch.Success)
            {
                data["sales_order"] = soMatch.Groups[1].Value.Trim();
                data["item_no"] = soMatch.Groups[2].Value.Trim();
            }

            // 3. Customer Info
            var custMatch = Regex.Match(text, @"Customer No\.\s*:\s*(\d+)?\s*([^\r\n]*?)(?=\r|\n|Customer Purchase|$)");
            if (custMatch.Success)
            {
                data["customer_no"] = custMatch.Groups[1].Value.Trim();
                data["customer_name"] = custMatch.Groups[2].Value.Trim();
            }

            // 4. Customer Purchase Order
            var poMatch = Regex.Match(text, @"Customer Purchase Order\s*:\s*([^\r\n]+)", RegexOptions.IgnoreCase);
            if (poMatch.Success) data["customer_po"] = poMatch.Groups[1].Value.Trim();

            // 5. SO Text & Prod Order Text Parsing
            void ParseCustomerTextLine(string lineText)
            {
                var partNoMatch = Regex.Match(lineText, @"Part\s*No\.?\s*:\s*([A-Z0-9\-_]+)", RegexOptions.IgnoreCase);
                if (partNoMatch.Success)
                {
                    data["cust_mat_no"] = partNoMatch.Groups[1].Value.Trim();
                    return;
                }

                var jobDelimMatch = Regex.Match(lineText, @"^(.*?)(?:\s*;\s*|\s+)JOB\s*:\s*(.+)$", RegexOptions.IgnoreCase);
                if (jobDelimMatch.Success)
                {
                    data["cust_mat_no"] = jobDelimMatch.Groups[1].Value.Trim(' ', ';', ':');
                    string rawJob = jobDelimMatch.Groups[2].Value.Trim(' ', ';', ':');
                    data["cust_job_no"] = Regex.Replace(rawJob.Replace(";", " "), @"\s{2,}", " ").Trim();
                }
                else if (lineText.Contains(';'))
                {
                    var semiTokens = lineText.Split(new[] { ';' }, 2, StringSplitOptions.RemoveEmptyEntries);
                    if (semiTokens.Length >= 1) data["cust_mat_no"] = semiTokens[0].Trim(' ', ';', ':');
                    if (semiTokens.Length >= 2)
                    {
                        string rawJob = Regex.Replace(semiTokens[1].Trim(' ', ';', ':'), @"^JOB\s*:\s*", "", RegexOptions.IgnoreCase);
                        data["cust_job_no"] = Regex.Replace(rawJob.Replace(";", " "), @"\s{2,}", " ").Trim();
                    }
                }
                else
                {
                    var tokens = lineText.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                    if (tokens.Length == 1)
                    {
                        data["cust_mat_no"] = tokens[0].Trim(' ', ';', ':');
                    }
                    else if (tokens.Length == 2)
                    {
                        data["cust_mat_no"] = tokens.First().Trim(' ', ';', ':');
                        data["cust_job_no"] = tokens.Last().Trim(' ', ';', ':');
                    }
                }
            }

            var soBlockMatch = Regex.Match(text, @"SO Text\s*:\s*([\s\S]*?)Prod\. Order Text");
            if (soBlockMatch.Success)
            {
                string rawSo = soBlockMatch.Groups[1].Value.Trim();
                if (!string.IsNullOrEmpty(rawSo))
                {
                    var lines = rawSo.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                        .Select(l => l.Trim())
                        .Where(l => !string.IsNullOrEmpty(l) && l != ":")
                        .ToList();
                    if (lines.Any())
                        ParseCustomerTextLine(Regex.Replace(string.Join(" ", lines), @"\s{2,}", " ").Trim());
                }
            }

            if (string.IsNullOrEmpty(data["cust_mat_no"]) && string.IsNullOrEmpty(data["cust_job_no"]))
            {
                var prodBlockMatch = Regex.Match(text, @"Prod\. Order Text\s*:\s*([\s\S]*?)(?:===END_LEFT_HEADER===|Ord No\.|Mat No\.)");
                if (prodBlockMatch.Success)
                {
                    string rawProd = prodBlockMatch.Groups[1].Value.Trim();
                    if (!string.IsNullOrEmpty(rawProd))
                    {
                        var lines = rawProd.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                            .Select(l => l.Trim())
                            .Where(l => !string.IsNullOrEmpty(l) && l != ":")
                            .ToList();
                        if (lines.Any())
                            ParseCustomerTextLine(Regex.Replace(string.Join(" ", lines), @"\s{2,}", " ").Trim());
                    }
                }
            }

            // 6. Order Quantity
            var qtyMatch = Regex.Match(text, @"Order Quantity\s*:\s*(\d+)\s*PC");
            if (qtyMatch.Success && int.TryParse(qtyMatch.Groups[1].Value, out int rawQty))
            {
                data["order_qty"] = rawQty.ToString("D4");
                data["print_copies"] = rawQty.ToString();
            }

            // 7. Material Number & Template Detection
            var matMatches = Regex.Matches(text, @"Mat No\.\s*[\r\n]*\s*:\s*([A-Z0-9\-\.]+)\s+([^\r\n]+)");
            string matDescCorpus = "";
            if (matMatches.Count > 0)
            {
                data["mat_no"] = matMatches[0].Groups[1].Value.Trim();
                matDescCorpus = string.Join(" ", matMatches.Cast<Match>().Select(m => m.Groups[2].Value)).ToUpperInvariant();

                if (matDescCorpus.Contains("B.GUIDE RAIL CS")) data["template_type"] = "B.GUIDE RAIL CS";
                else if (matDescCorpus.Contains("B.GUIDE RAIL NRII")) data["template_type"] = "B.GUIDE RAIL NRII";
                else if (matDescCorpus.Contains("BALL GUIDE")) data["template_type"] = "BALL GUIDE";
                else if (matDescCorpus.Contains("MINI GUI.RAIL NRII")) data["template_type"] = "MINI GUI.RAIL NRII";
                else if (matDescCorpus.Contains("BALL SCREW")) data["template_type"] = "BALL SCREW ASSEMB.";
                else if (matDescCorpus.Contains("MINIATURE RAIL SET")) data["template_type"] = "MINIATURE RAIL SET";
            }

            string searchCorpus = matDescCorpus + " " + text;
            string tmpl = data["template_type"];

            // --- SPECIFIC FIELD EXTRACTION ---
            if (tmpl == "B.GUIDE RAIL CS" || tmpl == "B.GUIDE RAIL NRII")
            {
                var runnerMatch = Regex.Match(matDescCorpus, @"(KS[A-Z]-[A-Z0-9\-]+)");
                if (!runnerMatch.Success) runnerMatch = Regex.Match(text, @"(KS[A-Z]-[A-Z0-9\-]+)");
                if (runnerMatch.Success) data["runner_blk_qty"] = runnerMatch.Groups[1].Value;

                var explicitLen = Regex.Match(text, @"Length\s*:\s*([\d\,\.]+)\s*mm", RegexOptions.IgnoreCase);
                if (explicitLen.Success) data["rail_length"] = FormatLen(explicitLen.Groups[1].Value);

                var t1Pattern = Regex.Match(text, @"Hole pattern - rail\s*:\s*([\d\.]+)/", RegexOptions.IgnoreCase);
                if (t1Pattern.Success && double.TryParse(t1Pattern.Groups[1].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double val))
                    data["t1_length"] = (val % 1 == 0) ? ((int)val).ToString() : val.ToString("F2", CultureInfo.InvariantCulture);
            }
            else if (tmpl == "BALL GUIDE")
            {
                var blkMatch = Regex.Match(text, @"(\d+B)\s*R?\s*(\d{8,10})");
                if (blkMatch.Success)
                {
                    string prefix = blkMatch.Groups[1].Value;
                    string d = blkMatch.Groups[2].Value;
                    data["runner_blk_qty"] = $"{prefix} R{d.Substring(0, 4)} {d.Substring(4, 3)} {d.Substring(7)}";
                }

                var lenMatch = Regex.Match(searchCorpus, @"[RL]\s*([\d\.]+)\s*MM", RegexOptions.IgnoreCase);
                var commaMm = Regex.Match(searchCorpus, @",\s*([\d\.]+)\s*MM", RegexOptions.IgnoreCase);
                var spaceMm = Regex.Match(searchCorpus, @"\s([\d\.]+)\s*MM\b", RegexOptions.IgnoreCase);
                var commaL = Regex.Match(searchCorpus, @",\s*L\s*([\d\.]+)\b", RegexOptions.IgnoreCase);
                var slashT1 = Regex.Match(searchCorpus, @"/([\d\.]+)\s*T1=", RegexOptions.IgnoreCase);
                var explicitLen = Regex.Match(text, @"Length\s*:\s*([\d\,\.]+)\s*mm", RegexOptions.IgnoreCase);

                if (lenMatch.Success) data["rail_length"] = FormatLen(lenMatch.Groups[1].Value);
                else if (commaMm.Success) data["rail_length"] = FormatLen(commaMm.Groups[1].Value);
                else if (spaceMm.Success) data["rail_length"] = FormatLen(spaceMm.Groups[1].Value);
                else if (commaL.Success) data["rail_length"] = FormatLen(commaL.Groups[1].Value);
                else if (slashT1.Success) data["rail_length"] = FormatLen(slashT1.Groups[1].Value);
                else if (explicitLen.Success) data["rail_length"] = FormatLen(explicitLen.Groups[1].Value);

                var t1Match = Regex.Match(searchCorpus, @"T1\s*=\s*([\d\.]+)", RegexOptions.IgnoreCase);
                if (t1Match.Success) data["t1_length"] = FormatLen(t1Match.Groups[1].Value);
            }
            else if (tmpl == "MINI GUI.RAIL NRII")
            {
                var runnerMatch = Regex.Match(matDescCorpus, @"(MSA-[A-Z0-9\-]+)");
                if (runnerMatch.Success) data["runner_blk_qty"] = runnerMatch.Groups[1].Value;

                var explicitLen = Regex.Match(text, @"Length\s*:\s*([\d\,\.]+)\s*mm", RegexOptions.IgnoreCase);
                if (explicitLen.Success) data["rail_length"] = FormatLen(explicitLen.Groups[1].Value);

                var t1Pattern = Regex.Match(text, @"Hole pattern - rail\s*:\s*([\d\.]+)/", RegexOptions.IgnoreCase);
                if (t1Pattern.Success && double.TryParse(t1Pattern.Groups[1].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double val))
                    data["t1_length"] = (val % 1 == 0) ? ((int)val).ToString() : val.ToString("F2", CultureInfo.InvariantCulture);
            }
            else if (tmpl == "BALL SCREW ASSEMB.")
            {
                var sizeMatch = Regex.Match(matDescCorpus, @"(\d+X[\d\,\.]+[A-Z]+[\d\,\.]+)");
                if (!sizeMatch.Success)
                    sizeMatch = Regex.Match(text, @"BALL\s+SCREW(?:\s+ASSEMB\.)?\s+(\d+X[\w\,\.]+)", RegexOptions.IgnoreCase);
                if (!sizeMatch.Success)
                    sizeMatch = Regex.Match(text, @"(\d+X[\d\,\.]+[A-Z]+[\d\,\.]+)");
                if (!sizeMatch.Success)
                    sizeMatch = Regex.Match(text, @"(\d+X[\w\,\.]+)");

                if (sizeMatch.Success)
                    data["bs_size"] = sizeMatch.Groups[1].Value.Trim('.', ',');

                var lenMatch = Regex.Match(text, @"Overall length\s*:\s*([\d\,\.]+)\s*mm", RegexOptions.IgnoreCase);
                if (lenMatch.Success) data["bs_length"] = FormatLen(lenMatch.Groups[1].Value);
                else
                {
                    var lMatch = Regex.Match(matDescCorpus, @"L=?([\d\.]+)");
                    if (lMatch.Success) data["bs_length"] = FormatLen(lMatch.Groups[1].Value);
                }

                // MIT CUSTOMER OVERRIDE
                if (data["customer_name"].ToUpperInvariant().Contains("MIT") ||
                    Regex.IsMatch(text, @"Customer No\..*?\bMIT\b", RegexOptions.IgnoreCase))
                {
                    if (soBlockMatch.Success)
                    {
                        var lines = soBlockMatch.Groups[1].Value.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                            .Select(l => l.Trim())
                            .Where(l => !string.IsNullOrEmpty(l) && l != ":")
                            .ToList();
                        if (lines.Any())
                            data["cust_job_no"] = Regex.Replace(string.Join(" ", lines), @"\s{2,}", " ").Trim();
                    }

                    if (matMatches.Count > 0)
                    {
                        string firstWord = matMatches[0].Groups[2].Value.Trim().Split(' ')[0];
                        data["cust_mat_no"] = firstWord.Equals("BALL", StringComparison.OrdinalIgnoreCase) ? "" : firstWord;
                    }
                }
            }
            else if (tmpl == "MINIATURE RAIL SET")
            {
                var blkMatch = Regex.Match(searchCorpus, @"(\d+B)\s*R?\s*(\d{8,10})");
                if (blkMatch.Success)
                {
                    string prefix = blkMatch.Groups[1].Value;
                    string d = blkMatch.Groups[2].Value;
                    data["runner_blk_qty"] = $"{prefix} R{d.Substring(0, 4)} {d.Substring(4, 3)} {d.Substring(7)}";
                }
                else
                {
                    var compBlock = Regex.Match(text, @"0010\s+00\d0\s+R?(\d{8,10})");
                    if (compBlock.Success)
                    {
                        string d = compBlock.Groups[1].Value;
                        data["runner_blk_qty"] = $"1B R{d.Substring(0, 4)} {d.Substring(4, 3)} {d.Substring(7)}";
                    }
                }

                var rlMm = Regex.Match(searchCorpus, @"[RL]\s*([\d\.]+)\s*MM", RegexOptions.IgnoreCase);
                var commaMm = Regex.Match(searchCorpus, @",\s*([\d\.]+)\s*MM", RegexOptions.IgnoreCase);
                var slashT1 = Regex.Match(searchCorpus, @"/([\d\.]+)\s*T1=", RegexOptions.IgnoreCase);
                var lEq = Regex.Match(searchCorpus, @"\bL\s*=\s*([\d\.]+)", RegexOptions.IgnoreCase);
                var explicitLen = Regex.Match(searchCorpus, @"Length\s*:\s*([\d\,\.]+)\s*mm", RegexOptions.IgnoreCase);

                if (rlMm.Success) data["rail_length"] = FormatLen(rlMm.Groups[1].Value);
                else if (commaMm.Success) data["rail_length"] = FormatLen(commaMm.Groups[1].Value);
                else if (slashT1.Success) data["rail_length"] = FormatLen(slashT1.Groups[1].Value);
                else if (lEq.Success) data["rail_length"] = FormatLen(lEq.Groups[1].Value);
                else if (explicitLen.Success) data["rail_length"] = FormatLen(explicitLen.Groups[1].Value);

                var t1Match = Regex.Match(searchCorpus, @"T1\s*=\s*([\d\.]+)", RegexOptions.IgnoreCase);
                var t1Pattern = Regex.Match(searchCorpus, @"Hole pattern - rail\s*:\s*([\d\.]+)/", RegexOptions.IgnoreCase);
                if (t1Match.Success && double.TryParse(t1Match.Groups[1].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double v1))
                    data["t1_length"] = (v1 % 1 == 0) ? ((int)v1).ToString() : v1.ToString("F2", CultureInfo.InvariantCulture);
                else if (t1Pattern.Success && double.TryParse(t1Pattern.Groups[1].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double v2))
                    data["t1_length"] = (v2 % 1 == 0) ? ((int)v2).ToString() : v2.ToString("F2", CultureInfo.InvariantCulture);
            }

            // ---> NEW: Overlay any user-edited persistent fields from the shared network folder <---
            SharedFieldMemoryService.ApplySavedOverrides(data, pdfPath);

            return data;
        }
    }
}
