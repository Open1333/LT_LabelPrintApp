using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;

namespace RickyLabelPrintApp
{
    public static class ZPLGenerator
    {
        public static (string? zpl, string? err) GenerateFromTemplate(
            string category,
            string templateDir,
            Dictionary<string, string> fields,
            int copies,
            bool useCln,
            string clnText)
        {
            if (string.IsNullOrWhiteSpace(category) || category == "UNKNOWN" || category == "Auto-detecting...")
                return (null, "Please select a valid PDF with a mapped template.");

            string basePath = Path.Combine(Path.GetFullPath(templateDir), category);
            string templateFile = File.Exists(basePath + ".prn") ? basePath + ".prn" : basePath + ".txt";
            string? zpl = null;

            if (File.Exists(templateFile))
            {
                zpl = File.ReadAllText(templateFile);
            }
            else
            {
                var asm = Assembly.GetExecutingAssembly();
                string norm = category.Replace(' ', '_');
                string? resName = asm.GetManifestResourceNames().FirstOrDefault(n =>
                    n.EndsWith($".{category}.prn", StringComparison.OrdinalIgnoreCase) ||
                    n.EndsWith($".{norm}.prn", StringComparison.OrdinalIgnoreCase) ||
                    n.EndsWith($".{category}.txt", StringComparison.OrdinalIgnoreCase));

                if (resName != null)
                {
                    using var stream = asm.GetManifestResourceStream(resName);
                    if (stream != null)
                    {
                        using var reader = new StreamReader(stream);
                        zpl = reader.ReadToEnd();
                    }
                }
            }

            if (string.IsNullOrEmpty(zpl))
                return (null, $"Template '{category}' (.prn or .txt) not found in:\n{templateDir}");

            // Darkness = 25, Speed = 6
            zpl = zpl.Contains("~SD") ? Regex.Replace(zpl, @"~SD\d+", "~SD25") : zpl.Replace("^XA", "^XA\n~SD25");
            zpl = zpl.Contains("^PR") ? Regex.Replace(zpl, @"\^PR[0-9\,]+", "^PR6,6,6") : zpl.Replace("^XA", "^XA\n^PR6,6,6");

            // Strip hardcoded CLN
            zpl = Regex.Replace(zpl, @"(?i)(\^FD.*?)\s*CLN\s*(\^FS)", "$1$2");

            string cln = useCln ? $" {clnText.Trim()}" : "";
            string fdNum = fields.GetValueOrDefault("fd_num", "675");
            string colB = fields.GetValueOrDefault("prod_order", "");
            string colC = fields.GetValueOrDefault("sales_order", "");
            string colD = fields.GetValueOrDefault("item_no", "");
            string colE = fields.GetValueOrDefault("customer_short", "");
            string colF = fields.GetValueOrDefault("mat_no", "");
            string cpo = fields.GetValueOrDefault("customer_po", "");
            string cmat = fields.GetValueOrDefault("cust_mat_no", "");
            string cjob = fields.GetValueOrDefault("cust_job_no", "");
            string qtyText = fields.GetValueOrDefault("order_qty", "0001");
            string runnerBlk = fields.GetValueOrDefault("runner_blk_qty", "");
            string railLen = fields.GetValueOrDefault("rail_length", "");
            string t1Len = fields.GetValueOrDefault("t1_length", "");
            string bsSize = fields.GetValueOrDefault("bs_size", "");
            string bsLen = fields.GetValueOrDefault("bs_length", "");

            var replacements = new Dictionary<string, string>();

            if (category == "B.GUIDE RAIL CS" || category == "B.GUIDE RAIL NRII")
            {
                zpl = Regex.Replace(zpl, @"\^FDKS[A-Z]-[A-Z0-9\-]+(?: CLN)?\^FS", $"^FD{runnerBlk}{cln}^FS");
                replacements = new Dictionary<string, string>
                {
                    ["^FD639^FS"] = $"^FD{fdNum}^FS",
                    ["^FD675^FS"] = $"^FD{fdNum}^FS",
                    ["^FDR1605104231^FS"] = $"^FD{colF}^FS",
                    ["^FDR160510331^FS"] = $"^FD{colF}^FS",
                    ["^FD4000^FS"] = $"^FD{railLen}^FS",
                    ["^FD10^FS"] = $"^FD{colD}^FS",
                    ["^FDT1IN^FS"] = $"^FD{t1Len}^FS",
                    ["^FDJCS^FS"] = $"^FD{colE}^FS",
                    ["^FD22551111^FS"] = $"^FD{colB}^FS",
                    ["^FD3278091^FS"] = $"^FD{colC}^FS",
                    ["^FD2026300561 - 0^FS"] = $"^FD{cpo}^FS",
                    ["^FDCust MatIN^FS"] = $"^FD{cmat}^FS",
                    ["^FDJob NoIN^FS"] = $"^FD{cjob}^FS",
                    ["^FD0002^FS"] = $"^FD{qtyText}^FS"
                };
            }
            else if (category == "BALL GUIDE")
            {
                replacements = new Dictionary<string, string>
                {
                    ["^FD675^FS"] = $"^FD{fdNum}^FS",
                    ["^FDR011001679^FS"] = $"^FD{colF}^FS",
                    ["^FD716^FS"] = $"^FD{railLen}^FS",
                    ["^FD28.00^FS"] = $"^FD{t1Len}^FS",
                    ["^FD1BR051703229^FS"] = $"^FD{runnerBlk}{cln}^FS",
                    ["^FDSTI^FS"] = $"^FD{colE}^FS",
                    ["^FD22574423^FS"] = $"^FD{colB}^FS",
                    ["^FD3287266^FS"] = $"^FD{colC}^FS",
                    ["^FD10^FS"] = $"^FD{colD}^FS",
                    ["^FDT08127^FS"] = $"^FD{cpo}^FS",
                    ["^FDMSL0219^FS"] = $"^FD{cmat}^FS",
                    ["^FD21981-L1^FS"] = $"^FD{cjob}^FS",
                    ["^FD0004^FS"] = $"^FD{qtyText}^FS"
                };
            }
            else if (category == "BALL SCREW ASSEMB.")
            {
                replacements = new Dictionary<string, string>
                {
                    ["^FD675^FS"] = $"^FD{fdNum}^FS",
                    ["^FDR151004990^FS"] = $"^FD{colF}^FS",
                    ["^FD16X10RX3^FS"] = $"^FD{bsSize}{cln}^FS",
                    ["^FD538^FS"] = $"^FD{bsLen}^FS",
                    ["^FDMIT^FS"] = $"^FD{colE}^FS",
                    ["^FD22743267^FS"] = $"^FD{colB}^FS",
                    ["^FD3338435^FS"] = $"^FD{colC}^FS",
                    ["^FD20^FS"] = $"^FD{colD}^FS",
                    ["^FD8380812^FS"] = $"^FD{cpo}^FS",
                    ["^FDE928-311-015 / REV D^FS"] = $"^FD{cmat}^FS",
                    ["^FDE928-271-000_BOM_JOB-B30517^FS"] = $"^FD{cjob}^FS",
                    ["^FD0001^FS"] = $"^FD{qtyText}^FS"
                };
            }
            else if (category == "MINI GUI.RAIL NRII")
            {
                replacements = new Dictionary<string, string>
                {
                    ["^FD675^FS"] = $"^FD{fdNum}^FS",
                    ["^FDR044570231^FS"] = $"^FD{colF}^FS",
                    ["^FD63.70^FS"] = $"^FD{railLen}^FS",
                    ["^FD12.90^FS"] = $"^FD{t1Len}^FS",
                    ["^FDSTI^FS"] = $"^FD{colE}^FS",
                    ["^FD22762109^FS"] = $"^FD{colB}^FS",
                    ["^FD3345373^FS"] = $"^FD{colC}^FS",
                    ["^FD30^FS"] = $"^FD{colD}^FS",
                    ["^FDT15521^FS"] = $"^FD{cpo}^FS",
                    ["^FDMRA0375^FS"] = $"^FD{cmat}^FS",
                    ["^FD56941-M11^FS"] = $"^FD{cjob}^FS",
                    ["^FD0001^FS"] = $"^FD{qtyText}^FS",
                    ["^FDMSA-015-SNS-H-MA-00^FS"] = $"^FD{runnerBlk}{cln}^FS",
                    ["^FDMSA-015-SNS-VC^FS"] = $"^FD{runnerBlk}{cln}^FS"
                };
            }
            else if (category == "MINIATURE RAIL SET")
            {
                replacements = new Dictionary<string, string>
                {
                    ["^FD675^FS"] = $"^FD{fdNum}^FS",
                    ["^FDR011001275^FS"] = $"^FD{colF}^FS",
                    ["^FD1B1BR044271301^FS"] = $"^FD{runnerBlk}{cln}^FS",
                    ["^FD1BR044271301^FS"] = $"^FD{runnerBlk}{cln}^FS",
                    ["^FD38^FS"] = $"^FD{railLen}^FS",
                    ["^FD4.00^FS"] = $"^FD{t1Len}^FS",
                    ["^FDSTI^FS"] = $"^FD{colE}^FS",
                    ["^FD22747667^FS"] = $"^FD{colB}^FS",
                    ["^FD3341330^FS"] = $"^FD{colC}^FS",
                    ["^FD141^FS"] = $"^FD{colD}^FS",
                    ["^FDT15075^FS"] = $"^FD{cpo}^FS",
                    ["^FDMGU0136^FS"] = $"^FD{cmat}^FS",
                    ["^FD54786-A6^FS"] = $"^FD{cjob}^FS",
                    ["^FD0004^FS"] = $"^FD{qtyText}^FS"
                };
            }

            replacements["^PQ1,0,1,Y"] = $"^PQ{copies},0,1,Y";

            // Single-pass replacement so a replaced value (e.g. T1 = ^FD10^FS) is never overwritten
            // by a subsequent placeholder key (e.g. Item No placeholder ^FD10^FS -> ^FD20^FS).
            if (replacements.Count > 0)
            {
                string pattern = string.Join("|", replacements.Keys.Select(Regex.Escape));
                zpl = Regex.Replace(zpl, pattern, m => replacements[m.Value]);
            }

            return (zpl, null);
        }
    }
}
