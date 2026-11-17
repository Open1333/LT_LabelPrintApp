using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.Net.Http;
using System.Runtime.InteropServices;
using System.Text;
using PdfiumViewer;

namespace RickyLabelPrintApp
{
    public static class PrinterService
    {
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
        public class DOCINFOA
        {
            [MarshalAs(UnmanagedType.LPStr)] public string pDocName = "Zebra_Label";
            [MarshalAs(UnmanagedType.LPStr)] public string? pOutputFile = null;
            [MarshalAs(UnmanagedType.LPStr)] public string pDataType = "RAW";
        }

        [DllImport("winspool.Drv", EntryPoint = "OpenPrinterA", SetLastError = true, CharSet = CharSet.Ansi, ExactSpelling = true)]
        public static extern bool OpenPrinter([MarshalAs(UnmanagedType.LPStr)] string szPrinter, out IntPtr hPrinter, IntPtr pd);

        [DllImport("winspool.Drv", EntryPoint = "ClosePrinter", SetLastError = true, ExactSpelling = true)]
        public static extern bool ClosePrinter(IntPtr hPrinter);

        [DllImport("winspool.Drv", EntryPoint = "StartDocPrinterA", SetLastError = true, CharSet = CharSet.Ansi, ExactSpelling = true)]
        public static extern bool StartDocPrinter(IntPtr hPrinter, Int32 level, [In, MarshalAs(UnmanagedType.LPStruct)] DOCINFOA di);

        [DllImport("winspool.Drv", EntryPoint = "EndDocPrinter", SetLastError = true, ExactSpelling = true)]
        public static extern bool EndDocPrinter(IntPtr hPrinter);

        [DllImport("winspool.Drv", EntryPoint = "StartPagePrinter", SetLastError = true, ExactSpelling = true)]
        public static extern bool StartPagePrinter(IntPtr hPrinter);

        [DllImport("winspool.Drv", EntryPoint = "EndPagePrinter", SetLastError = true, ExactSpelling = true)]
        public static extern bool EndPagePrinter(IntPtr hPrinter);

        [DllImport("winspool.Drv", EntryPoint = "WritePrinter", SetLastError = true, ExactSpelling = true)]
        public static extern bool WritePrinter(IntPtr hPrinter, IntPtr pBytes, Int32 dwCount, out Int32 dwWritten);

        public static List<string> GetPrinters()
        {
            var list = new List<string>();
            foreach (string printer in PrinterSettings.InstalledPrinters)
                list.Add(printer);
            return list;
        }

        public static (bool ok, string msg) SendZpl(string printerName, string zplCode, string jobName = "Zebra_Label")
        {
            if (string.IsNullOrWhiteSpace(printerName))
                return (false, "No Zebra printer selected.");

            byte[] bytes = Encoding.UTF8.GetBytes(zplCode + "\r\n");
            IntPtr pUnmanagedBytes = Marshal.AllocCoTaskMem(bytes.Length);
            Marshal.Copy(bytes, 0, pUnmanagedBytes, bytes.Length);

            try
            {
                if (!OpenPrinter(printerName.Normalize(), out IntPtr hPrinter, IntPtr.Zero))
                    return (false, $"Failed to open printer: {printerName}");

                try
                {
                    var di = new DOCINFOA { pDocName = jobName, pDataType = "RAW" };
                    if (StartDocPrinter(hPrinter, 1, di))
                    {
                        if (StartPagePrinter(hPrinter))
                        {
                            WritePrinter(hPrinter, pUnmanagedBytes, bytes.Length, out _);
                            EndPagePrinter(hPrinter);
                        }
                        EndDocPrinter(hPrinter);
                    }
                    return (true, "");
                }
                finally
                {
                    ClosePrinter(hPrinter);
                }
            }
            catch (Exception ex)
            {
                return (false, $"Windows Print Spooler Error:\n{ex.Message}");
            }
            finally
            {
                Marshal.FreeCoTaskMem(pUnmanagedBytes);
            }
        }

        public static (bool ok, string msg) CancelJobs(string printerName)
        {
            return SendZpl(printerName, "~JA", "Zebra_Cancel");
        }

        public static (bool ok, string msg) PrintPdfSilent(string pdfPath, string printerName)
        {
            if (string.IsNullOrWhiteSpace(pdfPath) || !File.Exists(pdfPath))
                return (false, "PDF file does not exist.");
            if (string.IsNullOrWhiteSpace(printerName))
                return (false, "No document printer selected.");

            try
            {
                using var document = PdfDocument.Load(pdfPath);
                using var printDoc = document.CreatePrintDocument();
                printDoc.PrinterSettings.PrinterName = printerName;
                printDoc.DocumentName = "SAP_Production_Order";
                printDoc.PrintController = new StandardPrintController(); // 100% silent
                printDoc.Print();
                return (true, "");
            }
            catch (Exception ex)
            {
                return (false, ex.Message);
            }
        }

        public static Image RenderLabelaryPreview(string zplCode)
        {
            // 1. Replace custom printer font TT0003M_ with Zebra's built-in proportional Font 0 (^A0)
            //    at 0.78x width so Labelary renders clean proportional text without overlapping columns.
            string previewZpl = System.Text.RegularExpressions.Regex.Replace(
                zplCode,
                @"\^A@([NRIB]),(\d+),(\d+),TT0003M_",
                m =>
                {
                    string orient = m.Groups[1].Value;
                    int h = int.Parse(m.Groups[2].Value);
                    int w = int.Parse(m.Groups[3].Value);
                    int propW = Math.Max((int)Math.Round(w * 0.78), 10);
                    return $"^A0{orient},{h},{propW}";
                });

            // 2. Remove the restrictive ^FB21,1,0,R (21-dot Field Block) on the FD Month line!
            //    Because the FD field is at X=48 in Inverted (I) orientation, a wide ^FB pushes X negative (off-screen),
            //    whereas removing ^FB21,1,0,R lets ^FT48,341 render "678" right next to "FD:" cleanly!
            previewZpl = System.Text.RegularExpressions.Regex.Replace(
                previewZpl,
                @"\^FB\d+,1,0,[LCRJ]",
                "");

            string url = "http://api.labelary.com/v1/printers/8dpmm/labels/3.15x2.05/0/";
            using var handler = new HttpClientHandler { UseProxy = true, DefaultProxyCredentials = System.Net.CredentialCache.DefaultCredentials };
            using var client = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(10) };
            var content = new StringContent(previewZpl, Encoding.UTF8, "application/x-www-form-urlencoded");
            client.DefaultRequestHeaders.Accept.ParseAdd("image/png");

            var resp = client.PostAsync(url, content).GetAwaiter().GetResult();
            resp.EnsureSuccessStatusCode();
            byte[] data = resp.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult();

            using var ms = new MemoryStream(data);
            using var rawImg = Image.FromStream(ms);
            rawImg.RotateFlip(RotateFlipType.Rotate180FlipNone);

            // Preserve exact aspect ratio (3.15 x 2.05) with HighQualityBicubic scaling
            int targetWidth = 520;
            int targetHeight = (int)Math.Round(targetWidth * ((double)rawImg.Height / rawImg.Width));
            var bmp = new Bitmap(targetWidth, targetHeight);
            using (var g = Graphics.FromImage(bmp))
            {
                g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;
                g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
                g.DrawImage(rawImg, 0, 0, targetWidth, targetHeight);
            }
            return bmp;
        }
    }
}
