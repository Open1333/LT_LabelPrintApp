using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;

namespace RickyLabelPrintApp
{
    [System.ComponentModel.DesignerCategory("Code")]
    public class AnalyticsChartsPanel : Panel
    {
        private AnalyticsDashboardData? _data;
        private bool _showLineChart;

        private readonly Panel _barCard;
        private readonly Panel _pieCard;
        private readonly Panel _doughnutCard;
        private readonly Panel _machineCard;
        private readonly Button _btnToggleBarLine;
        private readonly ToolTip _toolTip = new() { AutoPopDelay = 4000, InitialDelay = 100, ReshowDelay = 50 };

        private readonly List<(RectangleF Rect, AnalyticsChartBucket Bucket)> _barHits = new();
        private readonly List<(float StartAngle, float SweepAngle, AnalyticsSlice Slice)> _pieHits = new();
        private readonly List<(float StartAngle, float SweepAngle, AnalyticsSlice Slice)> _doughnutHits = new();
        private readonly List<(RectangleF Rect, AnalyticsSlice Slice)> _machineHits = new();

        private RectangleF _pieBounds;
        private RectangleF _doughnutBounds;
        private string _lastTip = "";

        private static readonly Color ColorGreen = Color.FromArgb(21, 128, 61);
        private static readonly Color ColorBlue = Color.FromArgb(37, 99, 235);
        private static readonly Color ColorAmber = Color.FromArgb(217, 119, 6);
        private static readonly Color ColorPurple = Color.FromArgb(124, 58, 237);
        private static readonly Color ColorTeal = Color.FromArgb(8, 145, 178);
        private static readonly Color ColorRed = Color.FromArgb(220, 38, 38);

        private static readonly Color[] Palette =
        {
            ColorGreen, ColorBlue, ColorAmber, ColorPurple, ColorTeal, ColorRed
        };

        public event Action<AnalyticsChartBucket>? BucketClicked;
        public event Action<string>? TemplateSliceClicked;
        public event Action<string>? PrintTypeSliceClicked;
        public event Action<string>? MachineBarClicked;

        public AnalyticsChartsPanel()
        {
            DoubleBuffered = true;
            BackColor = Color.FromArgb(243, 245, 248);

            var grid = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 2, Padding = new Padding(4) };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55f));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45f));
            grid.RowStyles.Add(new RowStyle(SizeType.Percent, 54f));
            grid.RowStyles.Add(new RowStyle(SizeType.Percent, 46f));

            _btnToggleBarLine = new Button
            {
                Text = "Switch to Line",
                AutoSize = true,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8f),
                BackColor = Color.White,
                Cursor = Cursors.Hand,
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            _btnToggleBarLine.FlatAppearance.BorderColor = Color.LightGray;
            _btnToggleBarLine.Click += (_, _) =>
            {
                _showLineChart = !_showLineChart;
                _btnToggleBarLine.Text = _showLineChart ? "Switch to Bar" : "Switch to Line";
                _barCard.Invalidate();
            };

            _barCard = CreateCard("Unique Orders Over Time (Click to filter)", PaintBarOrLine, OnBarMove, OnBarClick);
            _barCard.Controls.Add(_btnToggleBarLine);
            _barCard.Resize += (_, _) => _btnToggleBarLine.Location = new Point(_barCard.Width - _btnToggleBarLine.Width - 10, 6);

            _pieCard = CreateCard("Breakdown by Template (Pie — Click slice)", PaintTemplatePie, OnPieMove, OnPieClick);
            _doughnutCard = CreateCard("Unique vs. Reprints (Doughnut — Click slice)", PaintDoughnut, OnDoughnutMove, OnDoughnutClick);
            _machineCard = CreateCard("Unique Orders by PC Name (Click bar)", PaintMachineBars, OnMachineMove, OnMachineClick);

            grid.Controls.Add(_barCard, 0, 0);
            grid.Controls.Add(_pieCard, 1, 0);
            grid.Controls.Add(_doughnutCard, 0, 1);
            grid.Controls.Add(_machineCard, 1, 1);
            Controls.Add(grid);
        }

        public void SetData(AnalyticsDashboardData data)
        {
            _data = data;
            _barCard.Invalidate();
            _pieCard.Invalidate();
            _doughnutCard.Invalidate();
            _machineCard.Invalidate();
        }

        private Panel CreateCard(string title, PaintEventHandler paint, MouseEventHandler move, MouseEventHandler click)
        {
            var p = new DoubleBufferedPanel { Dock = DockStyle.Fill, BackColor = Color.White, Margin = new Padding(5) };
            p.Paint += (s, e) =>
            {
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                using var pen = new Pen(Color.FromArgb(221, 227, 236));
                e.Graphics.DrawRectangle(pen, 0, 0, p.Width - 1, p.Height - 1);
                using var f = new Font("Segoe UI", 9.5f, FontStyle.Bold);
                using var b = new SolidBrush(Color.FromArgb(30, 41, 59));
                e.Graphics.DrawString(title, f, b, 12, 8);
                paint(s, e);
            };
            p.MouseMove += move;
            p.MouseClick += click;
            return p;
        }

        private void PaintBarOrLine(object? sender, PaintEventArgs e)
        {
            _barHits.Clear();
            var g = e.Graphics;
            var rect = ((Panel)sender!).ClientRectangle;
            var buckets = _data?.Buckets;
            if (buckets == null || buckets.Count == 0) { DrawEmpty(g, rect); return; }

            int left = 36, right = 18, top = 40, bottom = 30;
            float plotW = Math.Max(40, rect.Width - left - right);
            float plotH = Math.Max(40, rect.Height - top - bottom);
            int maxVal = Math.Max(1, buckets.Max(b => b.UniqueCount));

            using var axisPen = new Pen(Color.FromArgb(203, 213, 225));
            g.DrawLine(axisPen, left, top + plotH, left + plotW, top + plotH);

            float step = plotW / buckets.Count;
            float barW = Math.Min(42f, step * 0.55f);
            var pts = new List<PointF>();

            using var barBrush = new SolidBrush(ColorGreen);
            using var linePen = new Pen(ColorBlue, 2.5f);
            using var lblFont = new Font("Segoe UI", 7.5f);
            using var valFont = new Font("Segoe UI", 8f, FontStyle.Bold);

            for (int i = 0; i < buckets.Count; i++)
            {
                var b = buckets[i];
                float h = (float)b.UniqueCount / maxVal * (plotH - 18);
                float cx = left + step * i + step / 2f;
                float x = cx - barW / 2f;
                float y = top + plotH - h;

                _barHits.Add((new RectangleF(x, y, barW, Math.Max(h, 6)), b));
                pts.Add(new PointF(cx, y));

                if (!_showLineChart) g.FillRectangle(barBrush, x, y, barW, h);

                var vs = g.MeasureString(b.UniqueCount.ToString(), valFont);
                g.DrawString(b.UniqueCount.ToString(), valFont, Brushes.Black, cx - vs.Width / 2f, y - vs.Height - 2);

                var ls = g.MeasureString(b.Label, lblFont);
                g.DrawString(b.Label, lblFont, Brushes.SlateGray, cx - ls.Width / 2f, top + plotH + 6);
            }

            if (_showLineChart && pts.Count > 0)
            {
                if (pts.Count > 1) g.DrawLines(linePen, pts.ToArray());
                foreach (var pt in pts) g.FillEllipse(Brushes.RoyalBlue, pt.X - 4, pt.Y - 4, 8, 8);
            }
        }

        private void PaintTemplatePie(object? sender, PaintEventArgs e)
        {
            _pieHits.Clear();
            var g = e.Graphics;
            var rect = ((Panel)sender!).ClientRectangle;
            var slices = _data?.TemplateBreakdown;
            if (slices == null || slices.Count == 0) { DrawEmpty(g, rect); return; }

            float size = Math.Max(60, Math.Min(rect.Height - 54, rect.Width * 0.45f));
            _pieBounds = new RectangleF(18, 38 + (rect.Height - 54 - size) / 2f, size, size);

            float total = slices.Sum(s => s.Count), start = -90f;
            for (int i = 0; i < slices.Count; i++)
            {
                float sweep = slices[i].Count / total * 360f;
                using var b = new SolidBrush(Palette[i % Palette.Length]);
                g.FillPie(b, _pieBounds.X, _pieBounds.Y, _pieBounds.Width, _pieBounds.Height, start, sweep);
                g.DrawPie(Pens.White, _pieBounds.X, _pieBounds.Y, _pieBounds.Width, _pieBounds.Height, start, sweep);
                _pieHits.Add((start, sweep, slices[i]));
                start += sweep;
            }
            DrawLegend(g, slices, (int)_pieBounds.Right + 16, 42, rect.Width - (int)_pieBounds.Right - 24);
        }

        private void PaintDoughnut(object? sender, PaintEventArgs e)
        {
            _doughnutHits.Clear();
            var g = e.Graphics;
            var rect = ((Panel)sender!).ClientRectangle;
            var slices = _data?.PrintTypeBreakdown;
            if (slices == null || slices.Count == 0) { DrawEmpty(g, rect); return; }

            float size = Math.Max(60, Math.Min(rect.Height - 54, rect.Width * 0.42f));
            _doughnutBounds = new RectangleF(24, 38 + (rect.Height - 54 - size) / 2f, size, size);

            Color[] colors = { ColorGreen, ColorAmber };
            float total = slices.Sum(s => s.Count), start = -90f;
            for (int i = 0; i < slices.Count; i++)
            {
                float sweep = slices[i].Count / total * 360f;
                using var b = new SolidBrush(colors[i % colors.Length]);
                g.FillPie(b, _doughnutBounds.X, _doughnutBounds.Y, _doughnutBounds.Width, _doughnutBounds.Height, start, sweep);
                _doughnutHits.Add((start, sweep, slices[i]));
                start += sweep;
            }

            float hole = size * 0.56f;
            g.FillEllipse(Brushes.White, _doughnutBounds.X + (size - hole) / 2f, _doughnutBounds.Y + (size - hole) / 2f, hole, hole);

            var u = slices.FirstOrDefault(s => s.Label == "Unique");
            string pct = u != null ? $"{u.Percentage:0}%" : "0%";
            using var big = new Font("Segoe UI", 11f, FontStyle.Bold);
            using var sub = new Font("Segoe UI", 7.5f);
            var ps = g.MeasureString(pct, big);
            var ss = g.MeasureString("Unique", sub);
            g.DrawString(pct, big, Brushes.DarkGreen, _doughnutBounds.X + (size - ps.Width) / 2f, _doughnutBounds.Y + size / 2f - ps.Height + 2);
            g.DrawString("Unique", sub, Brushes.Gray, _doughnutBounds.X + (size - ss.Width) / 2f, _doughnutBounds.Y + size / 2f + 2);

            DrawLegend(g, slices, (int)_doughnutBounds.Right + 18, 48, rect.Width - (int)_doughnutBounds.Right - 24, colors);
        }

        private void PaintMachineBars(object? sender, PaintEventArgs e)
        {
            _machineHits.Clear();
            var g = e.Graphics;
            var rect = ((Panel)sender!).ClientRectangle;
            var slices = _data?.MachineBreakdown;
            if (slices == null || slices.Count == 0) { DrawEmpty(g, rect); return; }

            int n = Math.Min(6, slices.Count);
            int maxVal = Math.Max(1, slices.Take(n).Max(s => s.Count));
            int labelW = 105, rightPad = 42, top = 38;
            float availW = Math.Max(40, rect.Width - labelW - rightPad);
            float rowH = Math.Min(28f, (rect.Height - top - 12f) / n);

            using var font = new Font("Segoe UI", 8f);
            using var bold = new Font("Segoe UI", 8f, FontStyle.Bold);
            using var barBrush = new SolidBrush(ColorBlue);

            for (int i = 0; i < n; i++)
            {
                var s = slices[i];
                float y = top + i * rowH;
                var barRect = new RectangleF(labelW, y + 3, Math.Max(4f, s.Count / (float)maxVal * availW), rowH - 8);
                _machineHits.Add((barRect, s));

                string name = s.Label.Length > 14 ? s.Label[..13] + "…" : s.Label;
                g.DrawString(name, font, Brushes.DimGray, 10, y + 4);
                g.FillRectangle(barBrush, barRect);
                g.DrawString(s.Count.ToString(), bold, Brushes.Black, barRect.Right + 5, y + 4);
            }
        }

        private static void DrawLegend(Graphics g, List<AnalyticsSlice> slices, int x, int y, int maxW, Color[]? custom = null)
        {
            var colors = custom ?? Palette;
            using var f = new Font("Segoe UI", 8f);
            for (int i = 0; i < Math.Min(6, slices.Count); i++)
            {
                var s = slices[i];
                int ry = y + i * 20;
                using var b = new SolidBrush(colors[i % colors.Length]);
                g.FillRectangle(b, x, ry + 3, 10, 10);
                g.DrawString($"{s.Label} ({s.Count} • {s.Percentage:0}%)", f, Brushes.Black, new RectangleF(x + 15, ry, Math.Max(40, maxW - 15), 18));
            }
        }

        private static void DrawEmpty(Graphics g, Rectangle r)
        {
            using var f = new Font("Segoe UI", 9f, FontStyle.Italic);
            var s = g.MeasureString("No data in selected range", f);
            g.DrawString("No data in selected range", f, Brushes.Gray, (r.Width - s.Width) / 2f, (r.Height - s.Height) / 2f);
        }

        private void ShowTip(Control c, string text) { if (_lastTip != text) { _lastTip = text; _toolTip.SetToolTip(c, text); } }
        private void OnBarMove(object? s, MouseEventArgs e) { var h = _barHits.FirstOrDefault(x => x.Rect.Contains(e.Location)); ShowTip((Control)s!, h.Bucket != null ? $"{h.Bucket.Label}: {h.Bucket.UniqueCount} unique ({h.Bucket.HoursSaved:0.00} hrs)" : ""); }
        private void OnBarClick(object? s, MouseEventArgs e) { var h = _barHits.FirstOrDefault(x => x.Rect.Contains(e.Location)); if (h.Bucket != null) BucketClicked?.Invoke(h.Bucket); }
        private void OnPieMove(object? s, MouseEventArgs e) { var x = HitPie(e.Location, _pieBounds, _pieHits); ShowTip((Control)s!, x != null ? $"{x.Label}: {x.Count} ({x.Percentage:0.0}%)" : ""); }
        private void OnPieClick(object? s, MouseEventArgs e) { var x = HitPie(e.Location, _pieBounds, _pieHits); if (x != null) TemplateSliceClicked?.Invoke(x.Label); }
        private void OnDoughnutMove(object? s, MouseEventArgs e) { var x = HitPie(e.Location, _doughnutBounds, _doughnutHits); ShowTip((Control)s!, x != null ? $"{x.Label}: {x.Count} ({x.Percentage:0.0}%)" : ""); }
        private void OnDoughnutClick(object? s, MouseEventArgs e) { var x = HitPie(e.Location, _doughnutBounds, _doughnutHits); if (x != null) PrintTypeSliceClicked?.Invoke(x.Label); }
        private void OnMachineMove(object? s, MouseEventArgs e) { var h = _machineHits.FirstOrDefault(x => x.Rect.Contains(e.Location)); ShowTip((Control)s!, h.Slice != null ? $"{h.Slice.Label}: {h.Slice.Count} ({h.Slice.Percentage:0.0}%)" : ""); }
        private void OnMachineClick(object? s, MouseEventArgs e) { var h = _machineHits.FirstOrDefault(x => x.Rect.Contains(e.Location)); if (h.Slice != null) MachineBarClicked?.Invoke(h.Slice.Label); }

        private static AnalyticsSlice? HitPie(Point pt, RectangleF b, List<(float Start, float Sweep, AnalyticsSlice Slice)> hits)
        {
            float dx = pt.X - (b.X + b.Width / 2f), dy = pt.Y - (b.Y + b.Height / 2f), r = b.Width / 2f;
            if (dx * dx + dy * dy > r * r) return null;
            float a = (float)(Math.Atan2(dy, dx) * 180.0 / Math.PI);
            if (a < -90f) a += 360f;
            return hits.FirstOrDefault(h => a >= h.Start && a <= h.Start + h.Sweep).Slice;
        }

        private sealed class DoubleBufferedPanel : Panel { public DoubleBufferedPanel() => DoubleBuffered = true; }
    }
}
