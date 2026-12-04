using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;
using System.Linq;
using System.Windows.Forms;

namespace LLexcel;

public class PdfCanvas : IHdmCanvas
{
    private readonly PurePdfBuilder _pdf;
    private readonly double _scale, _pageW, _pageH;
    private double _frameW, _frameH, _frameGap;
    private bool _useFrame;
    private int _currentPage = 0;
    private readonly Dictionary<string, (double r, double g, double b)> _colors = new();
    private readonly List<Action> _deferredTables = new();
    public bool IsCadSyntax => false;

    public PdfCanvas(bool isA3, double scaleDenom)
    {
        _pageW = isA3 ? 420.0 : 297.0; _pageH = isA3 ? 297.0 : 210.0;
        _scale = 1000.0 / Math.Max(1.0, scaleDenom);
        _pdf = new PurePdfBuilder(isA3);
    }

    public void EnsureLayer(string name, int aciColor)
    {
        _colors[name] = aciColor switch
        {
            1 => (0.85, 0.15, 0.15), 2 => (0.10, 0.10, 0.10), 3 => (0.05, 0.55, 0.25),
            4 => (0.00, 0.50, 0.70), 5 => (0.10, 0.35, 0.80), 6 => (0.70, 0.10, 0.65),
            8 => (0.45, 0.45, 0.45), 9 => (0.42, 0.42, 0.42), 92 => (0.05, 0.50, 0.45),
            140 => (0.25, 0.25, 0.70), 252 => (0.88, 0.88, 0.88), _ => (0.12, 0.12, 0.12)
        };
    }

    public void BeginDocument(int totalPages, double frameW, double frameH, double frameGap, bool useFrame)
    {
        _frameW = frameW; _frameH = frameH; _frameGap = frameGap; _useFrame = useFrame; _currentPage = 1;
    }

    public void BeginPage(int pageIndex) { _currentPage = Math.Max(1, pageIndex); _pdf.SetPage(_currentPage); }
    public void AddBookmark(string title, int pageIndex = -1) => _pdf.AddBookmark(title, pageIndex > 0 ? pageIndex : _currentPage);

    private (double mx, double my) ToPageMm(double x, double y)
    {
        if (_useFrame) { double fx = (_currentPage - 1) * (_frameW + _frameGap); return ((x - fx) * _scale, (_frameH + y) * _scale); }
        double pageSpanWorldY = (_pageH - 16.0) / _scale, topMarginWorld = 8.0 / _scale;
        int autoPage = Math.Max(1, (int)Math.Floor((-y) / pageSpanWorldY) + 1);
        while (_currentPage < autoPage) { _pdf.NewPage(); _currentPage++; }
        double localY = y + (autoPage - 1) * pageSpanWorldY;
        return ((x + _pageW * 0.45 / _scale) * _scale, (_pageH - topMarginWorld + localY) * _scale);
    }

    private void ApplyColor(string layer, double w = 0.65) { var c = _colors.GetValueOrDefault(layer, (0.12, 0.12, 0.12)); _pdf.SetStrokeColor(c.Item1, c.Item2, c.Item3, w); }
    public void AddLine(double x1, double y1, double x2, double y2, string layer) { ApplyColor(layer, layer.Contains("网格") ? 0.30 : 0.65); var a = ToPageMm(x1, y1); var b = ToPageMm(x2, y2); _pdf.AddLineMm(a.mx, a.my, b.mx, b.my); }
    public void AddPolyline(double[][] pts, string layer, bool closed = false) { if (pts.Length < 2) return; ApplyColor(layer, layer.Contains("图框") ? 1.15 : (layer.Contains("设计") ? 0.85 : 0.65)); _pdf.AddPolylineMm(pts.Select(p => ToPageMm(p[0], p[1])).ToArray(), closed); }
    public void AddText(string text, double x, double y, double height, string layer, double rotDeg = 0.0, int align = 0) { var c = _colors.GetValueOrDefault(layer, (0.10, 0.10, 0.10)); var p = ToPageMm(x, y); _pdf.AddTextMm(text, p.mx, p.my, height * _scale * 0.72, rotDeg, align, c.Item1, c.Item2, c.Item3); }
    public void AddTable(double tlX, double tlY, string title, List<string[]> rows, double[] colW, double rowH, double textH, string layer)
    {
        _deferredTables.Add(() =>
        {
            double margin = 12.0, rMm = 5.2, tMm = 2.6, totW = colW.Sum();
            double scaleW = Math.Min(1.0, (_pageW - margin * 2) / Math.Max(1.0, totW * _scale));
            double[] wMm = colW.Select(w => w * _scale * scaleW).ToArray();
            double tableW = wMm.Sum(), startX = (_pageW - tableW) * 0.5;
            int rowsPerPage = Math.Max(5, (int)Math.Floor((_pageH - margin * 2 - 14.0) / rMm));
            for (int startRow = 1; startRow < rows.Count; startRow += (rowsPerPage - 1))
            {
                _pdf.NewPage(); _currentPage++;
                if (startRow == 1) _pdf.AddBookmark(title, _currentPage);
                double curY = _pageH - margin - 6.0;
                _pdf.AddTextMm(title, _pageW * 0.5, curY + 2.0, 3.6, 0, 1);
                var slice = new List<string[]> { rows[0] }; slice.AddRange(rows.Skip(startRow).Take(rowsPerPage - 1));
                _pdf.SetStrokeColor(0.2, 0.2, 0.2, 0.18);
                for (int r = 0; r <= slice.Count; r++) _pdf.AddLineMm(startX, curY - r * rMm, startX + tableW, curY - r * rMm);
                double cx = startX;
                for (int c = 0; c <= wMm.Length; c++) { _pdf.AddLineMm(cx, curY, cx, curY - slice.Count * rMm); if (c < wMm.Length) cx += wMm[c]; }
                for (int r = 0; r < slice.Count; r++) { cx = startX; for (int c = 0; c < Math.Min(slice[r].Length, wMm.Length); c++) { _pdf.AddTextMm(slice[r][c], cx + wMm[c] * 0.5, curY - (r + 0.5) * rMm, tMm, 0, 4); cx += wMm[c]; } }
            }
        });
    }

    public (double w, double h) MeasureText(string text, double height, double rotDeg) => Math.Abs(rotDeg) > 45 ? (height, text.Length * height * 0.65) : (text.Length * height * 0.65, height);
    public void SaveOrFinish(string? outputPath) { foreach (var act in _deferredTables) act(); if (!string.IsNullOrEmpty(outputPath)) _pdf.Save(outputPath); }
}

public class PrintCanvas : IHdmCanvas
{
    private readonly List<List<Action<Graphics, Func<double, float>, Func<double, float>, float>>> _pages = new();
    private readonly Dictionary<string, Color> _colors = new();
    private int _curPage = 0;
    private double _frameW = 420, _frameH = 297, _frameGap = 20;
    private bool _useFrame = true;
    private readonly double _scaleDenom;
    public bool IsCadSyntax => false;
    public PrintCanvas(double scaleDenom) { _scaleDenom = Math.Max(1.0, scaleDenom); }

    public void EnsureLayer(string name, int aciColor)
    {
        _colors[name] = aciColor switch
        {
            1 => Color.Crimson, 2 => Color.Black, 3 => Color.ForestGreen, 4 => Color.DarkCyan,
            5 => Color.RoyalBlue, 6 => Color.DarkMagenta, 8 => Color.DimGray, 9 => Color.Gray,
            252 => Color.LightGray, _ => Color.Black
        };
    }

    public void BeginDocument(int totalPages, double frameW, double frameH, double frameGap, bool useFrame)
    {
        _frameW = frameW; _frameH = frameH; _frameGap = frameGap; _useFrame = useFrame;
        _pages.Clear();
        for (int i = 0; i < Math.Max(1, totalPages); i++) _pages.Add(new());
        _curPage = 1;
    }

    public void BeginPage(int pageIndex) { while (_pages.Count < pageIndex) _pages.Add(new()); _curPage = pageIndex; }

    public void AddLine(double x1, double y1, double x2, double y2, string layer)
    {
        int p = _curPage - 1; var c = _colors.GetValueOrDefault(layer, Color.Black);
        _pages[p].Add((g, mx, my, sc) => { using var pen = new Pen(c, 0.6f); g.DrawLine(pen, mx(x1), my(y1), mx(x2), my(y2)); });
    }

    public void AddPolyline(double[][] pts, string layer, bool closed = false)
    {
        if (pts.Length < 2) return;
        int p = _curPage - 1; var c = _colors.GetValueOrDefault(layer, Color.Black);
        _pages[p].Add((g, mx, my, sc) => { using var pen = new Pen(c, 0.8f); var arr = pts.Select(pt => new PointF(mx(pt[0]), my(pt[1]))).ToArray(); if (closed) g.DrawPolygon(pen, arr); else g.DrawLines(pen, arr); });
    }

    public void AddText(string text, double x, double y, double height, string layer, double rotDeg = 0.0, int align = 0)
    {
        int p = _curPage - 1; var c = _colors.GetValueOrDefault(layer, Color.Black);
        _pages[p].Add((g, mx, my, sc) => { float px = mx(x), py = my(y), fh = Math.Max(4f, (float)(height * sc * 0.72)); using var font = new Font("Microsoft YaHei UI", fh, GraphicsUnit.Pixel); using var br = new SolidBrush(c); var st = g.Save(); g.TranslateTransform(px, py); if (Math.Abs(rotDeg) > 1e-4) g.RotateTransform((float)-rotDeg); var sf = new StringFormat { Alignment = (align == 1 || align == 4) ? StringAlignment.Center : (align == 2 ? StringAlignment.Far : StringAlignment.Near), LineAlignment = align == 4 ? StringAlignment.Center : StringAlignment.Far }; g.DrawString(text, font, br, 0, 0, sf); g.Restore(st); });
    }

    public void AddTable(double tlX, double tlY, string title, List<string[]> rows, double[] colW, double rowH, double textH, string layer) { }
    public (double w, double h) MeasureText(string text, double height, double rotDeg) => Math.Abs(rotDeg) > 45 ? (height, text.Length * height * 0.65) : (text.Length * height * 0.65, height);

    public void SaveOrFinish(string? outputPath)
    {
        int pageIdx = 0;
        using var pd = new PrintDocument();
        pd.DefaultPageSettings.Landscape = true;
        pd.PrintPage += (_, e) => { if (e.Graphics == null || pageIdx >= _pages.Count) { e.HasMorePages = false; return; } float sc = (float)(1000.0 / _scaleDenom) * (100f / 25.4f); double fx = _useFrame ? pageIdx * (_frameW + _frameGap) : 0.0; float MapX(double x) => (float)((x - fx) * sc); float MapY(double y) => (float)(((_useFrame ? _frameH : 297.0 / (1000.0 / _scaleDenom)) + y) * sc); foreach (var draw in _pages[pageIdx]) draw(e.Graphics, MapX, MapY, sc); pageIdx++; e.HasMorePages = pageIdx < _pages.Count; };
        using var dlg = new PrintDialog { Document = pd, UseEXDialog = true };
        if (dlg.ShowDialog() == DialogResult.OK) pd.Print();
    }
}

public class AcadComCanvas : IHdmCanvas
{
    private readonly dynamic _ms, _doc;
    private readonly string _textStyle;
    private readonly double _wf;
    private readonly HashSet<string> _layers = new();
    public bool IsCadSyntax => true;

    public AcadComCanvas(dynamic ms, HdmPlotConfig cfg)
    {
        _ms = ms; _doc = ms.Document;
        _wf = Math.Clamp(cfg.TextWidthFactor, 0.4, 1.5);
        _textStyle = "HDM_STYLE";
        MyRibbon.SafeComCall(() =>
        {
            dynamic styles = _doc.TextStyles, st;
            try { st = styles.Item(_textStyle); } catch { st = styles.Add(_textStyle); }
            try { st.fontFile = cfg.ShxFontName; } catch { }
            if (!string.IsNullOrWhiteSpace(cfg.BigFontName)) try { st.BigFontFile = cfg.BigFontName; } catch { }
            try { st.Width = _wf; } catch { }
        });
    }

    public void EnsureLayer(string name, int aciColor)
    {
        _layers.Add(name);
        MyRibbon.SafeComCall(() => { dynamic l = _doc.Layers.Add(name); l.Color = aciColor; });
    }

    public void BeginDocument(int totalPages, double frameW, double frameH, double frameGap, bool useFrame)
    {
        MyRibbon.SafeComCall(() =>
        {
            for (int i = (int)_ms.Count - 1; i >= 0; i--)
            {
                dynamic ent = _ms.Item(i);
                if (_layers.Contains((string)ent.Layer)) ent.Delete();
            }
        });
    }

    public void BeginPage(int pageIndex) { }

    public void AddLine(double x1, double y1, double x2, double y2, string layer)
    {
        MyRibbon.SafeComCall(() => { dynamic l = _ms.AddLine(new[] { x1, y1, 0.0 }, new[] { x2, y2, 0.0 }); l.Layer = layer; l.Color = 256; });
    }

    public void AddPolyline(double[][] pts, string layer, bool closed = false)
    {
        if (pts.Length < 2) return;
        double[] v = new double[pts.Length * 2];
        for (int i = 0; i < pts.Length; i++) { v[i * 2] = pts[i][0]; v[i * 2 + 1] = pts[i][1]; }
        MyRibbon.SafeComCall(() => { dynamic p = _ms.AddLightWeightPolyline(v); if (closed) p.Closed = true; p.Layer = layer; p.Color = 256; });
    }

    public void AddText(string text, double x, double y, double height, string layer, double rotDeg = 0.0, int align = 0)
    {
        double rot = rotDeg * Math.PI / 180.0;
        MyRibbon.SafeComCall(() =>
        {
            dynamic t = _ms.AddText(text, new[] { x, y, 0.0 }, height);
            try { t.StyleName = _textStyle; t.ScaleFactor = _wf; } catch { }
            t.Layer = layer; t.Color = 256;
            if (Math.Abs(rot) > 1e-6) t.Rotation = rot;
            if (align != 0) { t.Alignment = align; t.TextAlignmentPoint = new[] { x, y, 0.0 }; }
        });
    }

    public void AddTable(double tlX, double tlY, string title, List<string[]> rows, double[] colW, double rowH, double textH, string layer)
    {
        MyRibbon.SafeComCall(() =>
        {
            dynamic tb = _ms.AddTable(new[] { tlX, tlY, 0.0 }, rows.Count + 1, colW.Length, rowH * 1.6, 14.0);
            tb.Layer = layer; tb.Color = 256; tb.RegenerateTableSuppressed = true;
            for (int c = 0; c < colW.Length; c++) tb.SetColumnWidth(c, colW[c]);
            tb.SetRowHeight(0, rowH * 2.2); tb.SetText(0, 0, title); tb.SetCellTextHeight(0, 0, textH * 1.4); tb.SetCellAlignment(0, 0, 5);
            for (int r = 0; r < rows.Count; r++) { tb.SetRowHeight(r + 1, rowH * 1.6); for (int c = 0; c < colW.Length; c++) { tb.SetText(r + 1, c, rows[r][c]); tb.SetCellTextHeight(r + 1, c, textH); tb.SetCellAlignment(r + 1, c, 5); } }
            tb.RegenerateTableSuppressed = false; tb.RecomputeTableBlock(true);
        });
    }

    public (double w, double h) MeasureText(string text, double height, double rotDeg)
    {
        double w = text.Length * height * _wf * 0.75, h = height, rot = rotDeg * Math.PI / 180.0;
        MyRibbon.SafeComCall(() =>
        {
            dynamic t = _ms.AddText(text, new[] { 0.0, 0.0, 0.0 }, height);
            try { t.StyleName = _textStyle; t.ScaleFactor = _wf; } catch { }
            if (Math.Abs(rot) > 1e-6) t.Rotation = rot;
            t.GetBoundingBox(out object minPt, out object maxPt);
            if (minPt is double[] a && maxPt is double[] b) { w = Math.Max(0.1, b[0] - a[0]); h = Math.Max(0.1, b[1] - a[1]); }
            t.Delete();
        });
        return (w, h);
    }

    public void SaveOrFinish(string? outputPath) => MyRibbon.SafeComCall(() => _doc.Application.ZoomExtents());
}
