using System.IO.Compression;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace LLexcel;

public class PurePdfBuilder
{
    private static readonly Lazy<ShxFontTool?> _shx = new(ShxFontTool.TryLoad);
    private static readonly Lazy<MiniTtfSubset?> _ttf = new(MiniTtfSubset.Load);
    private readonly double _pageW, _pageH;
    private readonly List<StringBuilder> _pages = new();
    private readonly List<(string title, int pageIndex)> _bookmarks = new();
    private readonly Dictionary<char, int> _charMap = new();
    private readonly List<char> _chars = new();
    private StringBuilder _cur = new();

    public double PageWidthMm { get; }
    public double PageHeightMm { get; }

    public PurePdfBuilder(bool isA3 = true)
    {
        PageWidthMm = isA3 ? 420.0 : 297.0;
        PageHeightMm = isA3 ? 297.0 : 210.0;
        _pageW = PageWidthMm * 2.83464567;
        _pageH = PageHeightMm * 2.83464567;
        NewPage();
    }

    public void AddBookmark(string title, int pageIndex = -1) => _bookmarks.Add((title, pageIndex > 0 ? pageIndex : Math.Max(1, _pages.Count)));
    public void NewPage() { _cur = new StringBuilder("0.5 w\n"); _pages.Add(_cur); }
    public void SetPage(int pageIndex) { while (_pages.Count < pageIndex) NewPage(); _cur = _pages[Math.Max(0, pageIndex - 1)]; }
    private static double MmToPt(double mm) => mm * 2.83464567;
    public void SetStrokeColor(double r, double g, double b, double w = 0.6) => _cur.AppendLine($"{r:F3} {g:F3} {b:F3} RG {w:F2} w");
    public void AddLineMm(double x1, double y1, double x2, double y2) => _cur.AppendLine($"{MmToPt(x1):F2} {MmToPt(y1):F2} m {MmToPt(x2):F2} {MmToPt(y2):F2} l S");

    public void AddPolylineMm(IEnumerable<(double x, double y)> pts, bool closed = false)
    {
        var arr = pts.ToList();
        if (arr.Count < 2) return;
        _cur.Append($"{MmToPt(arr[0].x):F2} {MmToPt(arr[0].y):F2} m ");
        for (int i = 1; i < arr.Count; i++) _cur.Append($"{MmToPt(arr[i].x):F2} {MmToPt(arr[i].y):F2} l ");
        _cur.AppendLine(closed ? "h S" : "S");
    }

    private int RegChar(char c)
    {
        if (!_charMap.TryGetValue(c, out int id)) { id = _chars.Count + 1; _charMap[c] = id; _chars.Add(c); }
        return id;
    }

    public void AddTextMm(string text, double xMm, double yMm, double hMm, double rotDeg = 0, int align = 0, double r = 0, double g = 0, double b = 0)
    {
        if (string.IsNullOrEmpty(text)) return;
        var shx = _shx.Value;
        var f = _ttf.Value;
        double fontPt = Math.Max(3.5, MmToPt(hMm) * 1.15);
        double rad = rotDeg * Math.PI / 180.0, cos = Math.Cos(rad), sin = Math.Sin(rad);

        if ((shx != null || f != null) && _chars.Count < 250)
        {
            double estW = text.Sum(c => (shx != null ? shx.AdvEm(c) : f!.AdvEm(c)) * fontPt * 0.85);
            double dx = align == 1 || align == 4 ? -estW * 0.5 : (align == 2 ? -estW : 0);
            double dy = align == 4 ? -fontPt * 0.35 : 0;
            double px = MmToPt(xMm) + dx * cos - dy * sin, py = MmToPt(yMm) + dx * sin + dy * cos;
            var hex = new StringBuilder(text.Length * 2);
            foreach (char c in text) hex.Append(RegChar(c).ToString("X2"));
            _cur.AppendLine($"BT /F1 {fontPt:F2} Tf 85 Tz {r:F3} {g:F3} {b:F3} RG {r:F3} {g:F3} {b:F3} rg {cos:F5} {sin:F5} {-sin:F5} {cos:F5} {px:F2} {py:F2} Tm <{hex}> Tj ET");
        }
        else
        {
            double estW = text.Sum(c => c > 127 ? fontPt * 0.78 : fontPt * 0.78 * (1.0 - ((c == '.' || c == ':' || c == ' ') ? 0.60 : 0.38)));
            double dx = align == 1 || align == 4 ? -estW * 0.5 : (align == 2 ? -estW : 0);
            double dy = align == 4 ? -fontPt * 0.35 : 0;
            double px = MmToPt(xMm) + dx * cos - dy * sin, py = MmToPt(yMm) + dx * sin + dy * cos;
            var sb = new StringBuilder($"BT /F2 {fontPt:F2} Tf 78 Tz {r:F3} {g:F3} {b:F3} rg {cos:F5} {sin:F5} {-sin:F5} {cos:F5} {px:F2} {py:F2} Tm [");
            foreach (char c in text)
            {
                byte[] b2 = Encoding.BigEndianUnicode.GetBytes(c.ToString());
                int k = c > 127 ? 0 : ((c == '.' || c == ':' || c == ' ') ? 600 : 380);
                sb.Append($"<{b2[0]:X2}{b2[1]:X2}>{k}");
            }
            sb.Append("] TJ ET");
            _cur.AppendLine(sb.ToString());
        }
    }

    public void Save(string outPath)
    {
        var enc = Encoding.GetEncoding("ISO-8859-1");
        var outBytes = new List<byte>();
        void W(string s) => outBytes.AddRange(enc.GetBytes(s));
        W("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");
        var offsets = new List<long> { 0, 0, 0, 0, 0 }; // 1:Catalog, 2:Pages, 3:F1(Type3), 4:F2(Fallback)
        int AddObj(string body) { int id = offsets.Count; offsets.Add(outBytes.Count); W($"{id} 0 obj\n{body}\nendobj\n"); return id; }
        int AddStream(byte[] raw)
        {
            using var ms = new MemoryStream();
            using (var zs = new ZLibStream(ms, CompressionLevel.Optimal, leaveOpen: true)) zs.Write(raw, 0, raw.Length);
            byte[] z = ms.ToArray();
            int id = offsets.Count; offsets.Add(outBytes.Count);
            W($"{id} 0 obj\n<< /Filter /FlateDecode /Length {z.Length} >>\nstream\n"); outBytes.AddRange(z); W("\nendstream\nendobj\n");
            return id;
        }

        int cidId = AddObj("<< /Type /Font /Subtype /CIDFontType0 /BaseFont /STSong-Light /CIDSystemInfo << /Registry (Adobe) /Ordering (GB1) /Supplement 2 >> /DW 1000 /W [ 1 95 500 ] >>");
        offsets[4] = outBytes.Count;
        W($"4 0 obj\n<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light /Encoding /UniGB-UCS2-H /DescendantFonts [{cidId} 0 R] >>\nendobj\n");

        var shx = _shx.Value;
        var f = _ttf.Value;
        if ((shx != null || f != null) && _chars.Count > 0)
        {
            var cp = new StringBuilder("<< "); var diffs = new StringBuilder("[ 1 "); var ws = new List<int>();
            for (int i = 0; i < _chars.Count; i++)
            {
                char ch = _chars[i];
                var (proc, w) = (shx != null && (ch < 128 || shx.GetGlyphPolylines(ch).Count > 0 || f == null)) ? shx.GlyphProc(ch) : f!.GlyphProc(ch);
                int pid = AddStream(enc.GetBytes(proc));
                cp.Append($"/g{i + 1} {pid} 0 R "); diffs.Append($"/g{i + 1} "); ws.Add(w);
            }
            int cpId = AddObj(cp.Append(">>").ToString());
            int encId = AddObj($"<< /Type /Encoding /Differences {diffs}] >>");
            offsets[3] = outBytes.Count;
            W($"3 0 obj\n<< /Type /Font /Subtype /Type3 /FontBBox [-100 -250 1100 1000] /FontMatrix [0.001 0 0 0.001 0 0] /CharProcs {cpId} 0 R /Encoding {encId} 0 R /FirstChar 1 /LastChar {_chars.Count} /Widths [{string.Join(" ", ws)}] >>\nendobj\n");
        }
        else { offsets[3] = offsets[4]; }

        var pageIds = new List<int>();
        foreach (var sb in _pages)
        {
            int cId = AddStream(enc.GetBytes(sb.ToString()));
            pageIds.Add(AddObj($"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {_pageW:F2} {_pageH:F2}] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents {cId} 0 R >>"));
        }

        int outId = 0;
        if (_bookmarks.Count > 0)
        {
            outId = AddObj("<< /Type /Outlines >>");
            var bmIds = Enumerable.Range(offsets.Count, _bookmarks.Count).ToList();
            for (int i = 0; i < _bookmarks.Count; i++)
            {
                int pId = pageIds[Math.Clamp(_bookmarks[i].pageIndex - 1, 0, pageIds.Count - 1)];
                string prev = i > 0 ? $"/Prev {bmIds[i - 1]} 0 R " : "", next = i < _bookmarks.Count - 1 ? $"/Next {bmIds[i + 1]} 0 R " : "";
                byte[] tb = Encoding.BigEndianUnicode.GetBytes(_bookmarks[i].title);
                string hexT = "FEFF" + string.Concat(tb.Select(x => x.ToString("X2")));
                AddObj($"<< /Title <{hexT}> /Parent {outId} 0 R {prev}{next}/Dest [{pId} 0 R /Fit] >>");
            }
            offsets[outId] = outBytes.Count;
            W($"{outId} 0 obj\n<< /Type /Outlines /First {bmIds[0]} 0 R /Last {bmIds[^1]} 0 R /Count {_bookmarks.Count} >>\nendobj\n");
        }

        offsets[1] = outBytes.Count;
        W($"1 0 obj\n<< /Type /Catalog /Pages 2 0 R{(outId > 0 ? $" /Outlines {outId} 0 R /PageMode /UseOutlines" : "")} >>\nendobj\n");
        offsets[2] = outBytes.Count;
        W($"2 0 obj\n<< /Type /Pages /Kids [{string.Join(" ", pageIds.Select(id => $"{id} 0 R"))}] /Count {pageIds.Count} >>\nendobj\n");

        long xref = outBytes.Count;
        W("x" + $"ref\n0 {offsets.Count}\n0000000000 65535 f \n");
        for (int i = 1; i < offsets.Count; i++) W($"{offsets[i]:D10} 00000 n \n");
        W($"trailer\n<< /Size {offsets.Count} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n");
        File.WriteAllBytes(outPath, outBytes.ToArray());
    }
}
