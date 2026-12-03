using System.IO.Compression;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace LLexcel;

public class PurePdfBuilder
{
    private readonly double _pageW; // pt (1 mm = 2.83464567 pt)
    private readonly double _pageH;
    private readonly List<StringBuilder> _pages = new();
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

    public void NewPage()
    {
        _cur = new StringBuilder();
        _cur.AppendLine("0.5 w");
        _pages.Add(_cur);
    }

    public void SetPage(int pageIndex)
    {
        while (_pages.Count < pageIndex) NewPage();
        _cur = _pages[Math.Max(0, pageIndex - 1)];
    }

    private static double MmToPt(double mm) => mm * 2.83464567;

    public void SetStrokeColor(double r, double g, double b, double lineWidthPt = 0.6)
    {
        _cur.AppendLine($"{r:F3} {g:F3} {b:F3} RG {lineWidthPt:F2} w");
    }

    public void AddLineMm(double x1Mm, double y1Mm, double x2Mm, double y2Mm)
    {
        _cur.AppendLine($"{MmToPt(x1Mm):F2} {MmToPt(y1Mm):F2} m {MmToPt(x2Mm):F2} {MmToPt(y2Mm):F2} l S");
    }

    public void AddPolylineMm(IEnumerable<(double x, double y)> pts, bool closed = false)
    {
        var arr = pts.ToList();
        if (arr.Count < 2) return;
        _cur.Append($"{MmToPt(arr[0].x):F2} {MmToPt(arr[0].y):F2} m ");
        for (int i = 1; i < arr.Count; i++)
            _cur.Append($"{MmToPt(arr[i].x):F2} {MmToPt(arr[i].y):F2} l ");
        _cur.AppendLine(closed ? "h S" : "S");
    }

    // align: 0=左对齐, 1=底居中, 2=右对齐, 4=正中心(水平+垂直居中)
    public void AddTextMm(string text, double xMm, double yMm, double hMm, double rotDeg = 0, int align = 0, double r = 0, double g = 0, double b = 0)
    {
        if (string.IsNullOrEmpty(text)) return;
        double fontPt = Math.Max(3.5, MmToPt(hMm) * 1.15);
        double estW = EstimateWidthPt(text, fontPt);
        double dx = align == 1 || align == 4 ? -estW * 0.5 : (align == 2 ? -estW : 0);
        double dy = align == 4 ? -fontPt * 0.35 : 0;

        double rad = rotDeg * Math.PI / 180.0;
        double cos = Math.Cos(rad), sin = Math.Sin(rad);
        double px = MmToPt(xMm) + dx * cos - dy * sin;
        double py = MmToPt(yMm) + dx * sin + dy * cos;

        string hex = EncodeUtf16BeHex(text);
        _cur.AppendLine($"BT /F1 {fontPt:F2} Tf 65 Tz -1.2 Tc {r:F3} {g:F3} {b:F3} rg {cos:F5} {sin:F5} {-sin:F5} {cos:F5} {px:F2} {py:F2} Tm <{hex}> Tj ET");
    }

    private static double EstimateWidthPt(string s, double fontPt)
    {
        double units = 0;
        foreach (char c in s) units += (c > 127 ? 1.0 : 0.95) * 0.60;
        return units * fontPt;
    }

    private static string EncodeUtf16BeHex(string s)
    {
        byte[] bytes = Encoding.BigEndianUnicode.GetBytes(s);
        var sb = new StringBuilder(bytes.Length * 2);
        foreach (byte b in bytes) sb.Append(b.ToString("X2"));
        return sb.ToString();
    }

    public void Save(string outPath)
    {
        var enc = Encoding.GetEncoding("ISO-8859-1");
        var outBytes = new List<byte>();
        void W(string s) => outBytes.AddRange(enc.GetBytes(s));

        W("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");
        var offsets = new List<long> { 0 };
        int AddObj(string body)
        {
            int id = offsets.Count;
            offsets.Add(outBytes.Count);
            W($"{id} 0 obj\n{body}\nendobj\n");
            return id;
        }

        // 1: Catalog, 2: Pages, 3: Font(Type0), 4: CIDFont
        offsets.Add(0); offsets.Add(0); offsets.Add(0); offsets.Add(0);

        offsets[3] = outBytes.Count;
        W("3 0 obj\n<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light /Encoding /UniGB-UCS2-H /DescendantFonts [4 0 R] >>\nendobj\n");

        offsets[4] = outBytes.Count;
        W("4 0 obj\n<< /Type /Font /Subtype /CIDFontType0 /BaseFont /STSong-Light /CIDSystemInfo << /Registry (Adobe) /Ordering (GB1) /Supplement 2 >> >>\nendobj\n");

        var pageIds = new List<int>();
        foreach (var sb in _pages)
        {
            byte[] rawData = enc.GetBytes(sb.ToString());
            using var msZ = new MemoryStream();
            using (var zs = new ZLibStream(msZ, CompressionLevel.Optimal, leaveOpen: true))
                zs.Write(rawData, 0, rawData.Length);
            byte[] streamData = msZ.ToArray();

            int contentId = offsets.Count;
            offsets.Add(outBytes.Count);
            W($"{contentId} 0 obj\n<< /Filter /FlateDecode /Length {streamData.Length} >>\nstream\n");
            outBytes.AddRange(streamData);
            W("\nendstream\nendobj\n");

            int pageId = AddObj($"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {_pageW:F2} {_pageH:F2}] /Resources << /Font << /F1 3 0 R >> >> /Contents {contentId} 0 R >>");
            pageIds.Add(pageId);
        }

        offsets[1] = outBytes.Count;
        W("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");

        offsets[2] = outBytes.Count;
        string kids = string.Join(" ", pageIds.Select(id => $"{id} 0 R"));
        W($"2 0 obj\n<< /Type /Pages /Kids [{kids}] /Count {pageIds.Count} >>\nendobj\n");

        long xrefPos = outBytes.Count;
        W("x" + $"ref\n0 {offsets.Count}\n0000000000 65535 f \n");
        for (int i = 1; i < offsets.Count; i++)
            W($"{offsets[i]:D10} 00000 n \n");
        W($"trailer\n<< /Size {offsets.Count} /Root 1 0 R >>\nstartxref\n{xrefPos}\n%%EOF\n");
        File.WriteAllBytes(outPath, outBytes.ToArray());
    }
}
