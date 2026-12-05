using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace LLexcel;

public sealed class ShxFontTool
{
    private readonly Dictionary<int, List<List<(double x, double y)>>> _glyphs = new();
    private static readonly Lazy<Encoding> _gb2312 = new(() =>
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        return Encoding.GetEncoding("GB2312");
    });

    public int GlyphCount => _glyphs.Count;

    public ShxFontTool(params string[] paths)
    {
        foreach (var p in paths)
        {
            if (string.IsNullOrWhiteSpace(p) || !File.Exists(p)) continue;
            try { ParseShxData(File.ReadAllBytes(p)); } catch { }
        }
    }

    public static ShxFontTool? TryLoad()
    {
        var dirs = new[] { AppDomain.CurrentDomain.BaseDirectory, Directory.GetCurrentDirectory(), "/storage/BA73-022B/pdf_test" };
        var files = new List<string>();
        foreach (var d in dirs.Distinct())
        {
            if (!Directory.Exists(d)) continue;
            foreach (var f in Directory.GetFiles(d, "*.shx", SearchOption.TopDirectoryOnly))
                files.Add(f);
            foreach (var f in Directory.GetFiles(d, "*.SHX", SearchOption.TopDirectoryOnly))
                if (!files.Contains(f)) files.Add(f);
        }
        if (files.Count == 0) return null;
        var tool = new ShxFontTool(files.ToArray());
        return tool.GlyphCount >= 16 ? tool : null;
    }

    internal void ParseShxData(byte[] data)
    {
        var indexed = ParseIndexTable(data);
        if (indexed.Count >= 16)
        {
            foreach (var kv in indexed) _glyphs.TryAdd(kv.Key, kv.Value);
            return;
        }
        for (int off = 24; off + 8 <= data.Length; off++)
        {
            int code = U16LE(data, off), len = U16LE(data, off + 2);
            long dataOff = U32LE(data, off + 4);
            if (IsValidGbCode(code) && len >= 4 && len <= 4096 && dataOff >= 24 && dataOff + len <= data.Length)
            {
                var polys = DecodeStrokes(data, (int)dataOff, len);
                if (polys.Count > 0) _glyphs.TryAdd(code, polys);
            }
        }
    }

    private static Dictionary<int, List<List<(double x, double y)>>> ParseIndexTable(byte[] data)
    {
        var best = new Dictionary<int, List<List<(double x, double y)>>>();
        if (data.Length < 32) return best;
        foreach (int countOff in new[] { 18, 20, 22, 24, 26 })
        {
            if (countOff + 4 > data.Length) continue;
            int count = U16LE(data, countOff);
            if (count <= 0 || count > 20000) continue;
            foreach (int tableStart in new[] { countOff + 2, countOff + 4, 24, 26, 28 })
            {
                long tableEnd = tableStart + count * 8L;
                if (tableStart < 16 || tableEnd > data.Length) continue;
                var cand = new Dictionary<int, List<List<(double x, double y)>>>();
                for (int idx = 0; idx < count; idx++)
                {
                    int off = tableStart + idx * 8;
                    int code = U16LE(data, off), len = U16LE(data, off + 2);
                    long dataOff = U32LE(data, off + 4);
                    if (IsValidGbCode(code) && len >= 4 && len <= 4096 && dataOff >= tableEnd && dataOff + len <= data.Length)
                    {
                        var polys = DecodeStrokes(data, (int)dataOff, len);
                        if (polys.Count > 0) cand[code] = polys;
                    }
                }
                if (cand.Count > best.Count) best = cand;
            }
        }
        return best;
    }

    private static bool IsValidGbCode(int code) { int hi = (code >> 8) & 0xFF, lo = code & 0xFF; return hi >= 0xA1 && hi <= 0xFE && lo >= 0xA1 && lo <= 0xFE; }
    private static int U16LE(byte[] b, int off) => b[off] | (b[off + 1] << 8);
    private static long U32LE(byte[] b, int off) => (long)b[off] | ((long)b[off + 1] << 8) | ((long)b[off + 2] << 16) | ((long)b[off + 3] << 24);
    private static bool IsReasonable(int x, int y) => x >= -512 && x <= 512 && y >= -512 && y <= 512;

    private static List<List<(double x, double y)>> DecodeStrokes(byte[] data, int start, int len)
    {
        int end = start + len, i = Math.Min(start + 2, end), x = 0, y = 0;
        var polys = new List<List<(double x, double y)>>();
        var cur = new List<(double x, double y)>();
        while (i + 1 < end)
        {
            int op1 = data[i], op2 = data[i + 1];
            if (op1 == 0x00 && op2 == 0x00) { if (cur.Count > 0) { polys.Add(cur); cur = new(); } i += 2; }
            else if (op1 == 0x02 && op2 == 0x08 && i + 3 < end)
            {
                if (cur.Count > 0) { polys.Add(cur); cur = new(); }
                int nx = x + (sbyte)data[i + 2], ny = y + (sbyte)data[i + 3];
                if (!IsReasonable(nx, ny)) return new();
                x = nx; y = ny; cur.Add((x, y)); i += 4;
            }
            else if (op1 == 0x01 && op2 == 0x08 && i + 3 < end)
            {
                if (cur.Count == 0) cur.Add((x, y));
                int nx = x + (sbyte)data[i + 2], ny = y + (sbyte)data[i + 3];
                if (!IsReasonable(nx, ny)) return new();
                x = nx; y = ny; cur.Add((x, y)); i += 4;
            }
            else if ((op1 == 0x01 || op1 == 0x02) && op2 == 0x09)
            {
                bool draw = op1 == 0x01;
                if (!draw && cur.Count > 0) { polys.Add(cur); cur = new(); }
                if (draw && cur.Count == 0) cur.Add((x, y));
                i += 2;
                while (i + 1 < end)
                {
                    if (data[i] == 0x00 && data[i + 1] == 0x00) { i += 2; break; }
                    int nx = x + (sbyte)data[i], ny = y + (sbyte)data[i + 1];
                    if (!IsReasonable(nx, ny)) return new();
                    x = nx; y = ny;
                    if (draw) cur.Add((x, y));
                    i += 2;
                }
                if (!draw) cur.Add((x, y));
            }
            else if (op1 == 0x0E) i += (op2 == 0x08 && i + 3 < end) ? 4 : 2;
            else i += 1;
        }
        if (cur.Count > 0) polys.Add(cur);
        polys.RemoveAll(pl => pl.Count < 2);
        return polys;
    }
    public List<List<(double x, double y)>> GetGlyphPolylines(char ch)
    {
        if (ch == '：') return AsciiGlyph(':');
        if (ch == '，') return AsciiGlyph(',');
        if (ch == '．') return AsciiGlyph('.');
        if (ch == '（') return AsciiGlyph('(');
        if (ch == '）') return AsciiGlyph(')');
        if (ch < 128) return AsciiGlyph(ch);
        try
        {
            byte[] gb = _gb2312.Value.GetBytes(ch.ToString());
            if (gb.Length >= 2)
            {
                int b0 = gb[0], b1 = gb[1];
                if (_glyphs.TryGetValue((b0 << 8) | b1, out var g1)) return g1;
                if (_glyphs.TryGetValue((b1 << 8) | b0, out var g2)) return g2;
            }
        }
        catch { }
        return new();
    }

    public double AdvEm(char ch)
    {
        if (char.IsWhiteSpace(ch)) return 0.45;
        var polys = GetGlyphPolylines(ch);
        if (polys.Count == 0) return ch > 127 ? 1.0 : 0.55;
        double minX = double.MaxValue, maxX = double.MinValue;
        foreach (var pl in polys) foreach (var p in pl) { minX = Math.Min(minX, p.x); maxX = Math.Max(maxX, p.x); }
        double gw = (ch is '.' or ',' or ':' or '：' or '，' or '．') ? Math.Max(12.0, maxX - minX) : Math.Max(24.0, maxX - minX);
        double pad = (ch is '.' or ',' or '．' or '，') ? 10.0 : 20.0;
        return (gw + pad) / 92.0;
    }

    public (string proc, int w) GlyphProc(char ch)
    {
        int w = (int)Math.Round(AdvEm(ch) * 1000.0);
        var polys = GetGlyphPolylines(ch);
        if (polys.Count == 0) return ($"{w} 0 d0", w);
        double gMinX = double.MaxValue, gMinY = double.MaxValue;
        foreach (var pl in polys) foreach (var p in pl) { gMinX = Math.Min(gMinX, p.x); gMinY = Math.Min(gMinY, p.y); }
        double shiftY = (ch >= 0x4E00 && ch <= 0x9FA5 && gMinY < -12.0) ? (-10.0 - gMinY) : 0.0;
        double sc = 1000.0 / 92.0;
        var sb = new StringBuilder($"{w} 0 d0 48 w 1 J 1 j ");
        foreach (var pl in polys)
        {
            if (pl.Count < 2) continue;
            sb.Append($"{(pl[0].x - gMinX) * sc:F1} {(pl[0].y + shiftY) * sc:F1} m ");
            for (int i = 1; i < pl.Count; i++)
                sb.Append($"{(pl[i].x - gMinX) * sc:F1} {(pl[i].y + shiftY) * sc:F1} l ");
            sb.Append("S ");
        }
        return (sb.ToString(), w);
    }

    private static List<(double x, double y)> P(params double[] c)
    {
        var list = new List<(double, double)>(c.Length / 2);
        for (int i = 0; i + 1 < c.Length; i += 2) list.Add((c[i], c[i + 1]));
        return list;
    }

    private static List<List<(double x, double y)>> AsciiGlyph(char ch) => ch switch
    {
        'A' => new() { P(0,0, 28,92, 56,0), P(11,34, 45,34) },
        'B' => new() { P(0,0, 0,92, 44,92, 54,80, 54,56, 44,46, 0,46), P(44,46, 56,36, 56,10, 44,0, 0,0) },
        'C' => new() { P(54,80, 42,92, 12,92, 0,80, 0,12, 12,0, 42,0, 54,12) },
        'D' => new() { P(0,0, 0,92, 40,92, 54,78, 54,14, 40,0, 0,0) },
        'E' => new() { P(52,92, 0,92, 0,0, 52,0), P(0,46, 38,46) },
        'F' => new() { P(52,92, 0,92, 0,0), P(0,46, 38,46) },
        'G' => new() { P(54,80, 42,92, 12,92, 0,80, 0,12, 12,0, 42,0, 54,12, 54,42, 30,42) },
        'H' => new() { P(0,0, 0,92), P(54,0, 54,92), P(0,46, 54,46) },
        'I' => new() { P(8,92, 40,92), P(24,92, 24,0), P(8,0, 40,0) },
        'J' => new() { P(14,92, 50,92, 50,14, 36,0, 12,0, 0,14) },
        'K' => new() { P(0,0, 0,92), P(52,92, 0,46, 54,0) },
        'L' => new() { P(0,92, 0,0, 52,0) },
        'M' => new() { P(0,0, 0,92, 28,42, 56,92, 56,0) },
        'N' => new() { P(0,0, 0,92, 54,0, 54,92) },
        'O' => new() { P(12,92, 42,92, 54,80, 54,12, 42,0, 12,0, 0,12, 0,80, 12,92) },
        'P' => new() { P(0,0, 0,92, 44,92, 54,80, 54,54, 44,42, 0,42) },
        'Q' => new() { P(12,92, 42,92, 54,80, 54,16, 42,4, 12,4, 0,16, 0,80, 12,92), P(32,26, 56,-4) },
        'R' => new() { P(0,0, 0,92, 44,92, 54,80, 54,54, 44,44, 0,44), P(32,44, 54,0) },
        'S' => new() { P(52,82, 42,92, 10,92, 0,82, 0,56, 10,46, 44,46, 54,36, 54,10, 44,0, 10,0, 0,10) },
        'T' => new() { P(0,92, 56,92), P(28,92, 28,0) },
        'U' => new() { P(0,92, 0,12, 12,0, 42,0, 54,12, 54,92) },
        'V' => new() { P(0,92, 28,0, 56,92) },
        'W' => new() { P(0,92, 14,0, 28,52, 42,0, 56,92) },
        'X' => new() { P(0,92, 54,0), P(54,92, 0,0) },
        'Y' => new() { P(0,92, 28,46, 56,92), P(28,46, 28,0) },
        'Z' => new() { P(0,92, 54,92, 0,0, 54,0) },
        'a' => new() { P(48,56, 38,64, 12,64, 0,52, 0,12, 12,0, 38,0, 48,10), P(48,64, 48,0) },
        'b' => new() { P(0,92, 0,0), P(0,54, 10,64, 38,64, 48,54, 48,10, 38,0, 10,0, 0,10) },
        'c' => new() { P(48,54, 38,64, 12,64, 0,52, 0,12, 12,0, 38,0, 48,10) },
        'd' => new() { P(48,92, 48,0), P(48,54, 38,64, 12,64, 0,54, 0,10, 12,0, 38,0, 48,10) },
        'e' => new() { P(0,32, 48,32, 48,52, 38,64, 12,64, 0,52, 0,12, 12,0, 40,0, 48,8) },
        'f' => new() { P(42,92, 28,92, 18,82, 18,0), P(4,58, 38,58) },
        'g' => new() { P(48,54, 38,64, 12,64, 0,54, 0,32, 12,22, 38,22, 48,32, 48,64, 48,-14, 36,-24, 12,-24, 4,-18) },
        'h' => new() { P(0,92, 0,0), P(0,46, 12,64, 38,64, 48,52, 48,0) },
        'i' => new() { P(22,64, 22,0), P(22,86, 22,90) },
        'j' => new() { P(28,64, 28,-14, 18,-24, 6,-24), P(28,86, 28,90) },
        'k' => new() { P(0,92, 0,0), P(46,64, 0,26, 48,0) },
        'l' => new() { P(18,92, 18,8, 26,0, 34,0) },
        'm' => new() { P(0,0, 0,64), P(0,52, 10,64, 22,64, 30,52, 30,0), P(30,52, 40,64, 50,64, 58,52, 58,0) },
        'n' => new() { P(0,0, 0,64), P(0,50, 12,64, 38,64, 48,52, 48,0) },
        'o' => new() { P(12,64, 38,64, 48,52, 48,12, 38,0, 12,0, 0,12, 0,52, 12,64) },
        'p' => new() { P(0,-24, 0,64), P(0,54, 10,64, 38,64, 48,54, 48,10, 38,0, 10,0, 0,10) },
        'q' => new() { P(48,-24, 48,64), P(48,54, 38,64, 12,64, 0,54, 0,10, 12,0, 38,0, 48,10) },
        'r' => new() { P(0,0, 0,64), P(0,46, 14,64, 36,64, 44,56) },
        's' => new() { P(46,56, 38,64, 10,64, 0,56, 0,40, 10,32, 38,32, 48,24, 48,8, 38,0, 10,0, 0,8) },
        't' => new() { P(18,86, 18,8, 26,0, 38,0), P(4,64, 34,64) },
        'u' => new() { P(0,64, 0,10, 10,0, 36,0, 48,12, 48,64) },
        'v' => new() { P(0,64, 24,0, 48,64) },
        'w' => new() { P(0,64, 12,0, 24,42, 36,0, 48,64) },
        'x' => new() { P(0,64, 46,0), P(46,64, 0,0) },
        'y' => new() { P(0,64, 24,0, 48,64, 16,-18, 6,-24) },
        'z' => new() { P(0,64, 46,64, 0,0, 46,0) },
        '0' => new() { P(12,92, 42,92, 54,80, 54,12, 42,0, 12,0, 0,12, 0,80, 12,92), P(6,6, 48,86) },
        '1' => new() { P(12,74, 28,92, 28,0) },
        '2' => new() { P(0,80, 12,92, 42,92, 54,80, 54,54, 0,12, 0,0, 56,0) },
        '3' => new() { P(0,82, 10,92, 42,92, 54,80, 54,56, 42,46, 18,46, 42,46, 54,36, 54,12, 42,0, 10,0, 0,10) },
        '4' => new() { P(42,0, 42,92, 0,28, 56,28) },
        '5' => new() { P(52,92, 4,92, 4,50, 42,50, 54,38, 54,12, 42,0, 6,0, 0,8) },
        '6' => new() { P(50,82, 40,92, 12,92, 0,80, 0,12, 12,0, 42,0, 54,12, 54,38, 42,48, 0,48) },
        '7' => new() { P(0,92, 54,92, 18,0) },
        '8' => new() { P(12,46, 0,56, 0,80, 12,92, 42,92, 54,80, 54,56, 42,46, 12,46, 0,36, 0,12, 12,0, 42,0, 54,12, 54,36, 42,46) },
        '9' => new() { P(54,44, 12,44, 0,54, 0,80, 12,92, 42,92, 54,80, 54,12, 42,0, 10,0, 0,8) },
        '-' => new() { P(8,46, 46,46) },
        '_' => new() { P(2,-4, 52,-4) },
        '+' => new() { P(8,46, 46,46), P(27,27, 27,65) },
        '=' => new() { P(8,32, 46,32), P(8,58, 46,58) },
        '/' => new() { P(4,0, 50,92) },
        '(' => new() { P(34,96, 16,76, 16,16, 34,-4) },
        ')' => new() { P(16,96, 34,76, 34,16, 16,-4) },
        '.' => new() { P(14,0, 22,0, 22,8, 14,8, 14,0) },
        ',' => new() { P(18,6, 24,6, 24,0, 14,-14) },
        ':' => new() { P(16,12, 24,12, 24,20, 16,20, 16,12), P(16,56, 24,56, 24,64, 16,64, 16,56) },
        '%' => new() { P(6,0, 48,92), P(6,72, 16,72, 16,84, 6,84, 6,72), P(38,8, 48,8, 48,20, 38,20, 38,8) },
        _ => new()
    };
}
