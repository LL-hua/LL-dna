using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace LLexcel;

public sealed class MiniTtfSubset
{
    private readonly byte[] _d;
    private readonly int _upm, _locFmt, _glyf, _loca, _hmtx, _nMetrics;
    private readonly Dictionary<int, int> _cmap = new();

    private MiniTtfSubset(byte[] d, int off)
    {
        _d = d;
        int n = U16(off + 4), head = 0, cmap = 0;
        for (int i = 0; i < n; i++)
        {
            int r = off + 12 + i * 16, tOff = (int)U32(r + 8);
            string tag = Encoding.ASCII.GetString(d, r, 4);
            if (tag == "head") head = tOff;
            else if (tag == "loca") _loca = tOff;
            else if (tag == "glyf") _glyf = tOff;
            else if (tag == "cmap") cmap = tOff;
            else if (tag == "hmtx") _hmtx = tOff;
            else if (tag == "hhea") _nMetrics = U16(tOff + 34);
        }
        if (head == 0 || _glyf == 0 || cmap == 0) throw new Exception();
        _upm = U16(head + 18);
        _locFmt = I16(head + 50);

        int sub = U16(cmap + 2), best = 0, fmt = 0;
        for (int i = 0; i < sub; i++)
        {
            int r = cmap + 4 + i * 8, sOff = cmap + (int)U32(r + 4), f = U16(sOff);
            if (f == 12) { best = sOff; fmt = 12; break; }
            if (f == 4) { best = sOff; fmt = 4; }
        }
        if (fmt == 4)
        {
            int sc = U16(best + 6) / 2, ec = best + 14, stc = ec + sc * 2 + 2, idd = stc + sc * 2, idr = idd + sc * 2;
            for (int i = 0; i < sc; i++)
            {
                int e = U16(ec + i * 2), s = U16(stc + i * 2), dl = I16(idd + i * 2), ro = U16(idr + i * 2);
                if (s == 0xFFFF) break;
                for (int c = s; c <= e; c++)
                {
                    int g = ro == 0 ? (c + dl) & 0xFFFF : U16(idr + i * 2 + ro + (c - s) * 2);
                    if (g != 0) _cmap[c] = g;
                }
            }
        }
        else if (fmt == 12)
        {
            int ng = (int)U32(best + 12);
            for (int i = 0; i < ng; i++)
            {
                int g = best + 16 + i * 12, s = (int)U32(g), e = (int)U32(g + 4), sg = (int)U32(g + 8);
                for (int c = s; c <= e && c <= 0xFFFF; c++) _cmap[c] = sg + (c - s);
            }
        }
    }

    public static MiniTtfSubset? Load()
    {
        foreach (var p in new[] { @"C:\Windows\Fonts\simhei.ttf", @"C:\Windows\Fonts\msyh.ttc", @"C:\Windows\Fonts\simsun.ttc", "/system/fonts/MiSansVF.ttf", "/system/fonts/DroidSansFallback.ttf" })
        {
            if (!File.Exists(p)) continue;
            try
            {
                byte[] b = File.ReadAllBytes(p);
                if (Encoding.ASCII.GetString(b, 0, 4) == "ttcf")
                {
                    int cnt = (int)((b[8] << 24) | (b[9] << 16) | (b[10] << 8) | b[11]);
                    for (int i = 0; i < cnt; i++)
                    {
                        try
                        {
                            var f = new MiniTtfSubset(b, (int)((b[12 + i * 4] << 24) | (b[13 + i * 4] << 16) | (b[14 + i * 4] << 8) | b[15 + i * 4]));
                            if (f._cmap.ContainsKey('填')) return f;
                        }
                        catch { }
                    }
                }
                else
                {
                    var f = new MiniTtfSubset(b, 0);
                    if (f._cmap.ContainsKey('填')) return f;
                }
            }
            catch { }
        }
        return null;
    }

    private ushort U16(int o) => (ushort)((_d[o] << 8) | _d[o + 1]);
    private short I16(int o) => (short)((_d[o] << 8) | _d[o + 1]);
    private uint U32(int o) => (uint)((_d[o] << 24) | (_d[o + 1] << 16) | (_d[o + 2] << 8) | _d[o + 3]);

    public double AdvEm(char c) => _cmap.TryGetValue(c, out int g) ? (double)U16(_hmtx + Math.Min(g, _nMetrics - 1) * 4) / _upm : (c > 127 ? 1.0 : 0.52);

    public (string proc, int w) GlyphProc(char c)
    {
        int w = (int)Math.Round(AdvEm(c) * 1000);
        if (!_cmap.TryGetValue(c, out int g)) return ($"{w} 0 d0", w);
        int o0 = _locFmt == 0 ? U16(_loca + g * 2) * 2 : (int)U32(_loca + g * 4);
        int o1 = _locFmt == 0 ? U16(_loca + (g + 1) * 2) * 2 : (int)U32(_loca + (g + 1) * 4);
        if (o1 <= o0) return ($"{w} 0 d0", w);
        var sb = new StringBuilder($"{w} 0 d0 ");
        DrawGlyf(sb, _glyf + o0, 1, 0, 0, 1, 0, 0);
        return (sb.Append("f*").ToString(), w);
    }

    private void DrawGlyf(StringBuilder sb, int o, double a, double b, double c, double d, double dx, double dy)
    {
        short nc = I16(o);
        double sc = 1000.0 / _upm;
        double Tx(double x, double y) => (a * x + c * y + dx) * sc;
        double Ty(double x, double y) => (b * x + d * y + dy) * sc;

        if (nc > 0)
        {
            int p = o + 10;
            int[] ep = new int[nc];
            for (int i = 0; i < nc; i++) { ep[i] = U16(p); p += 2; }
            int np = ep[^1] + 1;
            p += 2 + U16(p);

            byte[] fl = new byte[np];
            for (int i = 0; i < np; i++)
            {
                byte f = _d[p++];
                fl[i] = f;
                if ((f & 8) != 0)
                {
                    int r = _d[p++];
                    while (r-- > 0 && i + 1 < np) fl[++i] = f;
                }
            }

            int[] xs = new int[np], ys = new int[np];
            int cx = 0, cy = 0;
            for (int i = 0; i < np; i++)
            {
                byte f = fl[i];
                if ((f & 2) != 0) cx += (f & 16) != 0 ? _d[p++] : -_d[p++];
                else if ((f & 16) == 0) { cx += I16(p); p += 2; }
                xs[i] = cx;
            }
            for (int i = 0; i < np; i++)
            {
                byte f = fl[i];
                if ((f & 4) != 0) cy += (f & 32) != 0 ? _d[p++] : -_d[p++];
                else if ((f & 32) == 0) { cy += I16(p); p += 2; }
                ys[i] = cy;
            }

            for (int ci = 0, sp = 0; ci < nc; sp = ep[ci++] + 1)
            {
                var pts = new List<(double x, double y, bool on)>();
                for (int idx = sp; idx <= ep[ci]; idx++)
                    pts.Add((Tx(xs[idx], ys[idx]), Ty(xs[idx], ys[idx]), (fl[idx] & 1) != 0));
                if (pts.Count < 2) continue;

                var ex = new List<(double x, double y, bool on)>();
                for (int idx = 0; idx < pts.Count; idx++)
                {
                    var u = pts[idx];
                    var v = pts[(idx + 1) % pts.Count];
                    ex.Add(u);
                    if (!u.on && !v.on) ex.Add(((u.x + v.x) * 0.5, (u.y + v.y) * 0.5, true));
                }
                if (!ex[0].on)
                {
                    var last = ex[^1];
                    ex.Insert(0, last.on ? last : ((last.x + ex[0].x) * 0.5, (last.y + ex[0].y) * 0.5, true));
                }

                sb.Append($"{ex[0].x:F1} {ex[0].y:F1} m ");
                int curIdx = 1;
                while (curIdx < ex.Count)
                {
                    if (ex[curIdx].on)
                    {
                        sb.Append($"{ex[curIdx].x:F1} {ex[curIdx].y:F1} l ");
                        curIdx++;
                    }
                    else
                    {
                        var p1 = ex[curIdx];
                        var p2 = ex[(curIdx + 1) % ex.Count];
                        double x0 = ex[curIdx - 1].x, y0 = ex[curIdx - 1].y;
                        double c1x = x0 + (2.0 / 3.0) * (p1.x - x0);
                        double c1y = y0 + (2.0 / 3.0) * (p1.y - y0);
                        double c2x = p2.x + (2.0 / 3.0) * (p1.x - p2.x);
                        double c2y = p2.y + (2.0 / 3.0) * (p1.y - p2.y);
                        sb.Append($"{c1x:F1} {c1y:F1} {c2x:F1} {c2y:F1} {p2.x:F1} {p2.y:F1} c ");
                        curIdx += 2;
                    }
                }
                sb.Append("h ");
            }
        }
        else if (nc < 0)
        {
            int p = o + 10;
            while (true)
            {
                ushort fl = U16(p); p += 2;
                ushort sg = U16(p); p += 2;
                double e = 0, f = 0;
                if ((fl & 1) != 0) { if ((fl & 2) != 0) { e = I16(p); f = I16(p + 2); } p += 4; }
                else { if ((fl & 2) != 0) { e = (sbyte)_d[p]; f = (sbyte)_d[p + 1]; } p += 2; }
                double ma = 1, mb = 0, mc = 0, md = 1;
                if ((fl & 8) != 0) { ma = md = I16(p) / 16384.0; p += 2; }
                else if ((fl & 64) != 0) { ma = I16(p) / 16384.0; md = I16(p + 2) / 16384.0; p += 4; }
                else if ((fl & 128) != 0)
                {
                    ma = I16(p) / 16384.0; mb = I16(p + 2) / 16384.0;
                    mc = I16(p + 4) / 16384.0; md = I16(p + 6) / 16384.0;
                    p += 8;
                }
                int s0 = _locFmt == 0 ? U16(_loca + sg * 2) * 2 : (int)U32(_loca + sg * 4);
                int s1 = _locFmt == 0 ? U16(_loca + (sg + 1) * 2) * 2 : (int)U32(_loca + (sg + 1) * 4);
                if (s1 > s0) DrawGlyf(sb, _glyf + s0, a * ma + c * mb, b * ma + d * mb, a * mc + c * md, b * mc + d * md, a * e + c * f + dx, b * e + d * f + dy);
                if ((fl & 32) == 0) break;
            }
        }
    }
}
