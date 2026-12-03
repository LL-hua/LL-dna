using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;

namespace LLexcel;

public class FrameBox { public double MinX, MinY, MaxX, MaxY; public double Width => MaxX - MinX; public double Height => MaxY - MinY; }

public static class BatchPlotHelper
{
    public static bool IsPdfPlotter(string plotterName) =>
        !string.IsNullOrWhiteSpace(plotterName) && plotterName.IndexOf("PDF", StringComparison.OrdinalIgnoreCase) >= 0;

    public static List<FrameBox> ExtractFrames(IEnumerable<dynamic> entities, string? filterLayer, bool leftToRightFirst)
    {
        var raw = new List<FrameBox>();
        foreach (dynamic ent in entities)
        {
            try
            {
                if (!string.IsNullOrEmpty(filterLayer) && !string.Equals((string)ent.Layer, filterLayer, StringComparison.OrdinalIgnoreCase)) continue;
                string obj = (string)ent.ObjectName;
                if (obj != "AcDbPolyline" && obj != "AcDb2dPolyline" && obj != "AcDb3dPolyline" && obj != "AcDbBlockReference") continue;
                dynamic minPt = null!, maxPt = null!;
                ent.GetBoundingBox(out minPt, out maxPt);
                double[] p1 = (double[])minPt, p2 = (double[])maxPt;
                if (p2[0] - p1[0] > 1.0 && p2[1] - p1[1] > 1.0)
                    raw.Add(new FrameBox { MinX = p1[0], MinY = p1[1], MaxX = p2[0], MaxY = p2[1] });
            }
            catch { }
        }
        var outer = new List<FrameBox>();
        for (int i = 0; i < raw.Count; i++)
        {
            var a = raw[i];
            bool inside = raw.Where((b, j) => i != j && b.MinX <= a.MinX + 0.05 && b.MaxX >= a.MaxX - 0.05 && b.MinY <= a.MinY + 0.05 && b.MaxY >= a.MaxY - 0.05 && (b.Width * b.Height > a.Width * a.Height + 0.1)).Any();
            if (!inside) outer.Add(a);
        }
        if (outer.Count <= 1) return outer;
        double avgH = outer.Average(f => f.Height), avgW = outer.Average(f => f.Width);
        return leftToRightFirst
            ? outer.OrderBy(f => Math.Round(-f.MaxY / Math.Max(1.0, avgH * 0.6))).ThenBy(f => f.MinX).ToList()
            : outer.OrderBy(f => Math.Round(f.MinX / Math.Max(1.0, avgW * 0.6))).ThenByDescending(f => f.MaxY).ToList();
    }

    public static int PlotWithCurrentSettings(dynamic doc, List<FrameBox> frames, string currentPlotter, string? mergedPdfPath, CancellationToken token)
    {
        dynamic layout = doc.ActiveLayout;
        try { doc.SetVariable("BACKGROUNDPLOT", 0); } catch { }
        layout.PlotType = 4; layout.CenterPlot = true; layout.UseStandardScale = true; layout.StandardScale = 0;
        bool isPdf = IsPdfPlotter(currentPlotter) && !string.IsNullOrWhiteSpace(mergedPdfPath);
        string tempDir = Path.Combine(Path.GetTempPath(), "LL_Plot_" + Guid.NewGuid().ToString("N"));
        if (isPdf) Directory.CreateDirectory(tempDir);
        var tempPdfs = new List<string>();
        int plotted = 0;
        try
        {
            for (int i = 0; i < frames.Count; i++)
            {
                if (token.IsCancellationRequested) break;
                var f = frames[i];
                layout.SetWindowToPlot(new double[] { f.MinX, f.MinY }, new double[] { f.MaxX, f.MaxY });
                if (isPdf) { string p = Path.Combine(tempDir, $"p_{i:D4}.pdf"); doc.Plot.PlotToFile(p, currentPlotter); if (File.Exists(p)) { tempPdfs.Add(p); plotted++; } }
                else { doc.Plot.PlotToDevice(); plotted++; }
            }
            if (isPdf && tempPdfs.Count > 0 && !token.IsCancellationRequested) PurePdfMerger.Merge(tempPdfs, mergedPdfPath!);
        }
        finally { if (Directory.Exists(tempDir)) try { Directory.Delete(tempDir, true); } catch { } }
        return plotted;
    }
}

public static class PurePdfMerger
{
    public static void Merge(List<string> pdfFiles, string outFile)
    {
        var enc = Encoding.GetEncoding("ISO-8859-1");
        var outBytes = new List<byte>();
        void W(string s) => outBytes.AddRange(enc.GetBytes(s));
        W("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");
        var offsets = new List<long> { 0, 0, 0 };
        int nextObjId = 3;
        var pageObjIds = new List<int>();
        foreach (var file in pdfFiles)
        {
            byte[] raw = File.ReadAllBytes(file);
            string text = enc.GetString(raw);
            var objMap = new Dictionary<int, int>();
            var matches = Regex.Matches(text, @"(\d+)\s+0\s+obj\b");
            foreach (Match m in matches) { int oldId = int.Parse(m.Groups[1].Value); if (!objMap.ContainsKey(oldId)) objMap[oldId] = nextObjId++; }
            foreach (Match m in matches)
            {
                int oldId = int.Parse(m.Groups[1].Value), newId = objMap[oldId], bodyStart = m.Index + m.Length;
                int endObj = text.IndexOf("endobj", bodyStart, StringComparison.Ordinal);
                if (endObj < 0) continue;
                byte[] body = new byte[endObj - bodyStart]; Array.Copy(raw, bodyStart, body, 0, body.Length);
                string bodyStr = enc.GetString(body);
                if (Regex.IsMatch(bodyStr, @"/Type\s*/Catalog\b") || Regex.IsMatch(bodyStr, @"/Type\s*/Pages\b")) continue;
                bool isPage = Regex.IsMatch(bodyStr, @"/Type\s*/Page\b") && !Regex.IsMatch(bodyStr, @"/Type\s*/Pages\b");
                int streamIdx = bodyStr.IndexOf("stream", StringComparison.Ordinal);
                string dictPart = streamIdx >= 0 ? bodyStr.Substring(0, streamIdx) : bodyStr;
                dictPart = Regex.Replace(dictPart, @"(\d+)\s+0\s+R\b", rm => objMap.TryGetValue(int.Parse(rm.Groups[1].Value), out int mp) ? $"{mp} 0 R" : rm.Value);
                if (isPage) { dictPart = Regex.Replace(dictPart, @"/Parent\s+\d+\s+0\s+R", "/Parent 2 0 R"); pageObjIds.Add(newId); }
                while (offsets.Count <= newId) offsets.Add(0);
                offsets[newId] = outBytes.Count;
                W($"{newId} 0 obj{dictPart}");
                if (streamIdx >= 0) { byte[] tail = new byte[body.Length - streamIdx]; Array.Copy(body, streamIdx, tail, 0, tail.Length); outBytes.AddRange(tail); }
                W("endobj\n");
            }
        }
        offsets[1] = outBytes.Count; W("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        offsets[2] = outBytes.Count; W($"2 0 obj\n<< /Type /Pages /Kids [ {string.Join(" ", pageObjIds.Select(id => $"{id} 0 R"))} ] /Count {pageObjIds.Count} >>\nendobj\n");
        long xrefPos = outBytes.Count; W("x" + $"ref\n0 {offsets.Count}\n0000000000 65535 f \n");
        for (int i = 1; i < offsets.Count; i++) W($"{offsets[i]:D10} 00000 n \n");
        W($"trailer\n<< /Size {offsets.Count} /Root 1 0 R >>\nstartxref\n{xrefPos}\n%%EOF\n");
        File.WriteAllBytes(outFile, outBytes.ToArray());
    }
}

public class BatchPlotForm : Form
{
    public bool PickInCad { get; private set; } = true;
    public string SelectedLayer { get; private set; } = "HDM_图框";
    public bool LeftToRightFirst { get; private set; } = true;
    private readonly RadioButton _rbPick, _rbLayer, _rbOrderZ, _rbOrderN;
    private readonly ComboBox _cmbLayer;

    public BatchPlotForm(List<string> layers, string currentPlotter, string currentPaper)
    {
        bool isPdf = BatchPlotHelper.IsPdfPlotter(currentPlotter);
        Text = "AutoCAD 图框批量打印 (沿用当前打印设置)";
        Size = new Size(465, 285); StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.FixedDialog; MaximizeBox = false; MinimizeBox = false;
        Font = new Font("Microsoft YaHei UI", 9.5F);
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(14), ColumnCount = 2, RowCount = 5 };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
        layout.Controls.Add(new Label { Text = "当前设备：", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 4, 8, 4) }, 0, 0);
        string hint = isPdf ? " [自动合并为单个多页PDF]" : " [直接发送到实体打印机]";
        layout.Controls.Add(new Label { Text = $"{currentPlotter} ({currentPaper}){hint}", AutoSize = true, ForeColor = isPdf ? Color.FromArgb(180, 50, 45) : Color.FromArgb(16, 124, 65), Anchor = AnchorStyles.Left, Margin = new Padding(0, 4, 0, 4) }, 1, 0);
        var p1 = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true };
        _rbPick = new RadioButton { Text = "在 AutoCAD 中鼠标框选图框", Checked = true, AutoSize = true };
        _rbLayer = new RadioButton { Text = "按图层全图识别", AutoSize = true, Margin = new Padding(10, 0, 0, 0) };
        p1.Controls.AddRange(new Control[] { _rbPick, _rbLayer });
        layout.Controls.Add(new Label { Text = "选择方式：", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 8, 6) }, 0, 1); layout.Controls.Add(p1, 1, 1);
        layout.Controls.Add(new Label { Text = "图框图层：", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 8, 6) }, 0, 2);
        _cmbLayer = new ComboBox { Dock = DockStyle.Fill, Enabled = false };
        _cmbLayer.Items.AddRange(layers.ToArray()); _cmbLayer.Text = layers.Contains("HDM_图框") ? "HDM_图框" : (layers.FirstOrDefault() ?? "HDM_图框");
        _rbLayer.CheckedChanged += (_, _) => _cmbLayer.Enabled = _rbLayer.Checked;
        layout.Controls.Add(_cmbLayer, 1, 2);
        var p2 = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true };
        _rbOrderZ = new RadioButton { Text = "先左后右、再上后下 (横排)", Checked = true, AutoSize = true };
        _rbOrderN = new RadioButton { Text = "先上后下、再左后右 (竖排)", AutoSize = true, Margin = new Padding(8, 0, 0, 0) };
        p2.Controls.AddRange(new Control[] { _rbOrderZ, _rbOrderN });
        layout.Controls.Add(new Label { Text = "打印顺序：", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 6, 8, 6) }, 0, 3); layout.Controls.Add(p2, 1, 3);
        var bp = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Padding = new Padding(0, 10, 0, 0) };
        var btnOk = new Button { Text = "开始批量打印", AutoSize = true, Padding = new Padding(14, 5, 14, 5), BackColor = Color.FromArgb(16, 124, 65), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
        var btnCancel = new Button { Text = "取消", AutoSize = true, Padding = new Padding(12, 5, 12, 5), Margin = new Padding(8, 0, 0, 0) };
        btnOk.Click += (_, _) => { PickInCad = _rbPick.Checked; SelectedLayer = _cmbLayer.Text.Trim(); LeftToRightFirst = _rbOrderZ.Checked; DialogResult = DialogResult.OK; Close(); };
        btnCancel.Click += (_, _) => { DialogResult = DialogResult.Cancel; Close(); };
        bp.Controls.AddRange(new Control[] { btnCancel, btnOk }); layout.Controls.Add(bp, 1, 4); Controls.Add(layout);
    }
}
