using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using hengduanmian;

namespace LLexcel;

public partial class MyRibbon
{
    public void clearauth(IRibbonControl control)
    {
        AuthGuard.ClearRememberedAuth();
    }

    public void reloadhdmcache(IRibbonControl control)
    {
        ExcelAsyncUtil.QueueAsMacro(delegate
        {
            HdmProjectManager.ClearCache();
            var names = HdmProjectManager.GetAvailableProjectNames();
            string tip = names.Count > 0 ? string.Join(" | ", names) : "无 .xlsx 文件";
            ExcelToast.Show($"✅ 已清空项目缓存！可用项目: {tip}");
        });
    }

    private List<double> GetStationsFromSelectionOrColumn()
    {
        var result = new List<double>();
        try
        {
            object selObj = XlCall.Excel(XlCall.xlfSelection);
            if (selObj is ExcelReference selRef)
            {
                int rFirst = selRef.RowFirst, rLast = selRef.RowLast;
                int cFirst = selRef.ColumnFirst, cLast = selRef.ColumnLast;
                if (rLast > rFirst || cLast > cFirst)
                {
                    object raw = XlCall.Excel(XlCall.xlCoerce, selRef);
                    if (raw is object[,] mat)
                    {
                        for (int r = 0; r < mat.GetLength(0); r++)
                            for (int c = 0; c < mat.GetLength(1); c++)
                                if (TryExtractStation(mat[r, c], out double k)) result.Add(k);
                    }
                    else if (TryExtractStation(raw, out double singleK))
                        result.Add(singleK);
                }
                else
                {
                    var sheetRef = new ExcelReference(0, 65535, cFirst, cFirst, selRef.SheetId);
                    object colRaw = XlCall.Excel(XlCall.xlCoerce, sheetRef);
                    if (colRaw is object[,] colMat)
                    {
                        int rows = colMat.GetLength(0), startRow = rFirst;
                        while (startRow > 0 && TryExtractStation(colMat[startRow - 1, 0], out _)) startRow--;
                        for (int r = startRow; r < rows; r++)
                        {
                            if (TryExtractStation(colMat[r, 0], out double k)) result.Add(k);
                            else if (result.Count > 0) break;
                        }
                    }
                }
            }
        }
        catch { }

        if (result.Count == 0)
        {
            try
            {
                string projName = _hdmPaneCtrl?.Config.LastProjectName ?? "";
                if (string.IsNullOrWhiteSpace(projName))
                    projName = CollectAvailableProjects().FirstOrDefault() ?? "";
                if (!string.IsNullOrWhiteSpace(projName))
                {
                    var (pd, _) = HdmProjectManager.ResolveProjectAndRoad(projName);
                    if (pd.Kzb != null)
                        for (int i = 0; i < pd.Kzb.Length; i++)
                            if (pd.Kzb[i].Length > 0 && !double.IsNaN(pd.Kzb[i][0])) result.Add(pd.Kzb[i][0]);
                }
            }
            catch { }
        }
        return result;
    }

    private static bool TryExtractStation(object? val, out double station)
    {
        station = 0;
        if (val == null || val is ExcelEmpty || val is ExcelMissing || val is ExcelError) return false;
        if (val is double d) { station = d; return !double.IsNaN(d); }
        string s = val.ToString()?.Trim() ?? "";
        if (string.IsNullOrEmpty(s)) return false;
        if (double.TryParse(s, out double num)) { station = num; return true; }
        if (s.StartsWith("K", StringComparison.OrdinalIgnoreCase) && s.Contains('+'))
        {
            var parts = s.Substring(1).Split('+');
            if (parts.Length == 2 && double.TryParse(parts[0], out double km) && double.TryParse(parts[1], out double m))
            {
                station = km * 1000.0 + m;
                return true;
            }
        }
        return false;
    }

    private CustomTaskPane? _hdmTaskPane;
    private RoadSectionPaneControl? _hdmPaneCtrl;

    private List<string> CollectAvailableProjects()
    {
        var list = new List<string>();
        foreach (var pName in HdmProjectManager.GetAvailableProjectNames())
        {
            list.Add(pName);
            try { var (proj, _) = HdmProjectManager.ResolveProjectAndRoad(pName); foreach (var r in proj.ExtraRoads) list.Add($"{pName}-{r.Name}"); } catch { }
        }
        return list;
    }

    private void RunHdmExportFromPane(string mode, HdmPlotConfig cfg, List<double> stations)
    {
        ExcelAsyncUtil.QueueAsMacro(delegate
        {
            try
            {
                var (pd, roadName) = HdmProjectManager.ResolveProjectAndRoad(cfg.LastProjectName);
                pd.SwitchRoad(pd.GetPqxForRoad(roadName), roadName ?? "主线");
                var items = stations.Select(st => (k: st, res: pd.GetCalculatorForRoad(roadName).Compute(st))).ToList();
                string roadLabel = string.IsNullOrEmpty(roadName) ? pd.DisplayName : $"{pd.DisplayName}-{roadName}";
                string title = $"公路横断面土方量计算书 ({roadLabel})";

                if (mode is "PDF" or "DXF" or "HTML")
                {
                    using var sfd = new SaveFileDialog
                    {
                        Title = $"保存公路横断面 {mode} 文件",
                        Filter = mode == "PDF" ? "PDF 文档 (*.pdf)|*.pdf" : (mode == "DXF" ? "AutoCAD DXF (*.dxf)|*.dxf" : "交互式 HTML 网页图册 (*.html)|*.html"),
                        FileName = $"{roadLabel}_横断面.{mode.ToLowerInvariant()}"
                    };
                    if (sfd.ShowDialog() == DialogResult.OK)
                    {
                        var sw = System.Diagnostics.Stopwatch.StartNew();
                        IHdmCanvas canvas = mode == "PDF" ? new PdfCanvas(cfg.FrameMode != FrameLayoutMode.A4Landscape, cfg.ScaleDenominator) : (mode == "DXF" ? new DxfCanvas() : new SvgCanvas());
                        HdmSheetRenderer.RunExport(canvas, items, cfg, title, sfd.FileName);
                        sw.Stop();
                        ExcelToast.Show($"✅ {mode} 导出完成（共 {items.Count} 个断面，耗时 {sw.ElapsedMilliseconds}ms）");
                    }
                    return;
                }
                if (mode == "PRINT") { HdmSheetRenderer.RunExport(new PrintCanvas(cfg.ScaleDenominator), items, cfg, title); return; }

                ExecuteDrawingTask("绘制公路横断面及计算书", $"完成【{roadLabel}】共 {items.Count} 个公路断面绘制！", (ms, token) => DrawAllRoadSections(ms, items, cfg, title, token));
            }
            catch (Exception ex) { XlCall.Excel(XlCall.xlcAlert, $"操作失败：\n{ex.Message}"); }
        });
    }

    public void drawroadsections(IRibbonControl control)
    {
        ExcelAsyncUtil.QueueAsMacro(delegate
        {
            try
            {
                if (_hdmTaskPane == null)
                {
                    _hdmTaskPane = CustomTaskPaneFactory.CreateCustomTaskPane(typeof(RoadSectionPaneControl), "公路横断面出图工作台");
                    _hdmTaskPane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
                    _hdmTaskPane.Width = 455;
                    _hdmPaneCtrl = (RoadSectionPaneControl)_hdmTaskPane.ContentControl;
                    _hdmPaneCtrl.RefreshStationsRequested += GetStationsFromSelectionOrColumn;
                    _hdmPaneCtrl.ExportRequested += RunHdmExportFromPane;
                }
                _hdmTaskPane.Visible = true;
                _hdmPaneCtrl?.UpdateContext(CollectAvailableProjects(), GetStationsFromSelectionOrColumn());
            }
            catch (Exception ex) { XlCall.Excel(XlCall.xlcAlert, $"打开侧边栏失败：\n{ex.Message}"); }
        });
    }

    private void DrawAllRoadSections(dynamic ms, List<(double k, ComputeResult res)> items, HdmPlotConfig cfg, string title, System.Threading.CancellationToken token)
    {
        var canvas = new AcadComCanvas(ms, cfg);
        HdmSheetRenderer.Render(canvas, items, cfg, title, token);
        canvas.SaveOrFinish(null);
    }

    public void batchplot(IRibbonControl control)
    {
        ExecuteDrawingTask("批量打印图框", "批量打印任务已完成！", (ms, token) =>
        {
            dynamic doc = ms.Document;
            dynamic app = doc.Application;
            dynamic layout = doc.ActiveLayout;

            string curPlotter = "未设置", curPaper = "";
            try { curPlotter = (string)layout.ConfigName; } catch { }
            try { curPaper = (string)layout.CanonicalMediaName; } catch { }

            if (string.IsNullOrWhiteSpace(curPlotter) || curPlotter == "None")
            {
                MessageBox.Show("当前 AutoCAD 布局尚未设置打印设备！\n请先在 AutoCAD 中按 Ctrl+P 选好打印机或 PDF 设备并点击【应用到布局】。", "未设置打印机", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var layers = new List<string>();
            for (int i = 0; i < (int)doc.Layers.Count; i++)
                layers.Add((string)doc.Layers.Item(i).Name);

            bool pickInCad = true, leftToRight = true, confirmed = false;
            string selLayer = "HDM_图框";
            string? mergedPdfPath = null;
            bool isPdf = BatchPlotHelper.IsPdfPlotter(curPlotter);

            var staThread = new System.Threading.Thread(() =>
            {
                using var dlg = new BatchPlotForm(layers, curPlotter, curPaper);
                if (dlg.ShowDialog() != DialogResult.OK) return;
                pickInCad = dlg.PickInCad;
                selLayer = dlg.SelectedLayer;
                leftToRight = dlg.LeftToRightFirst;

                if (isPdf)
                {
                    using var sfd = new SaveFileDialog
                    {
                        Title = "保存合并后的多页 PDF 图册",
                        Filter = "PDF 文件 (*.pdf)|*.pdf",
                        FileName = $"{Path.GetFileNameWithoutExtension((string)doc.Name)}_批量打印图册.pdf"
                    };
                    if (sfd.ShowDialog() != DialogResult.OK) return;
                    mergedPdfPath = sfd.FileName;
                }
                confirmed = true;
            });
            staThread.SetApartmentState(System.Threading.ApartmentState.STA);
            staThread.Start();
            staThread.Join();

            if (!confirmed) return;

            var entities = new List<dynamic>();
            if (pickInCad)
            {
                try { app.Visible = true; try { app.WindowState = 3; } catch { } } catch { }
                string ssName = "LL_BATCH_PLOT_" + Guid.NewGuid().ToString("N")[..8];
                dynamic ss = doc.SelectionSets.Add(ssName);
                try
                {
                    doc.Utility.Prompt("\n[LL批量打印] 请在图中框选需要打印的图框（按回车或右键确认）：\n");
                    ss.SelectOnScreen();
                    for (int i = 0; i < (int)ss.Count; i++) entities.Add(ss.Item(i));
                }
                finally { try { ss.Delete(); } catch { } }

                if (entities.Count == 0)
                {
                    MessageBox.Show("未框选任何对象，已取消批量打印。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            else
            {
                for (int i = 0; i < (int)ms.Count; i++) entities.Add(ms.Item(i));
            }

            var frames = BatchPlotHelper.ExtractFrames(entities, pickInCad ? null : selLayer, leftToRight);
            if (frames.Count == 0)
            {
                MessageBox.Show(pickInCad ? "框选范围内未识别到闭合图框（多段线或图框块）！" : $"图层【{selLayer}】中未检测到闭合图框！", "未找到图框", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            int okCount = BatchPlotHelper.PlotWithCurrentSettings(doc, frames, curPlotter, mergedPdfPath, token);
            string msg = isPdf
                ? $"✅ 批量打印完成：已将 {okCount} 张图框自动合并导出为多页 PDF！"
                : $"✅ 批量打印完成：已向【{curPlotter}】发送 {okCount}/{frames.Count} 张图框！";
            ExcelToast.Show(msg);
        });
    }

    public void openjsstudio(IRibbonControl control)
    {
        ExcelAsyncUtil.QueueAsMacro(delegate
        {
            object[,]? mat = null;
            ExcelReference? baseRef = null;
            try
            {
                if (XlCall.Excel(XlCall.xlfSelection) is ExcelReference selRef)
                {
                    baseRef = selRef;
                    object raw = XlCall.Excel(XlCall.xlCoerce, selRef);
                    if (raw is object[,] m) mat = m;
                    else if (raw != null && raw is not ExcelEmpty) mat = new object[,] { { raw } };
                }
            }
            catch { }

            var writes = new List<(int r, int c, object v)>();
            using var dlg = new JsStudioForm(mat, (r, c, v) => writes.Add((r, c, v)));
            dlg.ShowDialog();

            if (baseRef != null && writes.Count > 0)
            {
                foreach (var (r, c, v) in writes)
                {
                    var target = new ExcelReference(baseRef.RowFirst + r, baseRef.RowFirst + r, baseRef.ColumnFirst + c, baseRef.ColumnFirst + c, baseRef.SheetId);
                    target.SetValue(v);
                }
            }
        });
    }
}
