using autocadexcel;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;

namespace LLexcel
{
    [ComVisible(true)]
    public partial class MyRibbon : ExcelRibbon
    {
        private bool _isDrawing = false;
        private CancellationTokenSource? _cts;

        [DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int vKey);

        public override string GetCustomUI(string RibbonID) => RibbonResources.Ribbon;
        public override object? LoadImage(string imageId) => RibbonResources.ResourceManager.GetObject(imageId);
        public void OnButtonPressed(IRibbonControl control) => ExcelToast.Show("Hello World! 这是一个无焦点提示。");

        private dynamic? GetModelSpace()
        {
            try
            {
                dynamic acad = myutiles.GetObject("AutoCAD.Application");
                return acad?.ActiveDocument?.ModelSpace;
            }
            catch
            {
                return null;
            }
        }

        // 确保 CAD 图层存在并设置颜色
        private void EnsureLayer(dynamic doc, string layerName, int colorIndex)
        {
            SafeComCall(() =>
            {
                dynamic layers = doc.Layers;
                dynamic layer = layers.Add(layerName);
                layer.Color = colorIndex;
            });
        }

        // 清空旧的横断面及计算书图层图元
        private void ClearOldSectionEntities(dynamic ms, HashSet<string> targetLayers)
        {
            SafeComCall(() =>
            {
                int count = ms.Count;
                for (int i = count - 1; i >= 0; i--)
                {
                    dynamic ent = ms.Item(i);
                    string layer = ent.Layer;
                    if (targetLayers.Contains(layer))
                    {
                        ent.Delete();
                    }
                }
            });
        }

        // 升级版框选方法：返回选区二维矩阵的同时，自动提取该选区所属的工作表名称
        private static (double[,]? data, string sheetName) PromptSelectMatrixWithSheet(string promptText, string title)
        {
            object res = XlCall.Excel(XlCall.xlfInput, promptText, 8, title);
            if (res is bool b && !b) return (null, "");

            if (res is ExcelReference rangeRef)
            {
                // 提取工作表名称（xlSheetNm 返回 "[工作簿名]工作表名"，截取 ']' 之后的部分）
                string rawName = XlCall.Excel(XlCall.xlSheetNm, rangeRef)?.ToString() ?? "";
                int bracketIdx = rawName.LastIndexOf(']');
                string sName = bracketIdx >= 0 ? rawName.Substring(bracketIdx + 1) : rawName;

                object rawVal = XlCall.Excel(XlCall.xlCoerce, rangeRef);
                if (rawVal is object[,] mat)
                {
                    int rows = mat.GetLength(0);
                    int cols = mat.GetLength(1);
                    double[,] data = new double[rows, cols];
                    for (int r = 0; r < rows; r++)
                    {
                        for (int c = 0; c < cols; c++)
                        {
                            if (mat[r, c] is double d) data[r, c] = d;
                            else if (mat[r, c] != null && double.TryParse(mat[r, c].ToString(), out double p)) data[r, c] = p;
                        }
                    }
                    return (data, sName);
                }
                if (rawVal is double singleVal)
                {
                    return (new double[,] { { singleVal } }, sName);
                }
            }
            return (null, "");
        }

        // 5️⃣ 手动按钮：绘制横断面图 + 生成带工作表动态标题的土方计算书
        public void drawsections(IRibbonControl control)
        {
            ExcelAsyncUtil.QueueAsMacro(delegate
            {
                try
                {
                    // 第 1 步：框选基准线两点坐标
                    var (baseLine, _) = PromptSelectMatrixWithSheet("请用鼠标框选基准线起点和终点坐标（2行2列：X1, Y1 / X2, Y2）：", "第 1/3 步：选择基准线");
                    if (baseLine == null || baseLine.GetLength(0) < 2 || baseLine.GetLength(1) < 2)
                    {
                        ExcelToast.Show("⚠️ 已取消或基准线坐标不足 2 行 2 列！");
                        return;
                    }
                    double x1 = baseLine[0, 0], y1 = baseLine[0, 1];
                    double x2 = baseLine[1, 0], y2 = baseLine[1, 1];

                    // 第 2 步：框选测量点集
                    var (points, _) = PromptSelectMatrixWithSheet("请用鼠标框选测量点集（至少 3 列：X, Y, Z）：", "第 2/3 步：选择测量点");
                    if (points == null || points.GetLength(1) < 3)
                    {
                        ExcelToast.Show("⚠️ 已取消或测量点集不足 X, Y, Z 三列！");
                        return;
                    }

                    // 第 3 步：框选待计算桩号列表（同时获取该选区所在的工作表名称）
                    var (queryKeys, targetSheetName) = PromptSelectMatrixWithSheet("请用鼠标框选待绘图的桩号列：", "第 3/3 步：选择桩号");
                    if (queryKeys == null || queryKeys.GetLength(0) < 1)
                    {
                        ExcelToast.Show("⚠️ 已取消或未选择桩号！");
                        return;
                    }

                    // 自动拼接计算书动态标题（如：横断面土方量计算(10-20石子)）
                    string calcTitle = string.IsNullOrWhiteSpace(targetSheetName)
                        ? "横断面土方量计算书"
                        : $"横断面土方量计算({targetSheetName})";

                    double tolerance = 4.0;

                    // 调用核心几何坐标转换
                    double[,] data = hengduanmian.LL.hua_getKBZ(x1, y1, x2, y2, points);
                    int dataLen = data.GetLength(0);
                    int keyRows = queryKeys.GetLength(0);

                    // 保留全部查询桩号（无匹配点时 pts 为空，面积记为 0）
                    var allSections = new List<(double k, double fallbackArea, List<(double offset, double z)> pts)>();

                    for (int idx = 0; idx < keyRows; idx++)
                    {
                        double qk = queryKeys[idx, 0];
                        var matched = new List<(double offset, double z)>();
                        for (int i = 0; i < dataLen; i++)
                        {
                            if (Math.Abs(data[i, 0] - qk) <= tolerance)
                            {
                                matched.Add((data[i, 1], data[i, 2]));
                            }
                        }
                        matched.Sort((a, b) => a.offset.CompareTo(b.offset));

                        double area = 0.0;
                        if (matched.Count >= 3)
                        {
                            int n = matched.Count;
                            for (int i = 0; i < n; i++)
                            {
                                var p1 = matched[i];
                                var p2 = matched[(i + 1) % n];
                                area += p1.offset * p2.z - p2.offset * p1.z;
                            }
                            area = Math.Abs(area) / 2.0;
                        }

                        allSections.Add((qk, area, matched));
                    }

                    // 后台 STA 线程安全绘图（采用道路横断面同款：居中标题 + 底部地面高程/偏距资料栏 + 独立中心线 + 右侧土方计算书）
                    ExecuteDrawingTask("绘制横断面及计算书", $"完成【{targetSheetName}】共 {allSections.Count} 个断面及计算书绘制！", (ms, token) =>
                    {
                        dynamic doc = ms.Document;
                        var cfg = HdmPlotConfig.Load();
                        double titleH = Math.Max(0.45, cfg.ModelTitleTextHeight);
                        double detailH = Math.Max(0.32, cfg.ModelDetailTextHeight);
                        double bandRowH = detailH * 4.6;

                        string layerSection = "HDM_断面线";
                        string layerCenter = "HDM_中心线";
                        string layerText = "HDM_桩号标注";
                        string layerBand = "HDM_资料栏";
                        string layerCalc = "HDM_计算书";

                        EnsureLayer(doc, layerSection, 3);
                        EnsureLayer(doc, layerCenter, 1);
                        EnsureLayer(doc, layerText, 2);
                        EnsureLayer(doc, layerBand, 8);
                        EnsureLayer(doc, layerCalc, 4);

                        ClearOldSectionEntities(ms, new HashSet<string> { layerSection, layerCenter, layerText, layerBand, layerCalc });

                        double currentTopY = 0.0;
                        var validPts = allSections.SelectMany(s => s.pts).ToList();
                        double minLeftX = validPts.Count > 0 ? validPts.Min(p => p.offset) : -15.0;
                        double maxRightX = validPts.Count > 0 ? validPts.Max(p => p.offset) : 15.0;
                        double headerW = Math.Max(detailH * 5.2, 2.2);

                        var calcRecords = new List<(double k, double area)>();

                        for (int idx = 0; idx < allSections.Count; idx++)
                        {
                            if (token.IsCancellationRequested) return;

                            var sec = allSections[idx];
                            string kStr = hengduanmian.LL.hua_Num2K(sec.k);

                            if (sec.pts.Count >= 2)
                            {
                                double minZ = sec.pts.Min(p => p.z);
                                double maxZ = sec.pts.Max(p => p.z);
                                double boxHeight = Math.Max(0.5, maxZ - minZ);
                                double secMinX = Math.Min(minLeftX, sec.pts.Min(p => p.offset));
                                double secMaxX = Math.Max(maxRightX, sec.pts.Max(p => p.offset));
                                double centerX = (secMinX + secMaxX) * 0.5;

                                double[] vertices = new double[sec.pts.Count * 2];
                                for (int i = 0; i < sec.pts.Count; i++)
                                {
                                    vertices[i * 2] = sec.pts[i].offset;
                                    vertices[i * 2 + 1] = currentTopY - (maxZ - sec.pts[i].z);
                                }

                                double secBottomY = currentTopY - boxHeight;
                                double bandTopY = secBottomY - Math.Max(0.8, detailH * 1.6);
                                double bandBotY = bandTopY - bandRowH * 2.0;
                                double titleY = currentTopY + Math.Max(0.8, titleH * 1.1);
                                double dynamicGap = Math.Max(2.8, titleH * 2.5);

                                double finalArea = 0.0;
                                SafeComCall(() =>
                                {
                                    dynamic pline = ms.AddLightWeightPolyline(vertices);
                                    pline.Closed = true;
                                    pline.Layer = layerSection;
                                    pline.Color = 256;
                                    finalArea = sec.pts.Count >= 3 ? (double)pline.Area : 0.0;

                                    dynamic cLine = ms.AddLine(new double[] { 0.0, currentTopY + titleH * 0.6, 0.0 }, new double[] { 0.0, bandTopY, 0.0 });
                                    cLine.Layer = layerCenter;
                                    cLine.Color = 256;

                                    string label = $"{kStr}  {cfg.AreaPrefix}{finalArea:F3}{cfg.AreaUnit}";
                                    dynamic txt = ms.AddText(label, new double[] { centerX, titleY, 0.0 }, titleH);
                                    txt.Alignment = 1;
                                    txt.TextAlignmentPoint = new double[] { centerX, titleY, 0.0 };
                                    txt.Layer = layerText;
                                    txt.Color = 256;

                                    double boxL = secMinX - headerW - 0.5;
                                    double boxR = secMaxX + 0.5;
                                    double midY = bandTopY - bandRowH;

                                    void DrawBandLine(double x1, double y1, double x2, double y2)
                                    {
                                        dynamic ln = ms.AddLine(new double[] { x1, y1, 0.0 }, new double[] { x2, y2, 0.0 });
                                        ln.Layer = layerBand;
                                        ln.Color = 256;
                                    }
                                    void DrawBandText(string s, double tx, double ty, double rotDeg)
                                    {
                                        dynamic t = ms.AddText(s, new double[] { tx, ty, 0.0 }, detailH);
                                        t.Alignment = 4;
                                        t.TextAlignmentPoint = new double[] { tx, ty, 0.0 };
                                        t.Rotation = rotDeg * Math.PI / 180.0;
                                        t.Layer = layerText;
                                        t.Color = 256;
                                    }

                                    DrawBandLine(boxL, bandTopY, boxR, bandTopY);
                                    DrawBandLine(boxL, midY, boxR, midY);
                                    DrawBandLine(boxL, bandBotY, boxR, bandBotY);
                                    DrawBandLine(boxL, bandTopY, boxL, bandBotY);
                                    DrawBandLine(boxL + headerW, bandTopY, boxL + headerW, bandBotY);
                                    DrawBandLine(boxR, bandTopY, boxR, bandBotY);

                                    DrawBandText(cfg.BandGroundHeader, boxL + headerW * 0.5, bandTopY - bandRowH * 0.5, 0.0);
                                    DrawBandText(cfg.BandOffsetHeader, boxL + headerW * 0.5, midY - bandRowH * 0.5, 0.0);

                                    double lastLabelX = double.NegativeInfinity;
                                    double minGapX = detailH * 1.45;
                                    for (int i = 0; i < sec.pts.Count; i++)
                                    {
                                        double px = sec.pts[i].offset;
                                        double py = currentTopY - (maxZ - sec.pts[i].z);
                                        if (px - lastLabelX < minGapX) continue;
                                        lastLabelX = px;
                                        DrawBandLine(px, py, px, bandTopY);
                                        DrawBandText($"{sec.pts[i].z:F3}", px, bandTopY - bandRowH * 0.5, 90.0);
                                        DrawBandText($"{px:F2}", px, midY - bandRowH * 0.5, 90.0);
                                    }
                                });
                                calcRecords.Add((sec.k, finalArea));
                                currentTopY = bandBotY - dynamicGap;
                            }
                            else
                            {
                                double titleY = currentTopY;
                                double botY = currentTopY - Math.Max(2.0, titleH * 2.2);
                                SafeComCall(() =>
                                {
                                    dynamic cLine = ms.AddLine(new double[] { 0.0, titleY + titleH * 0.4, 0.0 }, new double[] { 0.0, botY, 0.0 });
                                    cLine.Layer = layerCenter;
                                    cLine.Color = 256;
                                    string label = $"{kStr}  {cfg.AreaPrefix}0.000{cfg.AreaUnit} (无测点)";
                                    dynamic txt = ms.AddText(label, new double[] { 0.0, titleY - titleH * 0.8, 0.0 }, titleH);
                                    txt.Alignment = 1;
                                    txt.TextAlignmentPoint = new double[] { 0.0, titleY - titleH * 0.8, 0.0 };
                                    txt.Layer = layerText;
                                    txt.Color = 256;
                                });
                                calcRecords.Add((sec.k, 0.0));
                                currentTopY = botY - Math.Max(2.5, titleH * 2.0);
                            }
                        }
                        DrawCalculationSheet(ms, layerCalc, maxRightX + 12.0, 2.0, calcRecords, calcTitle);
                        SafeComCall(() => doc.Application.ZoomExtents());
                    });
                }
                catch (Exception ex)
                {
                    XlCall.Excel(XlCall.xlcAlert, $"绘图出错：\n{ex.Message}");
                }
            });
        }
        // 绘制 AutoCAD 土方量计算书表格
        // 使用 AutoCAD 原生表格对象绘制土方量计算书（自带合并标题行 + 居中对齐）
        private void DrawCalculationSheet(dynamic ms, string layerName, double startX, double startY, List<(double k, double area)> records, string title)
        {
            if (records.Count == 0) return;

            double[] colWidths = new double[] { 8.0, 18.0, 18.0, 14.0, 18.0, 18.0 };
            double rowHeight = 4.5;
            double textHeight = 1.4;

            // 准备数据行：[表头行] + [各桩号数据行...] + [合计行]
            var dataRows = new List<string[]>();
            dataRows.Add(new string[] { "序号", "桩号", "面积(㎡)", "间距(m)", "平均面积(㎡)", "土方量(m³)" });

            double totalDist = 0.0;
            double totalVol = 0.0;

            for (int i = 0; i < records.Count; i++)
            {
                double k = records[i].k;
                double area = records[i].area;
                string kStr = hengduanmian.LL.hua_Num2K(k);

                if (i == 0)
                {
                    dataRows.Add(new string[] { (i + 1).ToString(), kStr, $"{area:F3}", "-", "-", "0.000" });
                }
                else
                {
                    double dist = k - records[i - 1].k;
                    double avgArea = (area + records[i - 1].area) / 2.0;
                    double vol = avgArea * dist;

                    totalDist += dist;
                    totalVol += vol;

                    dataRows.Add(new string[] { (i + 1).ToString(), kStr, $"{area:F3}", $"{dist:F3}", $"{avgArea:F3}", $"{vol:F3}" });
                }
            }

            dataRows.Add(new string[] { "合计", "-", "-", $"{totalDist:F3}", "-", $"{totalVol:F3}" });

            SafeComCall(() =>
            {
                // 总行数 = 1行大标题 + dataRows行数
                int totalRows = dataRows.Count + 1;
                int totalCols = colWidths.Length;

                // 1. 创建 AutoCAD 原生表格（第 0 行默认就是跨列合并的大标题行）
                dynamic table = ms.AddTable(new double[] { startX, startY, 0.0 }, totalRows, totalCols, rowHeight, 16.0);
                table.Layer = layerName;
                table.Color = 256;

                // 暂时关闭自动重算以大幅提升 COM 写入速度
                table.RegenerateTableSuppressed = true;

                // 2. 设置各列列宽
                for (int c = 0; c < totalCols; c++)
                {
                    table.SetColumnWidth(c, colWidths[c]);
                }

                // 3. 填充第 0 行大标题
                table.SetRowHeight(0, rowHeight * 1.4);
                table.SetText(0, 0, title);
                table.SetCellTextHeight(0, 0, textHeight * 1.4);
                table.SetCellAlignment(0, 0, 5); // 5 = acMiddleCenter（正中对齐）

                // 4. 填充其余表头、数据与合计行
                for (int r = 0; r < dataRows.Count; r++)
                {
                    int tableRow = r + 1;
                    table.SetRowHeight(tableRow, rowHeight);

                    for (int c = 0; c < totalCols; c++)
                    {
                        table.SetText(tableRow, c, dataRows[r][c]);
                        table.SetCellTextHeight(tableRow, c, textHeight);
                        table.SetCellAlignment(tableRow, c, 5); // 5 = acMiddleCenter（正中对齐）
                    }
                }

                // 5. 恢复并刷新表格布局
                table.RegenerateTableSuppressed = false;
                table.RecomputeTableBlock(true);
            });
        }





        // COM 安全调用卫士
        public static void SafeComCall(Action action, int maxRetries = 100)
        {
            int retries = 0;
            while (true)
            {
                try
                {
                    action();
                    return;
                }
                catch (COMException ex)
                {
                    if ((uint)ex.ErrorCode == 0x8001010A || (uint)ex.ErrorCode == 0x80010001)
                    {
                        retries++;
                        if (retries > maxRetries) throw;
                        Thread.Sleep(100);
                    }
                    else
                    {
                        throw;
                    }
                }
            }
        }
        // 高阶统一包装器（Win32 硬件级 ESC 监听）
        private void ExecuteDrawingTask(string taskName, string successAlertText, Action<dynamic, CancellationToken> drawingAction)
        {
            if (_isDrawing)
            {
                ExcelToast.Show("⚠️ 任务正在执行中，请勿重复点击！");
                return;
            }
            dynamic? ms = GetModelSpace();
            if (ms == null)
            {
                ExcelToast.Show("❌ 连接失败！请确保 AutoCAD 软件已打开。");
                return;
            }
            _isDrawing = true;
            _cts = new CancellationTokenSource();
            var token = _cts.Token;
            ExcelToast.Show($"⚡ 开始执行：{taskName}...\n(长按键盘 ESC 键可强制中止)");
            GetAsyncKeyState(0x1B);
            System.Windows.Forms.Timer excelEscTracker = new System.Windows.Forms.Timer { Interval = 50 };
            excelEscTracker.Tick += (s, e) =>
            {
                if (GetAsyncKeyState(0x1B) < 0 && _cts != null && !_cts.IsCancellationRequested)
                {
                    _cts.Cancel();
                    excelEscTracker.Stop();
                    excelEscTracker.Dispose();
                }
            };
            excelEscTracker.Start();
            Thread staThread = new Thread(() =>
            {
                try
                {
                    drawingAction(ms, token);
                    if (token.IsCancellationRequested)
                    {
                        ExcelToast.Show($"🛑 {taskName} 已被用户强制中止！");
                    }
                    else
                    {
                        ExcelToast.Show($"🎉 {successAlertText}");
                    }
                    ExcelAsyncUtil.QueueAsMacro(delegate
        {
            excelEscTracker.Stop();
            excelEscTracker.Dispose();
            CleanUp();
        });
                }
                catch (Exception)
                {
                    ExcelToast.Show($"❌ 错误：{taskName} 过程中发生异常！");
                    ExcelAsyncUtil.QueueAsMacro(delegate
        {
            excelEscTracker.Stop();
            excelEscTracker.Dispose();
            CleanUp();
        });
                }
            });
            staThread.SetApartmentState(ApartmentState.STA);
            staThread.Start();
        }
        private void CleanUp()
        {
            _isDrawing = false;
            if (_cts != null)
            {
                _cts.Dispose();
                _cts = null;
            }
            XlCall.Excel(XlCall.xlcMessage, false);
        }
        // 1️⃣ 批量绘制点
        public void addpoints(IRibbonControl control)
        {
            ExcelAsyncUtil.QueueAsMacro(delegate
            {
                double[,]? data = myutiles.GetExcelValues();
                if (data == null || data.GetLength(1) < 2) return;
                int rows = data.GetLength(0), cols = data.GetLength(1);
                ExecuteDrawingTask("批量绘制点", "点批量处理完毕！", (ms, token) =>
    {
        for (int r = 0; r < rows; r++)
        {
            if (token.IsCancellationRequested) return;
            if (r % 100 == 0)
            {
                int progress = (int)((double)r / rows * 100);
                ExcelAsyncUtil.QueueAsMacro(delegate
    {
        XlCall.Excel(XlCall.xlcMessage, true, $"⚡ 正在绘制点... 进度: {progress}% (长按 ESC 中止)");
    });
            }
            double cadX = data[r, 1];
            double cadY = data[r, 0];
            double cadZ = cols >= 3 ? data[r, 2] : 0.0;
            double[] coords = new double[] { cadX, cadY, cadZ };
            SafeComCall(() => ms.AddPoint(coords));
            if (r % 50 == 0) Thread.Sleep(10);
        }
    });
            });
        }
        // 2️⃣ 批量绘制文字
        public void addtexts(IRibbonControl control)
        {
            ExcelAsyncUtil.QueueAsMacro(delegate
            {
                object[,]? data = myutiles.GetExcelObjects();
                if (data == null || data.GetLength(1) < 3) return;
                int rows = data.GetLength(0), cols = data.GetLength(1);
                Func<object, bool> isInvalidNum = val => val is not (null or ExcelEmpty) && val is not double;
                ExecuteDrawingTask("批量绘制文字", "文字批量处理完毕！", (ms, token) =>
    {
        for (int r = 0; r < rows; r++)
        {
            if (token.IsCancellationRequested) return;
            if (r % 50 == 0)
            {
                int progress = (int)((double)r / rows * 100);
                ExcelAsyncUtil.QueueAsMacro(delegate
    {
        XlCall.Excel(XlCall.xlcMessage, true, $"⚡ 正在绘制文字... 进度: {progress}% (长按 ESC 中止)");
    });
            }
            if (data[r, 0] is null or ExcelEmpty or ExcelError || data[r, 1] is not double || data[r, 2] is not double ||
(cols >= 4 && isInvalidNum(data[r, 3])) || (cols >= 5 && isInvalidNum(data[r, 4]))) continue;
            string text = data[r, 0].ToString() ?? "";
            double cadX = (double)data[r, 2];
            double cadY = (double)data[r, 1];
            double height = cols >= 4 && data[r, 3] is double h ? h : 2.5;
            double rotation = cols >= 5 && data[r, 4] is double rot ? rot : 0.0;
            double[] insertPoint = new double[] { cadX, cadY, 0.0 };
            SafeComCall(() =>
{
    dynamic textObj = ms.AddText(text, insertPoint, height);
    textObj.Rotation = rotation;
});
            if (r % 50 == 0) Thread.Sleep(10);
        }
    });
            });
        }
        // 3️⃣ 顺序连接多段线
        public void addpolylines(IRibbonControl control)
        {
            ExcelAsyncUtil.QueueAsMacro(delegate
            {
                double[,]? data = myutiles.GetExcelValues();
                if (data == null || data.GetLength(0) < 2 || data.GetLength(1) < 2) return;
                int rows = data.GetLength(0);
                double[] coords = new double[rows * 2];
                for (int r = 0; r < rows; r++)
                {
                    coords[r * 2] = data[r, 1];
                    coords[r * 2 + 1] = data[r, 0];
                }
                ExecuteDrawingTask("绘制顺序多段线", $"多段线绘制完成！(共 {rows} 个节点)", (ms, token) =>
    {
        if (token.IsCancellationRequested) return;
        SafeComCall(() =>
{
dynamic pline = ms.AddLightWeightPolyline(coords);
if (data.GetLength(1) >= 3) pline.Elevation = data[0, 2];
});
    });
            });
        }
        // 4️⃣ 批量绘制圆
        public void addcircles(IRibbonControl control)
        {
            ExcelAsyncUtil.QueueAsMacro(delegate
            {
                double[,]? data = myutiles.GetExcelValues();
                if (data == null || data.GetLength(1) < 3) return;
                int rows = data.GetLength(0), cols = data.GetLength(1);
                ExecuteDrawingTask("批量绘制圆", "圆形绘制处理完毕！", (ms, token) =>
    {
        for (int r = 0; r < rows; r++)
        {
            if (token.IsCancellationRequested) return;
            if (r % 50 == 0)
            {
                int progress = (int)((double)r / rows * 100);
                ExcelAsyncUtil.QueueAsMacro(delegate
    {
        XlCall.Excel(XlCall.xlcMessage, true, $"⚡ 正在绘制圆... 进度: {progress}% (长按 ESC 中止)");
    });
            }
            double radius = data[r, 2];
            if (radius <= 0) continue;
            double cadX = data[r, 1];
            double cadY = data[r, 0];
            double cadZ = cols >= 4 ? data[r, 3] : 0.0;
            double[] centerPoint = new double[] { cadX, cadY, cadZ };
            SafeComCall(() => ms.AddCircle(centerPoint, radius));
            if (r % 50 == 0) Thread.Sleep(10);
        }
    });
            });
        }
    }
}