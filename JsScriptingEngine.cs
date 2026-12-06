using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Reflection.Emit;
using System.Text;
using System.IO.Pipes;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using ExcelDna.Integration;
using hengduanmian;
using Jint;
using Jint.Runtime.Interop;

namespace LLexcel;

public static class JsScriptingEngine
{
    private static readonly HashSet<string> _registeredNames = new(StringComparer.OrdinalIgnoreCase);
    private static string _funcFilePath = "";

    public const string ApiHelpText = """
================= LL-excel JavaScript 二次开发 API 速查手册 =================
【一、专属 Excel 公式库：LL_Scripts/function.js】
  只有写在 function.js 里的顶层 function 会自动注册为原生 Excel 公式！
  示例：
    // @desc 计算圆管涵斜交实际长度
    function hanChang(kuanDu, xieJiaoDeg) {
        return Number(kuanDu) / Math.cos(Number(xieJiaoDeg) * Math.PI / 180.0);
    }
  保存后直接在单元格输入：=hanChang(B2, C2) （分类：刘建华JS公式）

【二、统一全局命名空间 LL.js】
  • LL.js.log("文本")
  • LL.js.excel.getSelection() / LL.js.excel.setCell(行, 列, 值)
  • LL.js.hdm.projects() / LL.js.hdm.compute("73公里", 85500)
  • LL.js.cad.EnsureLayer("图层", 1) / LL.js.cad.AddLine(x1, y1, x2, y2, "图层") / LL.js.cad.AddPolyline(pts, "图层", true) / LL.js.cad.AddText(txt, x, y, h, "图层", 0, 1)
  • LL.js.drawCad("myDraw") / LL.js.exportDxf(路径, "myDraw") / LL.js.exportSvg(路径, "myDraw")
  • LL.hua_Num2K(85525.5) / LL.hua_PolygonArea(pts) / LL.FromXgetY(pts, x)
=============================================================================
""";

    public static string GetScriptsDir()
    {
        string dir = Path.Combine(Path.GetDirectoryName(ExcelDnaUtil.XllPath) ?? AppDomain.CurrentDomain.BaseDirectory, "LL_Scripts");
        if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
        string fnFile = Path.Combine(dir, "function.js");
        if (!File.Exists(fnFile))
            File.WriteAllText(fnFile, "// 专属 Excel 公式库：此文件内的 function 会自动注册为 Excel 原生顶级公式！\n// @desc 根据正交宽度与斜交角度(度)计算涵洞斜长\nfunction hanChang(kuanDu, xieJiaoDeg) {\n    return Number(kuanDu || 0) / Math.cos(Number(xieJiaoDeg || 0) * Math.PI / 180.0);\n}\n", new UTF8Encoding(false));
        string cadCmdFile = Path.Combine(dir, "cad_commands.js");
        if (!File.Exists(cadCmdFile))
            File.WriteAllText(cadCmdFile, """
// AutoCAD 自定义原生命令库：在 CAD 命令行直接输入命令名即可执行（修改后在 CAD 输入 LL_RELOAD 刷新）
// @cad_cmd LL_ZB 连续点选屏幕标注测量坐标(X北/Y东)
function LL_ZB() {
    while (true) {
        var pt = LL.js.cad.pickPoint("请点击标注点 (按ESC结束):");
        if (!pt) break;
        LL.js.cad.AddText("X=" + pt.y.toFixed(3) + " Y=" + pt.x.toFixed(3), pt.x, pt.y, 2.5, "坐标标注", 0, 0);
    }
}
""", new UTF8Encoding(false));
        string dtsFile = Path.Combine(dir, "ll.d.ts");
        if (!File.Exists(dtsFile))
            File.WriteAllText(dtsFile, """
// VS Code 智能提示与中文参数注释声明文件（自动生成，无需修改）
declare namespace LL {
    /** 将数字里程转换为 K85+525.500 格式字符串 */
    function hua_Num2K(k: number): string;
    /** 将 K85+525.5 格式桩号字符串解析为数字里程 */
    function hua_K2Num(kStr: string): number;
    /** 计算封闭多边形面积（pts 为 [[x1,y1],[x2,y2],...]） */
    function hua_PolygonArea(pts: number[][]): number;
    /** 已知折线点集与X求对应插值Y */
    function FromXgetY(pts: number[][], x: number): number;

    namespace js {
        /** 输出调试文本到工作台底部控制台 */
        function log(msg: any): void;
        /** 调用自定义绘图函数 fnName(canvas) 直接在 AutoCAD 中出图 */
        function drawCad(fnName: string): void;
        /** 调用自定义绘图函数 fnName(canvas) 导出为标准 DXF 文件 */
        function exportDxf(outPath: string, fnName: string): void;
        /** 调用自定义绘图函数 fnName(canvas) 导出为 SVG 矢量图 */
        function exportSvg(outPath: string, fnName: string): void;

        namespace cad {
            /** 创建或切换 CAD 图层（aciColor: 1红 2黄 3绿 4青 5蓝 7白） */
            function EnsureLayer(name: string, aciColor: number): void;
            /** 绘制一条二维直线到指定图层 */
            function AddLine(x1: number, y1: number, x2: number, y2: number, layer?: string): void;
            /** 绘制多段线（pts 为 [[x1,y1],[x2,y2],...] 二维数组） */
            function AddPolyline(pts: number[][], layer?: string, closed?: boolean): void;
            /** 添加工程单行文字（align: 0左下 1底居中 2右下 4正中心） */
            function AddText(text: string, x: number, y: number, height: number, layer?: string, rotDeg?: number, align?: number): void;
            /** 在 AutoCAD 屏幕交互点选坐标，返回 {x, y, z}（按 ESC 返回 null） */
            function pickPoint(prompt?: string): { x: number; y: number; z: number } | null;
            /** 获取 AutoCAD 当前选中图元对象数组 */
            function getSelection(): Array<{ type: string; layer: string; [key: string]: any }>;
        }

        namespace excel {
            /** 获取当前 Excel 鼠标选区二维数组 rows[r][c] */
            function getSelection(): any[][];
            /** 相对于选区左上角偏移 (rowOff, colOff) 写入单元格值 */
            function setCell(rowOff: number, colOff: number, val: any): void;
        }

        namespace hdm {
            /** 获取当前已加载的所有横断面项目与路线名称数组 */
            function projects(): string[];
            /** 计算指定项目与桩号的填挖清表面积及中桩设计高程 */
            function compute(projName: string, station: number): { Success: boolean; Error: string; FillArea: number; CutArea: number; ClearArea: number; CenterY: number };
        }
    }
}
""", new UTF8Encoding(false));
        return dir;
    }

    public static int RegisterFunctionJs()
    {
        try
        {
            _funcFilePath = Path.Combine(GetScriptsDir(), "function.js");
            if (!File.Exists(_funcFilePath)) return 0;
            string code = File.ReadAllText(_funcFilePath, Encoding.UTF8);
            var candidates = new List<(string fn, string[] args, string desc)>();
            foreach (Match m in Regex.Matches(code, @"((?://\s*@(?:desc|param)\s+[^\r\n]+\r?\n\s*)*)function\s+([a-zA-Z_\u4e00-\u9fa5][\w\u4e00-\u9fa5]*)\s*\(([^)]*)\)"))
            {
                string doc = m.Groups[1].Value;
                var dm = Regex.Match(doc, @"@desc\s+([^\r\n]+)");
                string desc = dm.Success ? dm.Groups[1].Value.Trim() : "function.js 自定义公式";
                var pMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (Match pm in Regex.Matches(doc, @"@param\s+(\S+)\s+([^\r\n]+)")) pMap[pm.Groups[1].Value.Trim()] = pm.Groups[2].Value.Trim();
                string fn = m.Groups[2].Value.Trim();
                if (_registeredNames.Contains(fn) || fn.StartsWith("hua_", StringComparison.OrdinalIgnoreCase) || fn.StartsWith("LL_", StringComparison.OrdinalIgnoreCase)) continue;
                string[] args = m.Groups[3].Value.Split(',', StringSplitOptions.RemoveEmptyEntries).Select(a => a.Trim()).Select(a => pMap.TryGetValue(a, out var pd) ? $"{a}|{pd}" : a).ToArray();
                candidates.Add((fn, args, desc));
            }
            if (candidates.Count == 0) return 0;

            var ab = AssemblyBuilder.DefineDynamicAssembly(new AssemblyName("LL_JsUdf_" + Guid.NewGuid().ToString("N")[..6]), AssemblyBuilderAccess.Run);
            var tb = ab.DefineDynamicModule("M").DefineType("Host", TypeAttributes.Public | TypeAttributes.Abstract | TypeAttributes.Sealed);
            var invoke = typeof(JsScriptingEngine).GetMethod(nameof(InvokeUdf), BindingFlags.Public | BindingFlags.Static)!;
            var fnAttrs = new List<object>(); var argAttrs = new List<List<object>>();

            foreach (var (fn, args, desc) in candidates)
            {
                var mb = tb.DefineMethod(fn, MethodAttributes.Public | MethodAttributes.Static, typeof(object), Enumerable.Repeat(typeof(object), args.Length).ToArray());
                var il = mb.GetILGenerator();
                il.Emit(OpCodes.Ldstr, fn); il.Emit(OpCodes.Ldc_I4, args.Length); il.Emit(OpCodes.Newarr, typeof(object));
                for (int i = 0; i < args.Length; i++) { il.Emit(OpCodes.Dup); il.Emit(OpCodes.Ldc_I4, i); il.Emit(OpCodes.Ldarg, i); il.Emit(OpCodes.Stelem_Ref); }
                il.Emit(OpCodes.Call, invoke); il.Emit(OpCodes.Ret);
                fnAttrs.Add(new ExcelFunctionAttribute { Name = fn, Category = "刘建华JS公式", Description = desc });
                argAttrs.Add(args.Select(a => (object)new List<object> { new ExcelArgumentAttribute { Name = a.Split('|')[0], Description = a.Contains('|') ? a.Split('|')[1] : $"参数 {a}" } }).ToList());
                _registeredNames.Add(fn);
            }
            var built = tb.CreateType();
            ExcelIntegration.RegisterMethods(candidates.Select(c => built.GetMethod(c.fn)!).ToList(), fnAttrs, argAttrs);
            try { ExcelDna.IntelliSense.IntelliSenseServer.Refresh(); } catch { }
            return candidates.Count;
        }
        catch { return 0; }
    }

    public static object InvokeUdf(string fnName, object[] rawArgs)
    {
        try
        {
            if (string.IsNullOrEmpty(_funcFilePath) || !File.Exists(_funcFilePath)) return "#ERR: 找不到 function.js";
            var eng = new Engine(opts => opts.TimeoutInterval(TimeSpan.FromSeconds(5)).LimitRecursion(64));
            eng.SetValue("LL", TypeReference.CreateTypeReference<LL>(eng));
            eng.Execute(File.ReadAllText(_funcFilePath, Encoding.UTF8));
            return eng.Invoke(fnName, rawArgs.Select(v => (v is ExcelMissing || v is ExcelEmpty) ? (object)0.0 : v).ToArray()).ToObject() ?? "";
        }
        catch (Exception ex) { return $"#JS公式[{fnName}]错误: {ex.Message}"; }
    }

    private static Engine CreateEngine(Action<string>? logger = null, object[,]? selSnapshot = null, Action<int, int, object>? cellWriter = null, AcadComCanvas? directCad = null)
    {
        var eng = new Engine(opts => opts.TimeoutInterval(TimeSpan.FromSeconds(10)).LimitRecursion(128));
        directCad ??= new AcadComCanvas(null!, HdmPlotConfig.Load());
        var jsApi = new
        {
            cad = directCad,
            log = new Action<object>(msg => logger?.Invoke(msg?.ToString() ?? "")),
            hdm = new
            {
                projects = new Func<string[]>(() => HdmProjectManager.GetAvailableProjectNames().ToArray()),
                compute = new Func<string, double, object>((projName, station) =>
                {
                    var (pd, road) = HdmProjectManager.ResolveProjectAndRoad(projName);
                    pd.SwitchRoad(pd.GetPqxForRoad(road), road ?? "主线");
                    var cr = pd.GetCalculatorForRoad(road).Compute(station);
                    if (!cr.Success || cr.Result == null) return new { Success = false, Error = cr.ErrorMessage, FillArea = 0.0, CutArea = 0.0, ClearArea = 0.0, CenterY = 0.0 };
                    return new { Success = true, Error = "", cr.Result.FillArea, cr.Result.CutArea, cr.Result.ClearArea, cr.Result.CenterY };
                })
            },
            excel = new
            {
                getSelection = new Func<object[][]>(() =>
                {
                    if (selSnapshot == null) return Array.Empty<object[]>();
                    int rLen = selSnapshot.GetLength(0), cLen = selSnapshot.GetLength(1);
                    var rows = new object[rLen][];
                    for (int r = 0; r < rLen; r++) { rows[r] = new object[cLen]; for (int c = 0; c < cLen; c++) rows[r][c] = selSnapshot[r, c]; }
                    return rows;
                }),
                setCell = new Action<int, int, object>((rOff, cOff, val) => cellWriter?.Invoke(rOff, cOff, val))
            },
            exportDxf = new Action<string, string>((outPath, drawFnName) => RunCanvasScript(eng, new DxfCanvas(), outPath, drawFnName)),
            exportSvg = new Action<string, string>((outPath, drawFnName) => RunCanvasScript(eng, new SvgCanvas(), outPath, drawFnName)),
            drawCad = new Action<string>(drawFnName =>
            {
                dynamic? acad = null;
                try { acad = autocadexcel.myutiles.GetObject("AutoCAD.Application"); } catch { }
                dynamic? ms = acad?.ActiveDocument?.ModelSpace;
                if (ms == null) throw new Exception("未检测到已打开的 AutoCAD 窗口，请先打开 AutoCAD！");
                RunCanvasScript(eng, new AcadComCanvas(ms, HdmPlotConfig.Load()), "", drawFnName);
            })
        };
        eng.SetValue("LL", TypeReference.CreateTypeReference<LL>(eng));
        eng.SetValue("__ll_js_bridge", jsApi);
        eng.SetValue("__ll_pick_pt", new Func<string, object?>(pr => {
            string? raw = AcadBridgeClient.PickPointJson(string.IsNullOrWhiteSpace(pr) ? "\n请指定点: " : "\n" + pr + " ");
            if (string.IsNullOrEmpty(raw)) return null;
            using var doc = JsonDocument.Parse(raw);
            if (!doc.RootElement.TryGetProperty("ok", out var ok) || !ok.GetBoolean()) return null;
            return new { x = doc.RootElement.GetProperty("x").GetDouble(), y = doc.RootElement.GetProperty("y").GetDouble(), z = doc.RootElement.GetProperty("z").GetDouble() };
        }));
        eng.SetValue("__ll_get_sel", new Func<string>(() => AcadBridgeClient.GetSelectionJson() ?? "{\"ok\":false,\"entities\":[]}"));
        eng.SetValue("ApiHelpText", ApiHelpText);
        eng.Execute("LL.js = __ll_js_bridge; LL.js.cad.pickPoint = __ll_pick_pt; LL.js.cad.getSelection = () => JSON.parse(__ll_get_sel()).entities;");
        return eng;
    }

    private static void RunCanvasScript(Engine eng, IHdmCanvas canvas, string outPath, string drawFnName)
    {
        canvas.EnsureLayer("JS_自定义图层", 3);
        eng.SetValue("canvas", canvas);
        eng.Invoke(drawFnName, canvas);
        canvas.SaveOrFinish(outPath);
    }

    public static string ExecuteScript(string code, object[,]? selSnapshot, Action<int, int, object>? cellWriter)
    {
        var logs = new StringBuilder();
        var directCad = new AcadComCanvas(null!, HdmPlotConfig.Load());
        var eng = CreateEngine(line => logs.AppendLine(line), selSnapshot, cellWriter, directCad);
        var val = eng.Evaluate(code);
        directCad.SaveOrFinish(null);
        if (!val.IsUndefined() && !val.IsNull()) logs.AppendLine($"[返回值] {val}");
        return logs.Length > 0 ? logs.ToString() : "✅ 脚本执行成功（无控制台输出）。";
    }

    [ExcelFunction(Name = "LL_JS", Category = "刘建华JS公式", Description = "执行自定义 JavaScript 表达式或 LL_Scripts/*.js 中的函数")]
    public static object LL_JS([ExcelArgument(Name = "脚本或表达式")] string scriptOrExpr, [ExcelArgument(Name = "参数a")] object a, [ExcelArgument(Name = "参数b")] object b, [ExcelArgument(Name = "参数c")] object c, [ExcelArgument(Name = "参数d")] object d)
    {
        try
        {
            if (string.IsNullOrWhiteSpace(scriptOrExpr)) return "#ERR: 空表达式";
            var eng = CreateEngine();
            object Norm(object v) => (v is ExcelMissing || v is ExcelEmpty) ? 0.0 : v;
            object na = Norm(a), nb = Norm(b), nc = Norm(c), nd = Norm(d);
            int dot = scriptOrExpr.IndexOf('.');
            if (dot > 0 && !scriptOrExpr.Contains(' ') && !scriptOrExpr.Contains('('))
            {
                string fk = scriptOrExpr.Substring(0, dot), fn = scriptOrExpr.Substring(dot + 1);
                string p = Path.Combine(GetScriptsDir(), fk.EndsWith(".js", StringComparison.OrdinalIgnoreCase) ? fk : fk + ".js");
                if (!File.Exists(p)) return $"#ERR: 找不到 {fk}.js";
                eng.Execute(File.ReadAllText(p, Encoding.UTF8));
                return eng.Invoke(fn, na, nb, nc, nd).ToObject() ?? "";
            }
            eng.SetValue("a", na); eng.SetValue("b", nb); eng.SetValue("c", nc); eng.SetValue("d", nd);
            return eng.Evaluate(scriptOrExpr).ToObject() ?? "";
        }
        catch (Exception ex) { return "#JS_ERR: " + ex.Message; }
    }

    private static bool _hostStarted = false;
    public static void StartCadHostPipeServer()
    {
        if (_hostStarted) return;
        _hostStarted = true;
        Task.Run(async () =>
        {
            while (true)
            {
                try
                {
                    using var server = new NamedPipeServerStream("LL_EXCEL_JS_HOST", PipeDirection.InOut, 4, PipeTransmissionMode.Byte, PipeOptions.Asynchronous);
                    await server.WaitForConnectionAsync();
                    using var reader = new StreamReader(server, Encoding.UTF8, false, 4096, true);
                    using var writer = new StreamWriter(server, new UTF8Encoding(false), 4096, true) { AutoFlush = true };
                    string? cmdName = await reader.ReadLineAsync();
                    if (string.IsNullOrWhiteSpace(cmdName)) continue;
                    string reply = ExecuteCadCommand(cmdName.Trim());
                    await writer.WriteLineAsync(reply);
                }
                catch { await Task.Delay(100); }
            }
        });
    }

    private static string ExecuteCadCommand(string cmdName)
    {
        try
        {
            string dir = GetScriptsDir();
            var eng = CreateEngine();
            foreach (string file in Directory.GetFiles(dir, "*.js"))
                eng.Execute(File.ReadAllText(file, Encoding.UTF8));
            eng.Invoke(cmdName);
            return $"[LL-excel] 命令 {cmdName} 执行完成。";
        }
        catch (Exception ex) { return $"[LL-excel] {cmdName} 执行出错: {ex.Message}"; }
    }
}