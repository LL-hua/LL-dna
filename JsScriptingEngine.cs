using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Pipes;
using System.Linq;
using System.Reflection;
using System.Reflection.Emit;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using ExcelDna.Integration;
using hengduanmian;
using Jint;

namespace LLexcel;

public static class JsScriptingEngine
{
    private static readonly HashSet<string> _registeredNames = new(StringComparer.OrdinalIgnoreCase);
    private static string _funcFilePath = "";

    public const string ApiHelpText = """
================= LL-excel JavaScript 二次开发 API 速查 =================
【一、原生 Excel 公式库：LL_Scripts/function.js】
  // @desc 计算斜交圆管涵实际长度
  // @param w 正交宽度(m)
  // @param deg 斜交角度(度)
  function hanChang(w, deg) { return Number(w) / Math.cos(Number(deg) * Math.PI / 180.0); }
  保存后直接在单元格输入：=hanChang(B2, C2)

【二、统一一级命名空间 LL.*（支持 VS Code / 工作台全中文智能提示）】
  • LL.log(msg) / LL.drawCad(fn) / LL.exportDxf(path, fn) / LL.exportSvg(path, fn)
  • LL.cad.layer(name, color) / line(x1,y1,x2,y2,layer) / pline(pts,layer,closed) / text(...)
  • LL.cad.pickPoint(prompt) / LL.cad.selection()
  • LL.excel.selection() / LL.excel.setCell(rOff, cOff, val)
  • LL.hdm.projects() / compute(proj, k) / k2xy(proj, k, b, z) / xy2k(proj, x, y) / centerH(proj, k)
  • LL.geo.k2str(k) / str2k(s) / polyArea(pts) / interpY(pts, x)
=========================================================================
""";

    public static string GetScriptsDir()
    {
        string dir = Path.Combine(Path.GetDirectoryName(ExcelDnaUtil.XllPath) ?? AppDomain.CurrentDomain.BaseDirectory, "LL_Scripts");
        if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);

        string fnFile = Path.Combine(dir, "function.js");
        if (!File.Exists(fnFile))
            File.WriteAllText(fnFile, "// 专属 Excel 公式库：顶层 function 自动注册为 Excel 原生顶级公式\n// @desc 根据正交宽度与斜交角度(度)计算涵洞斜长\n// @param w 正交宽度(m)\n// @param deg 斜交角度(度)\nfunction hanChang(w, deg) {\n    return Number(w || 0) / Math.cos(Number(deg || 0) * Math.PI / 180.0);\n}\n", new UTF8Encoding(false));

        string cadCmdFile = Path.Combine(dir, "cad_commands.js");
        if (!File.Exists(cadCmdFile))
            File.WriteAllText(cadCmdFile, "// AutoCAD 自定义原生命令库（修改后输入 LL_RELOAD 热刷新）\n// @cad_cmd LL_ZB 连续点选屏幕标注测量坐标(X北/Y东)\nfunction LL_ZB() {\n    while (true) {\n        var pt = LL.cad.pickPoint(\"请点击标注点 (按ESC结束):\");\n        if (!pt) break;\n        LL.cad.text(\"X=\" + pt.y.toFixed(3) + \" Y=\" + pt.x.toFixed(3), pt.x, pt.y, 2.5, \"坐标标注\", 0, 0);\n    }\n}\n", new UTF8Encoding(false));

        File.WriteAllText(Path.Combine(dir, "ll.d.ts"), """
declare namespace LL {
    function log(msg: any): void;
    function drawCad(fnName: string): void;
    function exportDxf(outPath: string, fnName: string): void;
    function exportSvg(outPath: string, fnName: string): void;
    namespace cad {
        function layer(name: string, aciColor?: number): void;
        function line(x1: number, y1: number, x2: number, y2: number, layer?: string): void;
        function pline(pts: number[][], layer?: string, closed?: boolean): void;
        function text(txt: string, x: number, y: number, height: number, layer?: string, rotDeg?: number, align?: number): void;
        function pickPoint(prompt?: string): { x: number; y: number; z: number } | null;
        function selection(): Array<{ type: string; layer: string; [key: string]: any }>;
    }
    namespace excel {
        function selection(): any[][];
        function setCell(rOff: number, cOff: number, val: any): void;
    }
    namespace hdm {
        function projects(): string[];
        function compute(proj: string, k: number): { Success: boolean; Error: string; FillArea: number; CutArea: number; ClearArea: number; CenterY: number };
        function k2xy(proj: string, k: number, b: number, z: number): number[];
        function xy2k(proj: string, x: number, y: number): number[];
        function centerH(proj: string, k: number): number;
    }
    namespace geo {
        function k2str(k: number): string;
        function str2k(kStr: string): number;
        function polyArea(pts: number[][]): number;
        function interpY(pts: number[][], x: number): number;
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
                if (_registeredNames.Contains(fn) || fn.StartsWith("LL_", StringComparison.OrdinalIgnoreCase) || Regex.IsMatch(fn, @"^[A-Za-z]{1,3}\d+$")) continue;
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
                for (int i = 0; i < args.Length; i++) mb.DefineParameter(i + 1, ParameterAttributes.None, args[i].Split('|')[0]); argAttrs.Add(args.Select(a => (object)new ExcelArgumentAttribute { Name = a.Split('|')[0], Description = a.Contains('|') ? a.Split('|')[1] : $"参数 {a}" }).ToList());
                _registeredNames.Add(fn);
            }
            var built = tb.CreateType();
            ExcelIntegration.RegisterMethods(candidates.Select(c => built.GetMethod(c.fn)!).ToList(), fnAttrs, argAttrs);
            try { ExcelDna.IntelliSense.IntelliSenseServer.Refresh(); } catch { }
            return candidates.Count;
        }
        catch { return 0; }
    }

    private static double[,] To2D(double[][] jag)
    {
        int r = jag.Length, c = r > 0 ? jag[0].Length : 0;
        var res = new double[r, c];
        for (int i = 0; i < r; i++) for (int j = 0; j < c; j++) res[i, j] = jag[i][j];
        return res;
    }

    private static object BuildGeoApi() => new
    {
        k2str = new Func<double, string>(k => LL.hua_Num2K(k)),
        str2k = new Func<string, double>(s => double.Parse(Regex.Replace(s, "^[A-Za-z]+", "").Replace("+", ""))),
        polyArea = new Func<double[][], double>(pts => LL.hua_PolygonArea(To2D(pts))),
        interpY = new Func<double[][], double, double>((pts, x) => LL.FromXgetY(To2D(pts), x))
    };

    private static object BuildHdmApi() => new
    {
        projects = new Func<string[]>(() => HdmProjectManager.GetAvailableProjectNames().ToArray()),
        compute = new Func<string, double, object>((proj, k) =>
        {
            var (pd, road) = HdmProjectManager.ResolveProjectAndRoad(proj);
            pd.SwitchRoad(pd.GetPqxForRoad(road), road ?? "主线");
            var cr = pd.GetCalculatorForRoad(road).Compute(k);
            if (!cr.Success || cr.Result == null) return new { Success = false, Error = cr.ErrorMessage, FillArea = 0.0, CutArea = 0.0, ClearArea = 0.0, CenterY = 0.0 };
            return new { Success = true, Error = "", cr.Result.FillArea, cr.Result.CutArea, cr.Result.ClearArea, cr.Result.CenterY };
        }),
        k2xy = new Func<string, double, double, double, double[]>((proj, k, b, z) => { var (pd, road) = HdmProjectManager.ResolveProjectAndRoad(proj); return LL.hua_Dantiaoxianludange(To2D(pd.GetPqxForRoad(road)), k, b, z); }),
        xy2k = new Func<string, double, double, double[]>((proj, x, y) => { var (pd, road) = HdmProjectManager.ResolveProjectAndRoad(proj); return LL.hua_Fs(To2D(pd.GetPqxForRoad(road)), x, y); }),
        centerH = new Func<string, double, double>((proj, k) => { var (pd, _) = HdmProjectManager.ResolveProjectAndRoad(proj); return LL.hua_H(pd.Sqx, k); })
    };
    public static object InvokeUdf(string fnName, object[] rawArgs)
    {
        try
        {
            if (string.IsNullOrEmpty(_funcFilePath) || !File.Exists(_funcFilePath)) return "#ERR: 找不到 function.js";
            var eng = new Engine(opts => opts.TimeoutInterval(TimeSpan.FromSeconds(5)).LimitRecursion(64));
            eng.SetValue("LL", new { geo = BuildGeoApi(), hdm = BuildHdmApi() });
            eng.Execute(File.ReadAllText(_funcFilePath, Encoding.UTF8));
            return eng.Invoke(fnName, rawArgs.Select(v => (v is ExcelMissing || v is ExcelEmpty) ? (object)0.0 : v).ToArray()).ToObject() ?? "";
        }
        catch (Exception ex) { return $"#JS公式[{fnName}]错误: {ex.Message}"; }
    }

    private static Engine CreateEngine(Action<string>? logger = null, object[,]? selSnapshot = null, Action<int, int, object>? cellWriter = null, AcadComCanvas? directCad = null)
    {
        var eng = new Engine(opts => opts.TimeoutInterval(TimeSpan.FromSeconds(10)).LimitRecursion(128));
        directCad ??= new AcadComCanvas(null!, HdmPlotConfig.Load());
        eng.SetValue("__raw_cad", directCad);
        eng.SetValue("__pick_pt", new Func<string, object?>(pr => { string? raw = AcadBridgeClient.PickPointJson(string.IsNullOrWhiteSpace(pr) ? "\n请指定点: " : "\n" + pr + " "); if (string.IsNullOrEmpty(raw)) return null; using var doc = JsonDocument.Parse(raw); if (!doc.RootElement.TryGetProperty("ok", out var ok) || !ok.GetBoolean()) return null; return new { x = doc.RootElement.GetProperty("x").GetDouble(), y = doc.RootElement.GetProperty("y").GetDouble(), z = doc.RootElement.GetProperty("z").GetDouble() }; }));
        eng.SetValue("__get_sel", new Func<string>(() => AcadBridgeClient.GetSelectionJson() ?? "{\"ok\":false,\"entities\":[]}"));
        eng.SetValue("LL", new
        {
            log = new Action<object>(msg => logger?.Invoke(msg?.ToString() ?? "")), hdm = BuildHdmApi(), geo = BuildGeoApi(),
            excel = new { selection = new Func<object[][]>(() => { if (selSnapshot == null) return Array.Empty<object[]>(); int rLen = selSnapshot.GetLength(0), cLen = selSnapshot.GetLength(1); var rows = new object[rLen][]; for (int r = 0; r < rLen; r++) { rows[r] = new object[cLen]; for (int c = 0; c < cLen; c++) rows[r][c] = selSnapshot[r, c]; } return rows; }), setCell = new Action<int, int, object>((rOff, cOff, val) => cellWriter?.Invoke(rOff, cOff, val)) },
            exportDxf = new Action<string, string>((p, fn) => RunCanvasScript(eng, new DxfCanvas(), p, fn)), exportSvg = new Action<string, string>((p, fn) => RunCanvasScript(eng, new SvgCanvas(), p, fn)),
            drawCad = new Action<string>(fn => { dynamic? acad = null; try { acad = autocadexcel.myutiles.GetObject("AutoCAD.Application"); } catch { } dynamic? ms = acad?.ActiveDocument?.ModelSpace; if (ms == null) throw new Exception("请先打开 AutoCAD！"); RunCanvasScript(eng, new AcadComCanvas(ms, HdmPlotConfig.Load()), "", fn); })
        });
        eng.SetValue("ApiHelpText", ApiHelpText);
        eng.Execute("LL.cad = { layer: function(n,c){__raw_cad.EnsureLayer(n,c||7);}, line: function(x1,y1,x2,y2,l){__raw_cad.AddLine(x1,y1,x2,y2,l||'0');}, pline: function(p,l,c){__raw_cad.AddPolyline(p,l||'0',!!c);}, text: function(t,x,y,h,l,r,a){__raw_cad.AddText(String(t),x,y,h||2.5,l||'0',r||0,a||0);}, pickPoint: __pick_pt, selection: function(){return JSON.parse(__get_sel()).entities;} };");
        return eng;
    }

    private static void RunCanvasScript(Engine eng, IHdmCanvas canvas, string outPath, string drawFnName) { canvas.EnsureLayer("JS_自定义图层", 3); eng.SetValue("canvas", canvas); eng.Invoke(drawFnName, canvas); canvas.SaveOrFinish(outPath); }

    public static string ExecuteScript(string code, object[,]? selSnapshot, Action<int, int, object>? cellWriter)
    {
        var logs = new StringBuilder(); var directCad = new AcadComCanvas(null!, HdmPlotConfig.Load());
        var eng = CreateEngine(line => logs.AppendLine(line), selSnapshot, cellWriter, directCad);
        var val = eng.Evaluate(code); directCad.SaveOrFinish(null);
        if (!val.IsUndefined() && !val.IsNull()) logs.AppendLine($"[返回值] {val}");
        return logs.Length > 0 ? logs.ToString().Replace("\r\n", "\n").Replace("\n", Environment.NewLine) : "✅ 脚本执行成功（无控制台输出）。";
    }

    [ExcelFunction(Name = "LL_JS", Category = "刘建华JS公式", Description = "执行自定义 JavaScript 表达式或 LL_Scripts/*.js 中的函数")]
    public static object LL_JS([ExcelArgument(Name = "脚本或表达式")] string scriptOrExpr, [ExcelArgument(Name = "参数a")] object a, [ExcelArgument(Name = "参数b")] object b, [ExcelArgument(Name = "参数c")] object c, [ExcelArgument(Name = "参数d")] object d)
    {
        try
        {
            if (string.IsNullOrWhiteSpace(scriptOrExpr)) return "#ERR: 空表达式";
            var eng = new Engine(opts => opts.TimeoutInterval(TimeSpan.FromSeconds(5)).LimitRecursion(64));
            eng.SetValue("LL", new { geo = BuildGeoApi(), hdm = BuildHdmApi() });
            object Norm(object v) => (v is ExcelMissing || v is ExcelEmpty) ? 0.0 : v;
            object na = Norm(a), nb = Norm(b), nc = Norm(c), nd = Norm(d);
            int dot = scriptOrExpr.IndexOf('.');
            if (dot > 0 && !scriptOrExpr.Contains(' ') && !scriptOrExpr.Contains('('))
            {
                string fk = scriptOrExpr.Substring(0, dot), fn = scriptOrExpr.Substring(dot + 1);
                string p = Path.Combine(GetScriptsDir(), fk.EndsWith(".js", StringComparison.OrdinalIgnoreCase) ? fk : fk + ".js");
                if (!File.Exists(p)) return $"#ERR: 找不到 {fk}.js";
                eng.Execute(File.ReadAllText(p, Encoding.UTF8)); return eng.Invoke(fn, na, nb, nc, nd).ToObject() ?? "";
            }
            eng.SetValue("a", na); eng.SetValue("b", nb); eng.SetValue("c", nc); eng.SetValue("d", nd);
            return eng.Evaluate(scriptOrExpr).ToObject() ?? "";
        }
        catch (Exception ex) { return "#JS_ERR: " + ex.Message; }
    }

    private static bool _hostStarted = false;
    public static void StartCadHostPipeServer()
    {
        if (_hostStarted) return; _hostStarted = true;
        Task.Run(async () => { while (true) { try { using var server = new NamedPipeServerStream("LL_EXCEL_JS_HOST", PipeDirection.InOut, 4, PipeTransmissionMode.Byte, PipeOptions.Asynchronous); await server.WaitForConnectionAsync(); using var reader = new StreamReader(server, Encoding.UTF8, false, 4096, true); using var writer = new StreamWriter(server, new UTF8Encoding(false), 4096, true) { AutoFlush = true }; string? cmd = await reader.ReadLineAsync(); if (!string.IsNullOrWhiteSpace(cmd)) await writer.WriteLineAsync(ExecuteCadCommand(cmd.Trim())); } catch { await Task.Delay(100); } } });
    }

    private static string ExecuteCadCommand(string cmdName)
    {
        try { string dir = GetScriptsDir(); var eng = CreateEngine(); foreach (string f in Directory.GetFiles(dir, "*.js")) eng.Execute(File.ReadAllText(f, Encoding.UTF8)); eng.Invoke(cmdName); return $"[LL-excel] 命令 {cmdName} 执行完成。"; }
        catch (Exception ex) { return $"[LL-excel] {cmdName} 执行出错: {ex.Message}"; }
    }
}
