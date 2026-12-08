using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.Colors;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Internal;
using Autodesk.AutoCAD.Runtime;
using Jint;

namespace LLAcadBridge;

public static class DynamicCadCommands
{
    private static readonly HashSet<string> _loadedCmds = new(StringComparer.OrdinalIgnoreCase);
    private static readonly List<CommandCallback> _keepAlive = new();
    private static bool _idleHooked = false;

    public static int LoadFromScriptsDir()
    {
        if (!_idleHooked) { _idleHooked = true; Application.Idle += OnFirstIdle; }
        return 0;
    }

    private static void OnFirstIdle(object? sender, EventArgs e)
    {
        Application.Idle -= OnFirstIdle;
        try
        {
            int n = RegisterAll();
            var ed = Application.DocumentManager.MdiActiveDocument?.Editor;
            if (n > 0) ed?.WriteMessage($"\n[LL-excel] 已注册 {n} 个自定义 JS 命令: {string.Join(", ", _loadedCmds)}（输入 LL_RELOAD 刷新）\n");
        }
        catch (System.Exception ex)
        {
            Application.DocumentManager.MdiActiveDocument?.Editor?.WriteMessage($"\n[LL-excel] 注册 JS 命令警告: {ex.Message}\n");
        }
    }

    [CommandMethod("LL_RELOAD")]
    public static void ReloadJsCommands()
    {
        int n = RegisterAll();
        Application.DocumentManager.MdiActiveDocument?.Editor?.WriteMessage($"\n[LL-excel] 已刷新 {n} 个自定义 JS 命令: {string.Join(", ", _loadedCmds)}\n");
    }

    [CommandMethod("LL_JS", CommandFlags.Modal | CommandFlags.Session)]
    public static void PromptAndRunJs()
    {
        RegisterAll();
        var ed = Application.DocumentManager.MdiActiveDocument?.Editor;
        if (ed == null) return;
        var res = ed.GetString($"\n请输入 JS 命令名 ({string.Join("/", _loadedCmds)}): ");
        if (res.Status == PromptStatus.OK && !string.IsNullOrWhiteSpace(res.StringResult))
            SafeDispatch(res.StringResult.Trim());
    }

    private static string GetScriptsDir()
    {
        string dllDir = Path.GetDirectoryName(typeof(DynamicCadCommands).Assembly.Location) ?? "";
        string dir = Path.Combine(dllDir, "LL_Scripts");
        if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
        return dir;
    }

    private static int RegisterAll()
    {
        string scriptsDir = GetScriptsDir();
        foreach (string file in Directory.GetFiles(scriptsDir, "*.js"))
        {
            string code = File.ReadAllText(file, Encoding.UTF8);
            foreach (Match m in Regex.Matches(code, @"//\s*@cad_cmd\s+([a-zA-Z_][a-zA-Z0-9_]*)"))
            {
                string cmd = m.Groups[1].Value.Trim().ToUpperInvariant();
                if (_loadedCmds.Contains(cmd)) continue;
                CommandCallback cb = () => SafeDispatch(cmd);
                _keepAlive.Add(cb);
                Utils.AddCommand("LL_EXCEL_JS", cmd, cmd, CommandFlags.Modal | CommandFlags.Session, cb);
                _loadedCmds.Add(cmd);
            }
        }
        return _loadedCmds.Count;
    }

    private static void SafeDispatch(string cmdName)
    {
        var doc = Application.DocumentManager.MdiActiveDocument;
        if (doc == null) return;
        try { ExecuteJintCore(doc, GetScriptsDir(), cmdName); }
        catch (System.Exception ex) { doc.Editor.WriteMessage($"\n[LL-excel] {cmdName} 执行出错: {ex.Message}\n"); }
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static void ExecuteJintCore(Document doc, string scriptsDir, string cmdName)
    {
        var ed = doc.Editor;
        #if NET48
        var eng = new Engine(o => o.TimeoutInterval(TimeSpan.FromSeconds(30)).LimitRecursion(128));
#else
        var eng = new Engine(o => o.TimeoutInterval(TimeSpan.FromSeconds(30)).LimitRecursion(128));
#endif

        void WithTx(Action<Transaction, BlockTableRecord, LayerTable> act)
        {
            using (doc.LockDocument())
            using (var tr = doc.Database.TransactionManager.StartTransaction())
            {
                var bt = (BlockTable)tr.GetObject(doc.Database.BlockTableId, OpenMode.ForRead);
                var ms = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForWrite);
                var lt = (LayerTable)tr.GetObject(doc.Database.LayerTableId, OpenMode.ForRead);
                act(tr, ms, lt);
                tr.Commit();
            }
        }

        ObjectId GetLayer(Transaction tr, LayerTable lt, string name, short col = 7)
        {
            string n = string.IsNullOrWhiteSpace(name) ? "0" : name;
            if (lt.Has(n)) return lt[n];
            if (!lt.IsWriteEnabled) lt.UpgradeOpen();
            var ltr = new LayerTableRecord { Name = n, Color = Color.FromColorIndex(ColorMethod.ByAci, col) };
            var id = lt.Add(ltr); tr.AddNewlyCreatedDBObject(ltr, true);
            return id;
        }

        eng.SetValue("LL", new
        {
            log = new Action<object>(m => ed.WriteMessage("\n" + (m?.ToString() ?? "") + "\n")),
            geo = new
            {
                k2str = new Func<double, string>(k => { int km = (int)(k / 1000); double r = k - km * 1000; return $"K{km}+{r:0.###}"; }),
                str2k = new Func<string, double>(s => double.Parse(Regex.Replace(s, "^[A-Za-z]+", "").Replace("+", ""))),
                polyArea = new Func<double[][], double>(pts => { double a = 0; for (int i = 0; i < pts.Length; i++) { var p1 = pts[i]; var p2 = pts[(i + 1) % pts.Length]; a += p1[0] * p2[1] - p2[0] * p1[1]; } return Math.Abs(a) * 0.5; })
            },
            cad = new
            {
                layer = new Action<string, int>((n, c) => WithTx((tr, _, lt) => GetLayer(tr, lt, n, (short)(c == 0 ? 7 : c)))),
                line = new Action<double, double, double, double, string>((x1, y1, x2, y2, l) => WithTx((tr, ms, lt) => { var ln = new Line(new Point3d(x1, y1, 0), new Point3d(x2, y2, 0)) { LayerId = GetLayer(tr, lt, l) }; ms.AppendEntity(ln); tr.AddNewlyCreatedDBObject(ln, true); })),
                pline = new Action<double[][], string, bool>((pts, l, cl) => WithTx((tr, ms, lt) => { var pl = new Polyline { Closed = cl, LayerId = GetLayer(tr, lt, l) }; for (int i = 0; i < pts.Length; i++) pl.AddVertexAt(i, new Point2d(pts[i][0], pts[i][1]), 0, 0, 0); ms.AppendEntity(pl); tr.AddNewlyCreatedDBObject(pl, true); })),
                text = new Action<string, double, double, double, string, double, int>((t, x, y, h, l, rot, al) => WithTx((tr, ms, lt) => { var tx = new DBText { TextString = t, Height = h <= 0 ? 2.5 : h, Rotation = rot * Math.PI / 180.0, Position = new Point3d(x, y, 0), LayerId = GetLayer(tr, lt, l) }; if (al != 0) { tx.HorizontalMode = (al == 1 || al == 4) ? TextHorizontalMode.TextCenter : (al == 2 ? TextHorizontalMode.TextRight : TextHorizontalMode.TextLeft); tx.VerticalMode = al == 4 ? TextVerticalMode.TextVerticalMid : TextVerticalMode.TextBase; tx.AlignmentPoint = new Point3d(x, y, 0); } ms.AppendEntity(tx); tr.AddNewlyCreatedDBObject(tx, true); })),
                pickPoint = new Func<string, object?>(pr => { var r = ed.GetPoint(string.IsNullOrWhiteSpace(pr) ? "\n请指定点: " : "\n" + pr + " "); return r.Status == PromptStatus.OK ? new { x = r.Value.X, y = r.Value.Y, z = r.Value.Z } : null; })
            }
        });

        foreach (string f in Directory.GetFiles(scriptsDir, "*.js"))
            eng.Execute(File.ReadAllText(f, Encoding.UTF8));
        eng.Invoke(cmdName);
    }
}


