using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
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
    private static bool _resolverHooked = false;

    private static void EnsureJintResolver()
    {
        if (_resolverHooked) return;
        _resolverHooked = true;
        AppDomain.CurrentDomain.AssemblyResolve += (_, args) =>
        {
            string shortName = new AssemblyName(args.Name).Name + ".dll";
            var asm = typeof(DynamicCadCommands).Assembly;
            string? res = asm.GetManifestResourceNames().FirstOrDefault(n => n.Equals(shortName, StringComparison.OrdinalIgnoreCase));
            if (res == null) return null;
            using var ms = new MemoryStream();
            asm.GetManifestResourceStream(res)!.CopyTo(ms);
            return Assembly.Load(ms.ToArray());
        };
    }

    [CommandMethod("LL_RELOAD")]
    public static void ReloadJsCommands()
    {
        int n = LoadFromScriptsDir();
        Application.DocumentManager.MdiActiveDocument?.Editor.WriteMessage($"\n[LL-excel] 已刷新加载 {n} 个自定义 JS CAD 命令。\n");
    }

    public static int LoadFromScriptsDir()
    {
        try
        {
            EnsureJintResolver();
            string dllDir = Path.GetDirectoryName(typeof(DynamicCadCommands).Assembly.Location) ?? "";
            string scriptsDir = Path.Combine(dllDir, "LL_Scripts");
            if (!Directory.Exists(scriptsDir)) return 0;

            foreach (string file in Directory.GetFiles(scriptsDir, "*.js"))
            {
                string code = File.ReadAllText(file, Encoding.UTF8);
                foreach (Match m in Regex.Matches(code, @"//\s*@cad_cmd\s+([a-zA-Z_][a-zA-Z0-9_]*)"))
                {
                    string cmd = m.Groups[1].Value.Trim().ToUpperInvariant();
                    if (_loadedCmds.Contains(cmd)) continue;
                    CommandCallback cb = () => RunLocalJsCommand(cmd);
                    _keepAlive.Add(cb);
                    Utils.AddCommand("LL_EXCEL_JS", cmd, cmd, CommandFlags.Modal | CommandFlags.Session, cb);
                    _loadedCmds.Add(cmd);
                }
            }
            return _loadedCmds.Count;
        }
        catch { return _loadedCmds.Count; }
    }

    private static void RunLocalJsCommand(string cmdName)
    {
        var doc = Application.DocumentManager.MdiActiveDocument;
        if (doc == null) return;
        var ed = doc.Editor;
        try
        {
            EnsureJintResolver();
            string dllDir = Path.GetDirectoryName(typeof(DynamicCadCommands).Assembly.Location) ?? "";
            string scriptsDir = Path.Combine(dllDir, "LL_Scripts");
            var eng = new Engine(o => o.TimeoutInterval(TimeSpan.FromSeconds(30)).LimitRecursion(128).MaxStatements(50000));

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
        catch (System.Exception ex) { ed.WriteMessage($"\n[LL-excel] {cmdName} 执行出错: {ex.Message}\n"); }
    }
}
