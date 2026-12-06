using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.IO.Pipes;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
#if NET48
using System.Web.Script.Serialization;
#else
using System.Text.Json;
#endif
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.Colors;
using Autodesk.AutoCAD.DatabaseServices;
using Autodesk.AutoCAD.EditorInput;
using Autodesk.AutoCAD.Geometry;
using Autodesk.AutoCAD.Runtime;

[assembly: ExtensionApplication(typeof(LLAcadBridge.BridgeExtension))]

namespace LLAcadBridge;

public sealed class BridgeExtension : IExtensionApplication
{
    private CancellationTokenSource? _cts;
    public void Initialize() { DynamicCadCommands.LoadFromScriptsDir(); _cts = new CancellationTokenSource(); Task.Run(() => PipeServerLoop(_cts.Token)); }
    public void Terminate() => _cts?.Cancel();

    private static string ToJson(System.Object obj) =>
#if NET48
        new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.Serialize(obj);
#else
        JsonSerializer.Serialize(obj);
#endif

    private static Dictionary<string, System.Object?> ParseDict(string json)
    {
#if NET48
        return new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.Deserialize<Dictionary<string, System.Object?>>(json) ?? new();
#else
        using var doc = JsonDocument.Parse(json);
        return (Dictionary<string, System.Object?>)ConvEl(doc.RootElement)!;
#endif
    }

#if !NET48
    private static System.Object? ConvEl(JsonElement el) => el.ValueKind switch
    {
        JsonValueKind.Object => el.EnumerateObject().ToDictionary(p => p.Name, p => ConvEl(p.Value)),
        JsonValueKind.Array => el.EnumerateArray().Select(ConvEl).ToList(),
        JsonValueKind.String => el.GetString(),
        JsonValueKind.Number => el.TryGetInt64(out long l) ? l : el.GetDouble(),
        JsonValueKind.True => true, JsonValueKind.False => false, _ => null
    };
#endif

    private static async Task PipeServerLoop(CancellationToken token)
    {
        while (!token.IsCancellationRequested)
        {
            try
            {
                using var server = new NamedPipeServerStream("LL_ACAD_BRIDGE", PipeDirection.InOut, 4, PipeTransmissionMode.Byte, PipeOptions.Asynchronous);
                await server.WaitForConnectionAsync(token);
                using var reader = new StreamReader(server, Encoding.UTF8, false, 65536, true);
                using var writer = new StreamWriter(server, new UTF8Encoding(false), 65536, true) { AutoFlush = true };
                string? line = await reader.ReadLineAsync();
                if (string.IsNullOrWhiteSpace(line)) continue;
                var tcs = new TaskCompletionSource<string>();
                Application.Idle += OnIdle;
                void OnIdle(System.Object? s, EventArgs e)
                {
                    Application.Idle -= OnIdle;
                    try { tcs.SetResult(ExecuteOnMainThread(line)); }
                    catch (System.Exception ex) { tcs.SetResult(ToJson(new Dictionary<string, System.Object?> { ["ok"] = false, ["err"] = ex.Message })); }
                }
                await writer.WriteLineAsync(await tcs.Task);
            }
            catch (OperationCanceledException) { break; }
            catch { await Task.Delay(50, token); }
        }
    }

    private static double Dbl(Dictionary<string, System.Object?> d, string k, double def = 0) => d.TryGetValue(k, out var v) && v != null ? Convert.ToDouble(v) : def;
    private static string Str(Dictionary<string, System.Object?> d, string k, string def = "") => d.TryGetValue(k, out var v) && v != null ? Convert.ToString(v) ?? def : def;
    private static string ExecuteOnMainThread(string jsonReq)
    {
        var root = ParseDict(jsonReq);
        string action = Str(root, "action", "draw");
        if (action == "ping") return ToJson(new Dictionary<string, System.Object?> { ["ok"] = true, ["ver"] = Application.Version.ToString() });

        var doc = Application.DocumentManager.MdiActiveDocument;
        if (doc == null) return ToJson(new Dictionary<string, System.Object?> { ["ok"] = false, ["err"] = "No active doc" });

        if (action == "getSelection") return HandleGetSelection(doc);
        if (action == "pickPoint")
        {
            var res = doc.Editor.GetPoint(Str(root, "prompt", "\n请指定点: "));
            if (res.Status != PromptStatus.OK) return ToJson(new Dictionary<string, System.Object?> { ["ok"] = false });
            return ToJson(new Dictionary<string, System.Object?> { ["ok"] = true, ["x"] = res.Value.X, ["y"] = res.Value.Y, ["z"] = res.Value.Z });
        }

        if (!root.TryGetValue("cmds", out var cmdsObj) || cmdsObj is not IEnumerable cmdsList)
            return ToJson(new Dictionary<string, System.Object?> { ["ok"] = true, ["count"] = 0 });

        int count = 0;
        using (doc.LockDocument())
        using (var tr = doc.Database.TransactionManager.StartTransaction())
        {
            var bt = (BlockTable)tr.GetObject(doc.Database.BlockTableId, OpenMode.ForRead);
            var ms = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForWrite);
            var lt = (LayerTable)tr.GetObject(doc.Database.LayerTableId, OpenMode.ForRead);
            var tst = (TextStyleTable)tr.GetObject(doc.Database.TextStyleTableId, OpenMode.ForRead);
            ObjectId EnsureTextStyle(string styleName, string shx, string bigFont, double xScale)
            {
                string sn = string.IsNullOrWhiteSpace(styleName) ? "HDM_STYLE" : styleName;
                TextStyleTableRecord tsr;
                ObjectId id;
                if (tst.Has(sn))
                {
                    id = tst[sn];
                    tsr = (TextStyleTableRecord)tr.GetObject(id, OpenMode.ForWrite);
                }
                else
                {
                    if (!tst.IsWriteEnabled) tst.UpgradeOpen();
                    tsr = new TextStyleTableRecord { Name = sn };
                    id = tst.Add(tsr);
                    tr.AddNewlyCreatedDBObject(tsr, true);
                }
                if (!string.IsNullOrWhiteSpace(shx)) tsr.FileName = shx;
                tsr.BigFontFileName = bigFont ?? "";
                if (xScale > 0.05) tsr.XScale = xScale;
                return id;
            }
            ObjectId activeStyleId = EnsureTextStyle("HDM_STYLE", "romans.shx", "gbcbig.shx", 0.75);
            var cache = new Dictionary<string, ObjectId>(StringComparer.OrdinalIgnoreCase);

            ObjectId EnsureLayer(string lName, short col = 7)
            {
                string n = string.IsNullOrWhiteSpace(lName) ? "0" : lName;
                if (cache.TryGetValue(n, out var id)) return id;
                if (lt.Has(n)) return cache[n] = lt[n];
                if (!lt.IsWriteEnabled) lt.UpgradeOpen();
                var ltr = new LayerTableRecord { Name = n, Color = Color.FromColorIndex(ColorMethod.ByAci, col) };
                var newId = lt.Add(ltr); tr.AddNewlyCreatedDBObject(ltr, true);
                return cache[n] = newId;
            }

            foreach (var raw in cmdsList)
            {
                if (raw is not Dictionary<string, System.Object?> item) continue;
                string cmd = Str(item, "cmd").ToLowerInvariant(), layer = Str(item, "layer", "0");
                if (cmd == "style") { activeStyleId = EnsureTextStyle(Str(item, "name", "HDM_STYLE"), Str(item, "shx", "romans.shx"), Str(item, "bigFont", "gbcbig.shx"), Dbl(item, "widthFactor", 0.75)); count++; }
                else if (cmd == "layer") { EnsureLayer(Str(item, "name", "0"), (short)Dbl(item, "color", 7)); count++; }
                else if (cmd == "point") { var p = new DBPoint(new Point3d(Dbl(item, "x"), Dbl(item, "y"), Dbl(item, "z"))) { LayerId = EnsureLayer(layer) }; ms.AppendEntity(p); tr.AddNewlyCreatedDBObject(p, true); count++; }
                else if (cmd == "line") { var l = new Line(new Point3d(Dbl(item, "x1"), Dbl(item, "y1"), 0), new Point3d(Dbl(item, "x2"), Dbl(item, "y2"), 0)) { LayerId = EnsureLayer(layer) }; ms.AppendEntity(l); tr.AddNewlyCreatedDBObject(l, true); count++; }
                else if (cmd == "pline" && item.TryGetValue("points", out var ptsObj) && ptsObj is IEnumerable ptsEnum)
                {
                    bool cl = item.TryGetValue("closed", out var clObj) && clObj != null && Convert.ToBoolean(clObj);
                    var pl = new Polyline { Closed = cl, LayerId = EnsureLayer(layer) }; int idx = 0;
                    foreach (var pr in ptsEnum) if (pr is IList pL && pL.Count >= 2) pl.AddVertexAt(idx++, new Point2d(Convert.ToDouble(pL[0]), Convert.ToDouble(pL[1])), 0, 0, 0);
                    ms.AppendEntity(pl); tr.AddNewlyCreatedDBObject(pl, true); count++;
                }
                else if (cmd == "circle") { var c = new Circle(new Point3d(Dbl(item, "x"), Dbl(item, "y"), 0), Vector3d.ZAxis, Dbl(item, "r")) { LayerId = EnsureLayer(layer) }; ms.AppendEntity(c); tr.AddNewlyCreatedDBObject(c, true); count++; }
                else if (cmd == "text")
                {
                    double x = Dbl(item, "x"), y = Dbl(item, "y"), h = Dbl(item, "height", 0.35), rot = Dbl(item, "rot", 0) * Math.PI / 180.0, wf = Dbl(item, "widthFactor", 0.72);
                    int al = (int)Dbl(item, "align", 0);
                    var t = new DBText { TextString = Str(item, "text"), TextStyleId = activeStyleId, Height = h, Rotation = rot, WidthFactor = wf, Position = new Point3d(x, y, 0), LayerId = EnsureLayer(layer) };
                    if (al != 0) { t.HorizontalMode = (al == 1 || al == 4) ? TextHorizontalMode.TextCenter : (al == 2 ? TextHorizontalMode.TextRight : TextHorizontalMode.TextLeft); t.VerticalMode = al == 4 ? TextVerticalMode.TextVerticalMid : TextVerticalMode.TextBase; t.AlignmentPoint = new Point3d(x, y, 0); }
                    ms.AppendEntity(t); tr.AddNewlyCreatedDBObject(t, true); count++;
                }
            }
            tr.Commit();
        }
        return ToJson(new Dictionary<string, System.Object?> { ["ok"] = true, ["count"] = count });
    }

    private static string HandleGetSelection(Document doc)
    {
        var sel = doc.Editor.SelectImplied();
        if (sel.Status != PromptStatus.OK) sel = doc.Editor.GetSelection();
        var list = new List<Dictionary<string, System.Object?>>();
        if (sel.Status != PromptStatus.OK) return ToJson(new Dictionary<string, System.Object?> { ["ok"] = true, ["entities"] = list });
        using (var tr = doc.Database.TransactionManager.StartTransaction())
        {
            foreach (SelectedObject so in sel.Value)
            {
                if (so == null) continue;
                var ent = tr.GetObject(so.ObjectId, OpenMode.ForRead) as Entity;
                if (ent is Line ln) list.Add(new Dictionary<string, System.Object?> { ["type"] = "line", ["layer"] = ln.Layer, ["x1"] = ln.StartPoint.X, ["y1"] = ln.StartPoint.Y, ["x2"] = ln.EndPoint.X, ["y2"] = ln.EndPoint.Y });
                else if (ent is Polyline pl) { var pts = new List<double[]>(); for (int i = 0; i < pl.NumberOfVertices; i++) { var p = pl.GetPoint2dAt(i); pts.Add(new[] { p.X, p.Y }); } list.Add(new Dictionary<string, System.Object?> { ["type"] = "pline", ["layer"] = pl.Layer, ["closed"] = pl.Closed, ["points"] = pts }); }
                else if (ent is Circle cir) list.Add(new Dictionary<string, System.Object?> { ["type"] = "circle", ["layer"] = cir.Layer, ["x"] = cir.Center.X, ["y"] = cir.Center.Y, ["r"] = cir.Radius });
                else if (ent is DBPoint pt) list.Add(new Dictionary<string, System.Object?> { ["type"] = "point", ["layer"] = pt.Layer, ["x"] = pt.Position.X, ["y"] = pt.Position.Y, ["z"] = pt.Position.Z });
                else if (ent is DBText txt) list.Add(new Dictionary<string, System.Object?> { ["type"] = "text", ["layer"] = txt.Layer, ["x"] = txt.Position.X, ["y"] = txt.Position.Y, ["text"] = txt.TextString, ["height"] = txt.Height });
            }
            tr.Commit();
        }
        return ToJson(new Dictionary<string, System.Object?> { ["ok"] = true, ["entities"] = list });
    }
}
