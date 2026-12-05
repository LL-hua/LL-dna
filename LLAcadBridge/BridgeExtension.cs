using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Pipes;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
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

    public void Initialize()
    {
        _cts = new CancellationTokenSource();
        Task.Run(() => PipeServerLoop(_cts.Token));
    }

    public void Terminate() => _cts?.Cancel();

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
                void OnIdle(object? s, EventArgs e)
                {
                    Application.Idle -= OnIdle;
                    try { tcs.SetResult(ExecuteOnMainThread(line)); }
                    catch (System.Exception ex) { tcs.SetResult(JsonSerializer.Serialize(new { ok = false, err = ex.Message })); }
                }

                string resp = await tcs.Task;
                await writer.WriteLineAsync(resp);
            }
            catch (OperationCanceledException) { break; }
            catch { await Task.Delay(50, token); }
        }
    }

    private static string ExecuteOnMainThread(string jsonReq)
    {
        using var doc = JsonDocument.Parse(jsonReq);
        var root = doc.RootElement;
        string action = root.GetProperty("action").GetString() ?? "draw";

        if (action == "ping")
            return JsonSerializer.Serialize(new { ok = true, ver = Application.Version.ToString() });

        var activeDoc = Application.DocumentManager.MdiActiveDocument;
        if (activeDoc == null)
            return JsonSerializer.Serialize(new { ok = false, err = "No active AutoCAD document" });

        if (action == "getSelection")
            return HandleGetSelection(activeDoc);

        if (action == "pickPoint")
        {
            string prompt = root.TryGetProperty("prompt", out var pEl) ? (pEl.GetString() ?? "\n请指定点: ") : "\n请指定点: ";
            var res = activeDoc.Editor.GetPoint(prompt);
            if (res.Status != PromptStatus.OK)
                return JsonSerializer.Serialize(new { ok = false, cancelled = true });
            return JsonSerializer.Serialize(new { ok = true, x = res.Value.X, y = res.Value.Y, z = res.Value.Z });
        }

        // action == "draw": 单个数据库事务内极速批量创建图元（5000图元 < 30ms）
        var cmds = root.GetProperty("cmds");
        int count = 0;
        using (activeDoc.LockDocument())
        using (var tr = activeDoc.Database.TransactionManager.StartTransaction())
        {
            var bt = (BlockTable)tr.GetObject(activeDoc.Database.BlockTableId, OpenMode.ForRead);
            var ms = (BlockTableRecord)tr.GetObject(bt[BlockTableRecord.ModelSpace], OpenMode.ForWrite);
            var lt = (LayerTable)tr.GetObject(activeDoc.Database.LayerTableId, OpenMode.ForRead);
            var layerCache = new Dictionary<string, ObjectId>(StringComparer.OrdinalIgnoreCase);

            ObjectId EnsureLayer(string? layerName, short colorIdx = 7)
            {
                string name = string.IsNullOrWhiteSpace(layerName) ? "0" : layerName!;
                if (layerCache.TryGetValue(name, out var cached)) return cached;
                if (lt.Has(name))
                {
                    var id = lt[name];
                    layerCache[name] = id;
                    return id;
                }
                if (!lt.IsWriteEnabled) lt.UpgradeOpen();
                var ltr = new LayerTableRecord { Name = name, Color = Color.FromColorIndex(ColorMethod.ByAci, colorIdx) };
                var newId = lt.Add(ltr);
                tr.AddNewlyCreatedDBObject(ltr, true);
                layerCache[name] = newId;
                return newId;
            }

            foreach (var item in cmds.EnumerateArray())
            {
                string cmd = (item.GetProperty("cmd").GetString() ?? "").ToLowerInvariant();
                string? layer = item.TryGetProperty("layer", out var lEl) ? lEl.GetString() : null;

                if (cmd == "layer")
                {
                    string name = item.TryGetProperty("name", out var nEl) ? (nEl.GetString() ?? "0") : "0";
                    short col = item.TryGetProperty("color", out var cEl) ? (short)cEl.GetInt32() : (short)7;
                    EnsureLayer(name, col);
                    count++;
                }
                else if (cmd == "point")
                {
                    double x = item.GetProperty("x").GetDouble(), y = item.GetProperty("y").GetDouble();
                    double z = item.TryGetProperty("z", out var zEl) ? zEl.GetDouble() : 0.0;
                    var pt = new DBPoint(new Point3d(x, y, z)) { LayerId = EnsureLayer(layer) };
                    ms.AppendEntity(pt); tr.AddNewlyCreatedDBObject(pt, true); count++;
                }
                else if (cmd == "line")
                {
                    double x1 = item.GetProperty("x1").GetDouble(), y1 = item.GetProperty("y1").GetDouble();
                    double x2 = item.GetProperty("x2").GetDouble(), y2 = item.GetProperty("y2").GetDouble();
                    var ln = new Line(new Point3d(x1, y1, 0), new Point3d(x2, y2, 0)) { LayerId = EnsureLayer(layer) };
                    ms.AppendEntity(ln); tr.AddNewlyCreatedDBObject(ln, true); count++;
                }
                else if (cmd == "pline")
                {
                    var ptsArr = item.GetProperty("points");
                    bool closed = item.TryGetProperty("closed", out var clEl) && clEl.GetBoolean();
                    var pl = new Polyline { Closed = closed, LayerId = EnsureLayer(layer) };
                    int idx = 0;
                    foreach (var p in ptsArr.EnumerateArray())
                        pl.AddVertexAt(idx++, new Point2d(p[0].GetDouble(), p[1].GetDouble()), 0, 0, 0);
                    ms.AppendEntity(pl); tr.AddNewlyCreatedDBObject(pl, true); count++;
                }
                else if (cmd == "circle")
                {
                    double x = item.GetProperty("x").GetDouble(), y = item.GetProperty("y").GetDouble(), r = item.GetProperty("r").GetDouble();
                    var cir = new Circle(new Point3d(x, y, 0), Vector3d.ZAxis, r) { LayerId = EnsureLayer(layer) };
                    ms.AppendEntity(cir); tr.AddNewlyCreatedDBObject(cir, true); count++;
                }
                else if (cmd == "text")
                {
                    double x = item.GetProperty("x").GetDouble(), y = item.GetProperty("y").GetDouble();
                    string txtStr = item.GetProperty("text").GetString() ?? "";
                    double h = item.TryGetProperty("height", out var hEl) ? hEl.GetDouble() : 0.35;
                    double rot = item.TryGetProperty("rot", out var rEl) ? rEl.GetDouble() * Math.PI / 180.0 : 0.0;
                    int align = item.TryGetProperty("align", out var aEl) ? aEl.GetInt32() : 0;
                    double wf = item.TryGetProperty("widthFactor", out var wfEl) ? wfEl.GetDouble() : 0.72;

                    var dbTxt = new DBText
                    {
                        TextString = txtStr,
                        Height = h,
                        Rotation = rot,
                        WidthFactor = wf,
                        Position = new Point3d(x, y, 0),
                        LayerId = EnsureLayer(layer)
                    };
                    if (align != 0)
                    {
                        dbTxt.HorizontalMode = (align == 1 || align == 4) ? TextHorizontalMode.TextCenter : (align == 2 ? TextHorizontalMode.TextRight : TextHorizontalMode.TextLeft);
                        dbTxt.VerticalMode = align == 4 ? TextVerticalMode.TextVerticalMid : TextVerticalMode.TextBase;
                        dbTxt.AlignmentPoint = new Point3d(x, y, 0);
                    }
                    ms.AppendEntity(dbTxt); tr.AddNewlyCreatedDBObject(dbTxt, true); count++;
                }
            }
            tr.Commit();
        }
        return JsonSerializer.Serialize(new { ok = true, count });
    }

    private static string HandleGetSelection(Document doc)
    {

var selRes = doc.Editor.SelectImplied();
if (selRes.Status != PromptStatus.OK)
selRes = doc.Editor.GetSelection();
if (selRes.Status != PromptStatus.OK)
return JsonSerializer.Serialize(new { ok = true, entities = Array.Empty() });
var list = new List();
using (var tr = doc.Database.TransactionManager.StartTransaction())
{
foreach (SelectedObject so in selRes.Value)
{
if (so == null) continue;
var ent = tr.GetObject(so.ObjectId, OpenMode.ForRead) as Entity;
if (ent is Line ln)
list.Add(new { type = "line", layer = ln.Layer, x1 = ln.StartPoint.X, y1 = ln.StartPoint.Y, x2 = ln.EndPoint.X, y2 = ln.EndPoint.Y });
else if (ent is Polyline pl)
{
var pts = new List<double[]>();
for (int i = 0; i < pl.NumberOfVertices; i++) { var p = pl.GetPoint2dAt(i); pts.Add(new[] { p.X, p.Y }); }
list.Add(new { type = "pline", layer = pl.Layer, closed = pl.Closed, points = pts });
}
else if (ent is Circle cir)
list.Add(new { type = "circle", layer = cir.Layer, x = cir.Center.X, y = cir.Center.Y, r = cir.Radius });
else if (ent is DBPoint pt)
list.Add(new { type = "point", layer = pt.Layer, x = pt.Position.X, y = pt.Position.Y, z = pt.Position.Z });
else if (ent is DBText txt)
list.Add(new { type = "text", layer = txt.Layer, x = txt.Position.X, y = txt.Position.Y, text = txt.TextString, height = txt.Height });
}
tr.Commit();
}
return JsonSerializer.Serialize(new { ok = true, entities = list });
}
}
