using System;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.Json;

namespace LLexcel;

public static class AcadBridgeClient
{
    [DllImport("oleaut32.dll", PreserveSig = false)]
    private static extern void GetActiveObject(ref Guid rclsid, IntPtr pvReserved, [MarshalAs(UnmanagedType.IUnknown)] out object ppunk);

    [DllImport("ole32.dll")]
    private static extern int CLSIDFromProgID([MarshalAs(UnmanagedType.LPWStr)] string lpszProgID, out Guid pclsid);

    private static object? GetActiveAcadApp()
    {
        try
        {
            if (CLSIDFromProgID("AutoCAD.Application", out Guid clsid) != 0) return null;
            GetActiveObject(ref clsid, IntPtr.Zero, out object app);
            return app;
        }
        catch { return null; }
    }

    private static object? Call(object target, string name, params object?[] args)
        => target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, args);

    private static object? Get(object target, string name)
        => target.GetType().InvokeMember(name, BindingFlags.GetProperty, null, target, null);

    private static void Set(object target, string name, object? val)
        => target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, new[] { val });

    public static int DrawBatch(IEnumerable<object> rawCmds)
    {
        if (rawCmds == null) return 0;
        var cmds = new List<Dictionary<string, object?>>();
        foreach (var item in rawCmds)
        {
            if (item is Dictionary<string, object?> d) { cmds.Add(d); continue; }
            var map = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
            foreach (var p in item.GetType().GetProperties()) map[p.Name] = p.GetValue(item);
            cmds.Add(map);
        }
        if (cmds.Count == 0) return 0;
        object app = GetActiveAcadApp() ?? throw new Exception("未检测到正在运行的 AutoCAD，请先打开 AutoCAD 图纸！");
        object doc = Get(app, "ActiveDocument") ?? throw new Exception("AutoCAD 中没有打开的图纸！");
        object ms = Get(doc, "ModelSpace")!;
        object layers = Get(doc, "Layers")!;

        int count = 0;
        foreach (var c in cmds)
        {
            string cmd = c.TryGetValue("cmd", out var v) ? (v?.ToString() ?? "").ToLowerInvariant() : "";
            string layer = c.TryGetValue("layer", out var lv) && !string.IsNullOrWhiteSpace(lv?.ToString()) ? lv!.ToString()! : "0";
            if (cmd == "layer")
            {
                string ln = c.TryGetValue("name", out var nv) ? nv?.ToString() ?? "0" : "0";
                object ly = Call(layers, "Add", ln)!;
                if (c.TryGetValue("color", out var cv) && cv != null) Set(ly, "Color", Convert.ToInt32(cv));
                count++;
            }
            else if (cmd == "line")
            {
                double[] p1 = { Convert.ToDouble(c["x1"]), Convert.ToDouble(c["y1"]), 0 };
                double[] p2 = { Convert.ToDouble(c["x2"]), Convert.ToDouble(c["y2"]), 0 };
                object ent = Call(ms, "AddLine", p1, p2)!;
                Set(ent, "Layer", layer);
                count++;
            }
            else if (cmd == "circle")
            {
                double[] pt = { Convert.ToDouble(c["x"]), Convert.ToDouble(c["y"]), 0 };
                object ent = Call(ms, "AddCircle", pt, Convert.ToDouble(c["r"]))!;
                Set(ent, "Layer", layer);
                count++;
            }
            else if (cmd == "point")
            {
                double[] pt = { Convert.ToDouble(c["x"]), Convert.ToDouble(c["y"]), c.TryGetValue("z", out var zv) && zv != null ? Convert.ToDouble(zv) : 0 };
                object ent = Call(ms, "AddPoint", pt)!;
                Set(ent, "Layer", layer);
                count++;
            }
            else if (cmd == "pline" && c.TryGetValue("points", out var ptsObj) && ptsObj is IEnumerable<object> ptsEnum)
            {
                var flat = new List<double>();
                foreach (var item in ptsEnum)
                {
                    if (item is double[] arr && arr.Length >= 2) { flat.Add(arr[0]); flat.Add(arr[1]); }
                    else if (item is IList<object> list && list.Count >= 2) { flat.Add(Convert.ToDouble(list[0])); flat.Add(Convert.ToDouble(list[1])); }
                }
                if (flat.Count >= 4)
                {
                    object ent = Call(ms, "AddLightWeightPolyline", flat.ToArray())!;
                    Set(ent, "Layer", layer);
                    if (c.TryGetValue("closed", out var cl) && cl != null && Convert.ToBoolean(cl)) Set(ent, "Closed", true);
                    count++;
                }
            }
            else if (cmd == "text")
            {
                double[] pt = { Convert.ToDouble(c["x"]), Convert.ToDouble(c["y"]), 0 };
                double h = c.TryGetValue("height", out var hv) && hv != null ? Convert.ToDouble(hv) : 0.35;
                object ent = Call(ms, "AddText", c["text"]?.ToString() ?? "", pt, h)!;
                Set(ent, "Layer", layer);
                if (c.TryGetValue("rot", out var rv) && rv != null) Set(ent, "Rotation", Convert.ToDouble(rv) * Math.PI / 180.0);
                count++;
            }
        }
        Call(doc, "Regen", 1);
        return count;
    }

    public static string? PickPointJson(string prompt)
    {
        try
        {
            object? app = GetActiveAcadApp();
            if (app == null) return null;
            object doc = Get(app, "ActiveDocument")!;
            object util = Get(doc, "Utility")!;
            object? res = Call(util, "GetPoint", Type.Missing, prompt);
            if (res is double[] pt && pt.Length >= 2)
                return JsonSerializer.Serialize(new { ok = true, x = pt[0], y = pt[1], z = pt.Length > 2 ? pt[2] : 0.0 });
        }
        catch { }
        return null;
    }

    public static string? GetSelectionJson()
    {
        try
        {
            object? app = GetActiveAcadApp();
            if (app == null) return null;
            object doc = Get(app, "ActiveDocument")!;
            object ss = Get(doc, "PickfirstSelectionSet")!;
            int n = Convert.ToInt32(Get(ss, "Count"));
            var list = new List<object>();
            for (int i = 0; i < n; i++)
            {
                object ent = Call(ss, "Item", i)!;
                list.Add(new { type = Get(ent, "ObjectName")?.ToString() ?? "", layer = Get(ent, "Layer")?.ToString() ?? "0" });
            }
            return JsonSerializer.Serialize(new { ok = true, entities = list });
        }
        catch { }
        return null;
    }
}
