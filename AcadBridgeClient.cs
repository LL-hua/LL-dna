using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Pipes;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.Json;
using System.Threading;

namespace LLexcel;

public static class AcadBridgeClient
{
    private const string PipeName = "LL_ACAD_BRIDGE";

    private static string? SendRaw(string jsonPayload, int timeoutMs = 1500)
    {
        try
        {
            using var client = new NamedPipeClientStream(".", PipeName, PipeDirection.InOut);
            client.Connect(timeoutMs);
            using var writer = new StreamWriter(client, new UTF8Encoding(false), 65536, true) { AutoFlush = true };
            using var reader = new StreamReader(client, Encoding.UTF8, false, 65536, true);
            writer.WriteLine(jsonPayload);
            return reader.ReadLine();
        }
        catch { return null; }
    }

    public static bool EnsureBridgeLoaded()
    {
        string? pong = SendRaw("{\"action\":\"ping\"}", 250);
        if (pong != null && pong.Contains("\"ok\":true")) return true;

        try
        {
            dynamic acad = autocadexcel.myutiles.GetObject("AutoCAD.Application");
            if (acad?.ActiveDocument == null) return false;

            string verStr = Convert.ToString(acad.Version) ?? "24.0";
            int majorVer = 24;
            int dot = verStr.IndexOf('.');
            if (dot > 0) int.TryParse(verStr[..dot], out majorVer);

            // AutoCAD 2025+ (majorVer >= 25) 使用 net8.0 桥接 DLL；2013~2024 使用 net48 桥接 DLL
            string resSuffix = majorVer >= 25 ? "LLAcadBridge_net8.dll" : "LLAcadBridge_net48.dll";
            var asm = Assembly.GetExecutingAssembly();
            string? resName = asm.GetManifestResourceNames().FirstOrDefault(n => n.EndsWith(resSuffix, StringComparison.OrdinalIgnoreCase));
            if (resName == null) return false;

            string tempDir = Path.Combine(Path.GetTempPath(), "LLexcel_Bridge");
            Directory.CreateDirectory(tempDir);
            string dllPath = Path.Combine(tempDir, resSuffix);
            using (var s = asm.GetManifestResourceStream(resName)!)
            using (var fs = File.Create(dllPath))
                s.CopyTo(fs);

            string escaped = dllPath.Replace("\\", "/");
            acad.ActiveDocument.SendCommand($"(command \"_NETLOAD\" \"{escaped}\")\n");

            for (int i = 0; i < 20; i++)
            {
                Thread.Sleep(120);
                pong = SendRaw("{\"action\":\"ping\"}", 200);
                if (pong != null && pong.Contains("\"ok\":true")) return true;
            }
        }
        catch { }
        return false;
    }

    public static int DrawBatch(IEnumerable<object> cmds)
    {
        if (!EnsureBridgeLoaded()) return -1;
        string payload = JsonSerializer.Serialize(new { action = "draw", cmds });
        string? resp = SendRaw(payload, 15000);
        if (string.IsNullOrEmpty(resp)) return -1;
        try
        {
            using var doc = JsonDocument.Parse(resp);
            if (doc.RootElement.TryGetProperty("ok", out var okEl) && okEl.GetBoolean())
                return doc.RootElement.TryGetProperty("count", out var cEl) ? cEl.GetInt32() : 0;
        }
        catch { }
        return -1;
    }

    public static string? GetSelectionJson()
    {
        if (!EnsureBridgeLoaded()) return null;
        return SendRaw("{\"action\":\"getSelection\"}", 60000);
    }

    public static string? PickPointJson(string prompt = "\n请在 AutoCAD 中指定坐标点: ")
    {
        if (!EnsureBridgeLoaded()) return null;
        string payload = JsonSerializer.Serialize(new { action = "pickPoint", prompt });
        return SendRaw(payload, 60000);
    }
}
