using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Pipes;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.Json;
using System.Threading;
using ExcelDna.Integration;
using Microsoft.Win32;

namespace LLexcel;

    public static class AcadBridgeClient
{
    private const string PipeName = "LL_ACAD_BRIDGE";

    private static string GetXllDir()
    {
        try
        {
            string? d = Path.GetDirectoryName(ExcelDnaUtil.XllPath);
            if (!string.IsNullOrEmpty(d) && Directory.Exists(d)) return d;
        }
        catch { }
        return AppDomain.CurrentDomain.BaseDirectory;
    }

    public static (string net48Path, string net8Path) ExtractBridgeDllsToXllDir()
    {
        string dir = GetXllDir();
        var asm = Assembly.GetExecutingAssembly();
        string p48 = Path.Combine(dir, "LLAcadBridge_net48.dll");
        string p8 = Path.Combine(dir, "LLAcadBridge_net8.dll");
        void ExtractOne(string suffix, string targetPath)
        {
            string? resName = asm.GetManifestResourceNames().FirstOrDefault(n => n.EndsWith(suffix, StringComparison.OrdinalIgnoreCase));
            if (resName == null) return;
            using var s = asm.GetManifestResourceStream(resName)!;
            if (File.Exists(targetPath) && new FileInfo(targetPath).Length == s.Length) return;
            using var fs = File.Create(targetPath);
            s.CopyTo(fs);
        }
        ExtractOne("LLAcadBridge_net48.dll", p48);
        ExtractOne("LLAcadBridge_net8.dll", p8);
        ExtractOne("LLAcadBridge_net48_Jint.dll", Path.Combine(dir, "Jint.dll"));
        return (p48, p8);
    }

    public static int RegisterAutoLoadInRegistry()
    {
        int count = 0;
        try
        {
            var (p48, p8) = ExtractBridgeDllsToXllDir();
            using var acadRoot = Registry.CurrentUser.OpenSubKey(@"Software\Autodesk\AutoCAD", writable: true);
            if (acadRoot == null) return 0;
            foreach (string verKeyName in acadRoot.GetSubKeyNames())
            {
                if (!verKeyName.StartsWith("R", StringComparison.OrdinalIgnoreCase)) continue;
                double.TryParse(verKeyName[1..], out double rVer);
                string targetDll = rVer >= 25.0 ? p8 : p48;
                if (!File.Exists(targetDll)) continue;

                using var verKey = acadRoot.OpenSubKey(verKeyName, writable: true);
                if (verKey == null) continue;
                foreach (string prodKeyName in verKey.GetSubKeyNames())
                {
                    using var appsKey = verKey.OpenSubKey(prodKeyName + @"\Applications", writable: true);
                    if (appsKey == null) continue;
                    using var appKey = appsKey.CreateSubKey("LL_AcadBridge");
                    appKey.SetValue("DESCRIPTION", "LL-excel AutoCAD 实时事务与自定义命令桥梁", RegistryValueKind.String);
                    appKey.SetValue("LOADCTRLS", 2, RegistryValueKind.DWord); // 2 = 随 AutoCAD 启动自动加载
                    appKey.SetValue("MANAGED", 1, RegistryValueKind.DWord);
                    appKey.SetValue("LOADER", targetDll, RegistryValueKind.String);
                    count++;
                }
            }
        }
        catch { }
        return count;
    }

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
            var (p48, p8) = ExtractBridgeDllsToXllDir();
            RegisterAutoLoadInRegistry();

            dynamic acad = autocadexcel.myutiles.GetObject("AutoCAD.Application");
            if (acad?.ActiveDocument == null) return false;

            string verStr = Convert.ToString(acad.Version) ?? "24.0";
            int majorVer = 24;
            int dot = verStr.IndexOf('.');
            if (dot > 0) int.TryParse(verStr[..dot], out majorVer);

            string dllPath = majorVer >= 25 ? p8 : p48;
            if (!File.Exists(dllPath)) return false;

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


