using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Pipes;
using System.Linq;
using System.Reflection;
using System.Reflection.Emit;
using System.Text;
using System.Text.RegularExpressions;
using Autodesk.AutoCAD.ApplicationServices;
using Autodesk.AutoCAD.Runtime;

namespace LLAcadBridge;

public static class DynamicCadCommands
{
    private static readonly HashSet<string> _loadedCmds = new(StringComparer.OrdinalIgnoreCase);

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
            string dllDir = Path.GetDirectoryName(typeof(DynamicCadCommands).Assembly.Location) ?? "";
            string scriptsDir = Path.Combine(dllDir, "LL_Scripts");
            if (!Directory.Exists(scriptsDir)) return 0;

            var newCmds = new List<string>();
            foreach (string file in Directory.GetFiles(scriptsDir, "*.js"))
            {
                string code = File.ReadAllText(file, Encoding.UTF8);
                foreach (Match m in Regex.Matches(code, @"//\s*@cad_cmd\s+([a-zA-Z_][a-zA-Z0-9_]*)"))
                {
                    string cmd = m.Groups[1].Value.Trim().ToUpperInvariant();
                    if (!_loadedCmds.Contains(cmd)) { newCmds.Add(cmd); _loadedCmds.Add(cmd); }
                }
            }
            if (newCmds.Count == 0) return _loadedCmds.Count;

            var ab = AssemblyBuilder.DefineDynamicAssembly(new AssemblyName("LL_DynCadCmds_" + Guid.NewGuid().ToString("N").Substring(0, 6)), AssemblyBuilderAccess.Run);
            var tb = ab.DefineDynamicModule("M").DefineType("Host", TypeAttributes.Public | TypeAttributes.Abstract | TypeAttributes.Sealed);
            var attrCtor = typeof(CommandMethodAttribute).GetConstructor(new[] { typeof(string) })!;
            var dispatchMi = typeof(DynamicCadCommands).GetMethod(nameof(Dispatch), BindingFlags.Public | BindingFlags.Static)!;

            foreach (string cmd in newCmds)
            {
                var mb = tb.DefineMethod("Cmd_" + cmd, MethodAttributes.Public | MethodAttributes.Static, typeof(void), Type.EmptyTypes);
                mb.SetCustomAttribute(new CustomAttributeBuilder(attrCtor, new object[] { cmd }));
                var il = mb.GetILGenerator();
                il.Emit(OpCodes.Ldstr, cmd);
                il.Emit(OpCodes.Call, dispatchMi);
                il.Emit(OpCodes.Ret);
            }
            tb.CreateType();
            return _loadedCmds.Count;
        }
        catch { return _loadedCmds.Count; }
    }

    public static void Dispatch(string cmdName)
    {
        var ed = Application.DocumentManager.MdiActiveDocument?.Editor;
        try
        {
            using var client = new NamedPipeClientStream(".", "LL_EXCEL_JS_HOST", PipeDirection.InOut);
            client.Connect(1500);
            using var writer = new StreamWriter(client, new UTF8Encoding(false), 4096, true) { AutoFlush = true };
            using var reader = new StreamReader(client, Encoding.UTF8, false, 4096, true);
            writer.WriteLine(cmdName);
            string? resp = reader.ReadLine();
            if (!string.IsNullOrWhiteSpace(resp)) ed?.WriteMessage("\n" + resp + "\n");
        }
        catch
        {
            ed?.WriteMessage($"\n[LL-excel] 未连接到 Excel 插件，请先打开 Excel 并加载 LL-AddIn 后再执行 {cmdName}！\n");
        }
    }
}
