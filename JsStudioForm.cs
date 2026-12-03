using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace LLexcel;

public class JsStudioForm : Form
{
    private readonly ComboBox _cmbScripts;
    private readonly TextBox _txtCode, _txtOutput;
    private readonly string _scriptsDir;
    private readonly object[,]? _selSnapshot;
    private readonly Action<int, int, object>? _cellWriter;

    public JsStudioForm(object[,]? selSnapshot, Action<int, int, object>? cellWriter)
    {
        _selSnapshot = selSnapshot;
        _cellWriter = cellWriter;
        _scriptsDir = JsScriptingEngine.GetScriptsDir();

        Text = "LL-excel JavaScript 二次开发工作台 (统一命名空间 LL.js.* / LL.* / =LL_JS)";
        Size = new Size(860, 620);
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Microsoft YaHei UI", 9.5F);

        var topBar = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(8) };
        _cmbScripts = new ComboBox { Width = 220, DropDownStyle = ComboBoxStyle.DropDownList };
        var btnNew = new Button { Text = "新建脚本", AutoSize = true, Padding = new Padding(8, 3, 8, 3) };
        var btnSave = new Button { Text = "保存脚本", AutoSize = true, Padding = new Padding(8, 3, 8, 3) };
        var btnRun = new Button { Text = "▶ 运行脚本 (F5)", AutoSize = true, Padding = new Padding(12, 3, 12, 3), BackColor = Color.FromArgb(16, 124, 65), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
        var btnDir = new Button { Text = "打开脚本文件夹", AutoSize = true, Padding = new Padding(8, 3, 8, 3) };
        var btnHelp = new Button { Text = "📖 API 帮助手册", AutoSize = true, Padding = new Padding(8, 3, 8, 3), BackColor = Color.FromArgb(30, 64, 175), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };

        topBar.Controls.AddRange(new Control[] { new Label { Text = "脚本文件：", AutoSize = true, Margin = new Padding(0, 6, 4, 0) }, _cmbScripts, btnNew, btnSave, btnRun, btnDir, btnHelp });

        var split = new SplitContainer { Dock = DockStyle.Fill, Orientation = Orientation.Horizontal, SplitterDistance = 360 };
        _txtCode = new TextBox { Dock = DockStyle.Fill, Multiline = true, ScrollBars = ScrollBars.Both, WordWrap = false, Font = new Font("Consolas", 10.5F), AcceptsTab = true };
        _txtOutput = new TextBox { Dock = DockStyle.Fill, Multiline = true, ScrollBars = ScrollBars.Vertical, ReadOnly = true, BackColor = Color.FromArgb(24, 24, 28), ForeColor = Color.FromArgb(220, 235, 220), Font = new Font("Consolas", 9.5F) };
        split.Panel1.Controls.Add(_txtCode);
        split.Panel2.Controls.Add(_txtOutput);

        Controls.Add(split);
        Controls.Add(topBar);

        _cmbScripts.SelectedIndexChanged += (_, _) => LoadSelectedScript();
        btnSave.Click += (_, _) => SaveCurrentScript();
        btnRun.Click += (_, _) => RunCurrentScript();
        btnHelp.Click += (_, _) => { _txtOutput.Text = JsScriptingEngine.ApiHelpText; };
        btnDir.Click += (_, _) => { try { System.Diagnostics.Process.Start("explorer.exe", _scriptsDir); } catch { } };
        btnNew.Click += (_, _) =>
        {
            string name = $"rule_{DateTime.Now:HHmmss}.js";
            string p = Path.Combine(_scriptsDir, name);
            File.WriteAllText(p, "// 自定义公式: =LL_JS(\"" + Path.GetFileNameWithoutExtension(name) + ".calc\", B2, C2)\nfunction calc(a, b) {\n    return Number(a) + Number(b);\n}\n\napi.log(\"新脚本就绪！\");\n", new UTF8Encoding(false));
            RefreshScriptList(name);
        };

        KeyPreview = true;
        KeyDown += (_, e) => { if (e.KeyCode == Keys.F5) { e.SuppressKeyPress = true; RunCurrentScript(); } };
        RefreshScriptList("function.js");
        _txtOutput.Text = JsScriptingEngine.ApiHelpText;
    }

    private void RefreshScriptList(string? selectName = null)
    {
        _cmbScripts.Items.Clear();
        var files = Directory.GetFiles(_scriptsDir, "*.js").Select(Path.GetFileName).Where(x => x != null).ToArray();
        _cmbScripts.Items.AddRange(files!);
        if (files.Length > 0)
            _cmbScripts.SelectedItem = (selectName != null && files.Contains(selectName)) ? selectName : files[0];
    }

    private void LoadSelectedScript()
    {
        if (_cmbScripts.SelectedItem is not string name) return;
        string p = Path.Combine(_scriptsDir, name);
        if (File.Exists(p)) _txtCode.Text = File.ReadAllText(p, Encoding.UTF8);
    }

    private void SaveCurrentScript()
    {
        if (_cmbScripts.SelectedItem is not string name) return;
        File.WriteAllText(Path.Combine(_scriptsDir, name), _txtCode.Text, new UTF8Encoding(false));
        int reg = name.Equals("function.js", StringComparison.OrdinalIgnoreCase) ? JsScriptingEngine.RegisterFunctionJs() : 0;
        _txtOutput.Text = $"✅ 已保存：{name} ({DateTime.Now:HH:mm:ss})" + (reg > 0 ? $"  |  🎉 已注册 {reg} 个原生 Excel 公式！" : "");
    }

    private void RunCurrentScript()
    {
        SaveCurrentScript();
        try { _txtOutput.Text = JsScriptingEngine.ExecuteScript(_txtCode.Text, _selSnapshot, _cellWriter); }
        catch (Exception ex) { _txtOutput.Text = "❌ 运行错误：\r\n" + ex.Message; }
    }
}
