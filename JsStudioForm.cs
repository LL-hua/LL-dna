using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using hengduanmian;

namespace LLexcel;

public class JsStudioForm : Form
{
    private sealed record ApiItem(string FullPath, string Name, string Signature, string Desc, bool IsObject);
    private sealed record SuggestEntry(ApiItem Item) { public override string ToString() => $"{(Item.IsObject ? "📦" : "ƒ")}  {Item.Signature}"; }

    private readonly ComboBox _cmbScripts;
    private readonly TextBox _txtCode, _txtOutput;
    private readonly Panel _popupPanel;
    private readonly ListBox _lstSuggest;
    private readonly Label _lblHint;
    private readonly string _scriptsDir;
    private readonly object[,]? _selSnapshot;
    private readonly Action<int, int, object>? _cellWriter;
    private readonly List<ApiItem> _catalog;
    private string _curPrefix = "";

    public JsStudioForm(object[,]? selSnapshot, Action<int, int, object>? cellWriter)
    {
        _selSnapshot = selSnapshot; _cellWriter = cellWriter;
        _scriptsDir = JsScriptingEngine.GetScriptsDir();
        _catalog = BuildApiCatalog();

        Text = "LL-excel JavaScript 二次开发工作台 (支持 LL. 智能提示 / F5 运行)";
        Size = new Size(880, 640); StartPosition = FormStartPosition.CenterScreen; Font = new Font("Microsoft YaHei UI", 9.5F);

        var topBar = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(8) };
        _cmbScripts = new ComboBox { Width = 220, DropDownStyle = ComboBoxStyle.DropDownList };
        var btnNew = new Button { Text = "新建脚本", AutoSize = true, Padding = new Padding(8, 3, 8, 3) };
        var btnSave = new Button { Text = "保存脚本", AutoSize = true, Padding = new Padding(8, 3, 8, 3) };
        var btnRun = new Button { Text = "▶ 运行脚本 (F5)", AutoSize = true, Padding = new Padding(12, 3, 12, 3), BackColor = Color.FromArgb(16, 124, 65), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
        var btnDir = new Button { Text = "打开脚本文件夹", AutoSize = true, Padding = new Padding(8, 3, 8, 3) };
        var btnHelp = new Button { Text = "📖 API 帮助手册", AutoSize = true, Padding = new Padding(8, 3, 8, 3), BackColor = Color.FromArgb(30, 64, 175), ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
        topBar.Controls.AddRange(new Control[] { new Label { Text = "脚本文件：", AutoSize = true, Margin = new Padding(0, 6, 4, 0) }, _cmbScripts, btnNew, btnSave, btnRun, btnDir, btnHelp });

        var split = new SplitContainer { Dock = DockStyle.Fill, Orientation = Orientation.Horizontal, SplitterDistance = 380 };
        _txtCode = new TextBox { Dock = DockStyle.Fill, Multiline = true, ScrollBars = ScrollBars.Both, WordWrap = false, Font = new Font("Consolas", 10.5F), AcceptsTab = true };
        _txtOutput = new TextBox { Dock = DockStyle.Fill, Multiline = true, ScrollBars = ScrollBars.Vertical, ReadOnly = true, BackColor = Color.FromArgb(24, 24, 28), ForeColor = Color.FromArgb(220, 235, 220), Font = new Font("Consolas", 9.5F) };

        _popupPanel = new Panel { Size = new Size(460, 195), Visible = false, BackColor = Color.FromArgb(30, 32, 38), BorderStyle = BorderStyle.FixedSingle };
        _lstSuggest = new ListBox { Dock = DockStyle.Fill, BackColor = Color.FromArgb(30, 32, 38), ForeColor = Color.FromArgb(235, 240, 250), BorderStyle = BorderStyle.None, Font = new Font("Consolas", 9.5F), IntegralHeight = false };
        _lblHint = new Label { Dock = DockStyle.Bottom, Height = 26, BackColor = Color.FromArgb(22, 48, 88), ForeColor = Color.FromArgb(210, 230, 255), Font = new Font("Microsoft YaHei UI", 8.5F), TextAlign = ContentAlignment.MiddleLeft, Padding = new Padding(6, 0, 6, 0) };
        _popupPanel.Controls.Add(_lstSuggest); _popupPanel.Controls.Add(_lblHint);
        split.Panel1.Controls.Add(_popupPanel); split.Panel1.Controls.Add(_txtCode); _popupPanel.BringToFront();
        split.Panel2.Controls.Add(_txtOutput);
        Controls.Add(split); Controls.Add(topBar);

        _lstSuggest.SelectedIndexChanged += (_, _) => { if (_lstSuggest.SelectedItem is SuggestEntry ent) _lblHint.Text = ent.Item.Desc; };
        _lstSuggest.DoubleClick += (_, _) => CommitSuggestion();
        _txtCode.KeyDown += OnCodeKeyDown; _txtCode.KeyUp += OnCodeKeyUp; _txtCode.Click += (_, _) => _popupPanel.Visible = false;
        _cmbScripts.SelectedIndexChanged += (_, _) => LoadSelectedScript();
        btnSave.Click += (_, _) => SaveCurrentScript(); btnRun.Click += (_, _) => RunCurrentScript();
        btnHelp.Click += (_, _) => { _txtOutput.Text = JsScriptingEngine.ApiHelpText; };
        btnDir.Click += (_, _) => { try { System.Diagnostics.Process.Start("explorer.exe", _scriptsDir); } catch { } };
        btnNew.Click += (_, _) => { string name = $"rule_{DateTime.Now:HHmmss}.js"; File.WriteAllText(Path.Combine(_scriptsDir, name), "// 自定义公式\nfunction calc(a, b) {\n    return Number(a) + Number(b);\n}\n\nLL.js.log(\"新脚本就绪！\");\n", new UTF8Encoding(false)); RefreshScriptList(name); };

        KeyPreview = true;
        KeyDown += (_, e) => { if (e.KeyCode == Keys.F5) { e.SuppressKeyPress = true; _popupPanel.Visible = false; RunCurrentScript(); } };
        RefreshScriptList("function.js");
        _txtOutput.Text = JsScriptingEngine.ApiHelpText;
    }
    private static List<ApiItem> BuildApiCatalog()
    {
        var list = new List<ApiItem>
        {
            new("LL", "LL", "LL", "LL-excel 全局工程计算与二次开发根命名空间", true),
            new("LL.js", "js", "LL.js", "二次开发脚本接口（CAD绘图 / Excel读写 / 横断面算量）", true),
            new("LL.js.cad", "cad", "LL.js.cad", "AutoCAD 实时绘图事务接口（直线/多段线/文字/图层）", true),
            new("LL.js.excel", "excel", "LL.js.excel", "Excel 工作表选区读取与单元格写入接口", true),
            new("LL.js.hdm", "hdm", "LL.js.hdm", "公路横断面算量引擎接口", true),
            new("LL.js.log", "log", "log(msg)", "输出调试文本到下方控制台窗口", false),
            new("LL.js.drawCad", "drawCad", "drawCad(fnName)", "调用自定义绘图函数 fnName(canvas) 直接在 AutoCAD 中出图", false),
            new("LL.js.exportDxf", "exportDxf", "exportDxf(outPath, fnName)", "调用自定义绘图函数 fnName(canvas) 导出为标准 DXF 文件", false),
            new("LL.js.exportSvg", "exportSvg", "exportSvg(outPath, fnName)", "调用自定义绘图函数 fnName(canvas) 导出为 SVG 矢量图", false),
            new("LL.js.cad.EnsureLayer", "EnsureLayer", "EnsureLayer(name, aciColor)", "创建或切换 CAD 图层（aciColor: 1红 2黄 3绿 4青 5蓝 7白）", false),
            new("LL.js.cad.AddLine", "AddLine", "AddLine(x1, y1, x2, y2, layer)", "绘制一条二维直线到指定图层", false),
            new("LL.js.cad.AddPolyline", "AddPolyline", "AddPolyline(pts, layer, closed)", "绘制多段线（pts 为 [[x1,y1],[x2,y2],...] 二维数组）", false),
            new("LL.js.cad.AddText", "AddText", "AddText(text, x, y, height, layer, rotDeg, align)", "添加工程单行文字（align: 0左下 1底居中 2右下 4正中心）", false),
            new("LL.js.cad.pickPoint", "pickPoint", "pickPoint(prompt)", "在 AutoCAD 屏幕交互点选坐标，返回 {x, y, z}（按ESC返回null）", false),
            new("LL.js.cad.getSelection", "getSelection", "getSelection()", "获取 AutoCAD 当前选中图元对象数组（line/pline/circle/point/text）", false),
            new("LL.js.excel.getSelection", "getSelection", "getSelection()", "获取当前 Excel 鼠标选区二维数组 rows[r][c]", false),
            new("LL.js.excel.setCell", "setCell", "setCell(rowOff, colOff, val)", "相对于选区左上角偏移 (rowOff, colOff) 写入单元格值", false),
            new("LL.js.hdm.projects", "projects", "projects()", "获取当前已加载的所有横断面项目名称数组", false),
            new("LL.js.hdm.compute", "compute", "compute(projName, station)", "计算指定项目与桩号的填挖清表面积及中桩设计高程", false)
        };
        foreach (var m in typeof(LL).GetMethods(BindingFlags.Public | BindingFlags.Static))
        {
            if (m.IsSpecialName) continue;
            string args = string.Join(", ", m.GetParameters().Select(p => p.Name ?? "arg"));
            list.Add(new ApiItem($"LL.{m.Name}", m.Name, $"{m.Name}({args})", $"LL 核心工程函数 · 返回 {m.ReturnType.Name}", false));
        }
        return list;
    }

    private string ExtractLeftToken()
    {
        int pos = _txtCode.SelectionStart; string txt = _txtCode.Text; int i = pos - 1;
        while (i >= 0 && (char.IsLetterOrDigit(txt[i]) || txt[i] == '_' || txt[i] == '.')) i--;
        return txt.Substring(i + 1, pos - (i + 1));
    }

    private void UpdateSuggestions()
    {
        string token = ExtractLeftToken();
        if (string.IsNullOrEmpty(token)) { _popupPanel.Visible = false; return; }
        int lastDot = token.LastIndexOf('.');
        List<ApiItem> matches;
        if (lastDot >= 0)
        {
            string scope = token.Substring(0, lastDot), part = token.Substring(lastDot + 1);
            _curPrefix = part;
            matches = _catalog.Where(it => it.FullPath.StartsWith(scope + ".", StringComparison.OrdinalIgnoreCase) && it.FullPath.IndexOf('.', scope.Length + 1) < 0 && it.Name.StartsWith(part, StringComparison.OrdinalIgnoreCase))
                .OrderBy(it => it.IsObject ? 0 : 1).ThenBy(it => it.Name).ToList();
        }
        else { _curPrefix = token; matches = _catalog.Where(it => !it.FullPath.Contains('.') && it.Name.StartsWith(token, StringComparison.OrdinalIgnoreCase)).ToList(); }

        if (matches.Count == 0) { _popupPanel.Visible = false; return; }
        _lstSuggest.BeginUpdate(); _lstSuggest.Items.Clear();
        foreach (var m in matches) _lstSuggest.Items.Add(new SuggestEntry(m));
        _lstSuggest.SelectedIndex = 0; _lstSuggest.EndUpdate();

        Point pt = _txtCode.GetPositionFromCharIndex(_txtCode.SelectionStart);
        int x = Math.Clamp(pt.X + 4, 4, Math.Max(4, _txtCode.ClientSize.Width - _popupPanel.Width - 8));
        int y = pt.Y + 22;
        if (y + _popupPanel.Height > _txtCode.ClientSize.Height) y = Math.Max(4, pt.Y - _popupPanel.Height - 4);
        _popupPanel.Location = new Point(x, y); _popupPanel.Visible = true;
    }

    private void CommitSuggestion()
    {
        if (!_popupPanel.Visible || _lstSuggest.SelectedItem is not SuggestEntry ent) return;
        int pos = _txtCode.SelectionStart, start = pos - _curPrefix.Length;
        string insert = ent.Item.IsObject ? (ent.Item.Name + ".") : (ent.Item.Name + "()");
        _txtCode.Select(start, _curPrefix.Length); _txtCode.SelectedText = insert;
        if (!ent.Item.IsObject) _txtCode.SelectionStart = start + insert.Length - 1;
        _popupPanel.Visible = false;
        if (ent.Item.IsObject) UpdateSuggestions();
    }

    private void OnCodeKeyDown(object? sender, KeyEventArgs e)
    {
        if (!_popupPanel.Visible) return;
        if (e.KeyCode == Keys.Down) { e.SuppressKeyPress = true; if (_lstSuggest.SelectedIndex < _lstSuggest.Items.Count - 1) _lstSuggest.SelectedIndex++; }
        else if (e.KeyCode == Keys.Up) { e.SuppressKeyPress = true; if (_lstSuggest.SelectedIndex > 0) _lstSuggest.SelectedIndex--; }
        else if (e.KeyCode == Keys.Tab || e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; CommitSuggestion(); }
        else if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; _popupPanel.Visible = false; }
    }

    private void OnCodeKeyUp(object? sender, KeyEventArgs e)
    {
        if (e.KeyCode is Keys.Up or Keys.Down or Keys.Left or Keys.Right or Keys.Enter or Keys.Tab or Keys.Escape or Keys.ShiftKey or Keys.ControlKey) return;
        UpdateSuggestions();
    }

    private void RefreshScriptList(string? selectName = null)
    {
        _cmbScripts.Items.Clear();
        var files = Directory.GetFiles(_scriptsDir, "*.js").Select(Path.GetFileName).Where(x => x != null).ToArray();
        _cmbScripts.Items.AddRange(files!);
        if (files.Length > 0) _cmbScripts.SelectedItem = (selectName != null && files.Contains(selectName)) ? selectName : files[0];
    }

    private void LoadSelectedScript() { if (_cmbScripts.SelectedItem is string name && File.Exists(Path.Combine(_scriptsDir, name))) _txtCode.Text = File.ReadAllText(Path.Combine(_scriptsDir, name), Encoding.UTF8); }

    private void SaveCurrentScript()
    {
        if (_cmbScripts.SelectedItem is not string name) return;
        File.WriteAllText(Path.Combine(_scriptsDir, name), _txtCode.Text, new UTF8Encoding(false));
        int reg = name.Equals("function.js", StringComparison.OrdinalIgnoreCase) ? JsScriptingEngine.RegisterFunctionJs() : 0;
        _txtOutput.Text = $"✅ 已保存：{name} ({DateTime.Now:HH:mm:ss})" + (reg > 0 ? $"  |  🎉 已注册 {reg} 个原生 Excel 公式！" : "");
    }

    protected override bool ProcessCmdKey(ref Message msg, Keys keyData) { if (keyData == Keys.Return && _txtCode.Focused && !_popupPanel.Visible) { int p = _txtCode.SelectionStart; _txtCode.SelectedText = "\r\n"; _txtCode.SelectionStart = p + 2; return true; } return base.ProcessCmdKey(ref msg, keyData); }

    private void RunCurrentScript()
    {
        SaveCurrentScript();
        try { _txtOutput.Text = JsScriptingEngine.ExecuteScript(_txtCode.Text, _selSnapshot, _cellWriter); }
        catch (Exception ex) { _txtOutput.Text = "❌ 运行错误：\r\n" + ex.Message; }
    }
}
