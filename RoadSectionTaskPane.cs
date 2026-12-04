using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using hengduanmian;

namespace LLexcel;

[ComVisible(true)]
[Guid("8F4E2D1A-6B9C-4E3A-9D2B-1C5E7F8A9B0C")]
public interface IRoadSectionPane { }

[ComVisible(true)]
[ClassInterface(ClassInterfaceType.None)]
public class RoadSectionPaneControl : UserControl, IRoadSectionPane
{
    public HdmPlotConfig Config { get; private set; }
    private List<double> _stations = new();
    private int _previewIdx = 0;

    private ComboBox _cmbProject = null!;
    private NumericUpDown _numScale = null!, _numTitleMm = null!, _numDetailMm = null!, _numWidthFactor = null!;
    private ComboBox _cmbShxFont = null!, _cmbBigFont = null!;
    private Label _lblModelPreview = null!, _lblStationInfo = null!;

    private RadioButton _rbStyleBand = null!, _rbStyleInPlace = null!;
    private ComboBox _cmbGroundMode = null!;
    private NumericUpDown _numGroundStep = null!;
    private TextBox _txtFillPre = null!, _txtCutPre = null!, _txtClearPre = null!, _txtAreaUnit = null!;
    private TextBox _txtBandDesign = null!, _txtBandWidth = null!, _txtBandGround = null!, _txtBandOffset = null!;

    private CheckBox _chkArea = null!, _chkLayers = null!, _chkCrossSlope = null!, _chkSlopeRatio = null!;
    private CheckBox _chkBandDesign = null!, _chkBandWidth = null!, _chkBandGround = null!, _chkBandOffset = null!;
    private CheckBox _chkGrid = null!, _chkGridTicks = null!, _chkCalcSheet = null!;
    private NumericUpDown _numGridX = null!, _numGridY = null!;

    private RadioButton _rbFrameNone = null!, _rbFrameA3 = null!, _rbFrameA4 = null!;
    private CheckBox _chkMultiCol = null!, _chkBottomToTop = null!;
    private NumericUpDown _numVertGap = null!, _numFrameGap = null!;

    private HdmPreviewPanel _preview = null!;
    private ComboBox _cmbPreviewStation = null!;
    private CheckBox _chkDarkBg = null!;

    public event Action<string, HdmPlotConfig, List<double>>? ExportRequested;
    public event Func<List<double>>? RefreshStationsRequested;

    public RoadSectionPaneControl()
    {
        Config = HdmPlotConfig.Load();
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = new Font("Microsoft YaHei UI", 9.0F);
        BackColor = Color.FromArgb(248, 249, 250);
        InitializeUI();
        LoadFromConfig();
        BindLiveEvents();
    }

    public void UpdateContext(List<string> projects, List<double> stations)
    {
        string cur = _cmbProject.Text;
        _cmbProject.Items.Clear();
        foreach (var p in projects) _cmbProject.Items.Add(p);
        if (!string.IsNullOrWhiteSpace(cur) && projects.Contains(cur)) _cmbProject.Text = cur;
        else if (!string.IsNullOrWhiteSpace(Config.LastProjectName) && projects.Contains(Config.LastProjectName)) _cmbProject.Text = Config.LastProjectName;
        else if (_cmbProject.Items.Count > 0) _cmbProject.SelectedIndex = 0;

        _stations = stations;
        _previewIdx = 0;
        _cmbPreviewStation.Items.Clear();
        foreach (var st in _stations) _cmbPreviewStation.Items.Add(LL.hua_Num2K(st));
        if (_cmbPreviewStation.Items.Count > 0) _cmbPreviewStation.SelectedIndex = 0;
        _lblStationInfo.Text = _stations.Count > 0
            ? $"已选 {_stations.Count} 断面 ({LL.hua_Num2K(_stations.First())}～{LL.hua_Num2K(_stations.Last())})"
            : "请在左表选中桩号列后点刷新";
        RefreshPreview(resetView: true);
    }

    private static FlowLayoutPanel MakeRow() => new() { FlowDirection = FlowDirection.LeftToRight, WrapContents = true, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Margin = new Padding(0, 2, 0, 2) };
    private static Label MakeLbl(string text, int rightPad = 6) => new() { Text = text, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 4, rightPad, 2) };

    private void InitializeUI()
    {
        var topPrev = new Panel { Dock = DockStyle.Top, Height = 245, Padding = new Padding(6, 6, 6, 2) };
        _preview = new HdmPreviewPanel { Dock = DockStyle.Fill, BorderStyle = BorderStyle.FixedSingle };
        var prevBar = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 30, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, Padding = new Padding(0, 3, 0, 0) };
        var btnPrev = new Button { Text = "◀", Width = 28, Height = 24, Margin = new Padding(0, 0, 4, 0) };
        _cmbPreviewStation = new ComboBox { Width = 115, DropDownStyle = ComboBoxStyle.DropDownList, Margin = new Padding(0, 1, 4, 0) };
        var btnNext = new Button { Text = "▶", Width = 28, Height = 24, Margin = new Padding(0, 0, 6, 0) };
        var btnSync = new Button { Text = "🔄 刷新选区", AutoSize = true, Height = 24, Margin = new Padding(0, 0, 6, 0) };
        _chkDarkBg = new CheckBox { Text = "深色", Checked = true, AutoSize = true, Margin = new Padding(0, 4, 0, 0) };
        btnPrev.Click += (_, _) => { if (_previewIdx > 0) { _previewIdx--; _cmbPreviewStation.SelectedIndex = _previewIdx; } };
        btnNext.Click += (_, _) => { if (_previewIdx < _stations.Count - 1) { _previewIdx++; _cmbPreviewStation.SelectedIndex = _previewIdx; } };
        _cmbPreviewStation.SelectedIndexChanged += (_, _) => { _previewIdx = Math.Max(0, _cmbPreviewStation.SelectedIndex); RefreshPreview(resetView: false); };
        _chkDarkBg.CheckedChanged += (_, _) => { _preview.DarkBackground = _chkDarkBg.Checked; _preview.Invalidate(); };
        btnSync.Click += (_, _) => { if (RefreshStationsRequested != null) UpdateContext(HdmProjectManager.GetAvailableProjectNames(), RefreshStationsRequested()); };
        prevBar.Controls.AddRange(new Control[] { btnPrev, _cmbPreviewStation, btnNext, btnSync, _chkDarkBg });
        topPrev.Controls.Add(_preview);
        topPrev.Controls.Add(prevBar);

        var botBar = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 42, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, Padding = new Padding(6, 6, 6, 6), BackColor = Color.FromArgb(236, 239, 244) };
        Button MakeOutBtn(string txt, Color bg, string tag)
        {
            var b = new Button { Text = txt, AutoSize = true, Padding = new Padding(6, 4, 6, 4), Margin = new Padding(0, 0, 5, 0), BackColor = bg, ForeColor = Color.White, FlatStyle = FlatStyle.Flat };
            b.Click += (_, _) => { SyncToConfig(); if (string.IsNullOrWhiteSpace(Config.LastProjectName)) { MessageBox.Show("请选择项目！", "提示"); return; } if (_stations.Count == 0) { MessageBox.Show("请先在左侧表格选中桩号列并点刷新！", "提示"); return; } Config.Save(); ExportRequested?.Invoke(tag, Config, _stations); };
            return b;
        }
        botBar.Controls.AddRange(new Control[] {
            MakeOutBtn("CAD绘图", Color.FromArgb(0, 120, 215), "CAD"),
            MakeOutBtn("DXF", Color.FromArgb(16, 124, 65), "DXF"),
            MakeOutBtn("PDF", Color.FromArgb(180, 50, 45), "PDF"),
            MakeOutBtn("网页图册", Color.FromArgb(14, 116, 144), "HTML"),
            MakeOutBtn("打印", Color.FromArgb(75, 85, 99), "PRINT")
        });

        var scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, Padding = new Padding(6, 2, 14, 8) };
        var stack = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink };
        scroll.Controls.Add(stack);

        FlowLayoutPanel AddGrp(string title)
        {
            var gb = new GroupBox { Text = title, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, MinimumSize = new Size(375, 0), Padding = new Padding(8, 6, 8, 6), Margin = new Padding(0, 0, 0, 6) };
            var inner = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Fill };
            gb.Controls.Add(inner); stack.Controls.Add(gb);
            return inner;
        }

        var g1 = AddGrp("1. 项目与断面范围");
        var r1 = MakeRow(); r1.Controls.Add(MakeLbl("项目:"));
        _cmbProject = new ComboBox { Width = 240, DropDownStyle = ComboBoxStyle.DropDown };
        r1.Controls.Add(_cmbProject); g1.Controls.Add(r1);
        _lblStationInfo = new Label { ForeColor = Color.DarkBlue, AutoSize = true, Margin = new Padding(0, 2, 0, 2) };
        g1.Controls.Add(_lblStationInfo);

        var g2 = AddGrp("2. 比例、字高与 AutoCAD .shx 字体");
        var r2a = MakeRow();
        r2a.Controls.Add(MakeLbl("比例 1:")); _numScale = new NumericUpDown { Width = 68, Minimum = 10, Maximum = 5000, Increment = 50 }; r2a.Controls.Add(_numScale);
        r2a.Controls.Add(MakeLbl("标题mm:")); _numTitleMm = new NumericUpDown { Width = 54, DecimalPlaces = 1, Minimum = 1.0M, Maximum = 25.0M, Increment = 0.5M }; r2a.Controls.Add(_numTitleMm);
        r2a.Controls.Add(MakeLbl("标注mm:")); _numDetailMm = new NumericUpDown { Width = 54, DecimalPlaces = 1, Minimum = 1.0M, Maximum = 20.0M, Increment = 0.5M }; r2a.Controls.Add(_numDetailMm);
        g2.Controls.Add(r2a);
        var r2b = MakeRow();
        r2b.Controls.Add(MakeLbl("西文:")); _cmbShxFont = new ComboBox { Width = 92 }; _cmbShxFont.Items.AddRange(new object[] { "romans.shx", "txt.shx", "simplex.shx" }); r2b.Controls.Add(_cmbShxFont);
        r2b.Controls.Add(MakeLbl("大字体:")); _cmbBigFont = new ComboBox { Width = 92 }; _cmbBigFont.Items.AddRange(new object[] { "gbcbig.shx", "hztxt.shx" }); r2b.Controls.Add(_cmbBigFont);
        r2b.Controls.Add(MakeLbl("宽比:")); _numWidthFactor = new NumericUpDown { Width = 54, DecimalPlaces = 2, Minimum = 0.40M, Maximum = 1.50M, Increment = 0.05M }; r2b.Controls.Add(_numWidthFactor);
        g2.Controls.Add(r2b);
        _lblModelPreview = new Label { ForeColor = Color.DarkGreen, AutoSize = true }; g2.Controls.Add(_lblModelPreview);

        var g3 = AddGrp("3. 标注模式、采样与前缀");
        var r3a = MakeRow();
        _rbStyleBand = new RadioButton { Text = "下方资料栏(自动包框)", AutoSize = true };
        _rbStyleInPlace = new RadioButton { Text = "原位智能避让", AutoSize = true };
        r3a.Controls.AddRange(new Control[] { _rbStyleBand, _rbStyleInPlace }); g3.Controls.Add(r3a);
        var r3b = MakeRow();
        r3b.Controls.Add(MakeLbl("采样:")); _cmbGroundMode = new ComboBox { Width = 135, DropDownStyle = ComboBoxStyle.DropDownList }; _cmbGroundMode.Items.AddRange(new object[] { "与设计特征点对齐", "等距加密标注", "按原地面实测点" }); r3b.Controls.Add(_cmbGroundMode);
        r3b.Controls.Add(MakeLbl("步长m:")); _numGroundStep = new NumericUpDown { Width = 58, DecimalPlaces = 1, Minimum = 0.5M, Maximum = 50.0M, Increment = 0.5M }; r3b.Controls.Add(_numGroundStep);
        g3.Controls.Add(r3b);
        var r3c = MakeRow();
        r3c.Controls.Add(MakeLbl("填:")); _txtFillPre = new TextBox { Width = 46 }; r3c.Controls.Add(_txtFillPre);
        r3c.Controls.Add(MakeLbl("挖:")); _txtCutPre = new TextBox { Width = 46 }; r3c.Controls.Add(_txtCutPre);
        r3c.Controls.Add(MakeLbl("清:")); _txtClearPre = new TextBox { Width = 46 }; r3c.Controls.Add(_txtClearPre);
        r3c.Controls.Add(MakeLbl("单位:")); _txtAreaUnit = new TextBox { Width = 46 }; r3c.Controls.Add(_txtAreaUnit);
        g3.Controls.Add(r3c);
        var r3d = MakeRow();
        _txtBandDesign = new TextBox { Width = 78 }; _txtBandWidth = new TextBox { Width = 78 }; _txtBandGround = new TextBox { Width = 78 }; _txtBandOffset = new TextBox { Width = 72 };
        r3d.Controls.AddRange(new Control[] { _txtBandDesign, _txtBandWidth, _txtBandGround, _txtBandOffset }); g3.Controls.Add(r3d);

        var g4 = AddGrp("4. 标注元素与方格网");
        var r4a = MakeRow();
        _chkArea = new CheckBox { Text = "桩号面积", AutoSize = true }; _chkCrossSlope = new CheckBox { Text = "横坡%", AutoSize = true }; _chkSlopeRatio = new CheckBox { Text = "坡比1:m", AutoSize = true }; _chkCalcSheet = new CheckBox { Text = "计算书", AutoSize = true };
        r4a.Controls.AddRange(new Control[] { _chkArea, _chkCrossSlope, _chkSlopeRatio, _chkCalcSheet }); g4.Controls.Add(r4a);
        var r4b = MakeRow();
        _chkBandDesign = new CheckBox { Text = "设计高", AutoSize = true }; _chkBandWidth = new CheckBox { Text = "设计宽", AutoSize = true }; _chkBandGround = new CheckBox { Text = "地面高", AutoSize = true }; _chkBandOffset = new CheckBox { Text = "偏距", AutoSize = true }; _chkLayers = new CheckBox { Text = "结构层", AutoSize = true };
        r4b.Controls.AddRange(new Control[] { _chkBandDesign, _chkBandWidth, _chkBandGround, _chkBandOffset, _chkLayers }); g4.Controls.Add(r4b);
        var r4c = MakeRow();
        _chkGrid = new CheckBox { Text = "方格网", AutoSize = true }; _chkGridTicks = new CheckBox { Text = "标尺", AutoSize = true };
        r4c.Controls.AddRange(new Control[] { _chkGrid, _chkGridTicks });
        r4c.Controls.Add(MakeLbl("X:")); _numGridX = new NumericUpDown { Width = 54, DecimalPlaces = 1, Minimum = 0.5M, Maximum = 50.0M, Increment = 0.5M }; r4c.Controls.Add(_numGridX);
        r4c.Controls.Add(MakeLbl("Y:")); _numGridY = new NumericUpDown { Width = 54, DecimalPlaces = 1, Minimum = 0.5M, Maximum = 50.0M, Increment = 0.5M }; r4c.Controls.Add(_numGridY);
        g4.Controls.Add(r4c);

        var g5 = AddGrp("5. 标准图框与排布方向");
        var r5a = MakeRow();
        _rbFrameNone = new RadioButton { Text = "无框", AutoSize = true }; _rbFrameA3 = new RadioButton { Text = "A3横向", AutoSize = true }; _rbFrameA4 = new RadioButton { Text = "A4横向", AutoSize = true };
        _chkMultiCol = new CheckBox { Text = "框内多列", AutoSize = true }; _chkBottomToTop = new CheckBox { Text = "从下往上", AutoSize = true };
        r5a.Controls.AddRange(new Control[] { _rbFrameNone, _rbFrameA3, _rbFrameA4, _chkMultiCol, _chkBottomToTop }); g5.Controls.Add(r5a);
        var r5b = MakeRow();

r5b.Controls.Add(MakeLbl("垂直间距m:")); _numVertGap = new NumericUpDown { Width = 58, DecimalPlaces = 1, Minimum = 0.5M, Maximum = 100.0M, Increment = 0.5M }; r5b.Controls.Add(_numVertGap);
r5b.Controls.Add(MakeLbl("水平间距m:")); _numFrameGap = new NumericUpDown { Width = 58, DecimalPlaces = 1, Minimum = 1.0M, Maximum = 200.0M, Increment = 2.0M }; r5b.Controls.Add(_numFrameGap);
g5.Controls.Add(r5b);
void DisableWheel(Control root) { foreach (Control c in root.Controls) { if (c is ComboBox || c is NumericUpDown) c.MouseWheel += (_, e) => { if (e is HandledMouseEventArgs h) h.Handled = true; }; if (c.HasChildren) DisableWheel(c); } }
DisableWheel(scroll);
Controls.Add(scroll);
Controls.Add(topPrev);
Controls.Add(botBar);
}

    private void LoadFromConfig()
    {
        _numScale.Value = (decimal)Math.Clamp(Config.ScaleDenominator, 10, 5000);
        _numTitleMm.Value = (decimal)Math.Clamp(Config.TitlePaperHeightMm, 1.0, 25.0);
        _numDetailMm.Value = (decimal)Math.Clamp(Config.DetailPaperHeightMm, 1.0, 20.0);
        _cmbShxFont.Text = Config.ShxFontName; _cmbBigFont.Text = Config.BigFontName;
        _numWidthFactor.Value = (decimal)Math.Clamp(Config.TextWidthFactor, 0.4, 1.5);
        _rbStyleBand.Checked = Config.StyleMode == AnnotationStyleMode.DataBandBottom;
        _rbStyleInPlace.Checked = Config.StyleMode == AnnotationStyleMode.InPlaceSmart;
        _cmbGroundMode.SelectedIndex = (int)Config.GroundSampleMode;
        _numGroundStep.Value = (decimal)Math.Clamp(Config.GroundEqualStepMeters, 0.5, 50.0);
        _txtFillPre.Text = Config.FillPrefix; _txtCutPre.Text = Config.CutPrefix; _txtClearPre.Text = Config.ClearPrefix; _txtAreaUnit.Text = Config.AreaUnit;
        _txtBandDesign.Text = Config.BandDesignHeader; _txtBandWidth.Text = Config.BandWidthHeader; _txtBandGround.Text = Config.BandGroundHeader; _txtBandOffset.Text = Config.BandOffsetHeader;
        _chkArea.Checked = Config.ShowStationAndArea; _chkCrossSlope.Checked = Config.ShowCrossSlope; _chkSlopeRatio.Checked = Config.ShowSlopeRatio;
        _chkBandDesign.Checked = Config.ShowBandDesign; _chkBandWidth.Checked = Config.ShowBandDesignWidth; _chkBandGround.Checked = Config.ShowBandGround; _chkBandOffset.Checked = Config.ShowBandOffset;
        _chkLayers.Checked = Config.ShowLayerAreas; _chkCalcSheet.Checked = Config.DrawCalcSheet;
        _chkGrid.Checked = Config.DrawGrid; _chkGridTicks.Checked = Config.DrawGridTicks;
        _numGridX.Value = (decimal)Math.Clamp(Config.GridStepX, 0.5, 50.0); _numGridY.Value = (decimal)Math.Clamp(Config.GridStepY, 0.5, 50.0);
        _rbFrameNone.Checked = Config.FrameMode == FrameLayoutMode.Continuous;
        _rbFrameA3.Checked = Config.FrameMode == FrameLayoutMode.A3Landscape;
        _rbFrameA4.Checked = Config.FrameMode == FrameLayoutMode.A4Landscape;
        _chkMultiCol.Checked = Config.MultiColumnInFrame; _chkBottomToTop.Checked = Config.BottomToTop;
        _numVertGap.Value = (decimal)Math.Clamp(Config.VerticalGapMeters, 0.5, 100.0); _numFrameGap.Value = (decimal)Math.Clamp(Config.FrameGapMeters, 1.0, 200.0);
    }

    private void SyncToConfig()
    {
        Config.LastProjectName = _cmbProject.Text.Trim();
        Config.ScaleDenominator = (double)_numScale.Value;
        Config.TitlePaperHeightMm = (double)_numTitleMm.Value;
        Config.DetailPaperHeightMm = (double)_numDetailMm.Value;
        Config.ShxFontName = string.IsNullOrWhiteSpace(_cmbShxFont.Text) ? "romans.shx" : _cmbShxFont.Text.Trim();
        Config.BigFontName = _cmbBigFont.Text.Trim();
        Config.TextWidthFactor = (double)_numWidthFactor.Value;
        Config.StyleMode = _rbStyleBand.Checked ? AnnotationStyleMode.DataBandBottom : AnnotationStyleMode.InPlaceSmart;
        Config.GroundSampleMode = (GroundBandSampleMode)Math.Max(0, _cmbGroundMode.SelectedIndex);
        Config.GroundEqualStepMeters = (double)_numGroundStep.Value;
        Config.FillPrefix = _txtFillPre.Text; Config.CutPrefix = _txtCutPre.Text; Config.ClearPrefix = _txtClearPre.Text; Config.AreaUnit = _txtAreaUnit.Text;
        Config.BandDesignHeader = _txtBandDesign.Text; Config.BandWidthHeader = _txtBandWidth.Text; Config.BandGroundHeader = _txtBandGround.Text; Config.BandOffsetHeader = _txtBandOffset.Text;
        Config.ShowStationAndArea = _chkArea.Checked; Config.ShowCrossSlope = _chkCrossSlope.Checked; Config.ShowSlopeRatio = _chkSlopeRatio.Checked;
        Config.ShowBandDesign = _chkBandDesign.Checked; Config.ShowBandDesignWidth = _chkBandWidth.Checked; Config.ShowBandGround = _chkBandGround.Checked; Config.ShowBandOffset = _chkBandOffset.Checked;
        Config.ShowLayerAreas = _chkLayers.Checked; Config.DrawCalcSheet = _chkCalcSheet.Checked;
        Config.DrawGrid = _chkGrid.Checked; Config.DrawGridTicks = _chkGridTicks.Checked;
        Config.GridStepX = (double)_numGridX.Value; Config.GridStepY = (double)_numGridY.Value;
        Config.FrameMode = _rbFrameA3.Checked ? FrameLayoutMode.A3Landscape : (_rbFrameA4.Checked ? FrameLayoutMode.A4Landscape : FrameLayoutMode.Continuous);
        Config.MultiColumnInFrame = _chkMultiCol.Checked; Config.BottomToTop = _chkBottomToTop.Checked;
        Config.VerticalGapMeters = (double)_numVertGap.Value; Config.FrameGapMeters = (double)_numFrameGap.Value;
        _lblModelPreview.Text = $"模型字高：标题 {Config.ModelTitleTextHeight:F2}m / 标注 {Config.ModelDetailTextHeight:F2}m";
    }

    private void BindLiveEvents()
    {
        EventHandler any = (_, _) => RefreshPreview(resetView: false);
        _cmbProject.SelectedIndexChanged += (_, _) => RefreshPreview(resetView: true);
        foreach (var n in new[] { _numScale, _numTitleMm, _numDetailMm, _numWidthFactor, _numGroundStep, _numGridX, _numGridY }) n.ValueChanged += any;
        foreach (var rb in new[] { _rbStyleBand, _rbStyleInPlace, _rbFrameNone, _rbFrameA3, _rbFrameA4 }) rb.CheckedChanged += any;
        _cmbGroundMode.SelectedIndexChanged += any;
        foreach (var tb in new[] { _txtFillPre, _txtCutPre, _txtClearPre, _txtAreaUnit, _txtBandDesign, _txtBandWidth, _txtBandGround, _txtBandOffset }) tb.TextChanged += any;
        foreach (var cb in new[] { _chkArea, _chkCrossSlope, _chkSlopeRatio, _chkBandDesign, _chkBandWidth, _chkBandGround, _chkBandOffset, _chkLayers, _chkGrid, _chkGridTicks }) cb.CheckedChanged += any;
    }

    private void RefreshPreview(bool resetView)
    {
        SyncToConfig();
        _preview.Config = Config;
        if (_stations.Count > 0 && !string.IsNullOrWhiteSpace(Config.LastProjectName))
        {
            try
            {
                var (pd, road) = HdmProjectManager.ResolveProjectAndRoad(Config.LastProjectName);
                pd.SwitchRoad(pd.GetPqxForRoad(road), road ?? "主线");
                _preview.CurrentResult = pd.GetCalculatorForRoad(road).Compute(_stations[_previewIdx]);
            }
            catch (Exception ex) { _preview.CurrentResult = new ComputeResult { Success = false, ErrorMessage = ex.Message }; }
        }
        if (resetView) _preview.ResetView(); else _preview.Invalidate();
    }
}
