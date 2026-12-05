using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;

namespace LLexcel;

public interface IHdmCanvas
{
    bool IsCadSyntax { get; }
    void EnsureLayer(string name, int aciColor);
    void BeginDocument(int totalPages, double frameW, double frameH, double frameGap, bool useFrame);
    void BeginPage(int pageIndex);
    void AddBookmark(string title, int pageIndex = -1) { }
    void AddLine(double x1, double y1, double x2, double y2, string layer);
    void AddPolyline(double[][] pts, string layer, bool closed = false);
    void AddText(string text, double x, double y, double height, string layer, double rotDeg = 0.0, int align = 0);
    void AddTable(double topLeftX, double topLeftY, string title, List<string[]> rows, double[] colWidths, double rowHeight, double textHeight, string layer);
    (double w, double h) MeasureText(string text, double height, double rotDeg);
    void SaveOrFinish(string? outputPath);
}

public class DxfCanvas : IHdmCanvas
{
    private readonly DxfWriter _dxf = new();
    public bool IsCadSyntax => true;
    public void EnsureLayer(string name, int aciColor) => _dxf.AddLayer(name, aciColor);
    public void BeginDocument(int totalPages, double frameW, double frameH, double frameGap, bool useFrame) { }
    public void BeginPage(int pageIndex) { }
    public void AddLine(double x1, double y1, double x2, double y2, string layer) => _dxf.AddLine(x1, y1, x2, y2, layer);
    public void AddPolyline(double[][] pts, string layer, bool closed = false) => _dxf.AddPolyline(pts, layer, closed);
    public void AddText(string text, double x, double y, double height, string layer, double rotDeg = 0.0, int align = 0) => _dxf.AddText(text, x, y, height, layer, rotDeg, align);
    public void AddTable(double topLeftX, double topLeftY, string title, List<string[]> rows, double[] colWidths, double rowHeight, double textHeight, string layer) => _dxf.AddTable(topLeftX, topLeftY, title, rows, colWidths, rowHeight, textHeight, layer);
    public (double w, double h) MeasureText(string text, double height, double rotDeg) => Math.Abs(rotDeg) > 45 ? (height, text.Length * height * 0.65) : (text.Length * height * 0.65, height);
    public void SaveOrFinish(string? outputPath)
    {
        if (string.IsNullOrEmpty(outputPath)) return;
        if (_minX > _maxX) { _minX = 0; _maxX = 100; _minY = -100; _maxY = 0; }
        double pad = 2.0, vx = _minX - pad, vy = -_maxY - pad, vw = (_maxX - _minX) + pad * 2, vh = (_maxY - _minY) + pad * 2;
        File.WriteAllText(outputPath, $"<svg xmlns=\"http://w3.org\" viewBox=\"{vx:F2} {vy:F2} {vw:F2} {vh:F2}\" style=\"background:#ffffff\">\n{_sb}</svg>\n", new UTF8Encoding(false));
    }
}
