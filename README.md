# 🛣️ LL-excel · 工程测量算量与全载体横断面出图工作台

> **轻量化 · 零外部重型依赖 · Excel 原生停靠侧边栏 · 六载体统一渲染 · 内置 JS 二次开发引擎**

**LL-excel** 是专为公路、市政、水利及工程测量人员打造的 Excel 原生加载项（`.xll`）。无需配置复杂环境，双击加载即可在 Excel 中直接调用全套平纵横道路几何算量公式、在右侧原生停靠工作台中实时预览横断面，并一键输出至 **AutoCAD、DXF、多页矢量 PDF、交互式 HTML5 网页图册、纸张打印** 及 **智能框选批量打印**。

---

## 📥 快速下载与安装

1. 前往本仓库右侧 **[Releases (Latest)](../../releases/latest)** 页面直接免登录下载：
   - **64 位 Excel（推荐）**：下载 `LL-AddIn64.xll`
   - **32 位 Excel**：下载 `LL-AddIn32.xll`
2. 将下载的 `.xll` 文件与项目配置文件（如 `73公里.xlsx`）放在**同一个文件夹**内。
3. 双击 `.xll` 文件（或在 Excel `文件 -> 选项 -> 加载项 -> Excel 加载项` 中勾选添加），顶部功能区即会出现 **`LL-excel`** 选项卡。

---

## 🖥️ 核心功能亮点

### 1. Excel 原生右侧停靠工作台（Custom Task Pane）
- **左表右图非模态交互**：点击功能区 **「公路横断面」** 唤醒右侧停靠工作台，左侧表格随时点选桩号列或修改高程数据，不锁死界面；未选中桩号时自动兜底加载项目 `桩号` 表的全线桩号。
- **实时所见即所得预览**：支持滚轮缩放、左键拖拽、双击复位、深浅色背景切换，横坡与边坡坡比沿坡面倾角自动旋转对齐。
- **六大输出载体一线贯通**：
  - **AutoCAD 进程内 `.NET` 事务极速绘图**：内置微型 `.NET` 事务桥接器（自动适配 AutoCAD 2013~2025+，无需额外文件），单个数据库事务内毫秒级批量创建图元并支持双向读取 CAD 实体；
  - **极速 DXF 导出**：零 CAD 依赖直出标准 AutoCAD DXF 文件（支持 GBK 中文编码）；
  - **多页矢量 PDF 图册（微信/全平台秒开）**：纯手写零依赖矢量 PDF 引擎，按需提取实际用到字符的 TrueType 矢量字形子集嵌入（全线千断面仅 ~2.5MB），自带多级桩号目录书签与固定 2mm 紧凑资料栏，微信内置预览、手机及电脑浏览器 100% 清晰显示中文与精确比例尺；
  - **交互式 HTML5 网页图册**：生成单文件 `.html`，微信/浏览器秒开，支持无极缩放、拖拽平移与黑白底切换；
  - **纸张直接打印** & **屏幕框选智能批量打印**（自动识别图框、支持按行列顺序与横竖向）。

---

## 📐 内置工程计算公式一览

在 Excel 单元格中直接输入以下公式即可使用（支持 `IntelliSense` 黑色浮动参数提示）：

| 公式原型 | 功能说明 |
| :--- | :--- |
| `=LL_area(x1, y1, x2, y2, [ExcelArgument(Name, Description, y, double[, points, double[, queryKeys, tolerance)` | 二维数组，每行为 {查询k, 计算出的面积, 土方量}（无匹配点时面积为 0） |
| `=LL_PolygonArea(xCoords, yCoords)` | 计算多边形面积 |
| `=LL_k2xy(name, k, b, z)` | 已知里程计算坐标（支持 项目名 或 项目名-路线名） |
| `=LL_xy2k(name, x, y)` | 已知坐标反算桩号偏距（支持 项目名 或 项目名-路线名） |
| `=LL_center_h(name, k)` | 已知里程计算中桩高程（支持 项目名 或 项目名-路线名） |
| `=LL_left_width(name, k)` | 已知桩号计算左侧路面总宽度（米，单值返回） |
| `=LL_right_width(name, k)` | 已知桩号计算右侧路面总宽度（米，单值返回） |
| `=LL_left_slope(name, k)` | 已知桩号计算左侧路面横坡（%，单值返回） |
| `=LL_right_slope(name, k)` | 已知桩号计算右侧路面横坡（%，单值返回） |
| `=LLZK(name, k)` | 【左宽】已知桩号计算左侧路面总宽度（米） |
| `=LLYK(name, k)` | 【右宽】已知桩号计算右侧路面总宽度（米） |
| `=LLZP(name, k)` | 【左坡】已知桩号计算左侧路面横坡（%） |
| `=LLYP(name, k)` | 【右坡】已知桩号计算右侧路面横坡（%） |
| `=LL_jd2pqx([ExcelArgument(Name, Description, jdy, 起点里程, 0, 剩余为[jdx, jdy, ls1, ls2, double[, jds)` | 交点数据转为逐桩线元表（与 LL_交点转线元 相同） |
| `=LL_交点转线元([ExcelArgument(Name, Description, jdy, 起点里程, 0, 0]\n剩余为[jdx, jdy, ls1, ls2, double[, jds)` | 交点数据转为线元 |
| `=LL_k2xy_data(k, b, z, double[, data)` | 已知里程，计算对应的x y,灵活选择数据 |
| `=LL_xy2k_data(x, y, double[, data)` | 已知x,y计算对应的k b,灵活选择数据 |
| `=LL_center_h_data(k, double[, data)` | 已知里程，计算对应的h,灵活选择数据 |
| `=LL_hdm_earth(name, k)` | 计算公路横断面土方（返回横向4列：中桩高程, 填方面积, 挖方面积, 清表面积） |
| `=LL_fill_area(name, k)` | 计算公路横断面填方面积（㎡，单值返回） |
| `=LL_cut_area(name, k)` | 计算公路横断面挖方面积（㎡，单值返回） |
| `=LL_clear_area(name, k)` | 计算公路横断面清表面积（㎡，单值返回） |
| `=LLTFM(name, k)` | 【填方面积】计算公路横断面填方面积（㎡） |
| `=LLWFM(name, k)` | 【挖方面积】计算公路横断面挖方面积（㎡） |
| `=LLQBM(name, k)` | 【清表面积】计算公路横断面清表面积（㎡） |
| `=LL_hdm_layers(name, k)` | 计算公路横断面各结构层面积明细 |
| `=LL_hdm_bounds(name, k)` | 获取公路横断面完整矩形包围框 [MinX, MinY, MaxX, MaxY] |
| `=LL_hdm_reload(name)` | 刷新指定项目（或全部）的内存缓存 |
| `=LLTF(name, k)` | 【土方计算】计算公路横断面土方（横向4列：中桩高程, 填方面积, 挖方面积, 清表面积） |
| `=LLJGC(name, k)` | 【结构层面积】计算公路横断面左右幅各结构层面积明细 |
| `=LLBWK(name, k)` | 【绘图包围框】获取公路横断面完整矩形包围框 [最小偏距, 最低高程, 最大偏距, 最高高程] |
| `=LLSX(name)` | 【刷新缓存】修改项目Excel表格参数后刷新内存缓存 |
| `=LLZS(name, k, b, z)` | 【坐标正算】已知桩号偏距计算坐标（横向3列：北坐标X, 东坐标Y, 切线方位角弧度） |
| `=LLFS(name, x, y)` | 【坐标反算】已知实测坐标反算桩号与偏距（横向2列：对应桩号K, 偏距B） |
| `=LLGC(name, k)` | 【中桩高程】已知桩号计算设计竖曲线中桩高程（米） |
| `=LLMJ(xCoords, yCoords)` | 【多边形面积】根据封闭多边形顶点 X、Y 坐标列计算面积 |
| `=LLSDTF(x1, y1, x2, y2, [ExcelArgument(Name, Description, Y, double[, points, double[, queryKeys, tolerance)` | 【散点土方】基于基准线起终点与实测点集批量计算断面面积与体积 |
---

## ⚡ JS 二次开发与自定义 Excel 公式

LL-excel 内置高性能现代 JavaScript 引擎（`Jint`），无需安装 Visual Studio 或重新编译 `.xll`，即可通过脚本无限扩展公式与桌面自动化功能。

### 1. 编写全局自定义 Excel 原生公式（`LL_Scripts/function.js`）
- **存放位置**：固定位于 `.xll` 插件所在目录下的 `LL_Scripts/function.js`（全局通用，打开任意 Excel 工作簿均可直接调用，可通过功能区 **「JS脚本台」** 一键打开编辑与热重载）。
- **智能提示注释规范**：在函数上方添加 `// @desc` 和 `// @param 参数名 说明`，输入公式时即可自动弹出 **Excel 黑色函数与参数说明浮动提示框**：

```javascript
// @desc 根据正交宽度与斜交角度(度)计算涵洞斜长
// @param 宽度 正交设计净宽(m)
// @param 斜交角 路线与涵洞夹角(度)
function hanChang(宽度, 斜交角) {
    return Number(宽度 || 0) / Math.cos(Number(斜交角 || 0) * Math.PI / 180.0);
}

// @desc 棱台法计算两断面间土方体积(m³)
// @param A1 前断面面积(㎡)
// @param A2 后断面面积(㎡)
// @param L 断面间距(m)
function lengTaiVol(A1, A2, L) {
    const a1 = Number(A1 || 0), a2 = Number(A2 || 0), d = Number(L || 0);
    return (a1 + a2 + Math.sqrt(Math.max(0, a1 * a2))) * d / 3.0;
}
```
保存后，在任意单元格输入 `=hanChang(6, 30)` 或 `=lengTaiVol(B2, B3, 20)` 即可像 Excel 原生函数一样直接计算！

### 2. JS 自动化脚本内置对象（`LL.*`、`LL.js.*` 与 `LL.js.cad.*`）
在 **「JS脚本台」** 中运行自动化脚本时，可直接调用全部 `LL` 核心算法库、Excel 选区读写、以及内置 `.NET` 事务加速的 **AutoCAD 直写对象 `LL.js.cad`**：

| API 方法 | 说明 |
| :--- | :--- |
| `LL.js.cad.EnsureLayer(name, color)` | 在 AutoCAD 中创建或切换图层（支持标准 ACI 颜色号） |
| `LL.js.cad.AddLine(x1, y1, x2, y2, layer)` | 直接向 AutoCAD 绘制直线（自动进入事务批处理队列，脚本结束毫秒级统一提交） |
| `LL.js.cad.AddPolyline(pts, layer, closed)` | 直接向 AutoCAD 绘制多段线（`pts` 为 `[[x1,y1],[x2,y2],...]`） |
| `LL.js.cad.AddText(txt, x, y, h, layer, rot, align)` | 直接向 AutoCAD 写入文字（`align`: `0`左下、`1`底居中、`2`右下、`4`正中心） |
| `LL.js.getCadSelection()` | 通过 `.NET` 事务桥读取 AutoCAD 当前选中的直线、多段线顶点、圆、点与文字 |
| `LL.js.pickCadPoint(prompt)` | 在 AutoCAD 屏幕交互点选坐标点并返回 `{x, y, z}` |
| `LL.js.excel.getSelection()` / `setCell(r, c, val)` | 读取当前 Excel 选区二维数组 / 向选区偏移单元格写入计算结果 |
| `LL.js.hdm.projects()` / `compute(proj, k)` | 获取可用项目列表 / 计算指定桩号完整横断面几何与填挖清表面积 |
| `LL.js.exportDxf(path, fn)` / `exportSvg(path, fn)` | 将自定义绘图函数导出为标准 DXF 或 SVG 文件 |

#### 💡 实战示例：从 Excel 选区坐标直接绘入 AutoCAD
```javascript
// 1. 像写 VBA 一样直接顺序调用 LL.js.cad，底层自动单事务毫秒提交
LL.js.cad.EnsureLayer("涵洞边线", 1);  // 1=红色
LL.js.cad.EnsureLayer("文字标注", 2);  // 2=黄色

LL.js.cad.AddPolyline([[0, 0], [15, 0], [15, 4], [0, 4]], "涵洞边线", true);
LL.js.cad.AddLine(7.5, -1, 7.5, 5, "涵洞边线");
LL.js.cad.AddText("K85+600 盖板涵标准断面", 7.5, 4.8, 0.8, "文字标注", 0, 1);

LL.js.log("✅ 已通过 .NET 事务桥秒绘入 AutoCAD！");
```

---

## 🛠️ 本地编译（开发者）

环境要求：`.NET 8.0 SDK (Windows)`

```bash
dotnet build LLAcadBridge/LLAcadBridge.csproj -c Release && dotnet clean LLexcel.csproj -c Release && dotnet build LLexcel.csproj -c Release
```
编译产物自动打包输出至：`bin/Release/net8.0-windows/publish/LL64-packed.xll` 与 `LL-packed.xll`。
