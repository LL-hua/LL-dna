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
  - **AutoCAD 实时绘图**：自动创建规范图层与 `.shx` 字体样式，一键绘出断面及土方计算书；
  - **极速 DXF 导出**：零 CAD 依赖直出标准 AutoCAD DXF 文件（支持 GBK 中文编码）；
  - **多页矢量 PDF 图册**：自动分页、清晰线宽与彩色图层，附带土方量计算书；
  - **交互式 HTML5 网页图册**：生成单文件 `.html`，微信/浏览器秒开，支持无极缩放、拖拽平移与黑白底切换；
  - **纸张直接打印** & **屏幕框选智能批量打印**（自动识别图框、支持按行列顺序与横竖向）。

---

## 📐 内置工程计算公式一览

在 Excel 单元格中直接输入以下公式即可使用（支持 `IntelliSense` 黑色浮动参数提示）：

| 公式原型 | 功能说明 |
| :--- | :--- |
| `=LL_area([ExcelArgument(Name, Description)` | 二维数组，每行为 {查询k, 计算出的面积, 土方量}（无匹配点时面积为 0） |
| `=LL_PolygonArea([ExcelArgument(Name, Description)` | 计算多边形面积 |
| `=LL_k2xy([ExcelArgument(Name, Description)` | 已知里程计算坐标（支持 项目名 或 项目名-路线名） |
| `=LL_xy2k([ExcelArgument(Name, Description)` | 已知坐标反算桩号偏距（支持 项目名 或 项目名-路线名） |
| `=LL_center_h([ExcelArgument(Name, Description)` | 已知里程计算中桩高程（支持 项目名 或 项目名-路线名） |
| `=LL_left_width([ExcelArgument(Name, Description)` | 已知桩号计算左侧路面总宽度（米，单值返回） |
| `=LL_right_width([ExcelArgument(Name, Description)` | 已知桩号计算右侧路面总宽度（米，单值返回） |
| `=LL_left_slope([ExcelArgument(Name, Description)` | 已知桩号计算左侧路面横坡（%，单值返回） |
| `=LL_right_slope([ExcelArgument(Name, Description)` | 已知桩号计算右侧路面横坡（%，单值返回） |
| `=LLZK([ExcelArgument(Name, Description)` | 【左宽】已知桩号计算左侧路面总宽度（米） |
| `=LLYK([ExcelArgument(Name, Description)` | 【右宽】已知桩号计算右侧路面总宽度（米） |
| `=LLZP([ExcelArgument(Name, Description)` | 【左坡】已知桩号计算左侧路面横坡（%） |
| `=LLYP([ExcelArgument(Name, Description)` | 【右坡】已知桩号计算右侧路面横坡（%） |
| `=LL_jd2pqx([ExcelArgument(Name, Description, jdy, 起点里程, 0, 剩余为[jdx, jdy, ls1, ls2, r]")` | 交点数据转为逐桩线元表（与 LL_交点转线元 相同） |
| `=LL_交点转线元([ExcelArgument(Name, Description, jdy, 起点里程, 0, 0]\n剩余为[jdx, jdy, ls1, ls2, r]")` | 交点数据转为线元 |
| `=LL_k2xy_data([ExcelArgument(Name, Description)` | 已知里程，计算对应的x y,灵活选择数据 |
| `=LL_xy2k_data([ExcelArgument(Name, Description)` | 已知x,y计算对应的k b,灵活选择数据 |
| `=LL_center_h_data([ExcelArgument(Name, Description)` | 已知里程，计算对应的h,灵活选择数据 |
| `=LL_hdm_earth([ExcelArgument(Name, Description)` | 计算公路横断面土方（返回横向4列：中桩高程, 填方面积, 挖方面积, 清表面积） |
| `=LL_fill_area([ExcelArgument(Name, Description)` | 计算公路横断面填方面积（㎡，单值返回） |
| `=LL_cut_area([ExcelArgument(Name, Description)` | 计算公路横断面挖方面积（㎡，单值返回） |
| `=LL_clear_area([ExcelArgument(Name, Description)` | 计算公路横断面清表面积（㎡，单值返回） |
| `=LLTFM([ExcelArgument(Name, Description)` | 【填方面积】计算公路横断面填方面积（㎡） |
| `=LLWFM([ExcelArgument(Name, Description)` | 【挖方面积】计算公路横断面挖方面积（㎡） |
| `=LLQBM([ExcelArgument(Name, Description)` | 【清表面积】计算公路横断面清表面积（㎡） |
| `=LL_hdm_layers([ExcelArgument(Name, Description)` | 计算公路横断面各结构层面积明细 |
| `=LL_hdm_bounds([ExcelArgument(Name, Description)` | 获取公路横断面完整矩形包围框 [MinX, MinY, MaxX, MaxY] |
| `=LL_hdm_reload([ExcelArgument(Name, Description)` | 刷新指定项目（或全部）的内存缓存 |
| `=LLTF([ExcelArgument(Name, Description)` | 【土方计算】计算公路横断面土方（横向4列：中桩高程, 填方面积, 挖方面积, 清表面积） |
| `=LLJGC([ExcelArgument(Name, Description)` | 【结构层面积】计算公路横断面左右幅各结构层面积明细 |
| `=LLBWK([ExcelArgument(Name, Description)` | 【绘图包围框】获取公路横断面完整矩形包围框 [最小偏距, 最低高程, 最大偏距, 最高高程] |
| `=LLSX([ExcelArgument(Name, Description)` | 【刷新缓存】修改项目Excel表格参数后刷新内存缓存 |
| `=LLZS([ExcelArgument(Name, Description)` | 【坐标正算】已知桩号偏距计算坐标（横向3列：北坐标X, 东坐标Y, 切线方位角弧度） |
| `=LLFS([ExcelArgument(Name, Description)` | 【坐标反算】已知实测坐标反算桩号与偏距（横向2列：对应桩号K, 偏距B） |
| `=LLGC([ExcelArgument(Name, Description)` | 【中桩高程】已知桩号计算设计竖曲线中桩高程（米） |
| `=LLMJ([ExcelArgument(Name, Description)` | 【多边形面积】根据封闭多边形顶点 X、Y 坐标列计算面积 |
| `=LLSDTF([ExcelArgument(Name, Description)` | 【散点土方】基于基准线起终点与实测点集批量计算断面面积与体积 |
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

### 2. JS 自动化脚本内置对象（`LL.*` 与 `LL.js.*`）
在 **「JS脚本台」** 中运行自动化脚本时，可直接调用全部 `LL` 核心算法库以及以下桌面桥接接口：

| API 方法 | 说明 |
| :--- | :--- |
| `LL.js.getSelection()` | 读取当前 Excel 选中区域的二维数组数据 |
| `LL.js.setSelection(matrix)` | 将二维数组结果写回当前 Excel 选区 |
| `LL.js.alert(msg)` | 弹出提示消息框 / Toast 通知 |
| `LL.js.drawCad(cmds)` | 批量向 AutoCAD 发送绘图指令（支持点、多段线、圆、文字及图层） |
| `LL.js.computeHdm(proj, k)` | 计算指定项目与桩号的完整横断面几何与填挖方工程量 |

---

## 🛠️ 本地编译（开发者）

环境要求：`.NET 8.0 SDK (Windows)`

```bash
dotnet clean LLexcel.csproj -c Release && dotnet build LLexcel.csproj -c Release
```
编译产物自动打包输出至：`bin/Release/net8.0-windows/publish/LL64-packed.xll` 与 `LL-packed.xll`。
