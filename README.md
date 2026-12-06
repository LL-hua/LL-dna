# LL-excel (LL-dna) · 公路测量算量与 AutoCAD 双向脚本引擎

> **原生单文件架构（.xll） · 零外部运行库依赖 · Excel / AutoCAD / DXF / 矢量 PDF 三端统一出图**

**LL-excel** 将道路平纵横算量核心算法、AutoCAD 进程内实时事务桥梁、原生矢量 PDF 引擎与 JavaScript 二次开发工作台融为一体。无需安装庞大运行库，即可在 Excel 中直接调用工程公式，或用简洁的 JavaScript 编写自定义 Excel 函数与 AutoCAD 原生交互命令。

---

## 一、内置 Excel 工程公式速查表

> **说明**：所有支持项目参数的公式均同时兼容 **主线**（直接传 `"项目名"`）与 **互通匝道**（传 `"项目名-路线名"`，如 `"73公里-A匝道"`）。

### 1. 公路横断面算量公式（分类：`公路横断面`）

| 规范公式名 | 快捷别名 | 参数列表 | 功能说明 |
| :--- | :--- | :--- | :--- |
| `=LL_hdm_earth(name, k)` | `=LLTF(name, k)` | `name`: 项目/路线名, `k`: 桩号(m) | 返回横向 4 列数组：`[中桩高程, 填方面积, 挖方面积, 清表面积]` |
| `=LL_fill_area(name, k)` | `=LLTFM(name, k)` | `name`: 项目/路线名, `k`: 桩号(m) | 单值返回指定桩号的 **填方面积（㎡）** |
| `=LL_cut_area(name, k)` | `=LLWFM(name, k)` | `name`: 项目/路线名, `k`: 桩号(m) | 单值返回指定桩号的 **挖方面积（㎡）** |
| `=LL_clear_area(name, k)` | `=LLQBM(name, k)` | `name`: 项目/路线名, `k`: 桩号(m) | 单值返回指定桩号的 **清表面积（㎡）** |
| `=LL_hdm_layers(name, k)` | `=LLJGC(name, k)` | `name`: 项目/路线名, `k`: 桩号(m) | 返回左右幅各路面/路基结构层面积明细 |
| `=LL_hdm_bounds(name, k)` | `=LLBWK(name, k)` | `name`: 项目/路线名, `k`: 桩号(m) | 返回横断面绘图包围框 `[最小偏距, 最低高程, 最大偏距, 最高高程]` |
| `=LL_hdm_reload([name])` | `=LLSX([name])` | `name`: 可选，留空刷新全部 | 修改项目 Excel 参数表后刷新内存计算缓存 |

### 2. 道路平纵横与测量计算公式（分类：`测量计算`）

| 规范公式名 | 快捷别名 | 参数列表 | 功能说明 |
| :--- | :--- | :--- | :--- |
| `=LL_k2xy(name, k, b, z)` | `=LLZS(name, k, b, z)` | `name`, `k`: 桩号, `b`: 偏距(左负右正), `z`: 夹角(正交填90) | **坐标正算**：返回 `[北坐标X, 东坐标Y, 切线方位角弧度]` |
| `=LL_xy2k(name, x, y)` | `=LLFS(name, x, y)` | `name`, `x`: 北坐标X, `y`: 东坐标Y | **坐标反算**：返回 `[对应桩号K, 偏距B]` |
| `=LL_center_h(name, k)` | `=LLGC(name, k)` | `name`, `k`: 桩号(m) | **中桩高程**：根据竖曲线参数计算设计中桩高程（m） |
| `=LL_left_width(name, k)` | `=LLZK(name, k)` | `name`, `k`: 桩号(m) | 计算指定桩号 **左侧路面总宽度（m）** |
| `=LL_right_width(name, k)` | `=LLYK(name, k)` | `name`, `k`: 桩号(m) | 计算指定桩号 **右侧路面总宽度（m）** |
| `=LL_left_slope(name, k)` | `=LLZP(name, k)` | `name`, `k`: 桩号(m) | 计算指定桩号 **左侧路面横坡（%）** |
| `=LL_right_slope(name, k)` | `=LLYP(name, k)` | `name`, `k`: 桩号(m) | 计算指定桩号 **右侧路面横坡（%）** |
| `=LL_jd2pqx(jds)` | `=LL_交点转线元(jds)` | `jds`: 交点参数区域 | 将交点法平曲线数据转为逐桩线元表 |
| `=LL_k2xy_data(k, b, z, data)` | - | 线元数据区域 `data` | 不依赖项目文件，直接选取单元格区域进行坐标正算 |
| `=LL_xy2k_data(x, y, data)` | - | 线元数据区域 `data` | 不依赖项目文件，直接选取单元格区域进行坐标反算 |
| `=LL_center_h_data(k, data)` | - | 变坡点数据区域 `data` | 不依赖项目文件，直接选取单元格区域计算竖曲线高程 |
| `=LL_PolygonArea(xCol, yCol)` | `=LLMJ(xCol, yCol)` | `xCol`, `yCol`: 顶点坐标列 | 计算封闭多边形面积 |
| `=LL_area(x1,y1,x2,y2,pts,ks,tol)` | `=LLSDTF(...)` | 基准线两点、实测点集、查询桩号、容差 | **散点土方**：基于基准线与实测散点集批量计算断面面积与体积 |

---

## 二、JavaScript 二次开发指南

插件内置完整的 JavaScript 引擎与代码工作台（输入 `LL.`、`LL.js.`、`LL.js.cad.` 自动弹出智能提示与中文参数说明，支持 `Tab`/`Enter` 一键补全，`F5` 运行），脚本统一存放在 `.xll` 同级的 **`LL_Scripts/`** 目录中。

### 场景 1：用 JS 编写原生 Excel 公式（`LL_Scripts/function.js`）
写在 `function.js` 中的顶层函数，保存后会自动编译注册为**原生 Excel 顶级公式**（分类：`刘建华JS公式`），支持 `// @desc` 与 `// @param` 生成函数向导中文提示：

```javascript
// @desc 计算斜交圆管涵实际长度
// @param kuanDu 路基正交宽度(m)
// @param xieJiaoDeg 斜交角度(度)
function hanChang(kuanDu, xieJiaoDeg) {
    return Number(kuanDu) / Math.cos(Number(xieJiaoDeg) * Math.PI / 180.0);
}
```
保存后直接在任意单元格输入 **`=hanChang(B2, C2)`** 即可调用；也可在单元格通过通用调用器执行任意脚本函数：`=LL_JS("myScript.calc", B2, C2)`。

---

### 场景 2：用 JS 读写 Excel 表格 & 批量绘制 AutoCAD 图形
通过统一命名空间 **`LL.js`**，可在脚本中读取 Excel 当前选区、调用平纵横算量接口，并直接向 AutoCAD 模型空间（或 DXF/SVG）批量提交事务图元：

```javascript
// 读取 Excel 当前鼠标选区（二维数组 rows[r][c]），批量在 AutoCAD 中绘制桩号与点位
function drawPointsFromExcel() {
    var rows = LL.js.excel.getSelection();
    LL.js.cad.EnsureLayer("放样点位", 1);
    LL.js.cad.EnsureLayer("放样注记", 3);

    for (var i = 0; i < rows.length; i++) {
        var name = String(rows[i][0] || "");
        var x = Number(rows[i][1]); // 北坐标 X
        var y = Number(rows[i][2]); // 东坐标 Y
        if (isNaN(x) || isNaN(y)) continue;

        // 注意：CAD 数学坐标为 (东Y, 北X)
        LL.js.cad.AddLine(y - 0.5, x, y + 0.5, x, "放样点位");
        LL.js.cad.AddLine(y, x - 0.5, y, x + 0.5, "放样点位");
        LL.js.cad.AddText(name, y + 0.6, x + 0.3, 1.5, "放样注记", 0, 0);
        LL.js.excel.setCell(i, 3, "已绘制"); // 回写状态到 Excel 第 4 列
    }
    LL.js.log("共完成 " + rows.length + " 个放样点绘制！");
}
drawPointsFromExcel();
```

---

### 场景 3：用 JS 给 AutoCAD 添加原生命令行命令（`LL_Scripts/cad_commands.js`）
加载插件后，桥接模块会自动注册随 AutoCAD 启动加载（DemandLoad）。在 `LL_Scripts/cad_commands.js` 中使用 **`// @cad_cmd 命令名`** 注解定义的函数，会自动注册为 **AutoCAD 原生命令行命令**（修改脚本后在 CAD 命令行输入 **`LL_RELOAD`** 即可热刷新）：

```javascript
// @cad_cmd LL_ZB 连续点选屏幕标注测量坐标(X北/Y东)
function LL_ZB() {
    while (true) {
        var pt = LL.js.cad.pickPoint("请点击标注点 (按ESC结束):");
        if (!pt) break;
        LL.js.cad.AddText("X=" + pt.y.toFixed(3) + " Y=" + pt.x.toFixed(3), pt.x, pt.y, 2.5, "坐标标注", 0, 0);
    }
}

// @cad_cmd LL_SEL2XL 读取CAD当前选中图元并写入Excel选区
function LL_SEL2XL() {
    var ents = LL.js.cad.getSelection();
    for (var i = 0; i < ents.length; i++) {
        LL.js.excel.setCell(i, 0, ents[i].type);
        LL.js.excel.setCell(i, 1, ents[i].layer);
    }
}
```
在 AutoCAD 命令行直接输入 **`LL_ZB`** 并回车，即可连续在 CAD 屏幕上鼠标点选并自动生成测量坐标注记。

---

### 场景 4：`LL.js` & `LL.*` 核心 API 速查
* **CAD 绘图接口（`LL.js.cad.*`）**：
  * `EnsureLayer(name, aciColor)`：创建/切换图层（`1`红 `2`黄 `3`绿 `4`青 `5`蓝 `7`白）
  * `AddLine(x1, y1, x2, y2, layer)`：绘制直线
  * `AddPolyline(pts, layer, closed)`：绘制多段线（`pts` 为 `[[x1,y1], [x2,y2], ...]`）
  * `AddText(text, x, y, height, layer, rotDeg, align)`：添加单行文字（`align`: `0`左下 `1`底居中 `2`右下 `4`正中心）
  * `pickPoint(prompt)`：交互式等待用户在 AutoCAD 屏幕点选坐标，返回 `{x, y, z}`（按 `ESC` 返回 `null`）
  * `getSelection()`：获取 AutoCAD 当前选中图元列表（支持 `line` / `pline` / `circle` / `point` / `text`）
* **Excel 交互与算量接口**：
  * `LL.js.excel.getSelection()` / `LL.js.excel.setCell(rowOff, colOff, val)`：读取当前选区与偏移写入单元格
  * `LL.js.hdm.projects()` / `LL.js.hdm.compute(projName, station)`：查询项目列表与计算指定桩号填挖清表面积
  * `LL.js.log(msg)`：输出日志到工作台底部控制台
  * `LL.*` 核心几何算法：直接调用 `LL` 静态方法，如 `LL.hua_Num2K(85525.5)`、`LL.hua_K2Num("K85+525.5")`、`LL.hua_PolygonArea(pts)`、`LL.FromXgetY(pts, x)` 等。

---

## 三、三端出图与字体说明
* **AutoCAD / DXF / 矢量 PDF 三端统一**：使用标准工程单线 SHX 字体体系（西文 `romans.shx` + 中文大字体 `HZ.SHX` / `gbcbig.shx` + 工程单线 `㎡` 上标符号），原生矢量 PDF 内置 `Type3` 矢量字形子集，无需安装任何字体即可在手机、网页及电脑端高清浏览。
* **AutoCAD 字体提示**：完整版 AutoCAD 均自带 `romans.shx` 与 `gbcbig.shx`；若精简版 AutoCAD 中文字显示为 `?`，将 `gbcbig.shx` 或 `hztxt.shx` 放入 AutoCAD 安装目录下的 `Fonts` 文件夹即可。
