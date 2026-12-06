using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Linq;
using ExcelDna.Integration;
using ExcelDna.IntelliSense;
using hengduanmian;
using autocadexcel; // 引入你现有的 CAD 工具命名空间
using LLexcel;      // 引入你现有的 Toast 与 SafeComCall 命名空间

namespace hdm
{
    public class MyFunctions : IExcelAddIn
    {
        public static string? xllPath = null;
        public static string folderTips = "【未找到有效线路文件夹】";

        [ExcelFunction(Name = "LL_area", Description = "二维数组，每行为 {查询k, 计算出的面积, 土方量}（无匹配点时面积为 0）", Category = "测量计算")]
        public static object[,] LL_area(
            [ExcelArgument(Name = "x1", Description = "基准点起点 A 的 X 坐标")] double x1,
            [ExcelArgument(Name = "y1", Description = "基准点起点 A 的 Y 坐标")] double y1,
            [ExcelArgument(Name = "x2", Description = "基准点终点 B 的 X 坐标")] double x2,
            [ExcelArgument(Name = "y2", Description = "基准点终点 B 的 Y 坐标")] double y2,
            [ExcelArgument(Name = "points", Description = "测量的点 连续单元格 每行为 [x, y, z]")] double[,] points,
            [ExcelArgument(Name = "queryKeys", Description = "待计算的桩号 (竖向单元格，每行为 {k})")] double[,] queryKeys,
            [ExcelArgument(Name = "tolerance", Description = "桩号最大差值，比如 2.0")] double tolerance)
        {
            double[,] data = LL.hua_getKBZ(x1, y1, x2, y2, points);
            int dataLen = data.GetLength(0);
            int keyRows = queryKeys.GetLength(0); // 修复二维数组越界

            bool[] used = new bool[dataLen];
            double[,] areaResults = new double[keyRows, 2];

            for (int idx = 0; idx < keyRows; idx++)
            {
                double qk = queryKeys[idx, 0];
                var matched = new List<(double x, double y)>();
                for (int i = 0; i < dataLen; i++)
                {
                    if (Math.Abs(data[i, 0] - qk) <= tolerance)
                    {
                        matched.Add((data[i, 1], data[i, 2]));
                        used[i] = true;
                    }
                }
                matched.Sort((a, b) => a.x.CompareTo(b.x));
                double area = 0.0;
                if (matched.Count >= 3)
                {
                    int n = matched.Count;
                    for (int i = 0; i < n; i++)
                    {
                        var p1 = matched[i];
                        var p2 = matched[(i + 1) % n];
                        area += p1.x * p2.y - p2.x * p1.y;
                    }
                    area = Math.Abs(area) / 2.0;
                }
                areaResults[idx, 0] = qk;
                areaResults[idx, 1] = area;
            }

            var unusedList = new List<(double k, int rowIndex)>();
            for (int i = 0; i < dataLen; i++)
            {
                if (!used[i])
                {
                    unusedList.Add((data[i, 0], i));
                }
            }

            int totalRows = keyRows + 1 + unusedList.Count;
            object[,] result = new object[totalRows, 3];
            int row = 0;
            double totalVolume = 0.0;

            for (int i = 0; i < keyRows; i++)
            {
                double k = areaResults[i, 0];
                double area = areaResults[i, 1];
                double volume = 0.0;
                if (i > 0)
                {
                    double deltaK = k - areaResults[i - 1, 0];
                    double avgArea = (area + areaResults[i - 1, 1]) / 2.0;
                    volume = avgArea * deltaK;
                }
                totalVolume += volume;
                result[row, 0] = k;
                result[row, 1] = area;
                result[row, 2] = volume;
                row++;
            }

            result[row, 0] = 0.0;
            result[row, 1] = 0.0;
            result[row, 2] = totalVolume;
            row++;

            foreach (var item in unusedList)
            {
                result[row, 0] = -1.0;
                result[row, 1] = item.k;
                result[row, 2] = item.rowIndex;
                row++;
            }

            return result;
        }

        [ExcelFunction(Name = "LL_PolygonArea", Description = "计算多边形面积", Category = "测量计算")]
        public static object LL_PolygonArea(
            [ExcelArgument(Name = "X坐标", Description = "横坐标数组")] double[] xCoords,
            [ExcelArgument(Name = "Y坐标", Description = "纵坐标数组")] double[] yCoords)
        {
            try
            {
                if (xCoords == null || yCoords == null)
                    return ExcelError.ExcelErrorValue;

                if (xCoords.Length != yCoords.Length)
                    return ExcelError.ExcelErrorValue;

                if (xCoords.Length < 3)
                    return ExcelError.ExcelErrorValue;

                double area = 0;
                int n = xCoords.Length;

                for (int i = 0; i < n - 1; i++)
                {
                    area += xCoords[i] * yCoords[i + 1] - yCoords[i] * xCoords[i + 1];
                }
                area += xCoords[n - 1] * yCoords[0] - yCoords[n - 1] * xCoords[0];

                return Math.Abs(area) / 2.0;
            }
            catch
            {
                return ExcelError.ExcelErrorValue;
            }
        }

        [ExcelFunction(Name = "LL_k2xy", Description = "已知里程计算坐标（支持 项目名 或 项目名-路线名）", Category = "测量计算")]
        public static object LL_k2xy(
            [ExcelArgument(Name = "name", Description = "项目名称（默认主线）或 项目名称-路线名称")] string name,
            [ExcelArgument(Name = "k", Description = "桩号")] double k,
            [ExcelArgument(Name = "b", Description = "偏距（左负右正）")] double b,
            [ExcelArgument(Name = "z", Description = "夹角（如 90）")] double z)
        {
            try
            {
                var (pd, road) = HdmProjectManager.ResolveProjectAndRoad(name);
                double[][] pqx = pd.GetPqxForRoad(road);
                return LL.hua_Dantiaoxianludange(To2D(pqx), k, b, z);
            }
            catch (Exception ex) { return $"❌ {ex.Message}"; }
        }

        [ExcelFunction(Name = "LL_xy2k", Description = "已知坐标反算桩号偏距（支持 项目名 或 项目名-路线名）", Category = "测量计算")]
        public static object LL_xy2k(
            [ExcelArgument(Name = "name", Description = "项目名称（默认主线）或 项目名称-路线名称")] string name,
            [ExcelArgument(Name = "x", Description = "北坐标 X")] double x,
            [ExcelArgument(Name = "y", Description = "东坐标 Y")] double y)
        {
            try
            {
                var (pd, road) = HdmProjectManager.ResolveProjectAndRoad(name);
                double[][] pqx = pd.GetPqxForRoad(road);
                return LL.hua_Fs(To2D(pqx), x, y);
            }
            catch (Exception ex) { return $"❌ {ex.Message}"; }
        }

        [ExcelFunction(Name = "LL_center_h", Description = "已知里程计算中桩高程（支持 项目名 或 项目名-路线名）", Category = "测量计算")]
        public static object LL_center_h(
            [ExcelArgument(Name = "name", Description = "项目名称（默认主线）或 项目名称-路线名称")] string name,
            [ExcelArgument(Name = "k", Description = "桩号")] double k)
        {
            try
            {
                var (pd, _) = HdmProjectManager.ResolveProjectAndRoad(name);
                return LL.hua_H(pd.Sqx, k);
            }
            catch (Exception ex) { return $"❌ {ex.Message}"; }
        }

        private static double[,] To2D(double[][] jag)
        {
            int r = jag.Length, c = r > 0 ? jag[0].Length : 0;
            var res = new double[r, c];
            for (int i = 0; i < r; i++)
                for (int j = 0; j < c; j++) res[i, j] = jag[i][j];
            return res;
        }

        private static LuJiCheDaoJieGuoBao EvalRoadDao(string name, double k)
        {
            var (pd, road) = HdmProjectManager.ResolveProjectAndRoad(name);
            var calc = pd.GetCalculatorForRoad(road);
            return LuJiYaoSuYinQing.GetCrosectonXy(k, 0.0, calc.LeftWidths, calc.RightWidths);
        }

        [ExcelFunction(Name = "LL_left_width", Description = "已知桩号计算左侧路面总宽度（米，单值返回）", Category = "测量计算")]
        public static object LL_left_width(
            [ExcelArgument(Name = "name", Description = "项目名称（默认主线）或 项目名称-路线名称")] string name,
            [ExcelArgument(Name = "k", Description = "桩号（米）")] double k)
        {
            try { var dao = EvalRoadDao(name, k); return Math.Round(dao.ZuoBanKuai?.Sum(b => b[0]) ?? 0.0, 3); }
            catch (Exception ex) { return $"❌ {ex.Message}"; }
        }

        [ExcelFunction(Name = "LL_right_width", Description = "已知桩号计算右侧路面总宽度（米，单值返回）", Category = "测量计算")]
        public static object LL_right_width(
            [ExcelArgument(Name = "name", Description = "项目名称（默认主线）或 项目名称-路线名称")] string name,
            [ExcelArgument(Name = "k", Description = "桩号（米）")] double k)
        {
            try { var dao = EvalRoadDao(name, k); return Math.Round(dao.YouBanKuai?.Sum(b => b[0]) ?? 0.0, 3); }
            catch (Exception ex) { return $"❌ {ex.Message}"; }
        }

        [ExcelFunction(Name = "LL_left_slope", Description = "已知桩号计算左侧路面横坡（%，单值返回）", Category = "测量计算")]
        public static object LL_left_slope(
            [ExcelArgument(Name = "name", Description = "项目名称（默认主线）或 项目名称-路线名称")] string name,
            [ExcelArgument(Name = "k", Description = "桩号（米）")] double k)
        {
            try { var dao = EvalRoadDao(name, k); return (dao.ZuoBanKuai != null && dao.ZuoBanKuai.Length > 0) ? Math.Round(dao.ZuoBanKuai[0][1], 3) : 0.0; }
            catch (Exception ex) { return $"❌ {ex.Message}"; }
        }

        [ExcelFunction(Name = "LL_right_slope", Description = "已知桩号计算右侧路面横坡（%，单值返回）", Category = "测量计算")]
        public static object LL_right_slope(
            [ExcelArgument(Name = "name", Description = "项目名称（默认主线）或 项目名称-路线名称")] string name,
            [ExcelArgument(Name = "k", Description = "桩号（米）")] double k)
        {
            try { var dao = EvalRoadDao(name, k); return (dao.YouBanKuai != null && dao.YouBanKuai.Length > 0) ? Math.Round(dao.YouBanKuai[^1][1], 3) : 0.0; }
            catch (Exception ex) { return $"❌ {ex.Message}"; }
        }

        [ExcelFunction(Name = "LLZK", Description = "【左宽】已知桩号计算左侧路面总宽度（米）", Category = "测量计算")]
        public static object LLZK([ExcelArgument(Name = "项目或路线", Description = "项目名称或 项目名称-路线名称")] string name, [ExcelArgument(Name = "桩号", Description = "计算桩号（米）")] double k) => LL_left_width(name, k);

        [ExcelFunction(Name = "LLYK", Description = "【右宽】已知桩号计算右侧路面总宽度（米）", Category = "测量计算")]
        public static object LLYK([ExcelArgument(Name = "项目或路线", Description = "项目名称或 项目名称-路线名称")] string name, [ExcelArgument(Name = "桩号", Description = "计算桩号（米）")] double k) => LL_right_width(name, k);

        [ExcelFunction(Name = "LLZP", Description = "【左坡】已知桩号计算左侧路面横坡（%）", Category = "测量计算")]
        public static object LLZP([ExcelArgument(Name = "项目或路线", Description = "项目名称或 项目名称-路线名称")] string name, [ExcelArgument(Name = "桩号", Description = "计算桩号（米）")] double k) => LL_left_slope(name, k);

        [ExcelFunction(Name = "LLYP", Description = "【右坡】已知桩号计算右侧路面横坡（%）", Category = "测量计算")]
        public static object LLYP([ExcelArgument(Name = "项目或路线", Description = "项目名称或 项目名称-路线名称")] string name, [ExcelArgument(Name = "桩号", Description = "计算桩号（米）")] double k) => LL_right_slope(name, k);

        [ExcelFunction(Name = "LL_jd2pqx", Description = "交点数据转为逐桩线元表（与 LL_交点转线元 相同）", Category = "测量计算")]
        public static double[,] LL_jd2pqx([ExcelArgument(Name = "jds", Description = "[第一行为:jdx,jdy,起点里程,0,0] 剩余为[jdx,jdy,ls1,ls2,r]")] double[,] jds) => LL.hua_JD2PQX(jds);

        [ExcelFunction(Name = "LL_交点转线元", Description = "交点数据转为线元", Category = "测量计算")]
        public static double[,] LL_交点转线元([ExcelArgument(Name = "jds", Description = "[第一行为:jdx,jdy,起点里程,0,0]\n剩余为[jdx,jdy,ls1,ls2,r]")] double[,] jds)
        {
            var pqx = LL.hua_JD2PQX(jds);
            return pqx;
        }

        [ExcelFunction(
            Name = "LL_k2xy_data",
            Description = "已知里程，计算对应的x y,灵活选择数据",
            Category = "测量计算")]
        public static double[] LL_k2xy_data(
            [ExcelArgument(Name = "k", Description = "桩号")] double k,
            [ExcelArgument(Name = "b", Description = "宽度，左负右正")] double b,
            [ExcelArgument(Name = "z", Description = "右夹角  整数正常输入  \n若90°03分07.8秒 则输入 90.03078")] double z,
            [ExcelArgument(Name = "data", Description = "线元数据 可以选择连续单元格\n每行格式为\n1:起点里程\n2:起点x\n3:起点y\n4:十进制起点方位角123°08′02.3″则输入123.08023\n5:线元长度\n6:起点半径正数,直线为0\n7:终点半径\n8:转向:直线=0,左=-1,右=1")] double[,] data)
        {
            if (data.GetLength(0) > 0)
            {
                return LL.hua_Dantiaoxianludange(data, k, b, z);
            }
            return [0, 0, 0];
        }

        [ExcelFunction(Name = "LL_xy2k_data", Description = "已知x,y计算对应的k b,灵活选择数据", Category = "测量计算")]
        public static double[] LL_xy2k_data(
            [ExcelArgument(Name = "x", Description = "x")] double x,
            [ExcelArgument(Name = "y", Description = "y")] double y,
            [ExcelArgument(Name = "data", Description = "线元数据 可以选择连续单元格\n每行格式为\n1:起点里程\n2:起点x\n3:起点y\n4:十进制起点方位角123°08′02.3″则输入123.08023\n5:线元长度\n6:起点半径正数,直线为0\n7:终点半径\n8:转向:直线=0,左=-1,右=1")] double[,] data)
        {
            if (data.GetLength(0) > 0)
            {
                return LL.hua_Fs(data, x, y);
            }
            return [0, 0];
        }

        [ExcelFunction(Name = "LL_center_h_data", Description = "已知里程，计算对应的h,灵活选择数据", Category = "测量计算")]
        public static double LL_center_h_data(
            [ExcelArgument(Name = "k", Description = "桩号")] double k,
            [ExcelArgument(Name = "data", Description = "变坡点数据 可以选择连续单元格\n第一和最后一行格式为[变坡点里程,高程,半径输入0\n1:剩余为:[变坡点里程,高程,半径(都是正数)]:")] double[,] data)
        {
            if (data.GetLength(0) > 0)
            {
                return LL.hua_H(data, k);
            }
            return 0.0;
        }

        
        // =====================================================================
        // 双轨兼容：无下划线拼音首字母别名（保留全中文提示说明）
        // =====================================================================
        // ... (此处包含 LLTF, LLJGC, LLBWK, LLSX, LLZS, LLFS, LLGC 等完整方法定义)

        
    
        // =====================================================================
        // 新增：公路横断面土方与结构层计算公式（统一支持 项目名 或 项目名-路线名）
        // =====================================================================

        [ExcelFunction(Name = "LL_hdm_earth", Description = "计算公路横断面土方（返回横向4列：中桩高程, 填方面积, 挖方面积, 清表面积）", Category = "公路横断面")]
        public static object LL_hdm_earth(
            [ExcelArgument(Name = "name", Description = "项目名称（默认主线）或 项目名称-路线名")] string name,
            [ExcelArgument(Name = "k", Description = "桩号（如 103200）")] double k)
        {
            try
            {
                var (pd, road) = HdmProjectManager.ResolveProjectAndRoad(name);
                var res = pd.GetCalculatorForRoad(road).Compute(k);
                if (!res.Success || res.Result == null) return $"❌ {res.ErrorMessage}";
                var r = res.Result;
                return new object[] { Math.Round(r.CenterY, 3), Math.Round(r.FillArea, 3), Math.Round(r.CutArea, 3), Math.Round(r.ClearArea, 3) };
            }
            catch (Exception ex) { return $"❌ {ex.Message}"; }
        }

        [ExcelFunction(Name = "LL_fill_area", Description = "计算公路横断面填方面积（㎡，单值返回）", Category = "公路横断面")]
        public static object LL_fill_area([ExcelArgument(Name = "name", Description = "项目名称或 项目名称-路线名称")] string name, [ExcelArgument(Name = "k", Description = "桩号（米）")] double k)
        {
            try { var (pd, road) = HdmProjectManager.ResolveProjectAndRoad(name); var res = pd.GetCalculatorForRoad(road).Compute(k); return (!res.Success || res.Result == null) ? $"❌ {res.ErrorMessage}" : Math.Round(res.Result.FillArea, 3); }
            catch (Exception ex) { return $"❌ {ex.Message}"; }
        }

        [ExcelFunction(Name = "LL_cut_area", Description = "计算公路横断面挖方面积（㎡，单值返回）", Category = "公路横断面")]
        public static object LL_cut_area([ExcelArgument(Name = "name", Description = "项目名称或 项目名称-路线名称")] string name, [ExcelArgument(Name = "k", Description = "桩号（米）")] double k)
        {
            try { var (pd, road) = HdmProjectManager.ResolveProjectAndRoad(name); var res = pd.GetCalculatorForRoad(road).Compute(k); return (!res.Success || res.Result == null) ? $"❌ {res.ErrorMessage}" : Math.Round(res.Result.CutArea, 3); }
            catch (Exception ex) { return $"❌ {ex.Message}"; }
        }

        [ExcelFunction(Name = "LL_clear_area", Description = "计算公路横断面清表面积（㎡，单值返回）", Category = "公路横断面")]
        public static object LL_clear_area([ExcelArgument(Name = "name", Description = "项目名称或 项目名称-路线名称")] string name, [ExcelArgument(Name = "k", Description = "桩号（米）")] double k)
        {
            try { var (pd, road) = HdmProjectManager.ResolveProjectAndRoad(name); var res = pd.GetCalculatorForRoad(road).Compute(k); return (!res.Success || res.Result == null) ? $"❌ {res.ErrorMessage}" : Math.Round(res.Result.ClearArea, 3); }
            catch (Exception ex) { return $"❌ {ex.Message}"; }
        }

        [ExcelFunction(Name = "LLTFM", Description = "【填方面积】计算公路横断面填方面积（㎡）", Category = "公路横断面")]
        public static object LLTFM([ExcelArgument(Name = "项目或路线", Description = "项目名称或 项目名称-路线名称")] string name, [ExcelArgument(Name = "桩号", Description = "计算桩号（米）")] double k) => LL_fill_area(name, k);

        [ExcelFunction(Name = "LLWFM", Description = "【挖方面积】计算公路横断面挖方面积（㎡）", Category = "公路横断面")]
        public static object LLWFM([ExcelArgument(Name = "项目或路线", Description = "项目名称或 项目名称-路线名称")] string name, [ExcelArgument(Name = "桩号", Description = "计算桩号（米）")] double k) => LL_cut_area(name, k);

        [ExcelFunction(Name = "LLQBM", Description = "【清表面积】计算公路横断面清表面积（㎡）", Category = "公路横断面")]
        public static object LLQBM([ExcelArgument(Name = "项目或路线", Description = "项目名称或 项目名称-路线名称")] string name, [ExcelArgument(Name = "桩号", Description = "计算桩号（米）")] double k) => LL_clear_area(name, k);

        [ExcelFunction(Name = "LL_hdm_layers", Description = "计算公路横断面各结构层面积明细", Category = "公路横断面")]
        public static object LL_hdm_layers(
            [ExcelArgument(Name = "name", Description = "项目名称（默认主线）或 项目名称-路线名")] string name,
            [ExcelArgument(Name = "k", Description = "桩号（如 103200）")] double k)
        {
            try
            {
                var (pd, road) = HdmProjectManager.ResolveProjectAndRoad(name);
                var res = pd.GetCalculatorForRoad(road).Compute(k);
                if (!res.Success || res.Result == null) return $"❌ {res.ErrorMessage}";
                return res.Result.LayerAreas.Count > 0 ? string.Join(" | ", res.Result.LayerAreas) : "无结构层";
            }
            catch (Exception ex) { return $"❌ {ex.Message}"; }
        }

        [ExcelFunction(Name = "LL_hdm_bounds", Description = "获取公路横断面完整矩形包围框 [MinX, MinY, MaxX, MaxY]", Category = "公路横断面")]
        public static object LL_hdm_bounds(
            [ExcelArgument(Name = "name", Description = "项目名称（默认主线）或 项目名称-路线名")] string name,
            [ExcelArgument(Name = "k", Description = "桩号（如 103200）")] double k)
        {
            try
            {
                var (pd, road) = HdmProjectManager.ResolveProjectAndRoad(name);
                var res = pd.GetCalculatorForRoad(road).Compute(k);
                if (!res.Success || res.Result == null) return $"❌ {res.ErrorMessage}";
                var b = res.Result.Bounds;
                return new object[] { Math.Round(b[0], 3), Math.Round(b[1], 3), Math.Round(b[2], 3), Math.Round(b[3], 3) };
            }
            catch (Exception ex) { return $"❌ {ex.Message}"; }
        }

        [ExcelFunction(Name = "LL_hdm_reload", Description = "刷新指定项目（或全部）的内存缓存", Category = "公路横断面")]
        public static string LL_hdm_reload(
            [ExcelArgument(Name = "name", Description = "可选：项目名称（留空刷新全部缓存）")] string name = "")
        {
            try
            {
                if (string.IsNullOrWhiteSpace(name))
                {
                    HdmProjectManager.ClearCache();
                    return "✅ 已清空全部项目缓存，下次计算自动重新加载";
                }
                var (pd, _) = HdmProjectManager.ResolveProjectAndRoad(name, forceReload: true);
                return $"✅ 已刷新 [{pd.DisplayName}]，桩号总数: {pd.Stations().Length}";
            }
            catch (Exception ex) { return $"❌ {ex.Message}"; }
        }

        // =====================================================================
        // 双轨兼容：无下划线拼音首字母别名（全中文参数提示）
        // =====================================================================

        [ExcelFunction(Name = "LLTF", Description = "【土方计算】计算公路横断面土方（横向4列：中桩高程, 填方面积, 挖方面积, 清表面积）", Category = "公路横断面")]
        public static object LLTF(
            [ExcelArgument(Name = "项目或路线", Description = "项目名称（默认主线）或 项目名称-路线名称")] string name,
            [ExcelArgument(Name = "桩号", Description = "计算桩号（米，如 103200）")] double k)
            => LL_hdm_earth(name, k);

        [ExcelFunction(Name = "LLJGC", Description = "【结构层面积】计算公路横断面左右幅各结构层面积明细", Category = "公路横断面")]
        public static object LLJGC(
            [ExcelArgument(Name = "项目或路线", Description = "项目名称（默认主线）或 项目名称-路线名称")] string name,
            [ExcelArgument(Name = "桩号", Description = "计算桩号（米，如 103200）")] double k)
            => LL_hdm_layers(name, k);

        [ExcelFunction(Name = "LLBWK", Description = "【绘图包围框】获取公路横断面完整矩形包围框 [最小偏距, 最低高程, 最大偏距, 最高高程]", Category = "公路横断面")]
        public static object LLBWK(
            [ExcelArgument(Name = "项目或路线", Description = "项目名称（默认主线）或 项目名称-路线名称")] string name,
            [ExcelArgument(Name = "桩号", Description = "计算桩号（米，如 103200）")] double k)
            => LL_hdm_bounds(name, k);

        [ExcelFunction(Name = "LLSX", Description = "【刷新缓存】修改项目Excel表格参数后刷新内存缓存", Category = "公路横断面")]
        public static string LLSX(
            [ExcelArgument(Name = "项目名称", Description = "可选：项目名称（留空则清空全部项目缓存）")] string name = "")
            => LL_hdm_reload(name);

        [ExcelFunction(Name = "LLZS", Description = "【坐标正算】已知桩号偏距计算坐标（横向3列：北坐标X, 东坐标Y, 切线方位角弧度）", Category = "测量计算")]
        public static object LLZS(
            [ExcelArgument(Name = "项目或路线", Description = "项目名称（默认主线）或 项目名称-路线名称")] string name,
            [ExcelArgument(Name = "桩号", Description = "计算桩号（米）")] double k,
            [ExcelArgument(Name = "偏距", Description = "横断面偏距（左负右正，中桩填 0）")] double b,
            [ExcelArgument(Name = "夹角", Description = "与切线右夹角（正交横断面填 90）")] double z)
            => LL_k2xy(name, k, b, z);

        [ExcelFunction(Name = "LLFS", Description = "【坐标反算】已知实测坐标反算桩号与偏距（横向2列：对应桩号K, 偏距B）", Category = "测量计算")]
        public static object LLFS(
            [ExcelArgument(Name = "项目或路线", Description = "项目名称（默认主线）或 项目名称-路线名称")] string name,
            [ExcelArgument(Name = "北坐标X", Description = "实测点北方向坐标 X")] double x,
            [ExcelArgument(Name = "东坐标Y", Description = "实测点东方向坐标 Y")] double y)
            => LL_xy2k(name, x, y);

        [ExcelFunction(Name = "LLGC", Description = "【中桩高程】已知桩号计算设计竖曲线中桩高程（米）", Category = "测量计算")]
        public static object LLGC(
            [ExcelArgument(Name = "项目或路线", Description = "项目名称（默认主线）或 项目名称-路线名称")] string name,
            [ExcelArgument(Name = "桩号", Description = "计算桩号（米）")] double k)
            => LL_center_h(name, k);

        [ExcelFunction(Name = "LLMJ", Description = "【多边形面积】根据封闭多边形顶点 X、Y 坐标列计算面积", Category = "测量计算")]
        public static object LLMJ(
            [ExcelArgument(Name = "X坐标列", Description = "多边形顶点北坐标 X 区域")] double[] xCoords,
            [ExcelArgument(Name = "Y坐标列", Description = "多边形顶点东坐标 Y 区域")] double[] yCoords)
            => LL_PolygonArea(xCoords, yCoords);

        [ExcelFunction(Name = "LLSDTF", Description = "【散点土方】基于基准线起终点与实测点集批量计算断面面积与体积", Category = "测量计算")]
        public static object[,] LLSDTF(
            [ExcelArgument(Name = "起点X", Description = "基准点起点 A 的 X 坐标")] double x1,
            [ExcelArgument(Name = "起点Y", Description = "基准点起点 A 的 Y 坐标")] double y1,
            [ExcelArgument(Name = "终点X", Description = "基准点终点 B 的 X 坐标")] double x2,
            [ExcelArgument(Name = "终点Y", Description = "基准点终点 B 的 Y 坐标")] double y2,
            [ExcelArgument(Name = "测量点集", Description = "连续单元格区域，每行为 [X, Y, Z]")] double[,] points,
            [ExcelArgument(Name = "查询桩号列", Description = "待计算的桩号竖向单元格区域")] double[,] queryKeys,
            [ExcelArgument(Name = "容差", Description = "桩号匹配最大容差（如 2.0）")] double tolerance)
            => LL_area(x1, y1, x2, y2, points, queryKeys, tolerance);

        public void AutoOpen()
        {
            xllPath = Path.GetDirectoryName(ExcelDnaUtil.XllPath);
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            IntelliSenseServer.Install();
            LLexcel.JsScriptingEngine.RegisterFunctionJs();
            LLexcel.JsScriptingEngine.StartCadHostPipeServer();
            LLexcel.AcadBridgeClient.RegisterAutoLoadInRegistry();

            var projs = HdmProjectManager.GetAvailableProjectNames();
            if (projs.Count > 0)
                folderTips = "当前可用项目: " + string.Join(" | ", projs);
        }

        public void AutoClose()
        {
            IntelliSenseServer.Uninstall();
        }
    }
}
