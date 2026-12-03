using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using ExcelDna.Integration;

namespace autocadexcel
{
    public static class myutiles
    {
        [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
        private static extern int CLSIDFromProgID(string lpszProgID, out Guid pclsid);

        [DllImport("oleaut32.dll")]
        private static extern int GetActiveObject(ref Guid rclsid, IntPtr pvReserved, [MarshalAs(UnmanagedType.IUnknown)] out object ppunk);

        public static dynamic GetObject(string progId)
        {
            // 1. 获取 CLSID，如果失败（比如 ProgID 写错了）直接返回 null
            int hr = CLSIDFromProgID(progId, out Guid clsid);
            if (hr != 0) return null;

            // 2. 获取正在运行的实例，如果没打开或没找到，同样直接返回 null
            hr = GetActiveObject(ref clsid, IntPtr.Zero, out object runningObject);
            if (hr != 0) return null;

            return (dynamic)runningObject;
        }


        public static double[,]? GetExcelValues()
        {
            // 1. 获取鼠标当前选区
            object selection = XlCall.Excel(XlCall.xlfSelection);

            // 防呆：如果没有选择有效的单元格区域
            if (selection == null || !(selection is ExcelReference range))
            {
                XlCall.Excel(XlCall.xlcAlert, "操作中止：请先用鼠标在 Excel 中选择数据区域！");
                return null;
            }

            // 2. 获取区域内的数据
            object rawData = XlCall.Excel(XlCall.xlCoerce, range);
            if (rawData == null) return null;
            object[,] allData;
            if (rawData is not object[,] matrix)
            {
                allData = new object[1, 1] { { rawData } };
            }
            else
            {
                allData = matrix;
            }

            int rows = allData.GetLength(0);
            int cols = allData.GetLength(1);

            // 3. 分配 double 二维数组
            double[,] doubleData = new double[rows, cols];

            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    // 检查是否为 double 类型
                    if (allData[r, c] is double d)
                    {
                        doubleData[r, c] = d;
                    }
                    else
                    {
                        // 如果是字符串或其他非数字类型，弹窗报错
                        XlCall.Excel(XlCall.xlcAlert, $"数据转换失败！\n位置: 第 {r + 1} 行，第 {c + 1} 列\n错误内容: \"{allData[r, c]}\"\n该单元格不是标准的数字。");

                        // 整个方法直接返回空
                        return null;
                    }
                }
            }

            return doubleData;
        }

        public static object[,]? GetExcelObjects()
        {
            // 1. 获取鼠标当前选区
            object selection = XlCall.Excel(XlCall.xlfSelection);

            if (selection == null || !(selection is ExcelReference range))
            {
                XlCall.Excel(XlCall.xlcAlert, "操作中止：请先用鼠标在 Excel 中选择数据区域！");
                return null;
            }

            // 2. 将选区强制转换并 coercion 出来
            object rawData = XlCall.Excel(XlCall.xlCoerce, range);
            if (rawData == null) return null;

            // 统一转换为 object[,] 二维矩阵（单单元格兼容处理）
            object[,] allData = rawData is object[,] matrix ? matrix : new object[1, 1] { { rawData } };

            int rows = allData.GetLength(0);
            int cols = allData.GetLength(1);

            // 3. 遍历检查数据有效性
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    var value = allData[r, c];

                    // 防呆：如果是空单元格或 Excel 自身的报错单元格（如 #VALUE!），进行拦截提示
                    if (value == null || value is ExcelEmpty || value is ExcelError)
                    {
                        XlCall.Excel(XlCall.xlcAlert, $"操作中止！\n位置: 第 {r + 1} 行，第 {c + 1} 列\n错误内容: 单元格不能为空或包含错误公式。");
                        return null;
                    }
                }
            }

            return allData;
        }




    }

}