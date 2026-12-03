using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;

namespace LLexcel
{
    public static class ExcelToast
    {
        // 导入 Win32 API 用于精准获取 Excel 窗口的几何尺寸
        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }

        public static void Show(string message)
        {
            // 必须通过 QueueAsMacro 调度回 Excel 主线程以安全获取窗口句柄
            ExcelAsyncUtil.QueueAsMacro(delegate
            {
                try
                {
                    IntPtr excelHwnd = ExcelDnaUtil.WindowHandle;
                    int excelX = 0, excelY = 0, excelWidth = Screen.PrimaryScreen.Bounds.Width, excelHeight = Screen.PrimaryScreen.Bounds.Height;

                    // 获取 Excel 的精准屏幕坐标与大小
                    if (excelHwnd != IntPtr.Zero && GetWindowRect(excelHwnd, out RECT rect))
                    {
                        excelX = rect.Left;
                        excelY = rect.Top;
                        excelWidth = rect.Right - rect.Left;
                        excelHeight = rect.Bottom - rect.Top;
                    }

                    // 创建并弹出 Toast
                    ToastForm toast = new ToastForm(message, excelX, excelY, excelWidth, excelHeight);
                    toast.Show();
                }
                catch
                {
                    // 容错降级：万一获取句柄失败，确保不影响主进程
                }
            });
        }
    }

    internal class ToastForm : Form
    {
        private System.Windows.Forms.Timer _timer;
        private double _fadeOutSpeed = 0.05; // 渐隐动画速度

        public ToastForm(string message, int pX, int pY, int pWidth, int pHeight)
        {
            // 1. 扁平化无边框基础样式
            this.FormBorderStyle = FormBorderStyle.None;
            this.StartPosition = FormStartPosition.Manual;
            this.ShowInTaskbar = false;
            this.TopMost = true;
            this.BackColor = Color.FromArgb(40, 40, 40); // 深灰色偏黑背景
            this.Opacity = 0.95; // 初始不透明度

            // 2. 文本标签渲染
            Label label = new Label
            {
                Text = message,
                ForeColor = Color.White,
                Font = new Font("Microsoft YaHei", 10.5F, FontStyle.Regular),
                AutoSize = true,
                TextAlign = ContentAlignment.MiddleCenter,
                Padding = new Padding(20, 12, 20, 12) // 四周内边距留白
            };
            this.Controls.Add(label);

            // 3. 自动计算窗体宽高以完美契合文本
            this.Width = label.PreferredWidth;
            this.Height = label.PreferredHeight;
            label.Dock = DockStyle.Fill;

            // 4. 精准计算居中位置（居于传入的 Excel 窗口几何中心）
            int x = pX + (pWidth - this.Width) / 2;
            int y = pY + (pHeight - this.Height) / 2;
            this.Location = new Point(x, y);

            // 5. 淡出与销毁定时器
            _timer = new System.Windows.Forms.Timer { Interval = 30 }; // ~30 FPS
            _timer.Tick += (s, e) =>
            {
                if (this.Opacity > 0)
                {
                    this.Opacity -= _fadeOutSpeed;
                }
                else
                {
                    _timer.Stop();
                    this.Close();
                }
            };

            // 保持显示 1.8 秒后，触发淡出动画
            var delayTimer = new System.Windows.Forms.Timer { Interval = 1800 };
            delayTimer.Tick += (s, e) =>
            {
                delayTimer.Stop();
                _timer.Start();
            };
            delayTimer.Start();
        }

        // 💡 核心黑魔法：重写窗体创建参数，注入无激活样式，使其绝不抢占输入光标
        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x08000000; // WS_EX_NOACTIVATE 属性
                return cp;
            }
        }
    }
}
