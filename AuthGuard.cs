using System;
using System.Drawing;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Forms;
using ExcelDna.Integration;

namespace LLexcel;

public static class AuthGuard
{
    private const string Passcode = "2017";
    private static bool? _unlocked;

    private static string FlagFile =>
        Path.Combine(Path.GetDirectoryName(ExcelDnaUtil.XllPath) ?? AppDomain.CurrentDomain.BaseDirectory, ".ll_auth");

    private static string ExpectedToken()
    {
        byte[] hash = SHA256.HashData(Encoding.UTF8.GetBytes($"LL_{Environment.MachineName}_{Passcode}"));
        return Convert.ToHexString(hash);
    }

    public static bool IsUnlocked
    {
        get
        {
            if (_unlocked == true) return true;
            try
            {
                if (File.Exists(FlagFile) && File.ReadAllText(FlagFile).Trim() == ExpectedToken())
                {
                    _unlocked = true;
                    return true;
                }
            }
            catch { }
            return false;
        }
    }

    public static bool EnsureUnlocked()
    {
        if (IsUnlocked) return true;
        using var dlg = new Form
        {
            Text = "LL-excel 授权解锁",
            Width = 330, Height = 180,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            StartPosition = FormStartPosition.CenterScreen,
            MaximizeBox = false, MinimizeBox = false, TopMost = true,
            Font = new Font("Microsoft YaHei UI", 9.5f)
        };
        var lbl = new Label { Text = "请输入使用口令：", Left = 16, Top = 14, Width = 290 };
        var tb = new TextBox { Left = 16, Top = 40, Width = 280, PasswordChar = '*' };
        var chk = new CheckBox { Text = "记住本机授权（下次打开免输）", Left = 16, Top = 72, Width = 280, Checked = true };
        var btn = new Button { Text = "确认解锁", Left = 206, Top = 104, Width = 90, Height = 28, DialogResult = DialogResult.OK };
        dlg.AcceptButton = btn;
        dlg.Controls.AddRange(new Control[] { lbl, tb, chk, btn });

        if (dlg.ShowDialog() == DialogResult.OK && tb.Text.Trim() == Passcode)
        {
            _unlocked = true;
            if (chk.Checked)
            {
                try { File.WriteAllText(FlagFile, ExpectedToken()); } catch { }
            }
            return true;
        }
        if (dlg.DialogResult == DialogResult.OK)
            MessageBox.Show("口令错误，无法使用该功能！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        return false;
    }

    public static void ClearRememberedAuth()
    {
        _unlocked = false;
        try { if (File.Exists(FlagFile)) File.Delete(FlagFile); } catch { }
        ExcelToast.Show("🔒 已解除本机口令记住，下次使用需重新验证！");
    }
}
