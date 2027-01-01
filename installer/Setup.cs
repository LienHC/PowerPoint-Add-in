// PowerPoint 增益集安裝程式：單一執行檔，增益集內嵌在裡面，不需要系統管理員權限
// 用法：直接執行；或 /install、/uninstall（不顯示視窗，成功時結束代碼為 0）
using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("PowerPoint 增益集安裝程式")]
[assembly: AssemblyProduct("PowerPoint-Add-in")]
[assembly: AssemblyVersion("1.3.1.0")]
[assembly: AssemblyFileVersion("1.3.1.0")]

static class Setup
{
    const string Title = "PowerPoint 增益集";
    const string FileName = "PowerPoint-Add-in.ppam";
    const string KeyPath = @"Software\Microsoft\Office\16.0\PowerPoint\AddIns\PowerPoint-Add-in";

    static string TargetPath
    {
        get
        {
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                                @"Microsoft\AddIns", FileName);
        }
    }

    [STAThread]
    static int Main(string[] args)
    {
        string mode = args.Length > 0 ? args[0].ToLowerInvariant() : "";
        if (mode == "/install" || mode == "/uninstall")
        {
            if (PowerPointRunning()) return 2;
            try { if (mode == "/install") Install(); else Uninstall(); return 0; }
            catch (Exception) { return 1; }
        }

        Application.EnableVisualStyles();
        bool remove = false;
        if (File.Exists(TargetPath))
        {
            DialogResult r = MessageBox.Show(
                "這台電腦已經安裝過了。\n\n按「是」：更新或重新安裝\n按「否」：移除增益集\n按「取消」：離開",
                Title, MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (r == DialogResult.Cancel) return 0;
            remove = (r == DialogResult.No);
        }

        while (PowerPointRunning())
        {
            if (MessageBox.Show("PowerPoint 正在執行，請先存檔並關閉，再按「重試」。", Title,
                    MessageBoxButtons.RetryCancel, MessageBoxIcon.Warning) == DialogResult.Cancel) return 2;
        }

        try
        {
            if (remove)
            {
                Uninstall();
                MessageBox.Show("已移除。", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                Install();
                MessageBox.Show("安裝完成。\n\n之後開啟任何簡報，都能在「常用」分頁最右邊找到「Report Tools」。",
                    Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            return 0;
        }
        catch (Exception ex)
        {
            MessageBox.Show("沒有完成：\n" + ex.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }
    }

    static bool PowerPointRunning()
    {
        // 只看目前登入的工作階段，別人登入的 PowerPoint 不影響
        int session = Process.GetCurrentProcess().SessionId;
        foreach (Process p in Process.GetProcessesByName("POWERPNT"))
            if (p.SessionId == session) return true;
        return false;
    }

    static void Install()
    {
        Directory.CreateDirectory(Path.GetDirectoryName(TargetPath));
        using (Stream src = Assembly.GetExecutingAssembly().GetManifestResourceStream(FileName))
        using (FileStream dst = File.Create(TargetPath))
            src.CopyTo(dst);

        // AutoLoad = -1：每次開 PowerPoint 都自動載入，不必開啟特定簡報
        using (RegistryKey key = Registry.CurrentUser.CreateSubKey(KeyPath))
        {
            key.SetValue("Path", TargetPath, RegistryValueKind.String);
            key.SetValue("AutoLoad", -1, RegistryValueKind.DWord);
        }
    }

    static void Uninstall()
    {
        Registry.CurrentUser.DeleteSubKeyTree(KeyPath, false);
        if (File.Exists(TargetPath)) File.Delete(TargetPath);
    }
}
