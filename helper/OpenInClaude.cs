// Handler for poa-talk://chat/<uuid> links (Windows).
// Minimizes the Chrome window showing the "Opening Claude" bounce tab, then opens
// the chat in the Claude desktop app. The bounce page closes its own tab once hidden.
// Build: csc /target:winexe /win32icon:PlanOfAttack_v2.ico /out:OpenInClaude.exe OpenInClaude.cs
using System;
using System.Diagnostics;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

[assembly: AssemblyTitle("Claude (Plan of Attack)")]
[assembly: AssemblyProduct("Claude (Plan of Attack)")]
[assembly: AssemblyDescription("Opens a Claude chat in the desktop app and minimizes the Chrome window that launched it")]
[assembly: AssemblyVersion("1.0.0.0")]

static class OpenInClaude
{
    delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int cmd);
    [DllImport("user32.dll")] static extern bool AllowSetForegroundWindow(int pid);

    [STAThread]
    static int Main(string[] args)
    {
        if (args.Length < 1) return 1;
        Match m = Regex.Match(args[0].Trim(),
            @"^poa-talk://chat/([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})/?$");
        if (!m.Success) return 2;

        EnumWindows(delegate (IntPtr h, IntPtr l)
        {
            if (!IsWindowVisible(h)) return true;
            StringBuilder cls = new StringBuilder(64); GetClassName(h, cls, 64);
            if (cls.ToString() != "Chrome_WidgetWin_1") return true;
            StringBuilder title = new StringBuilder(256); GetWindowText(h, title, 256);
            if (title.ToString().StartsWith("Opening Claude")) ShowWindow(h, 6); // SW_MINIMIZE
            return true;
        }, IntPtr.Zero);

        AllowSetForegroundWindow(-1); // ASFW_ANY: let the Claude app take the foreground
        ProcessStartInfo psi = new ProcessStartInfo("claude://claude.ai/chat/" + m.Groups[1].Value);
        psi.UseShellExecute = true;
        Process.Start(psi);
        return 0;
    }
}
