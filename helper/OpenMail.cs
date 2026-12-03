// Handler for tne-mail: links (Windows), used by mail.html on billy613.github.io/open-claude,
// and for Apple-style message://%3C{Message-ID}%3E links clicked in Outlook on Windows.
// tne-mail:{Outlook EntryID hex}?m={URL-encoded Internet Message-ID without < >}
// Minimizes the Chrome window showing the "Opening email" bounce tab, then opens the
// item in classic Outlook. If the EntryID no longer resolves (the email was filed after
// the link was made), it finds the item by its Message-ID across the mailbox instead.
// Build: csc /target:winexe /r:Microsoft.CSharp.dll /r:System.Core.dll /out:OpenMail.exe OpenMail.cs
using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

[assembly: AssemblyTitle("TNE Mail link")]
[assembly: AssemblyProduct("TNE Mail link")]
[assembly: AssemblyDescription("Opens an email or draft from a TNE summary email in classic Outlook")]
[assembly: AssemblyVersion("1.0.0.0")]

static class OpenMail
{
    delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int cmd);
    [DllImport("user32.dll")] static extern bool AllowSetForegroundWindow(int pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int MessageBoxW(IntPtr h, string text, string caption, uint type);

    const string PR_INTERNET_MESSAGE_ID = "http://schemas.microsoft.com/mapi/proptag/0x1035001F";

    [STAThread]
    static int Main(string[] args)
    {
        if (args.Length < 1) return 1;
        // Apple-style message://%3C{Message-ID}%3E links (the same link opens Mail on the iPhone).
        Match ml = Regex.Match(args[0].Trim(), @"^message:(?://)?(.{3,400})$", RegexOptions.IgnoreCase);
        if (ml.Success)
        {
            string id = Uri.UnescapeDataString(ml.Groups[1].Value).Trim().TrimEnd('/').Trim('<', '>');
            if (!Regex.IsMatch(id, @"^[A-Za-z0-9.!#$%&*+/=?^_`{|}~@-]{3,300}$")) return 2;
            return Open(null, id);
        }
        Match m = Regex.Match(args[0].Trim(),
            @"^tne-mail:(?://)?([0-9A-Fa-f]{40,400})?/?(?:\?m=([^&\s]{1,400}))?$");
        if (!m.Success || m.Groups[1].Value.Length % 2 != 0) return 2;
        string entryId = m.Groups[1].Success ? m.Groups[1].Value.ToUpperInvariant() : null;
        string msgId = null;
        if (m.Groups[2].Success)
        {
            string raw = Uri.UnescapeDataString(m.Groups[2].Value);
            // Message-ID charset only: no quotes, spaces or angle brackets (it goes into a filter).
            if (Regex.IsMatch(raw, @"^[A-Za-z0-9.!#$%&*+/=?^_`{|}~@-]{3,300}$")) msgId = raw;
        }
        if (entryId == null && msgId == null) return 2;
        return Open(entryId, msgId);
    }

    static int Open(string entryId, string msgId)
    {
        // Hide the bounce tab's window first, so the page sees it is hidden and closes itself.
        EnumWindows(delegate (IntPtr h, IntPtr l)
        {
            if (!IsWindowVisible(h)) return true;
            StringBuilder cls = new StringBuilder(64); GetClassName(h, cls, 64);
            if (cls.ToString() != "Chrome_WidgetWin_1") return true;
            StringBuilder title = new StringBuilder(256); GetWindowText(h, title, 256);
            if (title.ToString().StartsWith("Opening email")) ShowWindow(h, 6); // SW_MINIMIZE
            return true;
        }, IntPtr.Zero);

        AllowSetForegroundWindow(-1);
        dynamic app;
        try { app = Marshal.GetActiveObject("Outlook.Application"); }
        catch { app = Activator.CreateInstance(Type.GetTypeFromProgID("Outlook.Application")); }
        dynamic ns = app.GetNamespace("MAPI");

        dynamic item = null;
        if (entryId != null) { try { item = ns.GetItemFromID(entryId); } catch { item = null; } }
        if (item == null && msgId != null)
        {
            string filter = "@SQL=\"" + PR_INTERNET_MESSAGE_ID + "\" = '<" + msgId + ">'";
            try { item = Find(ns.DefaultStore.GetRootFolder(), filter, 0); } catch { item = null; }
        }
        if (item == null)
        {
            // Say so instead of doing nothing (Billy, 3-Dec-2026: "nothing happens" on a draft already sent).
            MessageBoxW(IntPtr.Zero,
                "That email or draft isn't in Outlook any more. It may have been sent, deleted or filed.",
                "TNE Mail link", 0x40 /* MB_ICONINFORMATION */ | 0x40000 /* MB_TOPMOST */);
            return 3;
        }

        item.Display();
        try { item.GetInspector.Activate(); } catch { }
        return 0;
    }

    // Depth-first search of mail folders for the first item matching the filter.
    static dynamic Find(dynamic folder, string filter, int depth)
    {
        if (depth > 8) return null;
        try
        {
            if ((int)folder.DefaultItemType == 0) // olMailItem
            {
                dynamic hit = folder.Items.Restrict(filter);
                if (hit.Count > 0) return hit.Item(1);
            }
        }
        catch { }
        dynamic subs = folder.Folders;
        int n = subs.Count;
        for (int i = 1; i <= n; i++)
        {
            dynamic found = Find(subs.Item(i), filter, depth + 1);
            if (found != null) return found;
        }
        return null;
    }
}
