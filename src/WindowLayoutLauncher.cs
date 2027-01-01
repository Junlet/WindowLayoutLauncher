using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using WA = System.Windows.Automation;
using System.Runtime.InteropServices.ComTypes;

namespace WindowLayoutLauncher
{
    static class Program
    {
        public const string Version = "3.2.0";
        public const string AppName = "窗口管理器";
        public const string RepoUrl = "https://github.com/zwmopen/WindowLayoutLauncher";
        public const string VersionCheckUrl = "https://raw.githubusercontent.com/zwmopen/WindowLayoutLauncher/main/version.json";
        public static readonly int ShowMainWindowMessage = Native.RegisterWindowMessage("WindowLayoutLauncher.ShowMainWindow.v3");
        private static Mutex appMutex;

        private static void WriteCliLog(string logDir, string line)
        {
            try
            {
                Directory.CreateDirectory(logDir);
                File.AppendAllText(Path.Combine(logDir, "cli.log"),
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + line + Environment.NewLine, Encoding.UTF8);
            }
            catch
            {
            }
        }

        /// <summary>命令行里用 * 表示“任意进程”，用 - 表示“留空”。</summary>
        private static string CliExclusionValue(string value)
        {
            var text = (value ?? "").Trim();
            if (text == "*" || text == "-") return "";
            return text;
        }




        [STAThread]
        static void Main(string[] args)
        {
            // 注意：STAThread 必须标在 Main 上。此前被误标到 WriteCliLog，整个进程跑在 MTA，
            // CLI 恢复布局时 Shell.Application 的 COM 枚举（GetExplorerWindows）拿不到窗口，
            // 含资源管理器文件夹的布局用 --restore 恢复必超时；GUI 侧的剪贴板/拖放/文件对话框也依赖 STA。
            try
            {
                TrySetDpiAwareness();
                TaskbarIntegration.Initialize();
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);

                if (args.Length == 0)
                {
                    bool createdNew;
                    appMutex = new Mutex(true, "Local\\WindowLayoutLauncher.v3", out createdNew);
                    if (!createdNew)
                    {
                        ActivateExistingInstance();
                        return;
                    }
                }

                var manager = new LayoutManager(AppDomain.CurrentDomain.BaseDirectory);
                var logDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "logs");
                if (args.Length >= 1 && string.Equals(args[0], "--probe", StringComparison.OrdinalIgnoreCase))
                {
                    Directory.CreateDirectory(logDir);
                    var probeFile = Path.Combine(logDir, "browser_probe_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".json");
                    File.WriteAllText(probeFile, BrowserProbe.BuildReport(), Encoding.UTF8);
                    return;
                }
                if (args.Length >= 2 && string.Equals(args[0], "--save", StringComparison.OrdinalIgnoreCase))
                {
                    var quick = args.Any(a => string.Equals(a, "--quick", StringComparison.OrdinalIgnoreCase));
                    var saved = manager.SaveCurrent(args[1], null, null, quick);
                    var browsers = 0;
                    if (saved != null)
                    {
                        foreach (var item in saved.Items)
                        {
                            if (item.Kind == "browser" || item.Kind == "web") browsers++;
                        }
                    }
                    WriteCliLog(logDir, "save \"" + args[1] + "\" quick=" + (quick ? 1 : 0) + " items=" + (saved != null ? saved.Items.Count : 0) + " browsers=" + browsers + " excluded=" + manager.LastExcludedCount + "  " + BrowserProbe.LastTiming);
                    return;
                }
                if (args.Length >= 1 && string.Equals(args[0], "--exclude-list", StringComparison.OrdinalIgnoreCase))
                {
                    var rules = manager.GetExcludedWindows();
                    var lines = new List<string>();
                    for (int i = 0; i < rules.Count; i++)
                    {
                        lines.Add((i + 1) + "." + WindowExclusions.Describe(rules[i]));
                    }
                    WriteCliLog(logDir, "exclude-list count=" + rules.Count + (lines.Count > 0 ? " | " + string.Join(" ; ", lines.ToArray()) : ""));
                    return;
                }
                if (args.Length >= 2 && string.Equals(args[0], "--exclude-add", StringComparison.OrdinalIgnoreCase))
                {
                    var process = CliExclusionValue(args[1]);
                    var keyword = args.Length >= 3 ? CliExclusionValue(args[2]) : "";
                    var exePath = args.Length >= 4 ? CliExclusionValue(args[3]) : "";
                    var rule = WindowExclusions.Create(process, keyword, exePath);
                    if (!WindowExclusions.HasCriteria(rule))
                    {
                        WriteCliLog(logDir, "exclude-add failed: 需要至少一个条件（进程名、标题关键词或程序路径）");
                        return;
                    }
                    var rules = manager.GetExcludedWindows();
                    if (rules.Any(r => WindowExclusions.SameRule(r, rule)))
                    {
                        WriteCliLog(logDir, "exclude-add skipped(duplicate) " + WindowExclusions.Describe(rule));
                        return;
                    }
                    rules.Add(rule);
                    manager.SaveExcludedWindows(rules);
                    WriteCliLog(logDir, "exclude-add " + WindowExclusions.Describe(rule) + " total=" + rules.Count);
                    return;
                }
                if (args.Length >= 2 && string.Equals(args[0], "--exclude-remove", StringComparison.OrdinalIgnoreCase))
                {
                    var processArg = (args[1] ?? "").Trim();
                    var removeAnyProcess = processArg == "*";
                    var process = removeAnyProcess ? "" : CliExclusionValue(processArg);
                    var filterByKeyword = args.Length >= 3 && (args[2] ?? "").Trim() != "-";
                    var keyword = filterByKeyword ? (args[2] ?? "").Trim() : "";
                    var rules = manager.GetExcludedWindows();
                    var removed = rules.RemoveAll(r =>
                        (removeAnyProcess || string.Equals(WindowExclusions.NormalizeProcess(r.ProcessName), WindowExclusions.NormalizeProcess(process), StringComparison.OrdinalIgnoreCase)) &&
                        (!filterByKeyword || string.Equals((r.TitleKeyword ?? "").Trim(), keyword, StringComparison.OrdinalIgnoreCase)));
                    if (removed > 0)
                    {
                        manager.SaveExcludedWindows(rules);
                    }
                    WriteCliLog(logDir, "exclude-remove process=" + (removeAnyProcess ? "*" : process) + " keyword=" + (filterByKeyword ? keyword : "*") + " removed=" + removed + " total=" + rules.Count);
                    return;
                }
                if (args.Length >= 1 && string.Equals(args[0], "--exclude-clear", StringComparison.OrdinalIgnoreCase))
                {
                    var rules = manager.GetExcludedWindows();
                    manager.SaveExcludedWindows(new List<WindowExclusionRule>());
                    WriteCliLog(logDir, "exclude-clear removed=" + rules.Count);
                    return;
                }
                if (args.Length >= 3 && string.Equals(args[0], "--set-hotkey", StringComparison.OrdinalIgnoreCase))
                {
                    var layoutName = args[1];
                    var value = (args[2] ?? "").Trim();
                    if (value == "-" || value.Length == 0) value = null;
                    var summary = manager.GetLayouts().FirstOrDefault(x => string.Equals(x.Name, layoutName, StringComparison.OrdinalIgnoreCase));
                    if (summary == null)
                    {
                        WriteCliLog(logDir, "set-hotkey failed: layout not found \"" + layoutName + "\"");
                        return;
                    }
                    if (value != null)
                    {
                        uint modifiers, vk;
                        if (!HotkeyUtil.TryParse(value, out modifiers, out vk))
                        {
                            WriteCliLog(logDir, "set-hotkey failed: invalid hotkey \"" + value + "\"");
                            return;
                        }
                        value = HotkeyUtil.Normalize(value);
                    }
                    var layout = manager.GetLayout(summary);
                    if (layout == null)
                    {
                        WriteCliLog(logDir, "set-hotkey failed: cannot read layout \"" + layoutName + "\"");
                        return;
                    }
                    layout.Hotkey = value;
                    manager.SaveLayout(summary.Name, layout);
                    WriteCliLog(logDir, "set-hotkey \"" + summary.Name + "\" hotkey=" + (value ?? "(none)"));
                    return;
                }
                if (args.Length >= 2 && string.Equals(args[0], "--restore", StringComparison.OrdinalIgnoreCase))
                {
                    var restoreResult = manager.Restore(args[1]);
                    var details = restoreResult.FailDetails == null ? "" : (" | " + string.Join(" ; ", restoreResult.FailDetails.ToArray()));
                    WriteCliLog(logDir, "restore \"" + args[1] + "\" ok=" + restoreResult.Ok + " failed=" + restoreResult.Failed + details);
                    var quiet = args.Length >= 3 && string.Equals(args[2], "--quiet", StringComparison.OrdinalIgnoreCase);
                    if (restoreResult.Failed > 0 && !quiet)
                    {
                        Application.Run(NotificationToastForm.ForRestoreResult(restoreResult));
                    }
                    return;
                }

                Application.Run(new MainForm(manager));
            }
            catch (Exception ex)
            {
                WriteCrashLog(ex);
                if (args.Length == 0)
                {
                    MessageBox.Show(AppName + "遇到错误，已写入 crash.log。", AppName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private static void ActivateExistingInstance()
        {
            for (int attempt = 0; attempt < 20; attempt++)
            {
                IntPtr found = IntPtr.Zero;
                Native.EnumWindows((hWnd, lParam) =>
                {
                    int length = Native.GetWindowTextLength(hWnd);
                    if (length <= 0) return true;
                    var title = new StringBuilder(length + 1);
                    Native.GetWindowText(hWnd, title, title.Capacity);
                    if (!string.Equals(title.ToString(), AppName, StringComparison.Ordinal)) return true;
                    found = hWnd;
                    return false;
                }, IntPtr.Zero);
                if (found != IntPtr.Zero)
                {
                    Native.PostMessage(found, ShowMainWindowMessage, IntPtr.Zero, IntPtr.Zero);
                    return;
                }
                Thread.Sleep(100);
            }
        }

        private static void WriteCrashLog(Exception ex)
        {
            try
            {
                var path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "crash.log");
                var lines = new List<string>();
                lines.Add(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                lines.Add(ex == null ? "null exception" : ex.GetType().FullName);
                lines.Add(ex == null ? "" : ex.Message);
                lines.Add(ex == null ? "" : ex.StackTrace);
                if (ex != null && ex.InnerException != null)
                {
                    lines.Add("Inner:");
                    lines.Add(ex.InnerException.GetType().FullName);
                    lines.Add(ex.InnerException.Message);
                    lines.Add(ex.InnerException.StackTrace);
                }
                File.WriteAllLines(path, lines.ToArray(), Encoding.UTF8);
            }
            catch
            {
            }
        }

        private static void TrySetDpiAwareness()
        {
            try
            {
                Native.SetProcessDpiAwareness(1);
                return;
            }
            catch
            {
            }

            try
            {
                Native.SetProcessDPIAware();
            }
            catch
            {
            }
        }
    }

    [DataContract]
    public class LayoutConfig
    {
        [DataMember(Name = "format_version", EmitDefaultValue = false)]
        public int FormatVersion { get; set; }

        [DataMember(Name = "name")]
        public string Name { get; set; }

        [DataMember(Name = "task_mode", EmitDefaultValue = false)]
        public string TaskMode { get; set; }

        [DataMember(Name = "saved_at")]
        public string SavedAt { get; set; }

        /// <summary>该布局的全局快捷键（如 Ctrl+Alt+1）；为空表示未设置。</summary>
        [DataMember(Name = "hotkey", EmitDefaultValue = false)]
        public string Hotkey { get; set; }

        /// <summary>快速模式保存的布局：只记录窗口位置和大小，不记录网页；恢复时也不会打开或跳转网页。</summary>
        [DataMember(Name = "quick", EmitDefaultValue = false)]
        public bool Quick { get; set; }

        [DataMember(Name = "items")]
        public List<LayoutItem> Items { get; set; }

        [DataMember(Name = "screens", EmitDefaultValue = false)]
        public List<SavedScreen> Screens { get; set; }
    }

    [DataContract]
    public class SavedScreen
    {
        [DataMember(Name = "device")]
        public string Device { get; set; }

        [DataMember(Name = "index")]
        public int Index { get; set; }

        [DataMember(Name = "x")]
        public int X { get; set; }

        [DataMember(Name = "y")]
        public int Y { get; set; }

        [DataMember(Name = "w")]
        public int W { get; set; }

        [DataMember(Name = "h")]
        public int H { get; set; }

        [DataMember(Name = "primary")]
        public bool Primary { get; set; }
    }

    [DataContract]
    public class LayoutItem
    {
        [DataMember(Name = "kind")]
        public string Kind { get; set; }

        [DataMember(Name = "path", EmitDefaultValue = false)]
        public string Path { get; set; }

        [DataMember(Name = "browser", EmitDefaultValue = false)]
        public string Browser { get; set; }

        [DataMember(Name = "exe_path", EmitDefaultValue = false)]
        public string ExePath { get; set; }

        [DataMember(Name = "process_name", EmitDefaultValue = false)]
        public string ProcessName { get; set; }

        [DataMember(Name = "title", EmitDefaultValue = false)]
        public string Title { get; set; }

        [DataMember(Name = "url", EmitDefaultValue = false)]
        public string Url { get; set; }

        [DataMember(Name = "urls", EmitDefaultValue = false)]
        public List<string> Urls { get; set; }

        [DataMember(Name = "profile", EmitDefaultValue = false)]
        public string Profile { get; set; }

        [DataMember(Name = "profile_name", EmitDefaultValue = false)]
        public string ProfileName { get; set; }

        [DataMember(Name = "user_data_dir", EmitDefaultValue = false)]
        public string UserDataDir { get; set; }

        [DataMember(Name = "launch_args", EmitDefaultValue = false)]
        public string LaunchArgs { get; set; }

        /// <summary>Microsoft Store / UWP 应用的应用标识（AUMID，形如 包族名!AppId），用于可靠启动。</summary>
        [DataMember(Name = "aumid", EmitDefaultValue = false)]
        public string Aumid { get; set; }

        /// <summary>启动链接（例如 Obsidian 的 obsidian://open?vault=...），按仓库直链启动。</summary>
        [DataMember(Name = "launch_uri", EmitDefaultValue = false)]
        public string LaunchUri { get; set; }

        [DataMember(Name = "title_keyword", EmitDefaultValue = false)]
        public string TitleKeyword { get; set; }

        /// <summary>该窗口保存的全部网页，兼容只有 url 字段的旧布局。</summary>
        public List<string> UrlList
        {
            get
            {
                var list = new List<string>();
                if (Urls != null)
                {
                    foreach (var u in Urls)
                    {
                        if (!string.IsNullOrWhiteSpace(u) && !list.Contains(u)) list.Add(u.Trim());
                    }
                }
                if (list.Count == 0 && !string.IsNullOrWhiteSpace(Url)) list.Add(Url.Trim());
                return list;
            }
        }

        [DataMember(Name = "x")]
        public int X { get; set; }

        [DataMember(Name = "y")]
        public int Y { get; set; }

        [DataMember(Name = "w")]
        public int W { get; set; }

        [DataMember(Name = "h")]
        public int H { get; set; }

        [DataMember(Name = "screen_device", EmitDefaultValue = false)]
        public string ScreenDevice { get; set; }

        [DataMember(Name = "screen_index", EmitDefaultValue = false)]
        public int ScreenIndex { get; set; }

        [DataMember(Name = "relative_x", EmitDefaultValue = false)]
        public double RelativeX { get; set; }

        [DataMember(Name = "relative_y", EmitDefaultValue = false)]
        public double RelativeY { get; set; }

        [DataMember(Name = "relative_w", EmitDefaultValue = false)]
        public double RelativeW { get; set; }

        [DataMember(Name = "relative_h", EmitDefaultValue = false)]
        public double RelativeH { get; set; }
    }

    public class LayoutSummary
    {
        public string Name { get; set; }
        public string Path { get; set; }
        public string SavedAt { get; set; }
        public int Count { get; set; }
        public string TaskMode { get; set; }
        public string Hotkey { get; set; }
        public bool Quick { get; set; }
        public List<LayoutItem> Items { get; set; }
        public List<SavedScreen> Screens { get; set; }
        public string Display
        {
            get { return Name + "    " + Count + " 个窗口"; }
        }
    }

    public class HealthIssue
    {
        public string Level { get; set; }
        public string Message { get; set; }
    }

    public class HealthReport
    {
        public List<HealthIssue> Issues { get; set; }
        public bool HasBlockingIssues
        {
            get { return Issues != null && Issues.Any(x => string.Equals(x.Level, "error", StringComparison.OrdinalIgnoreCase)); }
        }
    }

    public class WindowInfo
    {
        public IntPtr Hwnd { get; set; }
        public int ProcessId { get; set; }
        public string ProcessName { get; set; }
        public string Title { get; set; }
        public string ExePath { get; set; }
        public bool IsMinimized { get; set; }
        public int X { get; set; }
        public int Y { get; set; }
        public int W { get; set; }
        public int H { get; set; }

        private string aumid;
        /// <summary>窗口所属应用的应用标识（AUMID）；普通桌面程序为空。延迟查询，避免每次枚举窗口都调用系统接口。</summary>
        public string Aumid
        {
            get
            {
                if (aumid == null)
                {
                    aumid = AppLauncher.GetAumidForWindow(Hwnd);
                    if (string.IsNullOrEmpty(aumid) && ProcessId > 0) aumid = AppLauncher.GetAumidForProcess(ProcessId);
                }
                return aumid;
            }
            set { aumid = value; }
        }
    }

    public class ExplorerInfo
    {
        public IntPtr Hwnd { get; set; }
        public string Path { get; set; }
        public int X { get; set; }
        public int Y { get; set; }
        public int W { get; set; }
        public int H { get; set; }
    }

    /// <summary>一条“不保存的窗口”规则：保存布局时命中规则的窗口会被跳过；删除规则后恢复正常保存。</summary>
    [DataContract]
    public class WindowExclusionRule
    {
        [DataMember(Name = "process_name", EmitDefaultValue = false)]
        public string ProcessName { get; set; }

        [DataMember(Name = "title_keyword", EmitDefaultValue = false)]
        public string TitleKeyword { get; set; }

        [DataMember(Name = "exe_path", EmitDefaultValue = false)]
        public string ExePath { get; set; }

        /// <summary>界面展示用文本（不参与序列化）。</summary>
        public string Display
        {
            get { return WindowExclusions.Describe(this); }
        }
    }

    [DataContract]
    public class WindowExclusionConfig
    {
        [DataMember(Name = "format_version")]
        public int FormatVersion { get; set; }

        [DataMember(Name = "rules")]
        public List<WindowExclusionRule> Rules { get; set; }
    }

    public static class WindowExclusions
    {
        public const int CurrentFormatVersion = 1;

        public static string NormalizeProcess(string processName)
        {
            var value = (processName ?? "").Trim();
            if (value.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
            {
                value = value.Substring(0, value.Length - 4);
            }
            return value;
        }

        public static WindowExclusionRule Create(string processName, string titleKeyword, string exePath)
        {
            return new WindowExclusionRule
            {
                ProcessName = NullIfBlank(NormalizeProcess(processName)),
                TitleKeyword = NullIfBlank(titleKeyword),
                ExePath = NullIfBlank(exePath)
            };
        }

        public static bool HasCriteria(WindowExclusionRule rule)
        {
            if (rule == null) return false;
            return NormalizeProcess(rule.ProcessName).Length > 0 ||
                   !string.IsNullOrWhiteSpace(rule.TitleKeyword) ||
                   !string.IsNullOrWhiteSpace(rule.ExePath);
        }

        public static bool SameRule(WindowExclusionRule a, WindowExclusionRule b)
        {
            if (a == null || b == null) return false;
            return string.Equals(NormalizeProcess(a.ProcessName), NormalizeProcess(b.ProcessName), StringComparison.OrdinalIgnoreCase) &&
                   string.Equals((a.TitleKeyword ?? "").Trim(), (b.TitleKeyword ?? "").Trim(), StringComparison.OrdinalIgnoreCase) &&
                   string.Equals(NormalizePath(a.ExePath), NormalizePath(b.ExePath), StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>规则里填写的条件需全部满足；留空的条件表示不限。至少需要一项条件。</summary>
        public static bool Matches(WindowExclusionRule rule, string processName, string title, string exePath, string extraText)
        {
            if (rule == null || !HasCriteria(rule)) return false;

            var ruleProcess = NormalizeProcess(rule.ProcessName);
            if (ruleProcess.Length > 0 &&
                !string.Equals(ruleProcess, NormalizeProcess(processName), StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            var ruleExe = (rule.ExePath ?? "").Trim();
            if (ruleExe.Length > 0)
            {
                if (string.IsNullOrWhiteSpace(exePath)) return false;
                if (!string.Equals(NormalizePath(ruleExe), NormalizePath(exePath), StringComparison.OrdinalIgnoreCase)) return false;
            }

            var keyword = (rule.TitleKeyword ?? "").Trim();
            if (keyword.Length > 0)
            {
                // 标题或补充文本（资源管理器文件夹路径）任意一处包含关键词即可
                if (!ContainsText(title, keyword) && !ContainsText(extraText, keyword)) return false;
            }
            return true;
        }

        public static bool IsExcluded(List<WindowExclusionRule> rules, string processName, string title, string exePath, string extraText)
        {
            if (rules == null || rules.Count == 0) return false;
            for (int i = 0; i < rules.Count; i++)
            {
                if (Matches(rules[i], processName, title, exePath, extraText)) return true;
            }
            return false;
        }

        public static string Describe(WindowExclusionRule rule)
        {
            if (rule == null) return "";
            var parts = new List<string>();
            var process = NormalizeProcess(rule.ProcessName);
            parts.Add(process.Length > 0 ? process : "任意进程");
            var keyword = (rule.TitleKeyword ?? "").Trim();
            if (keyword.Length > 0) parts.Add("标题/路径含「" + keyword + "」");
            var exe = (rule.ExePath ?? "").Trim();
            if (exe.Length > 0) parts.Add("程序：" + exe);
            return string.Join("  ·  ", parts.ToArray());
        }

        private static string NullIfBlank(string value)
        {
            return string.IsNullOrWhiteSpace(value) ? null : value.Trim();
        }

        private static string NormalizePath(string path)
        {
            var value = (path ?? "").Trim();
            if (value.Length == 0) return "";
            try { return System.IO.Path.GetFullPath(value).TrimEnd('\\'); }
            catch { return value.TrimEnd('\\'); }
        }

        private static bool ContainsText(string text, string value)
        {
            if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(value)) return false;
            return text.IndexOf(value, StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }

    /// <summary>全局快捷键的解析、格式化与校验，文本形式如 Ctrl+Alt+1、F9。</summary>
    public static class HotkeyUtil
    {
        public const uint ModAlt = 0x0001;
        public const uint ModControl = 0x0002;
        public const uint ModShift = 0x0004;
        public const uint ModWin = 0x0008;
        public const uint ModNoRepeat = 0x4000;

        private static readonly Dictionary<string, Keys> KeyNames = BuildKeyNames();

        private static Dictionary<string, Keys> BuildKeyNames()
        {
            var map = new Dictionary<string, Keys>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i <= 9; i++)
            {
                map[i.ToString()] = (Keys)((int)Keys.D0 + i);
            }
            for (char c = 'A'; c <= 'Z'; c++)
            {
                map[c.ToString()] = (Keys)(int)c;
            }
            for (int i = 1; i <= 24; i++)
            {
                map["F" + i] = (Keys)((int)Keys.F1 + i - 1);
            }
            map["Space"] = Keys.Space;
            map["Tab"] = Keys.Tab;
            map["Enter"] = Keys.Return;
            map["Backspace"] = Keys.Back;
            map["Insert"] = Keys.Insert;
            map["Delete"] = Keys.Delete;
            map["Home"] = Keys.Home;
            map["End"] = Keys.End;
            map["PageUp"] = Keys.PageUp;
            map["PageDown"] = Keys.PageDown;
            map["Up"] = Keys.Up;
            map["Down"] = Keys.Down;
            map["Left"] = Keys.Left;
            map["Right"] = Keys.Right;
            map["Minus"] = Keys.OemMinus;
            map["Plus"] = Keys.Oemplus;
            map["Comma"] = Keys.Oemcomma;
            map["Period"] = Keys.OemPeriod;
            map["Slash"] = Keys.OemQuestion;
            map["Semicolon"] = Keys.Oem1;
            map["Quote"] = Keys.Oem7;
            map["Tilde"] = Keys.Oemtilde;
            map["OpenBracket"] = Keys.OemOpenBrackets;
            map["CloseBracket"] = Keys.OemCloseBrackets;
            map["Backslash"] = Keys.OemPipe;
            map["PrintScreen"] = Keys.Snapshot;
            map["Pause"] = Keys.Pause;
            return map;
        }

        public static string KeyName(Keys key)
        {
            key = key & Keys.KeyCode;
            if (key >= Keys.D0 && key <= Keys.D9) return ((int)key - (int)Keys.D0).ToString();
            if (key >= Keys.A && key <= Keys.Z) return key.ToString();
            if (key >= Keys.F1 && key <= Keys.F24) return key.ToString();
            switch (key)
            {
                case Keys.Space: return "Space";
                case Keys.Tab: return "Tab";
                case Keys.Return: return "Enter";
                case Keys.Back: return "Backspace";
                case Keys.Insert: return "Insert";
                case Keys.Delete: return "Delete";
                case Keys.Home: return "Home";
                case Keys.End: return "End";
                case Keys.PageUp: return "PageUp";
                case Keys.PageDown: return "PageDown";
                case Keys.Up: return "Up";
                case Keys.Down: return "Down";
                case Keys.Left: return "Left";
                case Keys.Right: return "Right";
                case Keys.OemMinus: return "Minus";
                case Keys.Oemplus: return "Plus";
                case Keys.Oemcomma: return "Comma";
                case Keys.OemPeriod: return "Period";
                case Keys.OemQuestion: return "Slash";
                case Keys.Oem1: return "Semicolon";
                case Keys.Oem7: return "Quote";
                case Keys.Oemtilde: return "Tilde";
                case Keys.OemOpenBrackets: return "OpenBracket";
                case Keys.OemCloseBrackets: return "CloseBracket";
                case Keys.OemPipe: return "Backslash";
                case Keys.Snapshot: return "PrintScreen";
                case Keys.Pause: return "Pause";
                default: return null;
            }
        }

        public static bool IsFunctionKey(Keys key)
        {
            key = key & Keys.KeyCode;
            return key >= Keys.F1 && key <= Keys.F24;
        }

        /// <summary>录制时按键是否可用：至少要有 Ctrl 或 Alt，或者主键是 F1–F24。</summary>
        public static bool IsAcceptable(Keys keyCode, Keys modifiers)
        {
            var key = keyCode & Keys.KeyCode;
            if (KeyName(key) == null) return false;
            if ((modifiers & Keys.Control) == Keys.Control || (modifiers & Keys.Alt) == Keys.Alt) return true;
            return IsFunctionKey(key);
        }

        public static string Format(Keys keyCode, Keys modifiers)
        {
            var key = keyCode & Keys.KeyCode;
            if (KeyName(key) == null) return null;
            uint mods = 0;
            if ((modifiers & Keys.Control) == Keys.Control) mods |= ModControl;
            if ((modifiers & Keys.Alt) == Keys.Alt) mods |= ModAlt;
            if ((modifiers & Keys.Shift) == Keys.Shift) mods |= ModShift;
            return BuildString(mods, key);
        }

        public static bool TryParse(string text, out uint modifiers, out uint virtualKey)
        {
            modifiers = 0;
            virtualKey = 0;
            if (string.IsNullOrWhiteSpace(text)) return false;
            var tokens = text.Split('+');
            uint mods = 0;
            Keys key = Keys.None;
            bool hasKey = false;
            foreach (var raw in tokens)
            {
                var token = (raw ?? "").Trim();
                if (token.Length == 0) return false;
                if (EqualsToken(token, "Ctrl") || EqualsToken(token, "Control")) { mods |= ModControl; continue; }
                if (EqualsToken(token, "Alt")) { mods |= ModAlt; continue; }
                if (EqualsToken(token, "Shift")) { mods |= ModShift; continue; }
                if (EqualsToken(token, "Win") || EqualsToken(token, "Windows")) { mods |= ModWin; continue; }
                Keys parsed;
                if (hasKey || !KeyNames.TryGetValue(token, out parsed)) return false;
                key = parsed;
                hasKey = true;
            }
            if (!hasKey) return false;
            if (IsFunctionKey(key))
            {
                // F1–F24 允许不带修饰键，也允许任意修饰键组合
            }
            else if ((mods & (ModControl | ModAlt | ModWin)) == 0)
            {
                return false;
            }
            modifiers = mods;
            virtualKey = (uint)(int)key;
            return true;
        }

        public static string Normalize(string text)
        {
            uint mods, vk;
            if (!TryParse(text, out mods, out vk)) return (text ?? "").Trim();
            return BuildString(mods, (Keys)(int)vk & Keys.KeyCode);
        }

        private static string BuildString(uint mods, Keys key)
        {
            var parts = new List<string>();
            if ((mods & ModControl) != 0) parts.Add("Ctrl");
            if ((mods & ModAlt) != 0) parts.Add("Alt");
            if ((mods & ModShift) != 0) parts.Add("Shift");
            if ((mods & ModWin) != 0) parts.Add("Win");
            var name = KeyName(key);
            if (name == null) name = key.ToString();
            parts.Add(name);
            return string.Join("+", parts.ToArray());
        }

        private static bool EqualsToken(string token, string name)
        {
            return string.Equals(token, name, StringComparison.OrdinalIgnoreCase);
        }
    }

    /// <summary>快捷布局面板的触发方式配置（键盘快捷键 + 鼠标组合），保存在 quick_panel.json。</summary>
    [DataContract]
    public class QuickPanelConfig
    {
        /// <summary>键盘触发，如 Win+1、Ctrl+Alt+Space；为空表示不启用键盘触发。</summary>
        [DataMember(Name = "hotkey", EmitDefaultValue = false)]
        public string Hotkey { get; set; }

        /// <summary>鼠标触发：none / ctrl_middle / ctrl_right / hold_middle / hold_right。</summary>
        [DataMember(Name = "mouse", EmitDefaultValue = false)]
        public string MouseTrigger { get; set; }
    }

    public static class QuickPanelTrigger
    {
        public const string DefaultHotkey = "Win+1";
        public const string MouseNone = "none";
        public const string MouseCtrlMiddle = "ctrl_middle";
        public const string MouseCtrlRight = "ctrl_right";
        public const string MouseHoldMiddle = "hold_middle";
        public const string MouseHoldRight = "hold_right";

        /// <summary>鼠标触发选项（与 MouseLabels 一一对应）：仅保留 Ctrl+鼠标按键 与 长按鼠标按键。</summary>
        public static readonly string[] MouseValues =
        {
            MouseNone, MouseCtrlMiddle, MouseCtrlRight, MouseHoldMiddle, MouseHoldRight
        };

        public static readonly string[] MouseLabels =
        {
            "不使用",
            "Ctrl + 鼠标中键",
            "Ctrl + 鼠标右键",
            "长按鼠标中键（按住约 0.4 秒）",
            "长按鼠标右键（按住约 0.4 秒）"
        };

        public static QuickPanelConfig CreateDefault()
        {
            return new QuickPanelConfig { Hotkey = DefaultHotkey, MouseTrigger = MouseNone };
        }

        /// <summary>把鼠标触发值归一化；无法识别返回 null。</summary>
        public static string NormalizeMouse(string value)
        {
            var text = (value ?? "").Trim().ToLowerInvariant().Replace("-", "_").Replace("+", "_").Replace(" ", "_");
            switch (text)
            {
                case "":
                case "none":
                case "off":
                case "false":
                case "不使用":
                case "关闭":
                    return MouseNone;
                case "ctrl_middle":
                case "middle_ctrl":
                    return MouseCtrlMiddle;
                case "ctrl_right":
                case "right_ctrl":
                    return MouseCtrlRight;
                case "hold_middle":
                case "middle_hold":
                case "long_middle":
                case "longpress_middle":
                case "holdmiddle":
                    return MouseHoldMiddle;
                case "hold_right":
                case "right_hold":
                case "long_right":
                case "longpress_right":
                case "holdright":
                    return MouseHoldRight;
                default:
                    return null;
            }
        }

        /// <summary>是否为“长按”类鼠标触发（按下后按住约 0.4 秒才弹出面板）。</summary>
        public static bool IsHoldMouse(string value)
        {
            var mouse = NormalizeMouse(value);
            return mouse == MouseHoldMiddle || mouse == MouseHoldRight;
        }

        public static string DescribeMouse(string value)
        {
            switch (NormalizeMouse(value))
            {
                case MouseCtrlMiddle: return "Ctrl + 鼠标中键";
                case MouseCtrlRight: return "Ctrl + 鼠标右键";
                case MouseHoldMiddle: return "长按鼠标中键";
                case MouseHoldRight: return "长按鼠标右键";
                default: return "关闭";
            }
        }

        /// <summary>把键盘快捷键归一化（如 Win+1、Ctrl+Alt+Space）；为空返回空串，无法解析返回 null。</summary>
        public static string NormalizeHotkey(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) return "";
            uint modifiers, vk;
            if (!HotkeyUtil.TryParse(value, out modifiers, out vk)) return null;
            return HotkeyUtil.Normalize(value);
        }

        /// <summary>快捷面板快捷键是否可接受：至少需要 Ctrl / Alt / Win 之一，或直接使用 F1–F24。</summary>
        public static bool IsAcceptableHotkey(Keys keyCode, bool ctrl, bool alt, bool shift, bool win)
        {
            var key = keyCode & Keys.KeyCode;
            if (HotkeyUtil.KeyName(key) == null) return false;
            if (HotkeyUtil.IsFunctionKey(key)) return true;
            return ctrl || alt || win;
        }

        /// <summary>根据录制到的按键与修饰键状态生成快捷键文本；不可用时返回 null。</summary>
        public static string FormatHotkey(Keys keyCode, bool ctrl, bool alt, bool shift, bool win)
        {
            var key = keyCode & Keys.KeyCode;
            var name = HotkeyUtil.KeyName(key);
            if (name == null) return null;
            if (!IsAcceptableHotkey(key, ctrl, alt, shift, win)) return null;
            var parts = new List<string>();
            if (ctrl) parts.Add("Ctrl");
            if (alt) parts.Add("Alt");
            if (shift) parts.Add("Shift");
            if (win) parts.Add("Win");
            parts.Add(name);
            return NormalizeHotkey(string.Join("+", parts.ToArray()));
        }

        /// <summary>返回当前生效的触发方式说明，例如 “Win+1” 或 “Win+1 / Ctrl + 鼠标中键”。</summary>
        public static string Describe(QuickPanelConfig config)
        {
            var parts = new List<string>();
            var hotkey = config == null ? "" : (NormalizeHotkey(config.Hotkey) ?? "");
            if (hotkey.Length > 0) parts.Add(hotkey);
            var mouse = NormalizeMouse(config == null ? null : config.MouseTrigger) ?? MouseNone;
            if (mouse != MouseNone) parts.Add(DescribeMouse(mouse));
            return parts.Count == 0 ? "未设置" : string.Join(" / ", parts.ToArray());
        }
    }

    public class LayoutManager
    {
        private readonly string baseDir;
        private readonly string layoutDir;
        private readonly string excludedWindowsPath;
        private readonly string quickPanelConfigPath;

        public string LayoutDir { get { return layoutDir; } }
        public string ExcludedWindowsPath { get { return excludedWindowsPath; } }
        public string QuickPanelConfigPath { get { return quickPanelConfigPath; } }
        /// <summary>最近一次 SaveCurrent 因“不保存的窗口”规则跳过的窗口数量。</summary>
        public int LastExcludedCount { get; private set; }

        public LayoutManager(string baseDir)
        {
            this.baseDir = baseDir;
            layoutDir = System.IO.Path.Combine(baseDir, "layouts");
            excludedWindowsPath = System.IO.Path.Combine(baseDir, "excluded_windows.json");
            quickPanelConfigPath = System.IO.Path.Combine(baseDir, "quick_panel.json");
            Directory.CreateDirectory(layoutDir);
            PruneOldLogs();
        }

        /// <summary>恢复日志每次恢复都写一个，无限堆积；静默清理 30 天前的旧日志（失败不影响主流程）。</summary>
        private void PruneOldLogs()
        {
            try
            {
                var logDir = System.IO.Path.Combine(baseDir, "logs");
                if (!Directory.Exists(logDir)) return;
                var cutoff = DateTime.Now.AddDays(-30);
                foreach (var file in Directory.GetFiles(logDir, "restore_*.log"))
                {
                    try
                    {
                        if (File.GetLastWriteTime(file) < cutoff) File.Delete(file);
                    }
                    catch { }
                }
            }
            catch { }
        }

        /// <summary>读取快捷布局面板的触发方式；文件不存在时默认使用 Win+1。</summary>
        public QuickPanelConfig GetQuickPanelConfig()
        {
            try
            {
                if (!File.Exists(quickPanelConfigPath)) return QuickPanelTrigger.CreateDefault();
                var text = File.ReadAllText(quickPanelConfigPath, Encoding.UTF8);
                if (text.Length > 0 && text[0] == '\uFEFF') text = text.Substring(1);
                if (string.IsNullOrWhiteSpace(text)) return QuickPanelTrigger.CreateDefault();

                QuickPanelConfig config;
                using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(text)))
                {
                    var serializer = new DataContractJsonSerializer(typeof(QuickPanelConfig));
                    config = (QuickPanelConfig)serializer.ReadObject(stream);
                }
                if (config == null) return QuickPanelTrigger.CreateDefault();
                return new QuickPanelConfig
                {
                    Hotkey = QuickPanelTrigger.NormalizeHotkey(config.Hotkey) ?? "",
                    MouseTrigger = QuickPanelTrigger.NormalizeMouse(config.MouseTrigger) ?? QuickPanelTrigger.MouseNone
                };
            }
            catch
            {
                return QuickPanelTrigger.CreateDefault();
            }
        }

        public void SaveQuickPanelConfig(QuickPanelConfig config)
        {
            var normalized = new QuickPanelConfig
            {
                Hotkey = QuickPanelTrigger.NormalizeHotkey(config == null ? null : config.Hotkey),
                MouseTrigger = QuickPanelTrigger.NormalizeMouse(config == null ? null : config.MouseTrigger) ?? QuickPanelTrigger.MouseNone
            };
            if (string.IsNullOrEmpty(normalized.Hotkey)) normalized.Hotkey = null;

            var tempPath = quickPanelConfigPath + ".tmp";
            using (var stream = File.Create(tempPath))
            {
                var serializer = new DataContractJsonSerializer(typeof(QuickPanelConfig));
                serializer.WriteObject(stream, normalized);
            }
            if (File.Exists(quickPanelConfigPath)) File.Delete(quickPanelConfigPath);
            File.Move(tempPath, quickPanelConfigPath);
        }

        /// <summary>读取全局“不保存的窗口”规则；文件不存在或损坏时返回空列表。</summary>
        public List<WindowExclusionRule> GetExcludedWindows()
        {
            var result = new List<WindowExclusionRule>();
            try
            {
                if (!File.Exists(excludedWindowsPath)) return result;
                var text = File.ReadAllText(excludedWindowsPath, Encoding.UTF8);
                if (text.Length > 0 && text[0] == '\uFEFF') text = text.Substring(1);
                if (string.IsNullOrWhiteSpace(text)) return result;

                WindowExclusionConfig config;
                using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(text)))
                {
                    var serializer = new DataContractJsonSerializer(typeof(WindowExclusionConfig));
                    config = (WindowExclusionConfig)serializer.ReadObject(stream);
                }
                if (config == null || config.Rules == null) return result;
                foreach (var rule in config.Rules)
                {
                    if (rule == null) continue;
                    var normalized = WindowExclusions.Create(rule.ProcessName, rule.TitleKeyword, rule.ExePath);
                    if (WindowExclusions.HasCriteria(normalized)) result.Add(normalized);
                }
            }
            catch
            {
                return new List<WindowExclusionRule>();
            }
            return result;
        }

        public void SaveExcludedWindows(List<WindowExclusionRule> rules)
        {
            var config = new WindowExclusionConfig
            {
                FormatVersion = WindowExclusions.CurrentFormatVersion,
                Rules = new List<WindowExclusionRule>()
            };
            if (rules != null)
            {
                foreach (var rule in rules)
                {
                    if (rule == null) continue;
                    var normalized = WindowExclusions.Create(rule.ProcessName, rule.TitleKeyword, rule.ExePath);
                    if (WindowExclusions.HasCriteria(normalized)) config.Rules.Add(normalized);
                }
            }

            var tempPath = excludedWindowsPath + ".tmp";
            using (var stream = File.Create(tempPath))
            {
                var serializer = new DataContractJsonSerializer(typeof(WindowExclusionConfig));
                serializer.WriteObject(stream, config);
            }
            if (File.Exists(excludedWindowsPath)) File.Delete(excludedWindowsPath);
            File.Move(tempPath, excludedWindowsPath);
        }

        private static bool IsWindowExcluded(List<WindowExclusionRule> rules, bool needExePath,
            string processName, string title, string exePath, int processId, string extraText)
        {
            if (rules == null || rules.Count == 0) return false;
            if (needExePath && string.IsNullOrWhiteSpace(exePath) && processId > 0)
            {
                exePath = WindowTools.GetProcessPath(processId);
            }
            return WindowExclusions.IsExcluded(rules, processName, title, exePath, extraText);
        }

        public List<LayoutSummary> GetLayouts()
        {
            Directory.CreateDirectory(layoutDir);
            var result = new List<LayoutSummary>();
            foreach (var file in Directory.GetFiles(layoutDir, "*.json").OrderBy(x => x))
            {
                try
                {
                    var layout = ReadLayout(file);
                    result.Add(new LayoutSummary
                    {
                        Name = string.IsNullOrWhiteSpace(layout.Name) ? System.IO.Path.GetFileNameWithoutExtension(file) : layout.Name,
                        Path = file,
                        SavedAt = layout.SavedAt,
                        Count = layout.Items == null ? 0 : layout.Items.Count,
                        TaskMode = string.IsNullOrWhiteSpace(layout.TaskMode) ? InferTaskMode(layout.Name) : layout.TaskMode,
                        Hotkey = string.IsNullOrWhiteSpace(layout.Hotkey) ? "" : HotkeyUtil.Normalize(layout.Hotkey),
                        Quick = layout.Quick,
                        Items = layout.Items ?? new List<LayoutItem>(),
                        Screens = layout.Screens ?? new List<SavedScreen>()
                    });
                }
                catch
                {
                }
            }
            return result;
        }

        public LayoutConfig SaveCurrent(string name, string taskMode = null, string hotkey = null, bool quick = false)
        {
            var safeName = SafeName(name);
            var topWindows = WindowTools.GetTopLevelWindows();
            var items = new List<LayoutItem>();
            var screens = WindowTools.GetSavedScreens();
            var captured = new HashSet<IntPtr>();
            var currentExe = FullPathTrim(Application.ExecutablePath);
            var exclusions = GetExcludedWindows();
            var needExeForExclusion = exclusions.Any(r => !string.IsNullOrWhiteSpace(r.ExePath));
            int excludedCount = 0;

            foreach (var explorer in WindowTools.GetExplorerWindows(topWindows, false).OrderBy(w => w.X).ThenBy(w => w.Y))
            {
                var explorerWindow = topWindows.FirstOrDefault(t => t.Hwnd == explorer.Hwnd);
                var explorerTitle = explorerWindow == null ? "" : explorerWindow.Title;
                var explorerExe = needExeForExclusion && explorerWindow != null ? WindowTools.GetProcessPath(explorerWindow.ProcessId) : "";
                if (IsWindowExcluded(exclusions, needExeForExclusion, "explorer", explorerTitle, explorerExe, 0, explorer.Path))
                {
                    excludedCount++;
                    continue;
                }

                var item = new LayoutItem
                {
                    Kind = "explorer",
                    Path = explorer.Path,
                    X = explorer.X,
                    Y = explorer.Y,
                    W = explorer.W,
                    H = explorer.H
                };
                WindowTools.AttachScreenPosition(item, screens);
                items.Add(item);
                captured.Add(explorer.Hwnd);
            }

            var swTotal = Stopwatch.StartNew();
            var sw = Stopwatch.StartNew();

            var visibleWindows = topWindows.Where(w => !w.IsMinimized).ToList();
            var browserWindows = new List<WindowInfo>();
            // 快速模式不读标签页和网址，只按进程名挑出浏览器窗口，免去逐个窗口的界面树探测；
            // 最小化的浏览器也一并记下（用它的“正常位置”代替 -32000 的坐标），恢复时能把它摆回原位
            var browserCandidates = quick
                ? (IEnumerable<WindowInfo>)topWindows.Where(IsQuickBrowserWindow)
                : BrowserProbe.FilterBrowserWindows(visibleWindows, 6000);
            foreach (var candidate in browserCandidates)
            {
                if (IsWindowExcluded(exclusions, needExeForExclusion, candidate.ProcessName, candidate.Title, candidate.ExePath, candidate.ProcessId, null))
                {
                    excludedCount++;
                    continue;
                }
                browserWindows.Add(candidate);
            }
            browserWindows = browserWindows
                .OrderBy(w => w.X).ThenBy(w => w.Y)
                .ToList();
            var tProbe = sw.ElapsedMilliseconds; sw.Restart();

            var browserUrls = quick
                ? new Dictionary<IntPtr, string>()
                : BrowserProbe.ReadActiveUrls(browserWindows.Select(w => w.Hwnd).ToList(), 2500);
            var tUrls = sw.ElapsedMilliseconds; sw.Restart();

            var browserTabUrls = quick
                ? new Dictionary<IntPtr, List<string>>()
                : BrowserProbe.ReadAllTabUrlsForWindows(browserWindows.Select(w => w.Hwnd).ToList(), 10, 5000);
            var tTabs = sw.ElapsedMilliseconds; sw.Restart();

            foreach (var browser in browserWindows)
            {
                if (quick)
                {
                    // 快速模式：只记窗口位置和所属进程，不记录网页地址、标签页、标题与浏览器配置
                    int bx = browser.X, by = browser.Y, bw = browser.W, bh = browser.H;
                    if (browser.IsMinimized)
                    {
                        var normal = WindowTools.GetNormalPlacement(browser.Hwnd);
                        if (normal.Width > 0 && normal.Height > 0)
                        {
                            bx = normal.X; by = normal.Y; bw = normal.Width; bh = normal.Height;
                        }
                    }
                    var quickItem = new LayoutItem
                    {
                        Kind = "browser",
                        Browser = QuickBrowserFamily(browser.ProcessName),
                        ProcessName = browser.ProcessName,
                        ExePath = WindowTools.GetProcessPath(browser.ProcessId),
                        X = bx,
                        Y = by,
                        W = bw,
                        H = bh
                    };
                    WindowTools.AttachScreenPosition(quickItem, screens);
                    items.Add(quickItem);
                    captured.Add(browser.Hwnd);
                    continue;
                }

                var probe = BrowserProbe.Probe(browser.ProcessId, browser.ExePath, browser.Title, browser.Hwnd);
                if (probe == null)
                {
                    probe = new BrowserLaunchInfo { Family = "other", Profile = "", ProfileName = "" };
                }

                string onlyUrl;
                if (!browserUrls.TryGetValue(browser.Hwnd, out onlyUrl)) onlyUrl = null;

                var urls = new List<string>();

                // 多标签窗口尽量把整窗口的标签页都记下来；读不到就只记当前这一页
                List<string> tabUrls = null;
                if (browserTabUrls.TryGetValue(browser.Hwnd, out tabUrls) && tabUrls != null && tabUrls.Count > 0)
                {
                    urls.AddRange(tabUrls);
                }
                if (urls.Count == 0 && !string.IsNullOrWhiteSpace(onlyUrl)) urls.Add(onlyUrl.Trim());

                var item = new LayoutItem
                {
                    Kind = "browser",
                    Browser = string.IsNullOrWhiteSpace(probe.Family) ? "other" : probe.Family,
                    ProcessName = browser.ProcessName,
                    Profile = probe.Profile,
                    ProfileName = probe.ProfileName,
                    UserDataDir = probe.UserDataDir,
                    LaunchArgs = probe.Family == "bit" ? BrowserProbe.ArgsOnly(probe.CommandLine, probe.ExePath) : null,
                    ExePath = string.IsNullOrWhiteSpace(probe.ExePath) ? WindowTools.GetProcessPath(browser.ProcessId) : probe.ExePath,
                    Url = urls.Count > 0 ? urls[0] : null,
                    Urls = urls,
                    Title = browser.Title,
                    TitleKeyword = TitleKeywordFromTitle(BrowserProbe.KeywordFromTitle(browser.Title)),
                    X = browser.X,
                    Y = browser.Y,
                    W = browser.W,
                    H = browser.H
                };
                WindowTools.AttachScreenPosition(item, screens);
                items.Add(item);
                captured.Add(browser.Hwnd);
            }

            // 最小化的窗口也要记：以前只看未最小化的窗口，保存布局时最小化着的 QQ、滴答清单等会被直接漏掉。
            // 最小化窗口的 GetWindowRect 是 -32000 一类的占位坐标，改用 GetWindowPlacement 里的正常位置。
            foreach (var app in topWindows
                .Where(w => !captured.Contains(w.Hwnd))
                .OrderBy(w => w.IsMinimized ? 1 : 0)
                .ThenBy(w => w.X).ThenBy(w => w.Y))
            {
                var exePath = WindowTools.GetProcessPath(app.ProcessId);
                if (IsIgnoredAppWindow(app, exePath, currentExe)) continue;

                // 托管在 ApplicationFrameHost 里的 Store 应用：解析真正属于它的应用进程和 AUMID
                var itemProcessName = app.ProcessName;
                var itemProcessId = app.ProcessId;
                var itemExePath = exePath;
                var aumid = AppLauncher.GetAumidForWindow(app.Hwnd);
                if (string.IsNullOrEmpty(aumid)) aumid = AppLauncher.GetAumidForProcess(app.ProcessId);
                if (EqualsIgnoreCase(app.ProcessName, "ApplicationFrameHost"))
                {
                    var hosted = AppLauncher.ResolveHostedApp(app.Hwnd, aumid);
                    if (hosted == null) continue;
                    itemProcessName = hosted.ProcessName;
                    itemProcessId = hosted.ProcessId;
                    itemExePath = hosted.ExePath;
                    aumid = hosted.Aumid;
                }

                if (IsWindowExcluded(exclusions, needExeForExclusion, itemProcessName, app.Title, itemExePath, itemProcessId, null))
                {
                    excludedCount++;
                    continue;
                }

                var isObsidian = AppLauncher.IsObsidianApp(itemExePath, itemProcessName);
                int appX = app.X, appY = app.Y, appW = app.W, appH = app.H;
                if (app.IsMinimized)
                {
                    var normal = WindowTools.GetNormalPlacement(app.Hwnd);
                    if (normal.Width > 0 && normal.Height > 0)
                    {
                        appX = normal.X;
                        appY = normal.Y;
                        appW = normal.Width;
                        appH = normal.Height;
                    }
                }
                var item = new LayoutItem
                {
                    Kind = "app",
                    ProcessName = itemProcessName,
                    ExePath = itemExePath,
                    Aumid = AppLauncher.IsValidAumid(aumid) ? aumid : null,
                    LaunchUri = isObsidian ? AppLauncher.BuildObsidianLaunchUri(app.Title) : null,
                    Title = app.Title,
                    TitleKeyword = TitleKeywordFromTitle(app.Title),
                    X = appX,
                    Y = appY,
                    W = appW,
                    H = appH
                };
                WindowTools.AttachScreenPosition(item, screens);
                items.Add(item);
            }

            string resolvedHotkey = string.IsNullOrWhiteSpace(hotkey) ? null : HotkeyUtil.Normalize(hotkey);
            if (resolvedHotkey == null && hotkey == null)
            {
                // 调用方没指定快捷键（命令行保存、同名新建）时，保留已有布局的快捷键
                try
                {
                    var existingPath = GetLayoutPath(safeName);
                    if (File.Exists(existingPath))
                    {
                        var existing = ReadLayout(existingPath);
                        if (existing != null && !string.IsNullOrWhiteSpace(existing.Hotkey)) resolvedHotkey = HotkeyUtil.Normalize(existing.Hotkey);
                    }
                }
                catch { }
            }

            var layout = new LayoutConfig
            {
                FormatVersion = 3,
                Name = safeName,
                TaskMode = string.IsNullOrWhiteSpace(taskMode) ? InferTaskMode(safeName) : taskMode,
                SavedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),
                Hotkey = resolvedHotkey,
                Quick = quick,
                Items = items,
                Screens = screens
            };

            var tItems = sw.ElapsedMilliseconds;
            BrowserProbe.LastTiming = (quick ? "quick " : "") + "total=" + swTotal.ElapsedMilliseconds + "ms probe=" + tProbe + " urls=" + tUrls + " tabs=" + tTabs + " items=" + tItems;

            LastExcludedCount = excludedCount;
            WriteLayout(GetLayoutPath(safeName), layout);
            return layout;
        }

        public RestoreResult Restore(string nameOrPath, Action<string> progress = null)
        {
            var path = File.Exists(nameOrPath) ? nameOrPath : GetLayoutPath(SafeName(nameOrPath));
            if (!File.Exists(path))
            {
                return new RestoreResult { Ok = 0, Failed = 1, Message = "没有找到这个布局", FailDetails = new List<string> { "布局文件不存在: " + path } };
            }

            var layout = ReadLayout(path);
            var topWindows = WindowTools.GetTopLevelWindows();
            var explorerWindows = WindowTools.GetExplorerWindows(topWindows, true);
            var used = new HashSet<IntPtr>();
            int ok = 0;
            int failed = 0;
            var failDetails = new List<string>();
            var logLines = new List<string>();
            logLines.Add("===== 恢复布局: " + (layout.Name ?? Path.GetFileNameWithoutExtension(path)) + " =====");
            logLines.Add("时间: " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
            if (layout.Quick)
            {
                logLines.Add("模式: 快速（只恢复窗口位置，不读取、不打开也不跳转任何网页）");
            }
            logLines.Add("");

            // 先把当前所有浏览器窗口已经打开的网页收进来：已经开着的网址不再重复打开
            // 快速模式的布局不涉及网页，跳过这段扫描。
            // 只扫布局里出现的浏览器家族：别的浏览器开再多标签也不会和布局冲突，
            // 全量扫一趟最多多花十几秒，是恢复前“没反应”停顿的主要来源。
            var openUrls = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (!layout.Quick && (layout.Items ?? new List<LayoutItem>()).Any(i => EqualsIgnoreCase(i.Kind, "browser")))
            {
                var layoutBrowserProcesses = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var item in (layout.Items ?? new List<LayoutItem>()).Where(i => EqualsIgnoreCase(i.Kind, "browser")))
                {
                    if (!string.IsNullOrWhiteSpace(item.ProcessName)) layoutBrowserProcesses.Add(item.ProcessName);
                    var exe = ResolveBrowserExe(item.Browser, item.ProcessName);
                    if (!string.IsNullOrWhiteSpace(exe))
                    {
                        layoutBrowserProcesses.Add(exe.EndsWith(".exe", StringComparison.OrdinalIgnoreCase)
                            ? exe.Substring(0, exe.Length - 4)
                            : exe);
                    }
                }
                // 最小化的浏览器窗口也算：它们里面的网址同样已经开着
                var handles = topWindows
                    .Where(w => BrowserProbe.IsBrowserProcessName(w.ProcessName) && layoutBrowserProcesses.Contains(w.ProcessName))
                    .Select(w => w.Hwnd)
                    .ToList();
                if (handles.Count == 0)
                {
                    logLines.Add("布局里的浏览器当前没有已打开的窗口，跳过已开网页扫描。");
                    logLines.Add("");
                }
                else
                {
                    if (progress != null) progress("正在检查已打开的网页…");
                    try
                    {
                        foreach (var pair in BrowserProbe.ReadActiveUrls(handles, 2500))
                        {
                            var key = UrlKey(pair.Value);
                            if (key.Length > 0) openUrls.Add(key);
                        }
                        foreach (var pair in BrowserProbe.ReadAllTabUrlsForWindows(handles, 10, 8000))
                        {
                            foreach (var url in pair.Value)
                            {
                                var key = UrlKey(url);
                                if (key.Length > 0) openUrls.Add(key);
                            }
                        }
                    }
                    catch
                    {
                    }
                    var keyList = openUrls.OrderBy(k => k).Take(8).ToList();
                    logLines.Add("已打开的网页: " + openUrls.Count + " 个（恢复时不会重复打开）" +
                                 (keyList.Count > 0 ? "：" + string.Join("、", keyList) : ""));
                    logLines.Add("");
                }
            }

            int idx = 0;
            foreach (var item in layout.Items ?? new List<LayoutItem>())
            {
                idx++;
                string itemDesc = DescribeItem(item);
                logLines.Add("[" + idx + "] " + itemDesc);

                IntPtr hwnd = IntPtr.Zero;
                string failReason = null;

                if (EqualsIgnoreCase(item.Kind, "explorer"))
                {
                    hwnd = FindOrOpenExplorer(item.Path, explorerWindows, out failReason);
                }
                else if (EqualsIgnoreCase(item.Kind, "browser"))
                {
                    hwnd = layout.Quick
                        ? FindExistingBrowserForQuickRestore(item, topWindows, used, out failReason)
                        : FindOrOpenBrowser(item, topWindows, used, openUrls, out failReason);
                }
                else if (EqualsIgnoreCase(item.Kind, "app"))
                {
                    hwnd = FindOrOpenApp(item, topWindows, used, out failReason, progress);
                }
                else
                {
                    failReason = "未知类型: " + item.Kind;
                }

                if (hwnd == IntPtr.Zero)
                {
                    // 托盘常驻程序已在运行、没有可摆的窗口：只提示，不算失败
                    if (failReason != null && failReason.StartsWith("INFO:", StringComparison.Ordinal))
                    {
                        var note = failReason.Substring(5);
                        logLines.Add("    ○ " + note);
                        continue;
                    }

                    failed++;
                    var detail = itemDesc + " → " + (failReason ?? "未找到窗口");
                    failDetails.Add(detail);
                    logLines.Add("    ✗ 失败: " + (failReason ?? "未找到窗口"));
                    continue;
                }

                var target = WindowTools.GetTargetBounds(item, layout.Screens);
                if (WindowTools.MoveWindow(hwnd, target.X, target.Y, target.Width, target.Height))
                {
                    ok++;
                    used.Add(hwnd);
                    logLines.Add("    ✓ 已移动到 (" + target.X + "," + target.Y + ") " + target.Width + "x" + target.Height + "（窗口: " + GetWindowTitleSafe(hwnd) + "）");
                }
                else
                {
                    failed++;
                    var detail = itemDesc + " → 移动窗口失败";
                    failDetails.Add(detail);
                    logLines.Add("    ✗ 移动窗口失败");
                }
            }

            // 恢复完成后，把不属于这个布局的可见窗口最小化（布局用到的窗口和系统窗口不动）
            int minimized = 0;
            try
            {
                if (progress != null) progress("正在最小化无关窗口…");
                minimized = MinimizeUnrelatedWindows(layout, used, logLines);
            }
            catch (Exception ex)
            {
                logLines.Add("最小化无关窗口时出错: " + ex.Message);
            }

            logLines.Add("");
            logLines.Add("结果: 成功 " + ok + "，失败 " + failed +
                         (minimized > 0 ? "，最小化无关窗口 " + minimized + " 个" : ""));
            if (failDetails.Count > 0)
            {
                logLines.Add("失败详情:");
                foreach (var d in failDetails)
                {
                    logLines.Add("  - " + d);
                }
            }

            try
            {
                var logDir = Path.Combine(baseDir, "logs");
                Directory.CreateDirectory(logDir);
                var logPath = Path.Combine(logDir, "restore_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".log");
                File.WriteAllLines(logPath, logLines.ToArray(), Encoding.UTF8);
            }
            catch { }

            return new RestoreResult
            {
                Ok = ok,
                Failed = failed,
                Minimized = minimized,
                Message = (failed > 0
                    ? "已恢复 " + ok + "，失败 " + failed
                    : "已恢复窗口布局 " + ok)
                    + (minimized > 0 ? "，无关窗口已最小化 " + minimized + " 个" : ""),
                FailDetails = failDetails
            };
        }

        /// <summary>
        /// 恢复布局后把无关窗口最小化：窗口既没被本次恢复使用，进程又对不上布局里的任何一项
        /// （应用按进程名 / exe 路径 / AUMID 包族，浏览器按家族进程名），才最小化。
        /// 系统外壳窗口和本程序自己的窗口一律不动。
        /// </summary>
        private int MinimizeUnrelatedWindows(LayoutConfig layout, HashSet<IntPtr> used, List<string> logLines)
        {
            var currentPid = Process.GetCurrentProcess().Id;
            // --restore 命令行和常驻主程序是同一个 exe 的不同进程，按进程名排除才能都挡住
            var ownProcessName = Process.GetCurrentProcess().ProcessName;
            var appProcessNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var appExePaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var appAumids = new List<string>();
            var browserProcessNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            bool hasExplorerItem = false;
            bool hasStoreItem = false;

            foreach (var item in layout.Items ?? new List<LayoutItem>())
            {
                if (EqualsIgnoreCase(item.Kind, "explorer"))
                {
                    hasExplorerItem = true;
                    continue;
                }
                if (EqualsIgnoreCase(item.Kind, "browser"))
                {
                    if (!string.IsNullOrWhiteSpace(item.ProcessName)) browserProcessNames.Add(item.ProcessName);
                    var exe = ResolveBrowserExe(item.Browser, item.ProcessName);
                    if (!string.IsNullOrWhiteSpace(exe))
                    {
                        browserProcessNames.Add(exe.EndsWith(".exe", StringComparison.OrdinalIgnoreCase)
                            ? exe.Substring(0, exe.Length - 4)
                            : exe);
                    }
                    continue;
                }
                if (EqualsIgnoreCase(item.Kind, "app"))
                {
                    if (!string.IsNullOrWhiteSpace(item.ProcessName)) appProcessNames.Add(item.ProcessName);
                    if (!string.IsNullOrWhiteSpace(item.ExePath)) appExePaths.Add(FullPathTrim(item.ExePath));
                    if (AppLauncher.IsValidAumid(item.Aumid))
                    {
                        appAumids.Add(item.Aumid);
                        hasStoreItem = true;
                    }
                }
            }

            // 与保存时 IsIgnoredAppWindow 相同的系统噪声进程：布局不会保存它们，也不去最小化它们
            var systemProcesses = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "dwm", "sihost", "ShellExperienceHost", "StartMenuExperienceHost",
                "SearchHost", "TextInputHost", "SystemSettings", "RuntimeBroker",
                "LockApp", "SpeedBall", "msedgewebview2"
            };

            int minimized = 0;
            foreach (var w in WindowTools.GetTopLevelWindows())
            {
                if (used.Contains(w.Hwnd)) continue;
                if (w.ProcessId == currentPid) continue;
                if (EqualsIgnoreCase(w.ProcessName, ownProcessName)) continue;
                if (EqualsIgnoreCase(w.Title, "Program Manager")) continue;
                // 已经最小化的窗口不用处理：再最小化一次只会重复记日志，
                // 而且最小化状态下 GetWindowRect 是 160x28 假坐标，会让尺寸判断失真
                if (Native.IsIconic(w.Hwnd)) continue;
                // 小的浮动工具窗口（快速框选条、显卡悬浮层之类）不是任务窗口，不当作无关窗口处理
                if (IsSmallToolWindow(w.Hwnd, w.W, w.H)) continue;

                var pn = w.ProcessName ?? "";
                if (systemProcesses.Contains(pn))
                {
                    // 商店应用窗口托管在 ApplicationFrameHost 里：能对上布局里某个应用的包族就保留，
                    // 对不上就当作无关窗口最小化
                    if (EqualsIgnoreCase(pn, "ApplicationFrameHost") && hasStoreItem)
                    {
                        var aumid = AppLauncher.GetAumidForWindow(w.Hwnd);
                        if (!string.IsNullOrEmpty(aumid) && appAumids.Any(a => SamePackageFamily(a, aumid))) continue;
                    }
                    else
                    {
                        continue;
                    }
                }
                else if (EqualsIgnoreCase(pn, "explorer"))
                {
                    // explorer 既可能是布局要恢复的文件夹窗口，也承载着桌面外壳：
                    // 布局里有文件夹项就不动 explorer 的任何窗口，避免误伤
                    if (hasExplorerItem) continue;
                }
                else if (BrowserProbe.IsBrowserProcessName(pn))
                {
                    // 布局里包含这个浏览器的窗口就全部保留（同一浏览器的多个窗口无法按配置可靠区分）
                    if (browserProcessNames.Contains(pn)) continue;
                }
                else
                {
                    if (appProcessNames.Contains(pn)) continue;
                    if (appExePaths.Count > 0)
                    {
                        var exePath = WindowTools.GetProcessPath(w.ProcessId);
                        if (!string.IsNullOrWhiteSpace(exePath) && appExePaths.Contains(FullPathTrim(exePath))) continue;
                    }
                }

                // SW_MINIMIZE：只收起，不关闭，也不把别的窗口拉到前台
                if (Native.ShowWindowAsync(w.Hwnd, 6))
                {
                    minimized++;
                    logLines.Add("◇ 已最小化无关窗口: " + pn + " - " + w.Title);
                }
            }
            return minimized;
        }

        /// <summary>AUMID 的包族部分（"!" 之前）是否相同：同一包的不同入口窗口视为同一应用。</summary>
        private static bool SamePackageFamily(string a, string b)
        {
            var familyA = (a ?? "").Split('!')[0];
            var familyB = (b ?? "").Split('!')[0];
            return EqualsIgnoreCase(familyA, familyB);
        }

        /// <summary>
        /// 小尺寸且带 WS_EX_TOOLWINDOW 样式的浮动工具窗口（框选条、悬浮球、Overlay 等）：
        /// 不是用户摆布的任务窗口，最小化它们只会凭空收走浮层。大窗口即使标了工具样式
        /// （QQ 这类托盘程序的主面板可能如此）也照常参与无关窗口判定。
        /// </summary>
        private static bool IsSmallToolWindow(IntPtr hwnd, int width, int height)
        {
            try
            {
                if (width >= 400 && height >= 260) return false;
                int style = Native.GetWindowLong(hwnd, Native.GWL_EXSTYLE);
                return (style & Native.WS_EX_TOOLWINDOW) != 0;
            }
            catch { return false; }
        }

        private static string GetWindowTitleSafe(IntPtr hwnd)
        {
            try
            {
                if (hwnd == IntPtr.Zero) return "";
                var builder = new StringBuilder(256);
                if (Native.GetWindowText(hwnd, builder, builder.Capacity) <= 0) return "";
                return builder.ToString();
            }
            catch { return ""; }
        }

        private static string DescribeItem(LayoutItem item)
        {
            if (EqualsIgnoreCase(item.Kind, "explorer"))
            {
                return "资源管理器: " + item.Path;
            }
            if (EqualsIgnoreCase(item.Kind, "browser"))
            {
                var family = BrowserProbe.FamilyLabel(string.IsNullOrWhiteSpace(item.Browser) ? "" : item.Browser);
                var urls = item.UrlList;
                if (urls.Count == 0) return "浏览器窗口: " + family + "（未记录网页，仅窗口位置）";
                return "浏览器: " + (item.Browser ?? "") + " - " + urls[0];
            }
            if (EqualsIgnoreCase(item.Kind, "app"))
            {
                return "应用: " + (item.ProcessName ?? "") + " - " + (item.Title ?? "");
            }
            return item.Kind + ": " + (item.Title ?? "");
        }

        public void DeleteLayout(LayoutSummary summary)
        {
            if (summary == null || string.IsNullOrWhiteSpace(summary.Path)) return;
            if (File.Exists(summary.Path)) File.Delete(summary.Path);
        }

        public LayoutConfig GetLayout(LayoutSummary summary)
        {
            if (summary == null || string.IsNullOrWhiteSpace(summary.Path) || !File.Exists(summary.Path)) return null;
            return ReadLayout(summary.Path);
        }

        public HealthReport CheckHealth(LayoutSummary summary)
        {
            var report = new HealthReport { Issues = new List<HealthIssue>() };
            var layout = GetLayout(summary);
            if (layout == null)
            {
                report.Issues.Add(new HealthIssue { Level = "error", Message = "布局文件不存在或无法读取。" });
                return report;
            }

            var openWindows = WindowTools.GetTopLevelWindows();
            foreach (var item in layout.Items ?? new List<LayoutItem>())
            {
                if (EqualsIgnoreCase(item.Kind, "explorer") && !string.IsNullOrWhiteSpace(item.Path) && !Directory.Exists(item.Path))
                {
                    report.Issues.Add(new HealthIssue { Level = "error", Message = "文件夹不存在：" + item.Path });
                }
                else if (EqualsIgnoreCase(item.Kind, "app") && !AppLauncher.IsValidAumid(item.Aumid) && !string.IsNullOrWhiteSpace(item.ExePath) && !File.Exists(item.ExePath))
                {
                    var isOpen = openWindows.Any(w => EqualsIgnoreCase(w.ProcessName, item.ProcessName));
                    if (!isOpen)
                    {
                        report.Issues.Add(new HealthIssue { Level = "warning", Message = "软件路径失效：" + (item.Title ?? item.ProcessName ?? item.ExePath) });
                    }
                }
                else if (EqualsIgnoreCase(item.Kind, "browser") && !layout.Quick)
                {
                    if (string.IsNullOrWhiteSpace(item.Profile))
                    {
                        // 旧布局没有配置信息，按原来方式打开即可，不弹确认框打扰
                        report.Issues.Add(new HealthIssue
                        {
                            Level = "info",
                            Message = "旧布局未记录浏览器配置，会按当前默认配置打开：" + (item.Title ?? item.ProfileName ?? "")
                        });
                    }
                    else if (EqualsIgnoreCase(item.Browser, "bit") && BitBrowserApi.ListEnvironments().Count == 0)
                    {
                        report.Issues.Add(new HealthIssue
                        {
                            Level = "warning",
                            Message = "比特浏览器客户端没有运行，环境「" + (item.ProfileName ?? item.Profile) + "」可能打不开。"
                        });
                    }
                }
            }

            var savedCount = layout.Screens == null ? 0 : layout.Screens.Count;
            var currentCount = Screen.AllScreens.Length;
            if (savedCount > 0 && savedCount != currentCount)
            {
                report.Issues.Add(new HealthIssue { Level = "warning", Message = "保存时有 " + savedCount + " 台显示器，当前有 " + currentCount + " 台；窗口会自动适配。" });
            }
            return report;
        }

        public LayoutConfig RenameLayout(LayoutSummary summary, string newName)
        {
            if (summary == null || string.IsNullOrWhiteSpace(summary.Path) || !File.Exists(summary.Path))
            {
                throw new InvalidOperationException("先选择一个布局。");
            }

            var safeName = SafeName(newName);
            var newPath = GetLayoutPath(safeName);
            var oldPath = summary.Path;
            if (!EqualsIgnoreCase(oldPath, newPath) && File.Exists(newPath))
            {
                throw new InvalidOperationException("已经有同名布局。");
            }

            var layout = ReadLayout(oldPath);
            layout.Name = safeName;
            WriteLayout(newPath, layout);
            if (!EqualsIgnoreCase(oldPath, newPath) && File.Exists(oldPath))
            {
                File.Delete(oldPath);
            }
            return layout;
        }

        public void SaveLayout(string name, LayoutConfig layout)
        {
            if (layout == null) throw new InvalidOperationException("布局内容为空。");
            var safeName = SafeName(string.IsNullOrWhiteSpace(name) ? layout.Name : name);
            layout.Name = safeName;
            WriteLayout(GetLayoutPath(safeName), layout);
        }

        public string ExportLayoutJson(LayoutSummary summary)
        {
            if (summary == null || !File.Exists(summary.Path))
            {
                throw new InvalidOperationException("先选择一个布局。");
            }

            var exportRoot = System.IO.Path.Combine(baseDir, "exports");
            Directory.CreateDirectory(exportRoot);
            var safeName = SafeName(summary.Name);
            var stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
            var jsonPath = System.IO.Path.Combine(exportRoot, safeName + "-" + stamp + ".json");
            File.Copy(summary.Path, jsonPath, false);
            return jsonPath;
        }

        public LayoutConfig ImportLayoutJson(string sourcePath)
        {
            if (string.IsNullOrWhiteSpace(sourcePath) || !File.Exists(sourcePath))
            {
                throw new InvalidOperationException("没有找到要导入的布局文件。");
            }

            var imported = ReadLayout(sourcePath);
            var baseName = string.IsNullOrWhiteSpace(imported.Name)
                ? System.IO.Path.GetFileNameWithoutExtension(sourcePath)
                : imported.Name;
            var safeName = SafeName(baseName);
            var targetPath = GetUniqueLayoutPath(safeName, out safeName);
            imported.Name = safeName;
            if (string.IsNullOrWhiteSpace(imported.SavedAt))
            {
                imported.SavedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            }
            WriteLayout(targetPath, imported);
            return imported;
        }

        public string GetLayoutPath(string name)
        {
            return System.IO.Path.Combine(layoutDir, SafeName(name) + ".json");
        }

        private string GetUniqueLayoutPath(string name, out string finalName)
        {
            var baseName = SafeName(name);
            finalName = baseName;
            var path = GetLayoutPath(finalName);
            if (!File.Exists(path)) return path;

            for (int i = 2; i < 1000; i++)
            {
                finalName = baseName + "-" + i.ToString("00");
                path = GetLayoutPath(finalName);
                if (!File.Exists(path)) return path;
            }

            finalName = baseName + "-" + DateTime.Now.ToString("yyyyMMdd_HHmmss");
            return GetLayoutPath(finalName);
        }

        /// <summary>快速模式识别浏览器窗口：只看进程名，不做界面树探测（比特浏览器按进程名兜底）。</summary>
        private static bool IsQuickBrowserWindow(WindowInfo window)
        {
            if (window == null || string.IsNullOrWhiteSpace(window.Title)) return false;
            if (BrowserProbe.IsBrowserProcessName(window.ProcessName)) return true;
            return (window.ProcessName ?? "").IndexOf("bitbrowser", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static string QuickBrowserFamily(string processName)
        {
            if (EqualsIgnoreCase(processName, "msedge")) return "edge";
            if (EqualsIgnoreCase(processName, "chrome")) return "chrome";
            if (EqualsIgnoreCase(processName, "firefox")) return "firefox";
            if (EqualsIgnoreCase(processName, "iexplore")) return "ie";
            if ((processName ?? "").IndexOf("bitbrowser", StringComparison.OrdinalIgnoreCase) >= 0) return "bit";
            return "chromium";
        }

        private IntPtr FindOrOpenExplorer(string path, List<ExplorerInfo> existing, out string failReason)
        {
            failReason = null;
            if (string.IsNullOrWhiteSpace(path))
            {
                failReason = "路径为空";
                return IntPtr.Zero;
            }
            var target = FullPathTrim(path);
            var found = existing.FirstOrDefault(w => EqualsIgnoreCase(FullPathTrim(w.Path), target));
            if (found != null) return found.Hwnd;
            if (!Directory.Exists(path))
            {
                failReason = "文件夹不存在: " + path;
                return IntPtr.Zero;
            }

            try
            {
                Process.Start("explorer.exe", "\"" + path + "\"");
            }
            catch (Exception ex)
            {
                failReason = "启动资源管理器失败: " + ex.Message;
                return IntPtr.Zero;
            }

            var created = WaitFor(() =>
            {
                return WindowTools.GetExplorerWindows(WindowTools.GetTopLevelWindows(), true)
                    .FirstOrDefault(w => EqualsIgnoreCase(FullPathTrim(w.Path), target));
            }, 4500);
            if (created == null)
            {
                // 系统把文件夹打开重定向给第三方文件管理器（Arke / Files / Total Commander 等）时，
                // 弹出的窗口不属于 explorer.exe，Shell COM 永远枚举不到，等再久也没用。
                // 提示用户把该窗口按普通应用保存即可恢复。
                failReason = "等待资源管理器窗口超时（若系统用第三方文件管理器接管了文件夹打开，"
                    + "请把目标文件夹窗口当作普通应用重新保存布局）";
                return IntPtr.Zero;
            }
            return created.Hwnd;
        }

        /// <summary>快速模式恢复浏览器窗口：先找已打开的同类窗口（最小化的也算）；没有就开一个空白窗口再摆位置，绝不读取或跳转网页。</summary>
        private IntPtr FindExistingBrowserForQuickRestore(LayoutItem item, List<WindowInfo> existing, HashSet<IntPtr> used, out string failReason)
        {
            failReason = null;
            var family = string.IsNullOrWhiteSpace(item.Browser) ? "" : item.Browser;
            var processName = ResolveBrowserProcessName(family, item.ProcessName);
            if (string.IsNullOrWhiteSpace(processName) && !string.IsNullOrWhiteSpace(item.ExePath))
            {
                processName = System.IO.Path.GetFileNameWithoutExtension(item.ExePath);
            }
            processName = (processName ?? "").Trim();
            if (processName.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
            {
                processName = processName.Substring(0, processName.Length - 4);
            }

            var candidates = existing
                .Where(w => !used.Contains(w.Hwnd) &&
                            (w.IsMinimized || (w.W >= 120 && w.H >= 90)) &&
                            IsQuickSameBrowserProcess(w, family, processName))
                .OrderBy(w => w.IsMinimized ? 1 : 0)
                .ThenBy(w => w.X).ThenBy(w => w.Y)
                .ToList();
            if (candidates.Count > 0) return candidates[0].Hwnd;

            // 没有现成的窗口：用浏览器程序开一个新窗口（只开空白/新标签页，不带任何网址和配置参数）
            var exe = item.ExePath;
            if (string.IsNullOrWhiteSpace(exe) || !File.Exists(exe))
            {
                exe = ResolveBrowserExe(family, processName);
            }
            if (string.IsNullOrWhiteSpace(exe) || !File.Exists(exe))
            {
                failReason = "没有找到已打开的 " + BrowserProbe.FamilyLabel(family) + " 窗口，也找不到浏览器程序";
                return IntPtr.Zero;
            }

            var before = new HashSet<IntPtr>(existing.Select(w => w.Hwnd));
            try
            {
                var args = "";
                if (EqualsIgnoreCase(family, "edge") || EqualsIgnoreCase(family, "chrome") ||
                    EqualsIgnoreCase(family, "chromium") || EqualsIgnoreCase(family, "brave") ||
                    EqualsIgnoreCase(family, "vivaldi") || EqualsIgnoreCase(family, "opera"))
                {
                    args = "--new-window";
                }
                else if (EqualsIgnoreCase(family, "firefox"))
                {
                    args = "-new-window";
                }
                Process.Start(new ProcessStartInfo
                {
                    FileName = exe,
                    Arguments = args,
                    UseShellExecute = false
                });
            }
            catch (Exception ex)
            {
                failReason = "启动 " + BrowserProbe.FamilyLabel(family) + " 失败: " + ex.Message;
                return IntPtr.Zero;
            }

            var created = WaitFor(() =>
            {
                var all = WindowTools.GetTopLevelWindows();
                return all.FirstOrDefault(w => !before.Contains(w.Hwnd) && !used.Contains(w.Hwnd) &&
                                               (w.IsMinimized || (w.W >= 120 && w.H >= 90)) &&
                                               IsQuickSameBrowserProcess(w, family, processName));
            }, 8000);
            if (created == null)
            {
                failReason = "等待 " + BrowserProbe.FamilyLabel(family) + " 窗口打开超时";
                return IntPtr.Zero;
            }
            return created.Hwnd;
        }

        private static bool IsQuickSameBrowserProcess(WindowInfo window, string family, string processName)
        {
            if (window == null || string.IsNullOrWhiteSpace(window.ProcessName)) return false;
            if (!string.IsNullOrWhiteSpace(processName) && EqualsIgnoreCase(window.ProcessName, processName)) return true;
            // 兜底：条目里没写进程名时按浏览器系列判断
            if (EqualsIgnoreCase(family, "edge")) return EqualsIgnoreCase(window.ProcessName, "msedge");
            if (EqualsIgnoreCase(family, "chrome")) return EqualsIgnoreCase(window.ProcessName, "chrome");
            if (EqualsIgnoreCase(family, "firefox")) return EqualsIgnoreCase(window.ProcessName, "firefox");
            return false;
        }

        private IntPtr FindOrOpenBrowser(LayoutItem item, List<WindowInfo> existing, HashSet<IntPtr> used, HashSet<string> openUrls, out string failReason)
        {
            failReason = null;
            var family = string.IsNullOrWhiteSpace(item.Browser) ? "other" : item.Browser;
            var processName = ResolveBrowserProcessName(family, item.ProcessName);
            if (string.IsNullOrWhiteSpace(item.ProcessName) && !string.IsNullOrWhiteSpace(item.ExePath))
            {
                processName = System.IO.Path.GetFileNameWithoutExtension(item.ExePath);
            }
            var allUrls = item.UrlList;

            // 已经开着的不再打开，只补真正缺的那几个
            var urls = new List<string>();
            foreach (var u in allUrls)
            {
                var key = UrlKey(u);
                if (key.Length > 0 && openUrls != null && openUrls.Contains(key)) continue;
                urls.Add(u);
            }
            var profile = (item.Profile ?? "").Trim();
            var keyword = string.IsNullOrWhiteSpace(item.TitleKeyword) ? (item.Title ?? "") : item.TitleKeyword;
            var label = BrowserProbe.FamilyLabel(family) + (string.IsNullOrWhiteSpace(item.ProfileName) ? (string.IsNullOrWhiteSpace(profile) ? "" : " / " + profile) : " / " + item.ProfileName);

            // 1) 先复用“同一个用户配置”已经打开的窗口，避免开重
            var candidates = existing
                .Where(w => !used.Contains(w.Hwnd) && IsSameBrowserFamily(w, family, processName))
                .OrderBy(w => w.IsMinimized ? 1 : 0)
                .ThenBy(w => w.X).ThenBy(w => w.Y)
                .ToList();

            WindowInfo found = null;
            var itemDir = (item.UserDataDir ?? "").Trim().TrimEnd('\\', '/');
            var expectCustomDir = !string.IsNullOrWhiteSpace(itemDir) && !BrowserProbe.IsStandardUserDataDir(itemDir, family);
            var profileName = (item.ProfileName ?? "").Trim();

            // 先按“配置显示名”复用（Chrome 运行时最可靠的判据）
            if (!string.IsNullOrWhiteSpace(profileName))
            {
                foreach (var candidate in candidates)
                {
                    var info = BrowserProbe.Probe(candidate.ProcessId, candidate.ExePath, candidate.Title, candidate.Hwnd);
                    if (info == null) continue;
                    if (!string.IsNullOrWhiteSpace(info.ProfileName) && BrowserProbe.NamesCompatible(info.ProfileName, profileName))
                    {
                        if (expectCustomDir)
                        {
                            var candidateDir = (info.UserDataDir ?? "").Trim().TrimEnd('\\', '/');
                            if (!string.Equals(candidateDir, itemDir, StringComparison.OrdinalIgnoreCase)) continue;
                        }
                        found = candidate;
                        break;
                    }
                }
            }

            // 再按配置目录匹配（浏览器冷启动时命令行带 --profile-directory 的场景）
            if (found == null && !string.IsNullOrWhiteSpace(profile))
            {
                foreach (var candidate in candidates)
                {
                    var info = BrowserProbe.Probe(candidate.ProcessId, candidate.ExePath, candidate.Title, candidate.Hwnd);
                    if (info == null) continue;
                    if (!string.Equals((info.Profile ?? "").Trim(), profile, StringComparison.OrdinalIgnoreCase)) continue;
                    if (expectCustomDir)
                    {
                        var candidateDir = (info.UserDataDir ?? "").Trim().TrimEnd('\\', '/');
                        if (!string.Equals(candidateDir, itemDir, StringComparison.OrdinalIgnoreCase)) continue;
                    }
                    found = candidate;
                    break;
                }
            }

            // 标题/域名兜底只给“没有写明配置”的条目用：写明了配置却去抢别的窗口，
            // 会把别的配置的窗口挪走，比新开一个正确配置的窗口糟糕得多
            if (found == null && candidates.Count > 0 &&
                string.IsNullOrWhiteSpace(profile) && string.IsNullOrWhiteSpace(profileName))
            {
                var domain = GetDomain(urls.Count > 0 ? urls[0] : item.Url);
                found = candidates.FirstOrDefault(w =>
                {
                    // 已经识别出别的配置的窗口不能抢，否则多开时会张冠李戴
                    var info = BrowserProbe.Probe(w.ProcessId, w.ExePath, w.Title, w.Hwnd);
                    if (info != null && (!string.IsNullOrWhiteSpace(info.Profile) || !string.IsNullOrWhiteSpace(info.ProfileName))) return false;
                    return (!string.IsNullOrWhiteSpace(keyword) && ContainsIgnoreCase(w.Title, keyword)) ||
                           (!string.IsNullOrWhiteSpace(domain) && ContainsIgnoreCase(w.Title, domain));
                });
            }

            if (found != null)
            {
                // 复用窗口时，这个窗口里“所有标签页”的网址都算已经打开，不只是当前显示的那一页。
                // 否则保存的网址正好开在后台标签里时，会被当成没开过而重复开一遍。
                var windowKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var openedKey = UrlKey(BrowserProbe.ReadActiveUrl(found.Hwnd));
                if (openedKey.Length > 0) windowKeys.Add(openedKey);
                try
                {
                    foreach (var tabUrl in BrowserProbe.ReadAllTabUrls(found.Hwnd, 20, 6000))
                    {
                        var tabKey = UrlKey(tabUrl);
                        if (tabKey.Length > 0) windowKeys.Add(tabKey);
                    }
                }
                catch { }
                var pending = urls
                    .Where(u => !windowKeys.Contains(UrlKey(u)))
                    .ToList();
                if (pending.Count > 0)
                {
                    OpenBrowserTabs(family, item, found.Hwnd, pending);
                    if (openUrls != null)
                    {
                        foreach (var u in pending) openUrls.Add(UrlKey(u));
                    }
                }
                return found.Hwnd;
            }

            // 网址全都已经开着、又没有对应配置的窗口：不用再开新窗口
            if (allUrls.Count > 0 && urls.Count == 0)
            {
                failReason = "INFO:这 " + allUrls.Count + " 个网页已经在其它窗口打开，跳过";
                return IntPtr.Zero;
            }

            // 2) 打开新窗口
            var before = new HashSet<IntPtr>(existing
                .Where(w => IsSameBrowserFamily(w, family, processName))
                .Select(w => w.Hwnd));

            if (!LaunchBrowserWindow(family, item, urls, out failReason))
            {
                return IntPtr.Zero;
            }

            var created = WaitFor(() =>
            {
                var latest = WindowTools.GetTopLevelWindows();
                var fresh = latest
                    .Where(w => !before.Contains(w.Hwnd) && !used.Contains(w.Hwnd) && IsSameBrowserFamily(w, family, processName))
                    .OrderBy(w => w.X).ThenBy(w => w.Y)
                    .FirstOrDefault();
                if (fresh != null) return fresh;
                // 新窗口没等到时的兜底：排除本来就在的窗口，且带配置的条目
                // 只认“配置对得上”的窗口，避免把别的配置的窗口挪走
                return latest
                    .Where(w => !before.Contains(w.Hwnd) && !used.Contains(w.Hwnd) && IsSameBrowserFamily(w, family, processName))
                    .Where(w =>
                    {
                        if (string.IsNullOrWhiteSpace(profile) && string.IsNullOrWhiteSpace(profileName)) return true;
                        var info = BrowserProbe.Probe(w.ProcessId, w.ExePath, w.Title, w.Hwnd);
                        if (info == null) return false;
                        if (!string.IsNullOrWhiteSpace(profile) &&
                            string.Equals((info.Profile ?? "").Trim(), profile, StringComparison.OrdinalIgnoreCase)) return true;
                        if (!string.IsNullOrWhiteSpace(profileName) && !string.IsNullOrWhiteSpace(info.ProfileName) &&
                            BrowserProbe.NamesCompatible(info.ProfileName, profileName)) return true;
                        return false;
                    })
                    .Where(w => string.IsNullOrWhiteSpace(keyword) || ContainsIgnoreCase(w.Title, keyword))
                    .OrderBy(w => w.X).ThenBy(w => w.Y)
                    .FirstOrDefault();
            }, 10000);

            if (created == null)
            {
                failReason = "等待浏览器窗口超时（" + label + "）";
                return IntPtr.Zero;
            }

            // 比特浏览器环境打开后只带一个空白/上次页面：第一个网址用当前页，其余开新标签，不能互相顶掉
            if (string.Equals(family, "bit", StringComparison.OrdinalIgnoreCase) && urls.Count > 0)
            {
                Thread.Sleep(600);
                var firstBit = true;
                foreach (var url in urls)
                {
                    Native.NavigateInWindow(created.Hwnd, url, !firstBit);
                    firstBit = false;
                }
            }
            return created.Hwnd;
        }

        private static string ResolveBrowserProcessName(string family, string fallback)
        {
            if (EqualsIgnoreCase(family, "edge")) return "msedge";
            if (EqualsIgnoreCase(family, "chrome")) return "chrome";
            return string.IsNullOrWhiteSpace(fallback) ? (family ?? "") : fallback;
        }

        private static bool IsSameBrowserFamily(WindowInfo window, string family, string processName)
        {
            if (window == null) return false;
            if (EqualsIgnoreCase(family, "bit"))
            {
                var info = BrowserProbe.Probe(window.ProcessId, window.ExePath, window.Title, window.Hwnd);
                return info != null && EqualsIgnoreCase(info.Family, "bit");
            }
            return EqualsIgnoreCase(window.ProcessName, processName);
        }

        private static string ResolveBrowserExe(string family, string processName)
        {
            if (EqualsIgnoreCase(family, "edge")) return "msedge.exe";
            if (EqualsIgnoreCase(family, "chrome")) return "chrome.exe";
            if (!string.IsNullOrWhiteSpace(processName) && !processName.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
            {
                return processName + ".exe";
            }
            return processName;
        }

        /// <summary>组装“用哪个用户配置打开”的命令行参数：多开浏览器靠 user-data-dir 区分实例。</summary>
        private static string BrowserProfileArgs(LayoutItem item, string family)
        {
            var builder = new StringBuilder();
            var userDataDir = item.UserDataDir;
            if (!string.IsNullOrWhiteSpace(userDataDir) && !BrowserProbe.IsStandardUserDataDir(userDataDir, family))
            {
                builder.Append("--user-data-dir=").Append(Quote(userDataDir)).Append(' ');
            }
            var profile = (item.Profile ?? "").Trim();
            // 旧布局或界面树识别只留下配置名时，按名反查配置目录，否则会打开到默认配置上
            if (string.IsNullOrWhiteSpace(profile) && !string.IsNullOrWhiteSpace(item.ProfileName))
            {
                profile = ChromeProfiles.FindDirectory(family, item.ProfileName, "").Trim();
            }
            if (!string.IsNullOrWhiteSpace(profile))
            {
                builder.Append("--profile-directory=").Append(Quote(profile)).Append(' ');
            }
            return builder.ToString();
        }

        private bool LaunchBrowserWindow(string family, LayoutItem item, List<string> urls, out string failReason)
        {
            failReason = null;
            var profile = (item.Profile ?? "").Trim();
            var exe = item.ExePath;
            if (string.IsNullOrWhiteSpace(exe) || !File.Exists(exe))
            {
                exe = ResolveBrowserExe(family, item.ProcessName);
            }

            if (EqualsIgnoreCase(family, "bit"))
            {
                string apiError = null;
                if (!string.IsNullOrWhiteSpace(profile) && BitBrowserApi.OpenEnvironment(profile, out apiError))
                {
                    return true;
                }

                if (!string.IsNullOrWhiteSpace(item.LaunchArgs) && !string.IsNullOrWhiteSpace(exe) && File.Exists(exe))
                {
                    try
                    {
                        Process.Start(exe, item.LaunchArgs);
                        return true;
                    }
                    catch (Exception ex)
                    {
                        failReason = "比特浏览器环境启动失败: " + ex.Message;
                        return false;
                    }
                }

                failReason = "比特浏览器没有运行，无法打开环境「" +
                             (string.IsNullOrWhiteSpace(item.ProfileName) ? (profile.Length > 0 ? profile : "未知") : item.ProfileName) +
                             "」" + (string.IsNullOrWhiteSpace(apiError) ? "" : "（" + apiError + "）");
                return false;
            }

            if (string.IsNullOrWhiteSpace(exe))
            {
                failReason = "找不到浏览器程序";
                return false;
            }

            var firstUrl = urls.Count > 0 ? urls[0] : null;
            var profileArgs = BrowserProfileArgs(item, family);
            var args = new StringBuilder();
            args.Append(profileArgs);
            args.Append("--new-window");
            if (!string.IsNullOrWhiteSpace(firstUrl))
            {
                args.Append(' ').Append(Quote(firstUrl));
            }

            try
            {
                Process.Start(exe, args.ToString());
            }
            catch (Exception ex)
            {
                failReason = "启动浏览器失败: " + ex.Message;
                return false;
            }

            if (urls.Count > 1)
            {
                Thread.Sleep(800);
                for (int i = 1; i < urls.Count; i++)
                {
                    try
                    {
                        var tabArgs = profileArgs + Quote(urls[i]);
                        Process.Start(exe, tabArgs);
                    }
                    catch
                    {
                    }
                    Thread.Sleep(250);
                }
            }
            return true;
        }

        private static void OpenBrowserTabs(string family, LayoutItem item, IntPtr hwnd, List<string> urls)
        {
            if (EqualsIgnoreCase(family, "bit"))
            {
                // 第一个网址用当前页打开，其余开新标签；逐个在当前页输入会把前面的顶掉
                var firstBit = true;
                foreach (var url in urls)
                {
                    Native.NavigateInWindow(hwnd, url, !firstBit);
                    firstBit = false;
                }
                return;
            }

            var exe = item.ExePath;
            if (string.IsNullOrWhiteSpace(exe) || !File.Exists(exe))
            {
                exe = ResolveBrowserExe(family, item.ProcessName);
            }
            if (string.IsNullOrWhiteSpace(exe)) return;

            var profileArgs = BrowserProfileArgs(item, family);
            foreach (var url in urls)
            {
                try
                {
                    Process.Start(exe, profileArgs + Quote(url));
                }
                catch
                {
                }
                Thread.Sleep(300);
            }
        }

        private IntPtr FindOrOpenApp(LayoutItem item, List<WindowInfo> existing, HashSet<IntPtr> used, out string failReason, Action<string> progress = null)
        {
            failReason = null;
            var processName = NormalizeProcessName(item.ProcessName);
            var exePath = FullPathTrim(item.ExePath);
            var keyword = string.IsNullOrWhiteSpace(item.TitleKeyword) ? item.Title : item.TitleKeyword;
            // 只有真正的 Store / MSIX 打包应用（exe 在 WindowsApps 下）才用 AUMID 激活；
            // 普通桌面程序（包括 QQ、滴答清单这类自己设置了 AppUserModelID 的 Electron 应用）仍按 exe 启动，
            // AUMID 只拿来匹配窗口，避免把它们误当成商店应用去激活而“有时有效、有时没效果”。
            var packaged = AppLauncher.RequiresPackagedActivation(item);
            var aumids = AppLauncher.ResolveAumidCandidates(item);

            var found = FindBestAppWindow(existing, processName, exePath, keyword, used, null, aumids, item.W, item.H);
            if (found != null) return found.Hwnd;

            if (string.IsNullOrWhiteSpace(processName) && string.IsNullOrWhiteSpace(exePath) && aumids.Count == 0)
            {
                failReason = "进程名和路径都为空，无法定位";
                return IntPtr.Zero;
            }

            bool hasExe = !string.IsNullOrWhiteSpace(item.ExePath) && File.Exists(item.ExePath);
            bool isObsidian = AppLauncher.IsObsidianApp(exePath, processName);

            var before = new HashSet<IntPtr>(existing
                .Where(w => IsSameAppWindow(w, processName, exePath) || MatchesAumid(w, aumids))
                .Select(w => w.Hwnd));

            var runningProcesses = GetProcessesByNameSafe(processName);
            bool processRunning = runningProcesses.Length > 0;

            // 程序已经在跑：先按进程 ID 找它的可见窗口（比 Process.MainWindowHandle 可靠，Electron / 多进程应用也能找到）。
            if (processRunning && !packaged && !isObsidian)
            {
                foreach (var proc in runningProcesses)
                {
                    var handle = FindVisibleWindowForProcess(GetProcessIdSafe(proc), used, before);
                    if (handle != IntPtr.Zero) return handle;
                }

                // 程序有可见窗口，但都已经分配给了布局里更靠前的同名项：布局里的窗口比实际多，不必再启动
                bool anyVisible = false;
                foreach (var proc in runningProcesses)
                {
                    if (FindVisibleWindowForProcess(GetProcessIdSafe(proc), null, null) != IntPtr.Zero)
                    {
                        anyVisible = true;
                        break;
                    }
                }
                if (anyVisible)
                {
                    failReason = "INFO:程序已在运行，但没有更多可摆放的窗口";
                    return IntPtr.Zero;
                }
                // 完全没有可见窗口（后台 / 托盘运行）：优先调用应用自己的托盘图标唤起。
                // QQ、微信这类自绘窗口被直接 ShowWindow 后内部状态不同步（内容点不动、拖不动），
                // 走它们自己的托盘唤起路径才能得到完全正常的窗口。
                if (TrayIconInvoker.TryInvoke(processName, item.Title, () =>
                {
                    foreach (var proc in runningProcesses)
                    {
                        var h = FindVisibleWindowForProcess(GetProcessIdSafe(proc), used, before);
                        if (h != IntPtr.Zero) return h;
                    }
                    return IntPtr.Zero;
                }))
                {
                    var revivedObj = WaitFor<object>(() =>
                    {
                        var latest = WindowTools.GetTopLevelWindows();
                        var win = FindBestAppWindow(latest, processName, exePath, keyword, used, before, aumids, item.W, item.H);
                        if (win != null) return win.Hwnd;
                        foreach (var proc in runningProcesses)
                        {
                            var h = FindVisibleWindowForProcess(GetProcessIdSafe(proc), used, before);
                            if (h != IntPtr.Zero) return h;
                        }
                        return null;
                    }, 8000, true, progress, "正在通过托盘唤出 " + (item.Title ?? processName ?? "应用") + "…");
                    if (revivedObj is IntPtr && (IntPtr)revivedObj != IntPtr.Zero)
                    {
                        return (IntPtr)revivedObj;
                    }
                }

                // 托盘里找不到图标（图标被禁用 / 系统差异）：回退为显示被隐藏的主窗口。
                // 找不到就不动它——不要重新启动 exe，QQ 这类允许多开的程序会直接再开一个实例（托盘里出现第二个图标）
                var hiddenMain = FindHiddenMainWindowForProcesses(runningProcesses, used, before, keyword);
                if (hiddenMain != IntPtr.Zero)
                {
                    ReviveWindowToFront(hiddenMain);
                    for (int i = 0; i < 10; i++)
                    {
                        Thread.Sleep(100);
                        if (Native.IsWindowVisible(hiddenMain)) return hiddenMain;
                    }
                }
                failReason = "INFO:程序已在后台运行，但没有可显示的窗口（托盘运行）；请先从托盘图标打开它（" + (item.Title ?? processName ?? "") + "）";
                return IntPtr.Zero;
            }

            bool launched = false;
            string launchError = null;
            var displayName = !string.IsNullOrWhiteSpace(item.Title)
                ? item.Title
                : (!string.IsNullOrWhiteSpace(processName) ? processName : Path.GetFileNameWithoutExtension(item.ExePath ?? ""));
            if (string.IsNullOrEmpty(displayName)) displayName = "应用";
            if (displayName.Length > 24) displayName = displayName.Substring(0, 24) + "…";
            if (progress != null) progress("正在启动：" + displayName + "…");

            // 1) Obsidian：带仓库链接启动，直接开 exe 只会弹仓库选择器
            if (isObsidian)
            {
                var uri = AppLauncher.ResolveObsidianLaunchUri(item);
                if (!string.IsNullOrWhiteSpace(uri) && AppLauncher.LaunchObsidianWithUri(uri, item.ExePath, out launchError))
                {
                    launched = true;
                }
            }

            // 2) Microsoft Store / UWP 应用：AUMID + COM 激活，失败再用 shell:AppsFolder 兜底
            if (!launched && packaged)
            {
                string packagedError;
                launched = AppLauncher.LaunchPackagedAppForItem(item, out packagedError);
                if (!launched) launchError = packagedError;
            }

            // 3) 普通桌面程序：按 exe 启动（带工作目录与已记录的启动参数）。
            //    程序已经在后台运行时也照样启动一次：单实例程序（QQ、微信、滴答清单等）会把后台/托盘的窗口唤到前台，
            //    允许多实例的程序则会直接打开一个新窗口。
            if (!launched && hasExe && !packaged)
            {
                try
                {
                    var psi = new ProcessStartInfo
                    {
                        FileName = item.ExePath,
                        UseShellExecute = true
                    };
                    var dir = Path.GetDirectoryName(item.ExePath);
                    if (!string.IsNullOrWhiteSpace(dir) && Directory.Exists(dir)) psi.WorkingDirectory = dir;
                    if (!string.IsNullOrWhiteSpace(item.LaunchArgs)) psi.Arguments = item.LaunchArgs;
                    Process.Start(psi);
                    launched = true;
                }
                catch (Exception ex)
                {
                    launchError = ex.Message;
                }
            }

            // 4) 兜底：没有 exe 路径（旧布局或读不到路径）但带 AUMID 时，仍用 AUMID 激活
            if (!launched && !packaged && aumids.Count > 0)
            {
                string aumidError;
                if (AppLauncher.LaunchPackagedAppForItem(item, out aumidError)) launched = true;
                else if (launchError == null) launchError = aumidError;
            }

            if (!launched)
            {
                // exe 启动不了（路径失效 / 没记 exe）：程序在后台跑的话，直接把被隐藏的主窗口显示出来
                var hidden = FindHiddenMainWindowForProcesses(runningProcesses, used, before, keyword);
                if (hidden != IntPtr.Zero)
                {
                    ReviveWindowToFront(hidden);
                    return hidden;
                }

                failReason = processRunning
                    ? "INFO:程序已在后台运行，但没有可显示的窗口，也无法重新启动（" + (item.ExePath ?? (processName ?? "(空)")) + "）"
                    : "无法启动程序: " + (item.ExePath ?? (processName ?? "(空)")) +
                      (launchError != null ? " (" + launchError + ")" : "");
                return IntPtr.Zero;
            }

            int waitTimeout = AppLauncher.LaunchWaitTimeoutMs(item, exePath, packaged);
            var created = WaitFor(() =>
            {
                var latest = WindowTools.GetTopLevelWindows();
                var fresh = FindBestAppWindow(latest, processName, exePath, keyword, used, before, aumids, item.W, item.H);
                if (fresh != null) return fresh;
                return FindBestAppWindow(latest, processName, exePath, "", used, before, aumids, item.W, item.H);
            }, waitTimeout, true, progress, "仍在等待 " + displayName + " 窗口打开…");

            if (created == null)
            {
                // 有些程序二次启动只是把后台隐藏的主窗口显示出来，窗口可能还没标题：最后按进程找一次隐藏窗口并显示
                var latestProcesses = string.IsNullOrWhiteSpace(processName) ? new Process[0] : GetProcessesByNameSafe(processName);
                var hidden = FindHiddenMainWindowForProcesses(latestProcesses, used, before, keyword);
                if (hidden != IntPtr.Zero)
                {
                    ReviveWindowToFront(hidden);
                    return hidden;
                }

                failReason = packaged
                    ? "等待应用窗口超时（AUMID=" + (aumids.Count > 0 ? aumids[0] : (item.Aumid ?? "?")) + "）"
                    : "等待程序窗口超时 (进程=" + (processName ?? "?") + ")";
                return IntPtr.Zero;
            }
            return created.Hwnd;
        }

        private static IntPtr GetMainWindowHandleSafe(Process p)
        {
            try { return p.MainWindowHandle; }
            catch { return IntPtr.Zero; }
        }

        private static string NormalizeProcessName(string name)
        {
            name = (name ?? "").Trim();
            if (name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase)) name = name.Substring(0, name.Length - 4);
            return name;
        }

        private static Process[] GetProcessesByNameSafe(string processName)
        {
            if (string.IsNullOrWhiteSpace(processName)) return new Process[0];
            try { return Process.GetProcessesByName(processName); }
            catch { return new Process[0]; }
        }

        private static int GetProcessIdSafe(Process p)
        {
            try { return p.Id; }
            catch { return 0; }
        }

        /// <summary>按进程 ID 找可见顶层窗口（比 Process.MainWindowHandle 可靠，Electron / 多进程应用也能找到）。</summary>
        private static IntPtr FindVisibleWindowForProcess(int processId, HashSet<IntPtr> used, HashSet<IntPtr> exclude)
        {
            if (processId <= 0) return IntPtr.Zero;
            IntPtr found = IntPtr.Zero;
            Native.EnumWindows((hWnd, lParam) =>
            {
                uint pid;
                Native.GetWindowThreadProcessId(hWnd, out pid);
                if ((int)pid != processId) return true;
                if (!Native.IsWindowVisible(hWnd)) return true;
                if (used != null && used.Contains(hWnd)) return true;
                if (exclude != null && exclude.Contains(hWnd)) return true;
                bool iconic = Native.IsIconic(hWnd);
                Native.RECT rect;
                if (!Native.GetWindowRect(hWnd, out rect)) return true;
                if (!iconic && (rect.Right - rect.Left < 80 || rect.Bottom - rect.Top < 60)) return true;
                found = hWnd;
                return false;
            }, IntPtr.Zero);
            return found;
        }

        /// <summary>把从托盘 / 后台唤醒的窗口真正带到前台。
        /// 只调用 ShowWindow 不激活时，窗口会留在当前前台窗口的下面（看起来显示了，鼠标点击却全部落在别的窗口上）。</summary>
        private static void ReviveWindowToFront(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return;
            try { Native.ShowWindowAsync(hwnd, 9); } catch { }
            try { Native.SetWindowPos(hwnd, Native.HWND_TOP, 0, 0, 0, 0, Native.SWP_NOSIZE | Native.SWP_NOMOVE | Native.SWP_SHOWWINDOW); } catch { }
            try { Native.ForcePopupForeground(hwnd); } catch { }
            // 应用从托盘被外部显示后内部状态机不同步（微信实测：内容能点但拖不动），
            // 走一遍它自己的最小化→还原让状态机复位，再重新置顶激活。
            try
            {
                Native.PostMessage(hwnd, 0x0112, (IntPtr)0xF020, IntPtr.Zero); // WM_SYSCOMMAND / SC_MINIMIZE
                Thread.Sleep(250);
                Native.PostMessage(hwnd, 0x0112, (IntPtr)0xF120, IntPtr.Zero); // WM_SYSCOMMAND / SC_RESTORE
                Thread.Sleep(250);
                Native.SetWindowPos(hwnd, Native.HWND_TOP, 0, 0, 0, 0, Native.SWP_NOSIZE | Native.SWP_NOMOVE | Native.SWP_SHOWWINDOW);
                Native.ForcePopupForeground(hwnd);
            }
            catch { }
        }

        /// <summary>找进程被隐藏起来的主窗口（后台 / 托盘运行），恢复时把它重新显示出来。</summary>
        private static IntPtr FindHiddenMainWindowForProcesses(Process[] processes, HashSet<IntPtr> used, HashSet<IntPtr> exclude, string keyword = null)
        {
            if (processes == null || processes.Length == 0) return IntPtr.Zero;
            var ids = new HashSet<int>();
            foreach (var p in processes)
            {
                var id = GetProcessIdSafe(p);
                if (id > 0) ids.Add(id);
            }
            if (ids.Count == 0) return IntPtr.Zero;

            // 优先级：标题包含保存时的关键字 > 有标题的隐藏窗口 > 面积最大的隐藏窗口（无标题时的后备）。
            // 不按 WS_EX_TOOLWINDOW 过滤：QQ 这类托盘程序的主面板可能被标成工具窗口。
            return FindHiddenWindowCore(ids, used, exclude, keyword);
        }

        private static IntPtr FindHiddenWindowCore(HashSet<int> ids, HashSet<IntPtr> used, HashSet<IntPtr> exclude, string keyword)
        {
            IntPtr bestKeyword = IntPtr.Zero, bestTitled = IntPtr.Zero, bestAny = IntPtr.Zero;
            long bestKeywordArea = 0, bestTitledArea = 0, bestAnyArea = 0;
            Native.EnumWindows((hWnd, lParam) =>
            {
                uint pid;
                Native.GetWindowThreadProcessId(hWnd, out pid);
                if (!ids.Contains((int)pid)) return true;
                if (Native.IsWindowVisible(hWnd)) return true;
                if (used != null && used.Contains(hWnd)) return true;
                if (exclude != null && exclude.Contains(hWnd)) return true;
                if (Native.GetWindow(hWnd, Native.GW_OWNER) != IntPtr.Zero) return true;

                var normal = WindowTools.GetNormalPlacement(hWnd);
                long w = normal.Width, h = normal.Height;
                if (w <= 0 || h <= 0)
                {
                    Native.RECT rect2;
                    if (!Native.GetWindowRect(hWnd, out rect2)) return true;
                    w = rect2.Right - rect2.Left;
                    h = rect2.Bottom - rect2.Top;
                }
                if (w < 100 || h < 80) return true;
                long area = w * h;

                var title = GetWindowTitleSafe(hWnd);
                if (!string.IsNullOrWhiteSpace(keyword) && title.IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0 && area > bestKeywordArea)
                {
                    bestKeywordArea = area;
                    bestKeyword = hWnd;
                }
                if (!string.IsNullOrWhiteSpace(title) && area > bestTitledArea)
                {
                    bestTitledArea = area;
                    bestTitled = hWnd;
                }
                if (area > bestAnyArea)
                {
                    bestAnyArea = area;
                    bestAny = hWnd;
                }
                return true;
            }, IntPtr.Zero);

            if (bestKeyword != IntPtr.Zero) return bestKeyword;
            if (bestTitled != IntPtr.Zero) return bestTitled;
            return bestAny;
        }

        private static string GetUwpAppUserModelId(string exePath, string processName)
        {
            var path = exePath ?? "";
            var idx = path.IndexOf("\\WindowsApps\\", StringComparison.OrdinalIgnoreCase);
            if (idx < 0) return processName ?? "";

            var after = path.Substring(idx + "\\WindowsApps\\".Length);
            var parts = after.Split('\\');
            if (parts.Length >= 2)
            {
                var pkgName = parts[0];
                var underscoreIdx = pkgName.IndexOf('_');
                if (underscoreIdx > 0)
                {
                    var pubPart = pkgName.Substring(underscoreIdx + 1);
                    var nextUnderscore = pubPart.IndexOf('_');
                    if (nextUnderscore > 0)
                    {
                        var publisher = pubPart.Substring(nextUnderscore + 1);
                        return pkgName.Substring(0, underscoreIdx) + "_" + publisher + "!" +
                               (processName ?? "App");
                    }
                }
            }
            return processName ?? "";
        }

        private static WindowInfo FindBestAppWindow(List<WindowInfo> windows, string processName, string exePath, string keyword, HashSet<IntPtr> used, HashSet<IntPtr> exclude, List<string> expectedAumids = null, int targetW = 0, int targetH = 0)
        {
            var candidates = windows
                .Where(w => !used.Contains(w.Hwnd))
                .Where(w => exclude == null || !exclude.Contains(w.Hwnd))
                .Where(w => IsSameAppWindow(w, processName, exePath) || MatchesAumid(w, expectedAumids))
                .ToList();

            if (!string.IsNullOrWhiteSpace(keyword))
            {
                var titled = candidates
                    .Where(w => ContainsIgnoreCase(w.Title, keyword))
                    .OrderBy(w => w.IsMinimized ? 1 : 0)
                    .ThenBy(w => w.X).ThenBy(w => w.Y)
                    .FirstOrDefault();
                if (titled != null) return titled;
            }

            // 同进程有多个窗口（QQ 多个聊天窗、滴答清单多窗口）且标题变了时：
            // 优先挑尺寸最接近保存时的那个，避免一律抓到最左边那个摆错位置
            return candidates
                .OrderBy(w => w.IsMinimized ? 1 : 0)
                .ThenBy(w => SizeDistance(w, targetW, targetH))
                .ThenBy(w => w.X).ThenBy(w => w.Y)
                .FirstOrDefault();
        }

        private static long SizeDistance(WindowInfo window, int targetW, int targetH)
        {
            if (targetW <= 0 || targetH <= 0) return 0;
            int w = window.W, h = window.H;
            if (window.IsMinimized)
            {
                var normal = WindowTools.GetNormalPlacement(window.Hwnd);
                if (normal.Width > 0 && normal.Height > 0)
                {
                    w = normal.Width;
                    h = normal.Height;
                }
            }
            return Math.Abs(w - targetW) + Math.Abs(h - targetH);
        }

        private static bool MatchesAumid(WindowInfo window, List<string> expectedAumids)
        {
            if (window == null || expectedAumids == null || expectedAumids.Count == 0) return false;
            var aumid = window.Aumid;
            if (string.IsNullOrEmpty(aumid)) return false;
            for (int i = 0; i < expectedAumids.Count; i++)
            {
                if (EqualsIgnoreCase(aumid, expectedAumids[i])) return true;
            }
            return false;
        }

        private static bool IsSameAppWindow(WindowInfo window, string processName, string exePath)
        {
            if (!string.IsNullOrWhiteSpace(processName) && EqualsIgnoreCase(window.ProcessName, processName))
            {
                return true;
            }

            if (!string.IsNullOrWhiteSpace(exePath))
            {
                var windowExe = FullPathTrim(string.IsNullOrWhiteSpace(window.ExePath) ? WindowTools.GetProcessPath(window.ProcessId) : window.ExePath);
                return EqualsIgnoreCase(windowExe, exePath);
            }

            return false;
        }

        private static T WaitFor<T>(Func<T> getter, int timeoutMs) where T : class
        {
            return WaitFor(getter, timeoutMs, false, null, null);
        }

        /// <summary>轮询等待窗口出现；pumpMessages 为 true 时保持界面消息畅通（等待慢启动应用时不会假死）。</summary>
        private static T WaitFor<T>(Func<T> getter, int timeoutMs, bool pumpMessages, Action<string> progress, string slowHint) where T : class
        {
            var sw = Stopwatch.StartNew();
            bool hintShown = false;
            while (sw.ElapsedMilliseconds < timeoutMs)
            {
                var value = getter();
                if (value != null) return value;
                if (pumpMessages)
                {
                    try { Application.DoEvents(); } catch { }
                    if (!hintShown && timeoutMs > 10000 && sw.ElapsedMilliseconds > 6000 && progress != null && !string.IsNullOrEmpty(slowHint))
                    {
                        hintShown = true;
                        progress(slowHint);
                    }
                }
                Thread.Sleep(100);
            }
            return null;
        }

        private static string Quote(string value)
        {
            return "\"" + (value ?? "").Replace("\"", "\\\"") + "\"";
        }

        private static string GetDomain(string url)
        {
            try
            {
                Uri uri;
                return Uri.TryCreate(url, UriKind.Absolute, out uri) ? uri.Host.Replace("www.", "") : "";
            }
            catch { return ""; }
        }

        /// <summary>把网址化成可比较的键：忽略协议、www、末尾斜杠和大小写。</summary>
        private static string UrlKey(string url)
        {
            var value = BrowserProbe.NormalizeUrl(url);
            if (string.IsNullOrWhiteSpace(value)) return "";
            value = value.Trim();

            var scheme = value.IndexOf("://", StringComparison.Ordinal);
            if (scheme > 0) value = value.Substring(scheme + 3);
            if (value.StartsWith("www.", StringComparison.OrdinalIgnoreCase)) value = value.Substring(4);
            value = value.TrimEnd('/');
            return value.ToLowerInvariant();
        }

        private static string FullPathTrim(string path)
        {
            try { return System.IO.Path.GetFullPath(path).TrimEnd('\\'); }
            catch { return (path ?? "").TrimEnd('\\'); }
        }

        private static bool IsIgnoredAppWindow(WindowInfo window, string exePath, string currentExe)
        {
            if (window == null) return true;
            if (string.IsNullOrWhiteSpace(window.Title)) return true;
            // 最小化窗口的矩形是 (-32000,-32000) 附近的假尺寸，不能用它判断窗口太小
            if (!window.IsMinimized && (window.W < 120 || window.H < 90)) return true;
            if (EqualsIgnoreCase(window.Title, "Program Manager")) return true;

            var processName = window.ProcessName ?? "";
            var ignoredProcesses = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "explorer",
                "dwm",
                "sihost",
                "ShellExperienceHost",
                "StartMenuExperienceHost",
                "SearchHost",
                "TextInputHost",
                "ApplicationFrameHost",
                "SystemSettings",
                "RuntimeBroker",
                "LockApp",
                "SpeedBall",
                "msedgewebview2"
            };

            if (ignoredProcesses.Contains(processName))
            {
                // 商店应用（设置、计算器等）常托管在 ApplicationFrameHost / SystemSettings 里：
                // 能解析出有效的应用标识（AUMID）就当成真正的应用窗口保存，而不是当系统噪声丢掉。
                bool storeHost = EqualsIgnoreCase(processName, "ApplicationFrameHost") || EqualsIgnoreCase(processName, "SystemSettings");
                if (storeHost && AppLauncher.IsValidAumid(window.Aumid)) return false;
                return true;
            }
            if (!string.IsNullOrWhiteSpace(exePath) && EqualsIgnoreCase(FullPathTrim(exePath), currentExe)) return true;

            // 浏览器进程里剩下的窗口都是气泡/对话框（“翻译此页？”之类），不是真正的应用窗口
            if (BrowserProbe.IsBrowserProcessName(processName)) return true;
            return false;
        }

        private static string TitleKeywordFromTitle(string title)
        {
            var value = (title ?? "").Trim();
            if (value.Length > 60)
            {
                value = value.Substring(0, 60);
            }
            return value;
        }

        public static string SafeName(string name)
        {
            var value = string.IsNullOrWhiteSpace(name) ? "未命名布局" : name.Trim();
            foreach (var c in System.IO.Path.GetInvalidFileNameChars())
            {
                value = value.Replace(c, '_');
            }
            value = value.Trim(' ', '.');
            return string.IsNullOrWhiteSpace(value) ? "未命名布局" : value;
        }

        public static string InferTaskMode(string name)
        {
            var value = name ?? "";
            if (ContainsIgnoreCase(value, "素材")) return "素材处理";
            if (ContainsIgnoreCase(value, "小红书") || ContainsIgnoreCase(value, "写作") || ContainsIgnoreCase(value, "文案")) return "写小红书";
            if (ContainsIgnoreCase(value, "剪辑") || ContainsIgnoreCase(value, "视频")) return "剪辑";
            if (ContainsIgnoreCase(value, "团建") || ContainsIgnoreCase(value, "方案")) return "做团建方案";
            if (ContainsIgnoreCase(value, "客服")) return "客服工作";
            if (ContainsIgnoreCase(value, "运营")) return "运营";
            return "工作";
        }

        private static bool EqualsIgnoreCase(string a, string b)
        {
            return string.Equals(a ?? "", b ?? "", StringComparison.OrdinalIgnoreCase);
        }

        private static bool ContainsIgnoreCase(string text, string value)
        {
            if (string.IsNullOrEmpty(value)) return true;
            return (text ?? "").IndexOf(value, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static LayoutConfig ReadLayout(string path)
        {
            var text = File.ReadAllText(path, Encoding.UTF8);
            if (!string.IsNullOrEmpty(text) && text[0] == '\uFEFF')
            {
                text = text.Substring(1);
            }
            using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(text)))
            {
                var serializer = new DataContractJsonSerializer(typeof(LayoutConfig));
                return (LayoutConfig)serializer.ReadObject(stream);
            }
        }

        private static void WriteLayout(string path, LayoutConfig layout)
        {
            using (var stream = File.Create(path))
            {
                var serializer = new DataContractJsonSerializer(typeof(LayoutConfig));
                serializer.WriteObject(stream, layout);
            }
        }
    }

    public class RestoreResult
    {
        public int Ok { get; set; }
        public int Failed { get; set; }
        /// <summary>恢复布局时顺带最小化的无关窗口数量。</summary>
        public int Minimized { get; set; }
        public string Message { get; set; }
        public List<string> FailDetails { get; set; }
    }

    public static class WindowTools
    {
        public static List<WindowInfo> GetTopLevelWindows()
        {
            var result = new List<WindowInfo>();
            Native.EnumWindows((hWnd, lParam) =>
            {
                if (!Native.IsWindowVisible(hWnd)) return true;
                bool isMinimized = Native.IsIconic(hWnd);
                int length = Native.GetWindowTextLength(hWnd);
                if (length <= 0) return true;

                var builder = new StringBuilder(length + 1);
                Native.GetWindowText(hWnd, builder, builder.Capacity);
                var title = builder.ToString();
                if (string.IsNullOrWhiteSpace(title)) return true;

                Native.RECT rect;
                if (!Native.GetWindowRect(hWnd, out rect)) return true;
                int width = rect.Right - rect.Left;
                int height = rect.Bottom - rect.Top;
                if (!isMinimized && (width < 100 || height < 80)) return true;

                uint pid;
                Native.GetWindowThreadProcessId(hWnd, out pid);
                Process process = null;
                try { process = Process.GetProcessById((int)pid); }
                catch { return true; }

                result.Add(new WindowInfo
                {
                    Hwnd = hWnd,
                    ProcessId = (int)pid,
                    ProcessName = process.ProcessName,
                    Title = title,
                    ExePath = "",
                    IsMinimized = isMinimized,
                    X = rect.Left,
                    Y = rect.Top,
                    W = width,
                    H = height
                });
                return true;
            }, IntPtr.Zero);
            return result;
        }

        public static string GetProcessPath(int processId)
        {
            try
            {
                return Process.GetProcessById(processId).MainModule.FileName;
            }
            catch
            {
                return "";
            }
        }

        public static List<ExplorerInfo> GetExplorerWindows(List<WindowInfo> topWindows, bool includeMinimized)
        {
            var result = new List<ExplorerInfo>();
            var visible = new HashSet<IntPtr>(topWindows
                .Where(w => string.Equals(w.ProcessName, "explorer", StringComparison.OrdinalIgnoreCase) &&
                            !string.Equals(w.Title, "Program Manager", StringComparison.OrdinalIgnoreCase) &&
                            (includeMinimized || !w.IsMinimized))
                .Select(w => w.Hwnd));

            try
            {
                Type shellType = Type.GetTypeFromProgID("Shell.Application");
                dynamic shell = Activator.CreateInstance(shellType);
                foreach (object rawWindow in shell.Windows())
                {
                    try
                    {
                        dynamic window = rawWindow;
                        string fullName = Convert.ToString(window.FullName);
                        if (!string.Equals(System.IO.Path.GetFileName(fullName), "explorer.exe", StringComparison.OrdinalIgnoreCase))
                            continue;

                        IntPtr hwnd = new IntPtr(Convert.ToInt64(window.HWND));
                        if (!visible.Contains(hwnd)) continue;

                        string path = Convert.ToString(window.Document.Folder.Self.Path);
                        if (string.IsNullOrWhiteSpace(path)) continue;

                        Native.RECT rect;
                        if (!Native.GetWindowRect(hwnd, out rect)) continue;
                        result.Add(new ExplorerInfo
                        {
                            Hwnd = hwnd,
                            Path = path,
                            X = rect.Left,
                            Y = rect.Top,
                            W = rect.Right - rect.Left,
                            H = rect.Bottom - rect.Top
                        });
                    }
                    catch
                    {
                    }
                }
            }
            catch
            {
            }
            return result;
        }

        public static List<SavedScreen> GetSavedScreens()
        {
            var result = new List<SavedScreen>();
            var screens = Screen.AllScreens;
            for (int i = 0; i < screens.Length; i++)
            {
                var area = screens[i].WorkingArea;
                result.Add(new SavedScreen
                {
                    Device = screens[i].DeviceName,
                    Index = i,
                    X = area.X,
                    Y = area.Y,
                    W = area.Width,
                    H = area.Height,
                    Primary = screens[i].Primary
                });
            }
            return result;
        }

        public static void AttachScreenPosition(LayoutItem item, List<SavedScreen> screens)
        {
            if (item == null || screens == null || screens.Count == 0) return;
            var center = new Point(item.X + Math.Max(1, item.W) / 2, item.Y + Math.Max(1, item.H) / 2);
            var screen = screens.FirstOrDefault(s => new Rectangle(s.X, s.Y, s.W, s.H).Contains(center)) ?? screens.FirstOrDefault(s => s.Primary) ?? screens[0];
            item.ScreenDevice = screen.Device;
            item.ScreenIndex = screen.Index;
            item.RelativeX = screen.W <= 0 ? 0 : (item.X - screen.X) / (double)screen.W;
            item.RelativeY = screen.H <= 0 ? 0 : (item.Y - screen.Y) / (double)screen.H;
            item.RelativeW = screen.W <= 0 ? 0 : item.W / (double)screen.W;
            item.RelativeH = screen.H <= 0 ? 0 : item.H / (double)screen.H;
        }

        public static Rectangle GetTargetBounds(LayoutItem item, List<SavedScreen> savedScreens)
        {
            var fallback = new Rectangle(item.X, item.Y, Math.Max(240, item.W), Math.Max(160, item.H));
            var current = Screen.AllScreens;
            if (current == null || current.Length == 0) return fallback;

            Screen target = current.FirstOrDefault(s => string.Equals(s.DeviceName, item.ScreenDevice, StringComparison.OrdinalIgnoreCase));
            if (target == null && item.ScreenIndex >= 0 && item.ScreenIndex < current.Length) target = current[item.ScreenIndex];
            if (target == null) target = Screen.PrimaryScreen ?? current[0];
            var area = target.WorkingArea;

            bool hasRelative = item.RelativeW > 0.05 && item.RelativeH > 0.05;
            var rect = hasRelative
                ? new Rectangle(
                    area.X + (int)Math.Round(item.RelativeX * area.Width),
                    area.Y + (int)Math.Round(item.RelativeY * area.Height),
                    (int)Math.Round(item.RelativeW * area.Width),
                    (int)Math.Round(item.RelativeH * area.Height))
                : fallback;

            rect.Width = Math.Max(240, Math.Min(rect.Width, area.Width));
            rect.Height = Math.Max(160, Math.Min(rect.Height, area.Height));
            rect.X = Math.Max(area.Left, Math.Min(rect.X, area.Right - rect.Width));
            rect.Y = Math.Max(area.Top, Math.Min(rect.Y, area.Bottom - rect.Height));
            return rect;
        }

        /// <summary>取窗口的正常位置（最小化时用它恢复前的摆放矩形，避免用到 -32000 的坐标）。</summary>
        public static Rectangle GetNormalPlacement(IntPtr hwnd)
        {
            try
            {
                var placement = new Native.WINDOWPLACEMENT();
                placement.length = Marshal.SizeOf(typeof(Native.WINDOWPLACEMENT));
                if (Native.GetWindowPlacement(hwnd, ref placement))
                {
                    var r = placement.rcNormalPosition;
                    int w = r.Right - r.Left;
                    int h = r.Bottom - r.Top;
                    if (w > 0 && h > 0) return new Rectangle(r.Left, r.Top, w, h);
                }
            }
            catch
            {
            }
            return Rectangle.Empty;
        }

        public static bool MoveWindow(IntPtr hwnd, int x, int y, int width, int height)
        {
            if (hwnd == IntPtr.Zero || width <= 0 || height <= 0) return false;
            bool wasMinimized = Native.IsIconic(hwnd);
            Native.ShowWindowAsync(hwnd, 9);
            if (wasMinimized) Thread.Sleep(60);
            return Native.MoveWindow(hwnd, x, y, width, height, true);
        }
    }

    public class BrowserLaunchInfo
    {
        public string Family { get; set; }
        public string Profile { get; set; }
        public string ProfileName { get; set; }
        public string UserDataDir { get; set; }
        public string ExePath { get; set; }
        public string CommandLine { get; set; }
    }

    /// <summary>识别浏览器窗口属于哪个用户配置，并读取当前标签页地址。</summary>
    public static class BrowserProbe
    {
        private static readonly object Sync = new object();
        // 同一个浏览器进程里可以同时存在多个不同配置的窗口（Chrome 就是这样），
        // 所以缓存必须按窗口句柄做键，按进程 ID 缓存会把第一个窗口的配置名套到所有窗口上。
        private static readonly Dictionary<IntPtr, BrowserLaunchInfo> Cache = new Dictionary<IntPtr, BrowserLaunchInfo>();
        private static DateTime cacheStamp = DateTime.MinValue;

        private static readonly HashSet<string> ChromiumProcessNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "chrome", "msedge", "brave", "vivaldi", "chromium", "opera", "yandex",
            "360chrome", "360ChromeX", "360se", "360se6", "qqbrowser", "sogouexplorer",
            "ucbrowser", "liebao", "maxthon", "2345explorer", "centbrowser", "qiyu", "twinkstar"
        };

        private static readonly Dictionary<string, bool> ChromiumDirCache = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);

        /// <summary>是不是标准浏览器进程（用来区分“浏览器自己的气泡窗口”和“普通应用”）。</summary>
        public static bool IsBrowserProcessName(string processName)
        {
            if (string.IsNullOrWhiteSpace(processName)) return false;
            if (ChromiumProcessNames.Contains(processName)) return true;
            return EqualsIgnoreCase(processName, "firefox") || EqualsIgnoreCase(processName, "iexplore");
        }

        public static string FamilyLabel(string family)
        {
            if (EqualsIgnoreCase(family, "chrome")) return "Chrome";
            if (EqualsIgnoreCase(family, "edge")) return "Edge";
            if (EqualsIgnoreCase(family, "bit")) return "比特浏览器";
            if (EqualsIgnoreCase(family, "chromium")) return "其他 Chromium 浏览器";
            if (string.IsNullOrWhiteSpace(family)) return "浏览器";
            return family;
        }

        /// <summary>Chromium 内核浏览器都可以用这套方式识别配置，不限于 Chrome / Edge。</summary>
        private static bool LooksLikeChromium(string exePath)
        {
            if (string.IsNullOrWhiteSpace(exePath)) return false;
            try
            {
                var dir = System.IO.Path.GetDirectoryName(exePath);
                if (string.IsNullOrWhiteSpace(dir) || !Directory.Exists(dir)) return false;

                lock (Sync)
                {
                    bool hit;
                    if (ChromiumDirCache.TryGetValue(dir, out hit)) return hit;
                }

                var result = File.Exists(System.IO.Path.Combine(dir, "chrome_100_percent.pak"))
                             || File.Exists(System.IO.Path.Combine(dir, "chrome.dll"))
                             || (File.Exists(System.IO.Path.Combine(dir, "icudtl.dat")) && File.Exists(System.IO.Path.Combine(dir, "chrome_elf.dll")));

                lock (Sync) { ChromiumDirCache[dir] = result; }
                return result;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>是否是浏览器自带的默认用户目录（不是多开用的独立目录）。</summary>
        public static bool IsStandardUserDataDir(string userDataDir, string family)
        {
            if (string.IsNullOrWhiteSpace(userDataDir)) return true;
            var local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            var chromeDefault = System.IO.Path.Combine(local, "Google", "Chrome", "User Data");
            var edgeDefault = System.IO.Path.Combine(local, "Microsoft", "Edge", "User Data");
            var value = userDataDir.TrimEnd('\\', '/');
            if (value.Equals(chromeDefault, StringComparison.OrdinalIgnoreCase)) return true;
            if (value.Equals(edgeDefault, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        private static bool EqualsIgnoreCase(string a, string b)
        {
            return string.Equals(a ?? "", b ?? "", StringComparison.OrdinalIgnoreCase);
        }

        private static bool ContainsIgnoreCase(string text, string value)
        {
            if (string.IsNullOrEmpty(value)) return false;
            return (text ?? "").IndexOf(value, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        /// <summary>窗口标题里的配置名常写成 “Hichem (二次申诉xxx)”，配置目录里存的却是短名，这里取括号内的主体。</summary>
        public static string ProfileCore(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) return (value ?? "").Trim();
            var text = value.Trim();
            var match = Regex.Match(text, "\\((.+)\\)\\s*$");
            return match.Success ? match.Groups[1].Value.Trim() : text;
        }

        /// <summary>两个配置名是否指向同一个配置：允许 “人名 (配置名)” 与 “配置名” 互认。</summary>
        public static bool NamesCompatible(string a, string b)
        {
            if (string.IsNullOrWhiteSpace(a) || string.IsNullOrWhiteSpace(b)) return false;
            if (EqualsIgnoreCase(a, b)) return true;

            var coreA = ProfileCore(a);
            var coreB = ProfileCore(b);
            if (coreA.Length > 0 && EqualsIgnoreCase(coreA, b)) return true;
            if (coreB.Length > 0 && EqualsIgnoreCase(a, coreB)) return true;
            if (coreA.Length > 0 && EqualsIgnoreCase(coreA, coreB)) return true;

            var shorter = a.Length <= b.Length ? a : b;
            var longer = a.Length <= b.Length ? b : a;
            if (shorter.Length >= 6 && longer.IndexOf(shorter, StringComparison.OrdinalIgnoreCase) >= 0) return true;
            return false;
        }

        public static BrowserLaunchInfo Probe(int processId, string exeHint, string title, IntPtr hwnd)
        {
            lock (Sync)
            {
                if (DateTime.UtcNow - cacheStamp > TimeSpan.FromSeconds(3))
                {
                    Cache.Clear();
                    cacheStamp = DateTime.UtcNow;
                }
                BrowserLaunchInfo cached;
                if (hwnd != IntPtr.Zero && Cache.TryGetValue(hwnd, out cached)) return cached;
            }

            var info = ProbeCore(processId, exeHint, title, hwnd);
            lock (Sync)
            {
                if (hwnd != IntPtr.Zero) Cache[hwnd] = info;
            }
            return info;
        }

        // WMI 查询很慢，而同一个浏览器进程的几十个窗口命令行完全一样，按进程缓存即可
        private static readonly Dictionary<int, KeyValuePair<string, string>> CommandLineCache =
            new Dictionary<int, KeyValuePair<string, string>>();
        private static DateTime commandLineStamp = DateTime.MinValue;

        /// <summary>一次浅层遍历同时取到的窗口信息：配置名、地址栏网址。</summary>
        public class WindowInspect
        {
            public string Url = "";
            public bool Omnibox;
            public string ProfileName = "";
            public string RootName = "";
        }

        // 界面树遍历不便宜，同一个窗口短期内复用一次遍历的结果
        private static readonly Dictionary<IntPtr, WindowInspect> InspectCache = new Dictionary<IntPtr, WindowInspect>();
        private static DateTime inspectStamp = DateTime.MinValue;

        public static WindowInspect Inspect(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return new WindowInspect();

            lock (Sync)
            {
                if (DateTime.UtcNow - inspectStamp < TimeSpan.FromSeconds(30))
                {
                    WindowInspect hit;
                    if (InspectCache.TryGetValue(hwnd, out hit)) return hit;
                }
                else
                {
                    InspectCache.Clear();
                }
            }

            var result = new WindowInspect();
            try
            {
                var root = System.Windows.Automation.AutomationElement.FromHandle(hwnd);
                if (root != null)
                {
                    result.RootName = root.Current.Name ?? "";

                    var elements = new List<System.Windows.Automation.AutomationElement>();
                    CollectElements(root, elements, 0, 6, 150);

                    foreach (var element in elements)
                    {
                        string name;
                        try { name = element.Current.Name ?? ""; }
                        catch { continue; }
                        if (name.Length == 0 || !string.IsNullOrEmpty(result.ProfileName)) continue;
                        var match = Regex.Match(name, "^(.*?)\\s+-\\s+(Google Chrome|Microsoft Edge|Chromium|360[^\\s]*)\\s+-\\s+(.+)$");
                        if (match.Success) result.ProfileName = match.Groups[3].Value.Trim();
                    }

                    foreach (var element in elements)
                    {
                        string id;
                        try { id = element.Current.AutomationId ?? ""; }
                        catch { continue; }
                        if (!IsOmniboxId(id)) continue;
                        var value = TryGetValue(element);
                        if (string.IsNullOrWhiteSpace(value)) continue;
                        result.Omnibox = true;
                        result.Url = value.Trim();
                        break;
                    }

                    if (string.IsNullOrWhiteSpace(result.Url))
                    {
                        foreach (var element in elements)
                        {
                            string name;
                            try { name = element.Current.Name ?? ""; }
                            catch { continue; }
                            if (!IsOmniboxName(name)) continue;
                            var value = TryGetValue(element);
                            if (string.IsNullOrWhiteSpace(value)) continue;
                            result.Omnibox = true;
                            result.Url = value.Trim();
                            break;
                        }
                    }
                }
            }
            catch
            {
            }

            lock (Sync)
            {
                inspectStamp = DateTime.UtcNow;
                InspectCache[hwnd] = result;
            }
            return result;
        }

        private static string GetCommandLineCached(int processId, out string exePath)
        {
            exePath = null;
            lock (Sync)
            {
                if (DateTime.UtcNow - commandLineStamp > TimeSpan.FromSeconds(60)) CommandLineCache.Clear();
                KeyValuePair<string, string> hit;
                if (CommandLineCache.TryGetValue(processId, out hit))
                {
                    exePath = hit.Value;
                    return hit.Key;
                }
            }

            string exe;
            var commandLine = ProcessQuery.GetCommandLine(processId, out exe);
            lock (Sync)
            {
                commandLineStamp = DateTime.UtcNow;
                CommandLineCache[processId] = new KeyValuePair<string, string>(commandLine, exe);
            }
            exePath = exe;
            return commandLine;
        }

        private static BrowserLaunchInfo ProbeCore(int processId, string exeHint, string title, IntPtr hwnd)
        {
            string exeFromWmi;
            var commandLine = GetCommandLineCached(processId, out exeFromWmi);
            var exe = !string.IsNullOrWhiteSpace(exeFromWmi) ? exeFromWmi : (exeHint ?? "");

            string processName = "";
            try { processName = Process.GetProcessById(processId).ProcessName; }
            catch { }

            var family = DetectFamily(processName, exe, commandLine);
            if (family == null) return null;

            // 界面树里的配置名最可靠：Chrome 运行时会忽略 --profile-directory，一个进程里还能同时跑多个配置
            // 一次遍历同时取配置名和地址栏，分开各查一遍会让保存慢一倍
            var inspect = (hwnd != IntPtr.Zero) ? Inspect(hwnd) : null;
            string rootName = inspect != null ? inspect.RootName : null;
            var treeProfile = inspect != null ? inspect.ProfileName : null;

            // Chromium 系必须能读到地址栏、或从界面树认出配置名，
            // 否则它多半不是浏览器主窗口（翻译气泡、下载气泡、对话框等）
            if (EqualsIgnoreCase(family, "chrome") || EqualsIgnoreCase(family, "edge") || EqualsIgnoreCase(family, "chromium"))
            {
                if (hwnd == IntPtr.Zero) return null;
                var url = inspect != null ? inspect.Url : null;
                if (string.IsNullOrWhiteSpace(treeProfile) && string.IsNullOrWhiteSpace(url)) return null;
            }

            var profileDir = ExtractArgument(commandLine, "--profile-directory");
            var userDataDir = ExtractArgument(commandLine, "--user-data-dir");

            var info = new BrowserLaunchInfo
            {
                Family = family,
                ExePath = exe,
                CommandLine = commandLine,
                UserDataDir = userDataDir
            };

            if (EqualsIgnoreCase(family, "bit"))
            {
                var envId = BitBrowserApi.ResolveEnvironmentId(title, userDataDir);
                if (!string.IsNullOrWhiteSpace(envId))
                {
                    info.Profile = envId;
                    info.ProfileName = BitBrowserApi.NameOf(envId, title);
                }
                else if (!string.IsNullOrWhiteSpace(userDataDir))
                {
                    info.Profile = System.IO.Path.GetFileName(userDataDir.TrimEnd('\\', '/'));
                    info.ProfileName = info.Profile;
                }
                else
                {
                    // 比特浏览器客户端自己的界面窗口也带 bitbrowser 路径，不能当成环境窗口
                    return null;
                }
            }
            else
            {
                // 界面树里的配置名最可靠（Chrome 运行时会忽略 --profile-directory）
                var standardDir = IsStandardUserDataDir(userDataDir, family);

                if (!string.IsNullOrWhiteSpace(treeProfile))
                {
                    info.ProfileName = treeProfile;
                    info.Profile = ChromeProfiles.FindDirectory(family, treeProfile, profileDir);
                }
                else if (!standardDir)
                {
                    var folder = System.IO.Path.GetFileName((userDataDir ?? "").TrimEnd('\\', '/'));
                    var suffix = string.IsNullOrWhiteSpace(profileDir) || EqualsIgnoreCase(profileDir, "Default") ? "" : " / " + profileDir;
                    var name = string.IsNullOrWhiteSpace(folder) || EqualsIgnoreCase(folder, "User Data")
                        ? (profileDir ?? "Default")
                        : folder;
                    info.ProfileName = name + suffix;
                    info.Profile = string.IsNullOrWhiteSpace(profileDir) ? "Default" : profileDir;
                }
                else
                {
                    info.Profile = string.IsNullOrWhiteSpace(profileDir) ? "Default" : profileDir;
                    info.ProfileName = ChromeProfiles.GetDisplayName(family, info.Profile);
                }
            }

            // 进程名兜底：偶尔拿不到 exe 路径时，用进程名还原浏览器类型
            if (string.IsNullOrWhiteSpace(info.ExePath))
            {
                info.ExePath = "";
            }
            return info;
        }

        private static string DetectFamily(string processName, string exe, string commandLine)
        {
            if (EqualsIgnoreCase(processName, "msedgewebview2")) return null;
            if (ContainsIgnoreCase(exe, "bitbrowser") || ContainsIgnoreCase(commandLine, "bitbrowser")) return "bit";
            if (EqualsIgnoreCase(processName, "msedge") || ContainsIgnoreCase(exe, "msedge.exe")) return "edge";
            if (EqualsIgnoreCase(processName, "chrome") || ContainsIgnoreCase(exe, "chrome.exe")) return "chrome";
            if (ChromiumProcessNames.Contains(processName ?? "")) return "chromium";
            if (LooksLikeChromium(exe)) return "chromium";
            return null;
        }

        public static bool IsBrowserWindow(WindowInfo window)
        {
            if (window == null || string.IsNullOrWhiteSpace(window.Title)) return false;
            return Probe(window.ProcessId, window.ExePath, window.Title, window.Hwnd) != null;
        }

        /// <summary>并行判断哪些窗口是浏览器：单个窗口的界面树查询要一秒上下，串行会让保存卡住。</summary>
        public static List<WindowInfo> FilterBrowserWindows(List<WindowInfo> windows, int totalTimeoutMs)
        {
            var results = new Dictionary<IntPtr, bool>();
            if (windows == null || windows.Count == 0) return new List<WindowInfo>();

            var gate = new object();
            var threads = new List<Thread>();
            foreach (var window in windows)
            {
                var captured = window;
                var thread = new Thread(() =>
                {
                    var ok = false;
                    try { ok = IsBrowserWindow(captured); }
                    catch { }
                    lock (gate) { results[captured.Hwnd] = ok; }
                });
                thread.IsBackground = true;
                thread.SetApartmentState(ApartmentState.STA);
                thread.Start();
                threads.Add(thread);
            }

            var deadline = DateTime.UtcNow.AddMilliseconds(totalTimeoutMs);
            foreach (var thread in threads)
            {
                var left = (int)(deadline - DateTime.UtcNow).TotalMilliseconds;
                if (left > 0) thread.Join(left);
            }

            lock (gate)
            {
                var picked = new List<WindowInfo>();
                foreach (var window in windows)
                {
                    bool ok;
                    if (results.TryGetValue(window.Hwnd, out ok) && ok) picked.Add(window);
                }
                return picked;
            }
        }

        /// <summary>从完整命令行里去掉可执行文件本身，只留参数（用于按原样重启）。</summary>
        public static string ArgsOnly(string commandLine, string exePath)
        {
            if (string.IsNullOrWhiteSpace(commandLine)) return null;
            var text = commandLine.Trim();
            if (text.StartsWith("\"", StringComparison.Ordinal))
            {
                var end = text.IndexOf('"', 1);
                if (end > 0) return text.Substring(end + 1).Trim();
                return null;
            }
            if (!string.IsNullOrWhiteSpace(exePath) && text.StartsWith(exePath, StringComparison.OrdinalIgnoreCase))
            {
                return text.Substring(exePath.Length).Trim();
            }
            var space = text.IndexOf(' ');
            if (space > 0)
            {
                var first = text.Substring(0, space);
                if (first.EndsWith(".exe", StringComparison.OrdinalIgnoreCase)) return text.Substring(space + 1).Trim();
            }
            return null;
        }

        public static string ExtractArgument(string commandLine, string name)
        {
            if (string.IsNullOrWhiteSpace(commandLine)) return null;
            // 配置目录里可能带空格（如 Profile 32），未加引号时必须取到下一个 --参数 之前
            var pattern = Regex.Escape(name) + "=(?:\"([^\"]*)\"|(.*?))(?=\\s+--|\\s*$)";
            var match = Regex.Match(commandLine, pattern, RegexOptions.IgnoreCase);
            if (!match.Success) return null;
            var value = match.Groups[1].Success ? match.Groups[1].Value : match.Groups[2].Value;
            return string.IsNullOrWhiteSpace(value) ? null : value.Trim();
        }

    public class UrlRead
    {
        public string Url { get; set; }
        public bool Omnibox { get; set; }
        public int EditCount { get; set; }
        public int Ms { get; set; }
        public string Error { get; set; }
    }

        /// <summary>读取窗口当前标签页地址；读不到返回 null（不阻塞主流程）。</summary>
        public static string ReadActiveUrl(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return null;
            string result = null;
            var thread = new Thread(() =>
            {
                try { result = ReadActiveUrlCore(hwnd).Url; }
                catch { }
            });
            thread.IsBackground = true;
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            if (!thread.Join(2500)) return null;
            return NormalizeUrl(result);
        }

        /// <summary>带诊断信息的读取，用于排查“为什么读不到网址”。</summary>
        public static UrlRead ReadActiveUrlWithDiagnostics(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return new UrlRead { Error = "empty-handle" };
            UrlRead result = null;
            var thread = new Thread(() =>
            {
                try { result = ReadActiveUrlCore(hwnd); }
                catch (Exception ex) { result = new UrlRead { Error = ex.GetType().Name + ": " + ex.Message }; }
            });
            thread.IsBackground = true;
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            if (!thread.Join(3000))
            {
                return new UrlRead { Error = "timeout-3000ms" };
            }
            if (result == null) result = new UrlRead { Error = "unknown" };
            result.Url = NormalizeUrl(result.Url);
            return result;
        }

        /// <summary>并行读取多个窗口的地址，整体最多等 totalTimeoutMs，避免保存布局时被逐个卡住。</summary>
        public static Dictionary<IntPtr, string> ReadActiveUrls(List<IntPtr> handles, int totalTimeoutMs)
        {
            var results = new Dictionary<IntPtr, string>();
            if (handles == null || handles.Count == 0) return results;

            var gate = new object();
            var threads = new List<Thread>();
            foreach (var hwnd in handles)
            {
                var handle = hwnd;
                var thread = new Thread(() =>
                {
                    string value = null;
                    try { value = NormalizeUrl(ReadActiveUrlCore(handle).Url); }
                    catch { }
                    lock (gate) { results[handle] = value; }
                });
                thread.IsBackground = true;
                thread.SetApartmentState(ApartmentState.STA);
                thread.Start();
                threads.Add(thread);
            }

            var deadline = DateTime.UtcNow.AddMilliseconds(totalTimeoutMs);
            foreach (var thread in threads)
            {
                var left = (int)(deadline - DateTime.UtcNow).TotalMilliseconds;
                if (left > 0) thread.Join(left);
            }

            lock (gate) { return new Dictionary<IntPtr, string>(results); }
        }

        /// <summary>并行读出多个窗口的标签页网址，总耗时可控；单窗口读不到就返回空列表。</summary>
        public static Dictionary<IntPtr, List<string>> ReadAllTabUrlsForWindows(List<IntPtr> handles, int maxTabs, int totalTimeoutMs)
        {
            var results = new Dictionary<IntPtr, List<string>>();
            if (handles == null || handles.Count == 0) return results;

            var gate = new object();
            var threads = new List<Thread>();
            foreach (var hwnd in handles)
            {
                var handle = hwnd;
                var thread = new Thread(() =>
                {
                    List<string> value = null;
                    try { value = ReadAllTabUrls(handle, maxTabs, totalTimeoutMs); }
                    catch { }
                    lock (gate) { results[handle] = value ?? new List<string>(); }
                });
                thread.IsBackground = true;
                thread.SetApartmentState(ApartmentState.STA);
                thread.Start();
                threads.Add(thread);
            }

            var deadline = DateTime.UtcNow.AddMilliseconds(totalTimeoutMs);
            foreach (var thread in threads)
            {
                var left = (int)(deadline - DateTime.UtcNow).TotalMilliseconds;
                if (left > 0) thread.Join(left);
            }

            lock (gate) { return new Dictionary<IntPtr, List<string>>(results); }
        }

        /// <summary>
        /// 读出窗口里所有标签页的网址：逐个用界面树选中标签再读地址栏，读完切回原来的标签。
        /// 拿不到标签页（浏览器不暴露、或只有一个标签）时返回空列表，调用方退回“只记当前页”。
        /// </summary>
        public static List<string> ReadAllTabUrls(IntPtr hwnd, int maxTabs, int timeoutMs)
        {
            var result = new List<string>();
            if (hwnd == IntPtr.Zero) return result;
            try
            {
                var root = System.Windows.Automation.AutomationElement.FromHandle(hwnd);
                if (root == null) return result;

                // 先翻窗口顶部几层找标签条（快），翻不到再整棵树找一次，保证多标签不漏
                var candidates = new List<System.Windows.Automation.AutomationElement>();
                CollectElements(root, candidates, 0, 8, 200);

                var list = new List<System.Windows.Automation.AutomationElement>();
                foreach (var element in candidates)
                {
                    try
                    {
                        if (element.Current.ControlType == System.Windows.Automation.ControlType.TabItem) list.Add(element);
                    }
                    catch
                    {
                    }
                }

                if (list.Count < 2)
                {
                    var tabCondition = new System.Windows.Automation.PropertyCondition(
                        System.Windows.Automation.AutomationElement.ControlTypeProperty,
                        System.Windows.Automation.ControlType.TabItem);
                    var probe = root.FindFirst(System.Windows.Automation.TreeScope.Descendants, tabCondition);
                    if (probe != null)
                    {
                        list.Clear();
                        foreach (System.Windows.Automation.AutomationElement element in
                                 root.FindAll(System.Windows.Automation.TreeScope.Descendants, tabCondition))
                        {
                            list.Add(element);
                        }
                    }
                }

                if (list.Count < 2) return result;

                // 先记下当前正在看的这一页，读完再切回去，不改变用户视线所在
                var first = NormalizeUrl(ReadActiveUrl(hwnd));
                if (!string.IsNullOrWhiteSpace(first)) result.Add(first);

                System.Windows.Automation.AutomationElement original = null;
                foreach (var tab in list)
                {
                    object pat;
                    if (!tab.TryGetCurrentPattern(System.Windows.Automation.SelectionItemPattern.Pattern, out pat)) continue;
                    try
                    {
                        if (((System.Windows.Automation.SelectionItemPattern)pat).Current.IsSelected)
                        {
                            original = tab;
                            break;
                        }
                    }
                    catch
                    {
                    }
                }

                var sw = Stopwatch.StartNew();
                var done = 0;
                foreach (var tab in list)
                {
                    if (done >= maxTabs || sw.ElapsedMilliseconds > timeoutMs) break;

                    object pat;
                    if (!tab.TryGetCurrentPattern(System.Windows.Automation.SelectionItemPattern.Pattern, out pat)) continue;

                    var already = false;
                    try { already = ((System.Windows.Automation.SelectionItemPattern)pat).Current.IsSelected; }
                    catch { }
                    if (already) { done++; continue; }

                    try { ((System.Windows.Automation.SelectionItemPattern)pat).Select(); }
                    catch { continue; }

                    Thread.Sleep(120);
                    var url = NormalizeUrl(ReadActiveUrl(hwnd));
                    if (!string.IsNullOrWhiteSpace(url) && !result.Contains(url)) result.Add(url);
                    done++;
                }

                if (original != null)
                {
                    object pat;
                    if (original.TryGetCurrentPattern(System.Windows.Automation.SelectionItemPattern.Pattern, out pat))
                    {
                        try { ((System.Windows.Automation.SelectionItemPattern)pat).Select(); }
                        catch { }
                    }
                }
            }
            catch
            {
            }
            return result;
        }

        private static UrlRead ReadActiveUrlCore(IntPtr hwnd)
        {
            var read = new UrlRead();
            var sw = Stopwatch.StartNew();
            var root = System.Windows.Automation.AutomationElement.FromHandle(hwnd);
            if (root == null)
            {
                read.Error = "no-automation-element";
                read.Ms = (int)sw.ElapsedMilliseconds;
                return read;
            }

            // 1) 浅层快路径：地址栏就在窗口顶部几层里，只翻这几层。
            // 整棵树扫描（Descendants）在 ChatGPT 这种复杂页面上要好几秒，保存时会明显卡住。
            var shallow = new List<System.Windows.Automation.AutomationElement>();
            CollectElements(root, shallow, 0, 6, 150);

            foreach (var element in shallow)
            {
                string id;
                try { id = element.Current.AutomationId ?? ""; }
                catch { continue; }
                if (!IsOmniboxId(id)) continue;
                read.Omnibox = true;
                var value = TryGetValue(element);
                if (string.IsNullOrWhiteSpace(value)) continue;
                read.Url = value.Trim();
                read.Ms = (int)sw.ElapsedMilliseconds;
                return read;
            }

            foreach (var element in shallow)
            {
                string name;
                try { name = element.Current.Name ?? ""; }
                catch { continue; }
                if (!IsOmniboxName(name)) continue;
                read.Omnibox = true;
                var value = TryGetValue(element);
                if (string.IsNullOrWhiteSpace(value)) continue;
                read.Url = value.Trim();
                read.Ms = (int)sw.ElapsedMilliseconds;
                return read;
            }

            // 2) 浅层没翻到（浏览器结构特殊）才退回整棵树定位
            var omniboxIds = new[] { "view_1012", "view_1013", "view_1014", "omnibox" };
            foreach (var id in omniboxIds)
            {
                var element = root.FindFirst(System.Windows.Automation.TreeScope.Descendants,
                    new System.Windows.Automation.PropertyCondition(
                        System.Windows.Automation.AutomationElement.AutomationIdProperty, id));
                if (element == null) continue;
                read.Omnibox = true;
                var value = TryGetValue(element);
                if (!string.IsNullOrWhiteSpace(value))
                {
                    read.Url = value.Trim();
                    read.Ms = (int)sw.ElapsedMilliseconds;
                    return read;
                }
            }

            // 2) 按地址栏的显示名找
            var omniboxNames = new[] { "地址和搜索栏", "Address and search bar" };
            foreach (var text in omniboxNames)
            {
                var element = root.FindFirst(System.Windows.Automation.TreeScope.Descendants,
                    new System.Windows.Automation.PropertyCondition(
                        System.Windows.Automation.AutomationElement.NameProperty, text));
                if (element == null) continue;
                read.Omnibox = true;
                var value = TryGetValue(element);
                if (!string.IsNullOrWhiteSpace(value))
                {
                    read.Url = value.Trim();
                    read.Ms = (int)sw.ElapsedMilliseconds;
                    return read;
                }
            }

            // 3) 页面根节点（RootWebArea）通常带完整网址
            var webArea = root.FindFirst(System.Windows.Automation.TreeScope.Descendants,
                new System.Windows.Automation.PropertyCondition(
                    System.Windows.Automation.AutomationElement.AutomationIdProperty, "RootWebArea"));
            if (webArea != null)
            {
                var value = TryGetValue(webArea);
                if (!string.IsNullOrWhiteSpace(value) &&
                    (value.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                     value.StartsWith("https://", StringComparison.OrdinalIgnoreCase)))
                {
                    read.Url = value.Trim();
                    read.Ms = (int)sw.ElapsedMilliseconds;
                    return read;
                }
            }

            // 4) 兜底：编辑框 / 整棵树里找第一个像网址的值
            var all = root.FindAll(System.Windows.Automation.TreeScope.Descendants,
                System.Windows.Automation.Condition.TrueCondition);
            read.EditCount = all.Count;

            string documentValue = null;
            string anyHttpValue = null;

            foreach (System.Windows.Automation.AutomationElement element in all)
            {
                string id = null;
                string name = null;
                string value = null;
                try { id = element.Current.AutomationId; } catch { }
                try { name = element.Current.Name; } catch { }
                try
                {
                    object pattern;
                    if (element.TryGetCurrentPattern(System.Windows.Automation.ValuePattern.Pattern, out pattern))
                    {
                        value = ((System.Windows.Automation.ValuePattern)pattern).Current.Value;
                    }
                }
                catch { }

                if (string.IsNullOrWhiteSpace(value)) continue;

                var isOmnibox = IsOmniboxId(id) || IsOmniboxName(name);
                if (isOmnibox)
                {
                    read.Omnibox = true;
                    if (read.Url == null) read.Url = value.Trim();
                }
                else if (!string.IsNullOrWhiteSpace(id) && id.IndexOf("RootWebArea", StringComparison.OrdinalIgnoreCase) >= 0
                         && string.IsNullOrWhiteSpace(documentValue)
                         && (value.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || value.StartsWith("https://", StringComparison.OrdinalIgnoreCase)))
                {
                    documentValue = value.Trim();
                }
                else if (string.IsNullOrWhiteSpace(anyHttpValue)
                         && (value.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || value.StartsWith("https://", StringComparison.OrdinalIgnoreCase)))
                {
                    anyHttpValue = value.Trim();
                }
            }

            var picked = !string.IsNullOrWhiteSpace(read.Url) ? read.Url
                       : !string.IsNullOrWhiteSpace(documentValue) ? documentValue
                       : anyHttpValue;

            if (string.IsNullOrWhiteSpace(picked))
            {
                read.Error = read.Omnibox ? "omnibox-empty" : "not-found";
                read.Ms = (int)sw.ElapsedMilliseconds;
                return read;
            }

            read.Url = picked;
            read.Ms = (int)sw.ElapsedMilliseconds;
            return read;
        }

        /// <summary>
        /// Chrome / Edge 把窗口所属配置写在界面元素名里："标题 - Google Chrome - 配置名"。
        /// 命令行里的 --profile-directory 只在浏览器冷启动时有效，进程跑起来后一律失效，所以以这里为准。
        /// </summary>
        /// <summary>上一次保存各阶段耗时（毫秒），用于排查保存卡在哪一步。</summary>
        public static string LastTiming = "";

        public static string DetectProfileName(IntPtr hwnd, out string rootName)
        {
            rootName = null;
            try
            {
                var root = System.Windows.Automation.AutomationElement.FromHandle(hwnd);
                if (root == null) return null;
                rootName = root.Current.Name;

                var candidates = new List<System.Windows.Automation.AutomationElement>();
                CollectElements(root, candidates, 0, 3, 60);

                foreach (var element in candidates)
                {
                    string name = null;
                    try { name = element.Current.Name; } catch { }
                    if (string.IsNullOrWhiteSpace(name)) continue;
                    var match = Regex.Match(name, "^(.*?)\\s+-\\s+(Google Chrome|Microsoft Edge|Chromium|360[^\\s]*)\\s+-\\s+(.+)$");
                    if (match.Success)
                    {
                        var profile = match.Groups[3].Value.Trim();
                        if (profile.Length > 0) return profile;
                    }
                }
            }
            catch
            {
            }
            return null;
        }

        private static void CollectElements(System.Windows.Automation.AutomationElement parent,
            List<System.Windows.Automation.AutomationElement> result, int depth, int maxDepth, int maxCount)
        {
            if (depth >= maxDepth || result.Count >= maxCount) return;
            System.Windows.Automation.AutomationElementCollection children;
            try
            {
                children = parent.FindAll(System.Windows.Automation.TreeScope.Children,
                    System.Windows.Automation.Condition.TrueCondition);
            }
            catch
            {
                return;
            }

            foreach (System.Windows.Automation.AutomationElement child in children)
            {
                if (child == null) continue;
                result.Add(child);
                if (result.Count >= maxCount) return;
                CollectElements(child, result, depth + 1, maxDepth, maxCount);
            }
        }

        /// <summary>窗口根节点名字：Chrome 会把它写成“页面标题 - Google Chrome - 配置名”。</summary>
        public static string RootName(IntPtr hwnd)
        {
            try
            {
                var root = System.Windows.Automation.AutomationElement.FromHandle(hwnd);
                if (root == null) return null;
                return root.Current.Name;
            }
            catch
            {
                return null;
            }
        }

        private static string TryGetValue(System.Windows.Automation.AutomationElement element)
        {
            try
            {
                object pattern;
                if (element.TryGetCurrentPattern(System.Windows.Automation.ValuePattern.Pattern, out pattern))
                {
                    return ((System.Windows.Automation.ValuePattern)pattern).Current.Value;
                }
            }
            catch
            {
            }
            return null;
        }

        private static bool IsOmniboxId(string id)
        {
            if (string.IsNullOrWhiteSpace(id)) return false;
            return EqualsIgnoreCase(id, "omnibox")
                || EqualsIgnoreCase(id, "view_1012")
                || EqualsIgnoreCase(id, "view_1013")
                || EqualsIgnoreCase(id, "view_1014");
        }

        private static bool IsOmniboxName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return false;
            return name.IndexOf("地址和搜索栏", StringComparison.OrdinalIgnoreCase) >= 0
                || name.IndexOf("Address and search bar", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        /// <summary>导出窗口的自动化控件树，用于排查“地址栏到底暴露成什么”。</summary>
        public static string DumpTree(IntPtr hwnd, int max)
        {
            var builder = new StringBuilder();
            builder.AppendLine("[");
            try
            {
                var root = System.Windows.Automation.AutomationElement.FromHandle(hwnd);
                var all = root.FindAll(System.Windows.Automation.TreeScope.Descendants,
                    System.Windows.Automation.Condition.TrueCondition);
                var count = Math.Min(all.Count, max);
                for (int i = 0; i < count; i++)
                {
                    var element = all[i] as System.Windows.Automation.AutomationElement;
                    if (element == null) continue;
                    var type = "";
                    var id = "";
                    var name = "";
                    var value = "";
                    try { type = element.Current.ControlType.ProgrammaticName; } catch { }
                    try { id = element.Current.AutomationId; } catch { }
                    try { name = element.Current.Name; } catch { }
                    try
                    {
                        object pattern;
                        if (element.TryGetCurrentPattern(System.Windows.Automation.ValuePattern.Pattern, out pattern))
                        {
                            value = ((System.Windows.Automation.ValuePattern)pattern).Current.Value;
                        }
                    }
                    catch { }
                    builder.Append("  {\"t\":\"").Append(JsonEscape(type))
                           .Append("\",\"id\":\"").Append(JsonEscape(Truncate(id, 40)))
                           .Append("\",\"n\":\"").Append(JsonEscape(Truncate(name, 60)))
                           .Append("\",\"v\":\"").Append(JsonEscape(Truncate(value, 160)))
                           .Append("\"}");
                    if (i < count - 1) builder.AppendLine(","); else builder.AppendLine();
                }
            }
            catch (Exception ex)
            {
                builder.AppendLine("  {\"error\":\"" + JsonEscape(ex.Message) + "\"}");
            }
            builder.AppendLine("]");
            return builder.ToString();
        }

        private static string Truncate(string value, int max)
        {
            if (string.IsNullOrEmpty(value)) return "";
            return value.Length <= max ? value : value.Substring(0, max);
        }

        public static string NormalizeUrl(string url)
        {
            if (string.IsNullOrWhiteSpace(url)) return null;
            var value = url.Trim();
            if (value.Length == 0) return null;
            if (value.IndexOf(' ') >= 0 && value.IndexOf("://") < 0) return null; // 地址栏里是搜索词，不是网址
            if (value.StartsWith("about:", StringComparison.OrdinalIgnoreCase)) return null;
            if (value.StartsWith("chrome:", StringComparison.OrdinalIgnoreCase)) return null;
            if (value.StartsWith("edge:", StringComparison.OrdinalIgnoreCase)) return null;
            if (value.StartsWith("chrome-extension://", StringComparison.OrdinalIgnoreCase)) return null;
            if (value.StartsWith("edge-extension://", StringComparison.OrdinalIgnoreCase)) return null;
            if (value.StartsWith("view-source:", StringComparison.OrdinalIgnoreCase)) return null;

            // 地址栏常常不带协议头（如 chatgpt.com/xxx），补全成 https
            if (value.IndexOf("://") < 0)
            {
                if (value.IndexOf('.') < 0 && value.IndexOf(':') < 0) return null;
                value = "https://" + value;
            }
            return value;
        }

        /// <summary>诊断用：把当前所有浏览器窗口的识别结果导出为 JSON。</summary>
        public static string BuildReport()
        {
            var builder = new StringBuilder();
            builder.AppendLine("[");
            bool first = true;
            foreach (var window in WindowTools.GetTopLevelWindows().Where(w => !w.IsMinimized))
            {
                var info = Probe(window.ProcessId, window.ExePath, window.Title, window.Hwnd);
                if (info == null) continue;
                if (first) dumpFirstWindowHwnd = window.Hwnd;
                if (!first) builder.AppendLine(",");
                first = false;
                var urlRead = ReadActiveUrlWithDiagnostics(window.Hwnd);
                string treeRoot;
                var treeProfile = DetectProfileName(window.Hwnd, out treeRoot);
                var tabUrls = ReadAllTabUrls(window.Hwnd, 12, 2500);
                var tabUrlsText = new StringBuilder();
                foreach (var tabUrl in tabUrls)
                {
                    if (tabUrlsText.Length > 0) tabUrlsText.Append(" , ");
                    tabUrlsText.Append(tabUrl);
                }
                builder.Append("  {\"title\":\"").Append(JsonEscape(window.Title))
                       .Append("\",\"process\":\"").Append(JsonEscape(window.ProcessName))
                       .Append("\",\"pid\":").Append(window.ProcessId)
                       .Append(",\"family\":\"").Append(JsonEscape(info.Family))
                       .Append("\",\"profile\":\"").Append(JsonEscape(info.Profile))
                       .Append("\",\"profile_name\":\"").Append(JsonEscape(info.ProfileName))
                       .Append("\",\"exe\":\"").Append(JsonEscape(info.ExePath))
                       .Append("\",\"url\":\"").Append(JsonEscape(urlRead.Url ?? ""))
                       .Append("\",\"omnibox\":").Append(urlRead.Omnibox ? "true" : "false")
                       .Append(",\"edits\":").Append(urlRead.EditCount)
                       .Append(",\"ms\":").Append(urlRead.Ms)
                       .Append(",\"root\":\"").Append(JsonEscape(RootName(window.Hwnd) ?? "")).Append("\"")
                       .Append(",\"treeprofile\":\"").Append(JsonEscape(treeProfile ?? "")).Append("\"")
                       .Append(",\"tabs\":").Append(tabUrls.Count)
                       .Append(",\"taburls\":\"").Append(JsonEscape(tabUrlsText.ToString())).Append("\"")
                       .Append(",\"why\":\"").Append(JsonEscape(urlRead.Error ?? ""))
                       .Append("\"}");
            }
            builder.AppendLine();
            builder.AppendLine("]");

            if (dumpFirstWindowHwnd != IntPtr.Zero)
            {
                builder.AppendLine("--- tree ---");
                builder.Append(DumpTree(dumpFirstWindowHwnd, 120));
            }
            return builder.ToString();
        }

        internal static IntPtr dumpFirstWindowHwnd = IntPtr.Zero;

        private static string JsonEscape(string value)
        {
            if (string.IsNullOrEmpty(value)) return "";
            var builder = new StringBuilder(value.Length + 8);
            foreach (var c in value)
            {
                switch (c)
                {
                    case '\\': builder.Append("\\\\"); break;
                    case '"': builder.Append("\\\""); break;
                    case '\r': builder.Append("\\r"); break;
                    case '\n': builder.Append("\\n"); break;
                    case '\t': builder.Append("\\t"); break;
                    default:
                        if (c < ' ') builder.Append("\\u").Append(((int)c).ToString("x4"));
                        else builder.Append(c);
                        break;
                }
            }
            return builder.ToString();
        }

        public static string KeywordFromTitle(string title)
        {
            var value = (title ?? "").Trim();
            var suffixes = new[]
            {
                " - Google Chrome", " - Microsoft Edge", " - Chromium", " - 比特浏览器", " - BitBrowser",
                " - 360极速浏览器", " - 360安全浏览器", " - QQ浏览器"
            };
            foreach (var suffix in suffixes)
            {
                if (value.EndsWith(suffix, StringComparison.OrdinalIgnoreCase))
                {
                    value = value.Substring(0, value.Length - suffix.Length).Trim();
                    break;
                }
            }
            if (value.Length > 60) value = value.Substring(0, 60);
            return value;
        }
    }

    /// <summary>读取 Chrome / Edge 的配置显示名。</summary>
    public static class ChromeProfiles
    {
        private static readonly object Sync = new object();
        private static readonly Dictionary<string, string> Cache = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        public static string GetDisplayName(string family, string profileDirectory)
        {
            if (string.IsNullOrWhiteSpace(profileDirectory)) return "";
            var key = (family ?? "") + "|" + profileDirectory;
            lock (Sync)
            {
                string hit;
                if (Cache.TryGetValue(key, out hit)) return hit;
            }

            var name = ReadName(family, profileDirectory);
            lock (Sync) { Cache[key] = name; }
            return name;
        }

        private class ProfileEntry
        {
            public string Dir;
            public string Name;
            public string UserName;
        }

        // Local State 有几 MB，每个窗口都读一遍会让保存卡好几秒，这里整个进程只解析一次
        private static readonly object StateSync = new object();
        private static readonly Dictionary<string, List<ProfileEntry>> StateCache =
            new Dictionary<string, List<ProfileEntry>>(StringComparer.OrdinalIgnoreCase);
        private static DateTime stateStamp = DateTime.MinValue;

        private static List<ProfileEntry> LoadEntries(string family)
        {
            lock (StateSync)
            {
                if (DateTime.UtcNow - stateStamp < TimeSpan.FromMinutes(5))
                {
                    List<ProfileEntry> hit;
                    if (StateCache.TryGetValue(family, out hit)) return hit;
                }
                else
                {
                    StateCache.Clear();
                }

                var list = ParseEntries(family);
                stateStamp = DateTime.UtcNow;
                StateCache[family] = list;
                return list;
            }
        }

        private static List<ProfileEntry> ParseEntries(string family)
        {
            var list = new List<ProfileEntry>();
            try
            {
                var local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                var userData = EqualsIgnoreCase(family, "edge")
                    ? System.IO.Path.Combine(local, "Microsoft", "Edge", "User Data")
                    : System.IO.Path.Combine(local, "Google", "Chrome", "User Data");
                var statePath = System.IO.Path.Combine(userData, "Local State");
                if (!File.Exists(statePath)) return list;

                var json = File.ReadAllText(statePath, Encoding.UTF8);
                // info_cache 里形如 "Profile 27":{"name":"GPT1半价-曹",...}
                foreach (Match block in Regex.Matches(json, "\"(Profile \\d+|Default)\"\\s*:\\s*\\{[^{}]*\\}"))
                {
                    var body = block.Value;
                    var dir = Regex.Match(body, "\"(Profile \\d+|Default)\"\\s*:").Groups[1].Value;
                    var nameMatch = Regex.Match(body, "\"name\"\\s*:\\s*\"([^\"]*)\"");
                    var userMatch = Regex.Match(body, "\"user_name\"\\s*:\\s*\"([^\"]*)\"");
                    list.Add(new ProfileEntry
                    {
                        Dir = dir,
                        Name = DecodeJsonString(nameMatch.Success ? nameMatch.Groups[1].Value : ""),
                        UserName = DecodeJsonString(userMatch.Success ? userMatch.Groups[1].Value : "")
                    });
                }
            }
            catch
            {
            }
            return list;
        }

        /// <summary>按界面树里读到的配置显示名反查配置目录（Profile 27 之类），用于冷启动时按配置打开。</summary>
        public static string FindDirectory(string family, string displayName, string fallbackDirectory)
        {
            if (string.IsNullOrWhiteSpace(displayName)) return fallbackDirectory ?? "";
            try
            {
                foreach (var entry in LoadEntries(family))
                {
                    if (BrowserProbe.NamesCompatible(entry.Name, displayName)) return entry.Dir;
                    if (!string.IsNullOrWhiteSpace(entry.UserName) && BrowserProbe.NamesCompatible(entry.UserName, displayName)) return entry.Dir;
                }
            }
            catch
            {
            }
            return fallbackDirectory ?? "";
        }

        private static string ReadName(string family, string profileDirectory)
        {
            try
            {
                foreach (var entry in LoadEntries(family))
                {
                    if (!EqualsIgnoreCase(entry.Dir, profileDirectory)) continue;
                    return string.IsNullOrWhiteSpace(entry.Name) ? profileDirectory : entry.Name;
                }
            }
            catch
            {
            }
            return profileDirectory;
        }

        private static string DecodeJsonString(string value)
        {
            if (string.IsNullOrEmpty(value) || value.IndexOf('\\') < 0) return value;
            return Regex.Replace(value, "\\\\u([0-9a-fA-F]{4})", m => ((char)Convert.ToInt32(m.Groups[1].Value, 16)).ToString());
        }

        private static bool EqualsIgnoreCase(string a, string b)
        {
            return string.Equals(a ?? "", b ?? "", StringComparison.OrdinalIgnoreCase);
        }
    }

    /// <summary>比特浏览器本地接口：按环境 ID 打开环境。</summary>
    public static class BitBrowserApi
    {
        private const string BaseUrl = "http://127.0.0.1:54345";
        private static readonly object Sync = new object();
        private static List<BitEnv> cache;
        private static DateTime cacheStamp = DateTime.MinValue;

        [DataContract]
        public class BitEnv
        {
            [DataMember(Name = "id")] public string Id { get; set; }
            [DataMember(Name = "name")] public string Name { get; set; }
            [DataMember(Name = "remark")] public string Remark { get; set; }
            [DataMember(Name = "seq")] public int Seq { get; set; }
        }

        private static bool EqualsIgnoreCase(string a, string b)
        {
            return string.Equals(a ?? "", b ?? "", StringComparison.OrdinalIgnoreCase);
        }

        [DataContract]
        private class BitListResponse
        {
            [DataMember(Name = "code")] public int Code { get; set; }
            [DataMember(Name = "data")] public BitListData Data { get; set; }
        }

        [DataContract]
        private class BitListData
        {
            [DataMember(Name = "list")] public List<BitEnv> List { get; set; }
        }

        [DataContract]
        private class BitOpenResponse
        {
            [DataMember(Name = "code")] public int Code { get; set; }
            [DataMember(Name = "msg")] public string Msg { get; set; }
        }

        public static List<BitEnv> ListEnvironments()
        {
            lock (Sync)
            {
                if (cache != null && DateTime.UtcNow - cacheStamp < TimeSpan.FromSeconds(30)) return cache;
            }

            var list = new List<BitEnv>();
            try
            {
                var json = Post("/browser/list", "{\"page\":0,\"pageSize\":200}");
                if (!string.IsNullOrWhiteSpace(json))
                {
                    using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(json)))
                    {
                        var serializer = new DataContractJsonSerializer(typeof(BitListResponse));
                        var response = serializer.ReadObject(stream) as BitListResponse;
                        if (response != null && response.Data != null && response.Data.List != null)
                        {
                            list = response.Data.List;
                        }
                    }
                }
            }
            catch
            {
            }

            lock (Sync)
            {
                cache = list;
                cacheStamp = DateTime.UtcNow;
            }
            return list;
        }

        public static string ResolveEnvironmentId(string windowTitle, string userDataDir)
        {
            var list = ListEnvironments();
            if (list.Count == 0) return null;

            var title = windowTitle ?? "";
            string bestId = null;
            int bestLength = 0;
            foreach (var env in list)
            {
                if (env == null || string.IsNullOrWhiteSpace(env.Name)) continue;
                if (title.IndexOf(env.Name, StringComparison.OrdinalIgnoreCase) >= 0 && env.Name.Length > bestLength)
                {
                    bestId = env.Id;
                    bestLength = env.Name.Length;
                }
            }
            if (!string.IsNullOrWhiteSpace(bestId)) return bestId;

            if (!string.IsNullOrWhiteSpace(userDataDir))
            {
                foreach (var env in list)
                {
                    if (env == null || string.IsNullOrWhiteSpace(env.Id)) continue;
                    if (userDataDir.IndexOf(env.Id, StringComparison.OrdinalIgnoreCase) >= 0) return env.Id;
                }
            }
            return null;
        }

        public static string NameOf(string envId, string fallback)
        {
            var list = ListEnvironments();
            var env = list.FirstOrDefault(x => x != null && EqualsIgnoreCase(x.Id, envId));
            if (env != null && !string.IsNullOrWhiteSpace(env.Name)) return env.Name;
            return string.IsNullOrWhiteSpace(fallback) ? envId : fallback;
        }

        public static bool OpenEnvironment(string envId, out string error)
        {
            error = null;
            if (string.IsNullOrWhiteSpace(envId))
            {
                error = "缺少环境 ID";
                return false;
            }

            try
            {
                var json = Post("/browser/open", "{\"id\":\"" + envId.Replace("\"", "") + "\"}");
                if (string.IsNullOrWhiteSpace(json))
                {
                    error = "本地接口没有响应（比特浏览器未启动？）";
                    return false;
                }
                using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(json)))
                {
                    var serializer = new DataContractJsonSerializer(typeof(BitOpenResponse));
                    var response = serializer.ReadObject(stream) as BitOpenResponse;
                    if (response != null && response.Code == 0) return true;
                    error = response == null ? "返回内容无法识别" : (string.IsNullOrWhiteSpace(response.Msg) ? "接口返回 code=" + response.Code : response.Msg);
                    return false;
                }
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        private static string Post(string path, string body)
        {
            var request = (System.Net.HttpWebRequest)System.Net.WebRequest.Create(BaseUrl + path);
            request.Method = "POST";
            request.ContentType = "application/json";
            request.Timeout = 3000;
            request.ReadWriteTimeout = 3000;
            var bytes = Encoding.UTF8.GetBytes(body ?? "{}");
            request.ContentLength = bytes.Length;
            using (var stream = request.GetRequestStream())
            {
                stream.Write(bytes, 0, bytes.Length);
            }
            using (var response = (System.Net.HttpWebResponse)request.GetResponse())
            using (var reader = new StreamReader(response.GetResponseStream(), Encoding.UTF8))
            {
                return reader.ReadToEnd();
            }
        }
    }

    public static class ProcessQuery
    {
        public static string GetCommandLine(int processId, out string executablePath)
        {
            executablePath = null;
            try
            {
                using (var searcher = new System.Management.ManagementObjectSearcher(
                    "SELECT CommandLine, ExecutablePath FROM Win32_Process WHERE ProcessId=" + processId))
                using (var results = searcher.Get())
                {
                    foreach (System.Management.ManagementObject item in results)
                    {
                        executablePath = Convert.ToString(item["ExecutablePath"]);
                        return Convert.ToString(item["CommandLine"]);
                    }
                }
            }
            catch
            {
            }
            return null;
        }
    }

    /// <summary>
    /// 应用启动器：移植自开源项目 biomes（AbdelGhafourRebbouh/biomes）的 AppLauncher。
    /// 支持普通桌面程序、Microsoft Store / UWP 应用（AUMID + COM 激活，失败回退 shell:AppsFolder）、
    /// Obsidian 仓库直链，以及慢启动应用的耐心等待。
    /// </summary>
    /// <summary>通过 UIA 调用应用自己的托盘图标唤起窗口（等同用户左键单击托盘图标）。
    /// QQ、微信这类自绘窗口被直接 ShowWindow 后应用内部状态不同步：内容区点不动、拖不动，
    /// 只有走它们自己的托盘唤起路径才能得到完全正常的窗口。</summary>
    public static class TrayIconInvoker
    {
        [DllImport("user32.dll")]
        private static extern bool SetCursorPos(int x, int y);
        [DllImport("user32.dll")]
        private static extern void mouse_event(uint dwFlags, uint dx, uint dy, uint dwData, UIntPtr dwExtraInfo);
        [DllImport("user32.dll")]
        private static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo);

        private const uint MouseEventLeftDown = 0x0002;
        private const uint MouseEventLeftUp = 0x0004;
        private const uint KeyEventKeyUp = 0x0002;
        private const byte VkEscape = 0x1B;

        /// <summary>
        /// 通过托盘图标唤起应用（等同用户点一下托盘）。windowProbe 返回目标应用当前已出现的窗口句柄
        /// （IntPtr.Zero 表示还没出现），用来确认托盘调用真的生效；不传则只确认"动作执行了"。
        /// </summary>
        public static bool TryInvoke(string processName, string title, Func<IntPtr> windowProbe = null)
        {
            if (string.IsNullOrWhiteSpace(processName) && string.IsNullOrWhiteSpace(title)) return false;
            bool ok = false;
            // UIA 调用可能被忙目标卡住：放到后台线程限时执行，超时就走 ShowWindow 回退
            var worker = new Thread(() =>
            {
                try { ok = InvokeCore(processName, title, windowProbe); } catch { ok = false; }
            });
            worker.SetApartmentState(ApartmentState.MTA);
            worker.IsBackground = true;
            worker.Start();
            // 展开溢出飞出窗 + 等窗口出现 + 真实点击兜底，最坏情况比单纯 Invoke 慢，限时放宽
            if (!worker.Join(15000))
            {
                // 不能 Abort：UIA 卡在原生调用里时 Abort 要等调用返回才生效，还会留下 COM 状态不一致的线程。
                // worker 是后台线程，超时后放任它自己结束，调用方直接走 ShowWindow 回退。
                return false;
            }
            return ok;
        }

        private static bool InvokeCore(string processName, string title, Func<IntPtr> windowProbe)
        {
            var desktop = WA.AutomationElement.RootElement;
            var tray = desktop.FindFirst(WA.TreeScope.Children,
                new WA.PropertyCondition(WA.AutomationElement.ClassNameProperty, "Shell_TrayWnd"));
            var icon = FindTrayIcon(tray, processName, title);
            bool flyoutOpened = false;
            if (icon == null)
            {
                // 图标被收纳进溢出区：Win11 溢出窗口的 UIA 树只在飞出窗打开时才暴露内容，
                // 必须先点"显示隐藏的图标"把飞出窗展开，再在里面找（WorkBuddy / Epic 的图标都在这里）
                var chevron = FindChevron(tray);
                if (chevron != null)
                {
                    InvokeElement(chevron);
                    Thread.Sleep(1200);
                    flyoutOpened = true;
                    var overflow = desktop.FindFirst(WA.TreeScope.Children,
                        new WA.PropertyCondition(WA.AutomationElement.ClassNameProperty, "TopLevelWindowForOverflowXamlIsland"));
                    if (overflow != null) icon = FindTrayIcon(overflow, processName, title);
                }
            }
            if (icon == null)
            {
                if (flyoutOpened) CloseFlyout();
                return false;
            }

            var invoke = icon.GetCurrentPattern(WA.InvokePattern.Pattern) as WA.InvokePattern;
            bool acted = false;
            if (invoke != null)
            {
                invoke.Invoke();
                acted = true;
            }

            if (windowProbe == null)
            {
                if (flyoutOpened) CloseFlyout();
                return acted;
            }

            // InvokePattern 对部分 XAML 溢出按钮不触发应用回调（WorkBuddy / Epic 实测）：
            // 先等一小会儿，窗口没出现就改用真实鼠标点击图标中心（等同用户亲手点）。
            for (int i = 0; i < 12; i++)
            {
                Thread.Sleep(250);
                if (windowProbe() != IntPtr.Zero) { if (flyoutOpened) CloseFlyout(); return true; }
            }
            ClickElement(icon);
            for (int i = 0; i < 12; i++)
            {
                Thread.Sleep(250);
                if (windowProbe() != IntPtr.Zero) { if (flyoutOpened) CloseFlyout(); return true; }
            }
            if (flyoutOpened) CloseFlyout();
            return acted;
        }

        private static WA.AutomationElement FindChevron(WA.AutomationElement tray)
        {
            if (tray == null) return null;
            var buttons = tray.FindAll(WA.TreeScope.Descendants, WA.Condition.TrueCondition);
            foreach (WA.AutomationElement el in buttons)
            {
                var name = (el.Current.Name ?? "").Trim();
                if (name.Length == 0) continue;
                if (name.IndexOf("显示隐藏", StringComparison.Ordinal) >= 0 ||
                    name.IndexOf("Show hidden", StringComparison.OrdinalIgnoreCase) >= 0)
                    return el;
            }
            return null;
        }

        private static void InvokeElement(WA.AutomationElement el)
        {
            if (el == null) return;
            var invoke = el.GetCurrentPattern(WA.InvokePattern.Pattern) as WA.InvokePattern;
            if (invoke != null)
            {
                invoke.Invoke();
                return;
            }
            ClickElement(el);
        }

        private static void ClickElement(WA.AutomationElement el)
        {
            try
            {
                var r = el.Current.BoundingRectangle;
                if (r.Width <= 0 || r.Height <= 0) return;
                int x = (int)(r.Left + r.Width / 2);
                int y = (int)(r.Top + r.Height / 2);
                SetCursorPos(x, y);
                Thread.Sleep(120);
                mouse_event(MouseEventLeftDown, 0, 0, 0, UIntPtr.Zero);
                Thread.Sleep(60);
                mouse_event(MouseEventLeftUp, 0, 0, 0, UIntPtr.Zero);
            }
            catch { }
        }

        private static void CloseFlyout()
        {
            keybd_event(VkEscape, 0, 0, UIntPtr.Zero);
            Thread.Sleep(60);
            keybd_event(VkEscape, 0, KeyEventKeyUp, UIntPtr.Zero);
        }

        private static WA.AutomationElement FindTrayIcon(WA.AutomationElement container, string processName, string title)
        {
            if (container == null) return null;
            var buttons = container.FindAll(WA.TreeScope.Descendants, WA.Condition.TrueCondition);
            var loose = new List<WA.AutomationElement>();
            foreach (WA.AutomationElement el in buttons)
            {
                var name = (el.Current.Name ?? "").Trim();
                if (name.Length == 0) continue;
                var cls = el.Current.ClassName ?? "";
                // 排除任务栏上的窗口按钮（"QQ - 1 个运行窗口"这种）
                if (cls.IndexOf("TaskListButton", StringComparison.OrdinalIgnoreCase) >= 0) continue;
                // 精确 / 前缀命中直接采用，立即返回
                if (MatchesIconName(name, processName, title)) return el;
                if (ContainsIconName(name, processName, title)) loose.Add(el);
            }
            if (loose.Count == 0) return null;
            if (loose.Count == 1) return loose[0];
            // 同名应用可能有多个相似图标（如国内版"WorkBuddy"与国际版"WorkBuddy AI"，两者都 Contains "WorkBuddy"）：
            // 宽松命中择优——图标名精确等于布局标题的优先，其次取名字更短的（去掉修饰词的图标名更可能是主图标）。
            var tt = (title ?? "").Trim();
            WA.AutomationElement best = null;
            int bestScore = int.MaxValue;
            int bestLen = int.MaxValue;
            foreach (var el in loose)
            {
                var name = (el.Current.Name ?? "").Trim();
                int score = (tt.Length > 1 && string.Equals(name, tt, StringComparison.OrdinalIgnoreCase)) ? 0 : 1;
                if (score < bestScore || (score == bestScore && name.Length < bestLen))
                {
                    best = el;
                    bestScore = score;
                    bestLen = name.Length;
                }
            }
            return best;
        }

        private static bool MatchesIconName(string name, string processName, string title)
        {
            var pn = (processName ?? "").Trim();
            var tt = (title ?? "").Trim();
            if (pn.Length > 0 &&
                (string.Equals(name, pn, StringComparison.OrdinalIgnoreCase) ||
                 name.StartsWith(pn + " ", StringComparison.OrdinalIgnoreCase) ||
                 name.StartsWith(pn + ":", StringComparison.OrdinalIgnoreCase) ||
                 name.StartsWith(pn + "(" , StringComparison.OrdinalIgnoreCase)))
                return true;
            if (tt.Length > 1 && string.Equals(name, tt, StringComparison.Ordinal)) return true;
            return false;
        }

        private static bool ContainsIconName(string name, string processName, string title)
        {
            var pn = (processName ?? "").Trim();
            var tt = (title ?? "").Trim();
            if (tt.Length > 1 && name.Contains(tt)) return true;
            if (pn.Length > 1 && name.Contains(pn)) return true;
            return false;
        }
    }

    public static class AppLauncher
    {
        private const int ErrorInsufficientBuffer = 122;
        private const uint ProcessQueryLimitedInformation = 0x1000;
        private const uint SeeMaskNoCloseProcess = 0x00000040;
        private const uint SeeMaskFlagNoUI = 0x00000400;
        private const int SwShowNormal = 1;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetApplicationUserModelId(IntPtr hProcess, ref uint appModelIdLength, StringBuilder appModelId);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr OpenProcess(uint access, bool inheritHandle, int processId);

        [DllImport("kernel32.dll")]
        private static extern bool CloseHandle(IntPtr handle);

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct SHELLEXECUTEINFO
        {
            public int cbSize;
            public uint fMask;
            public IntPtr hwnd;
            public string lpVerb;
            public string lpFile;
            public string lpParameters;
            public string lpDirectory;
            public int nShow;
            public IntPtr hInstApp;
            public IntPtr lpIDList;
            public string lpClass;
            public IntPtr hkeyClass;
            public uint dwHotKey;
            public IntPtr hIconOrMonitor;
            public IntPtr hProcess;
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool ShellExecuteEx(ref SHELLEXECUTEINFO info);

        [ComImport, Guid("2e941141-7f97-4756-ba1d-9decde894a3d"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IApplicationActivationManager
        {
            [PreserveSig]
            int ActivateApplication([MarshalAs(UnmanagedType.LPWStr)] string appUserModelId,
                                    [MarshalAs(UnmanagedType.LPWStr)] string arguments,
                                    int options, out uint processId);
            [PreserveSig]
            int ActivateForFile([MarshalAs(UnmanagedType.LPWStr)] string appUserModelId,
                                IntPtr itemArray, [MarshalAs(UnmanagedType.LPWStr)] string verb, out uint processId);
            [PreserveSig]
            int ActivateForProtocol([MarshalAs(UnmanagedType.LPWStr)] string appUserModelId,
                                    IntPtr itemArray, out uint processId);
        }

        [ComImport, Guid("45BA127D-10A8-46EA-8AB7-56EA9078943C")]
        private class ApplicationActivationManager
        {
        }

        /// <summary>托管在 ApplicationFrameHost 里的 Store 应用解析结果。</summary>
        public class AppIdentity
        {
            public int ProcessId;
            public string ProcessName;
            public string ExePath;
            public string Aumid;
        }

        private class ObsidianVaultInfo
        {
            public string Id;
            public string Path;
            public string Name;
            public bool Open;
            public long Ts;
        }

        private static bool EqualsIgnoreCase(string a, string b)
        {
            return string.Equals(a ?? "", b ?? "", StringComparison.OrdinalIgnoreCase);
        }

        private static bool ContainsIgnoreCase(string text, string value)
        {
            if (string.IsNullOrEmpty(value)) return true;
            return (text ?? "").IndexOf(value, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        // ───────────── AUMID（Microsoft Store / UWP 应用） ─────────────

        public static bool IsValidAumid(string aumid)
        {
            if (string.IsNullOrWhiteSpace(aumid)) return false;
            var sep = aumid.IndexOf('!');
            return sep > 0 && sep < aumid.Length - 1 && aumid.IndexOf('!', sep + 1) < 0;
        }

        public static bool IsPackagedAppPath(string path)
        {
            return !string.IsNullOrEmpty(path) &&
                   path.IndexOf("\\WindowsApps\\", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        public static bool RequiresPackagedActivation(LayoutItem item)
        {
            if (item == null) return false;
            if (IsPackagedAppPath(item.ExePath)) return true;
            // 没有 exe 路径却带 AUMID（旧布局或读不到路径）时才退回 AUMID 激活；
            // 普通桌面程序（QQ、滴答清单等自己设了 AppUserModelID 的 Electron 应用）仍按 exe 启动
            return string.IsNullOrWhiteSpace(item.ExePath) && IsValidAumid(item.Aumid);
        }

        private static string ReadAumidFromHandle(IntPtr handle)
        {
            uint length = 0;
            int rc = GetApplicationUserModelId(handle, ref length, null);
            if (rc != ErrorInsufficientBuffer || length == 0) return "";
            var buffer = new StringBuilder((int)length);
            rc = GetApplicationUserModelId(handle, ref length, buffer);
            return rc == 0 ? buffer.ToString() : "";
        }

        private static readonly Guid AppUserModelIdFmtid = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3");
        private const uint AppUserModelIdPid = 5;
        private static readonly Guid PropertyStoreIid = new Guid("886d8eeb-8cf2-4446-8d02-cdba1dbdcf99");

        [DllImport("shell32.dll")]
        private static extern int SHGetPropertyStoreForWindow(IntPtr hwnd, ref Guid iid, out IPropertyStore propertyStore);

        [DllImport("ole32.dll")]
        private static extern int PropVariantClear(ref PROPVARIANT pvar);

        [ComImport, Guid("886d8eeb-8cf2-4446-8d02-cdba1dbdcf99"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IPropertyStore
        {
            [PreserveSig] int GetCount(out uint cProps);
            [PreserveSig] int GetAt(uint iProp, out PROPERTYKEY pkey);
            [PreserveSig] int GetValue(ref PROPERTYKEY key, out PROPVARIANT pv);
            [PreserveSig] int SetValue(ref PROPERTYKEY key, ref PROPVARIANT pv);
            [PreserveSig] int Commit();
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct PROPERTYKEY
        {
            public Guid fmtid;
            public uint pid;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct PROPVARIANT
        {
            public ushort vt;
            public ushort wReserved1;
            public ushort wReserved2;
            public ushort wReserved3;
            public IntPtr ptr;
            public IntPtr ptr2;
        }

        /// <summary>读取窗口的 AppUserModelID（与 biomes 的 QueryWindowAumid 相同：SHGetPropertyStoreForWindow + PKEY_AppUserModel_ID）。</summary>
        public static string GetAumidForWindow(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return "";
            IPropertyStore store = null;
            try
            {
                var iid = PropertyStoreIid;
                int hr = SHGetPropertyStoreForWindow(hwnd, ref iid, out store);
                if (hr < 0 || store == null) return "";
                var key = new PROPERTYKEY { fmtid = AppUserModelIdFmtid, pid = AppUserModelIdPid };
                PROPVARIANT value;
                hr = store.GetValue(ref key, out value);
                if (hr < 0) return "";
                try
                {
                    if (value.vt == 31 && value.ptr != IntPtr.Zero)
                    {
                        var text = Marshal.PtrToStringUni(value.ptr);
                        return text ?? "";
                    }
                    return "";
                }
                finally
                {
                    try { PropVariantClear(ref value); } catch { }
                }
            }
            catch { return ""; }
            finally
            {
                if (store != null)
                {
                    try { Marshal.ReleaseComObject(store); } catch { }
                }
            }
        }

        public static string GetAumidForProcess(int processId)
        {
            if (processId <= 0) return "";
            IntPtr handle = IntPtr.Zero;
            try
            {
                handle = OpenProcess(ProcessQueryLimitedInformation, false, processId);
                if (handle == IntPtr.Zero) return "";
                return ReadAumidFromHandle(handle);
            }
            catch { return ""; }
            finally
            {
                if (handle != IntPtr.Zero)
                {
                    try { CloseHandle(handle); } catch { }
                }
            }
        }

        /// <summary>
        /// 解析 ApplicationFrameHost 窗口里真正承载的应用：枚举可见子窗口，找到属于独立进程且带 AUMID 的那个。
        /// 找不到子进程窗口时，退而使用外层窗口的 AUMID（激活与匹配仍可用）。
        /// </summary>
        public static AppIdentity ResolveHostedApp(IntPtr hwnd, string windowAumid)
        {
            try
            {
                if (string.IsNullOrEmpty(windowAumid)) windowAumid = GetAumidForWindow(hwnd);
                uint hostPid;
                Native.GetWindowThreadProcessId(hwnd, out hostPid);
                AppIdentity found = null;
                Native.EnumChildWindows(hwnd, (child, lparam) =>
                {
                    if (found != null) return false;
                    if (!Native.IsWindowVisible(child)) return true;
                    uint pid;
                    Native.GetWindowThreadProcessId(child, out pid);
                    if (pid == 0 || pid == hostPid) return true;
                    var childAumid = GetAumidForProcess((int)pid);
                    if (!IsValidAumid(childAumid)) return true;
                    if (IsValidAumid(windowAumid) && !EqualsIgnoreCase(childAumid, windowAumid)) return true;
                    string name = "";
                    try { name = Process.GetProcessById((int)pid).ProcessName; } catch { }
                    found = new AppIdentity
                    {
                        ProcessId = (int)pid,
                        ProcessName = name,
                        ExePath = WindowTools.GetProcessPath((int)pid),
                        Aumid = childAumid
                    };
                    return false;
                }, IntPtr.Zero);
                if (found != null) return found;
                if (IsValidAumid(windowAumid))
                {
                    return new AppIdentity { ProcessId = 0, ProcessName = "", ExePath = "", Aumid = windowAumid };
                }
            }
            catch { }
            return null;
        }

        private static List<string> ReadManifestAppIds(string packageRoot)
        {
            var ids = new List<string>();
            try
            {
                var manifestPath = Path.Combine(packageRoot, "AppxManifest.xml");
                if (!File.Exists(manifestPath)) return ids;
                var xml = File.ReadAllText(manifestPath, Encoding.UTF8);
                foreach (Match match in Regex.Matches(xml, "<Application\\b[^>]*\\bId\\s*=\\s*\"([^\"]+)\"", RegexOptions.IgnoreCase))
                {
                    var id = match.Groups[1].Value;
                    if (!string.IsNullOrWhiteSpace(id) && !ids.Any(x => EqualsIgnoreCase(x, id))) ids.Add(id);
                }
            }
            catch { }
            return ids;
        }

        /// <summary>从 WindowsApps 下的包路径推出包族名（PackageFamilyName）与包根目录。</summary>
        private static bool TryGetPackageFamilyName(string path, out string packageFamilyName, out string packageRoot)
        {
            packageFamilyName = "";
            packageRoot = "";
            try
            {
                if (string.IsNullOrWhiteSpace(path)) return false;
                var marker = "\\WindowsApps\\";
                var markerIndex = path.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
                if (markerIndex < 0) return false;
                var start = markerIndex + marker.Length;
                var end = path.IndexOf('\\', start);
                var folder = end < 0 ? path.Substring(start) : path.Substring(start, end - start);
                if (folder.Length == 0) return false;
                var hashSep = folder.LastIndexOf("__", StringComparison.Ordinal);
                if (hashSep < 0 || hashSep + 2 >= folder.Length) return false;
                var left = folder.Substring(0, hashSep);
                var archSep = left.LastIndexOf('_');
                if (archSep < 0) return false;
                left = left.Substring(0, archSep);
                var verSep = left.LastIndexOf('_');
                if (verSep <= 0) return false;
                packageFamilyName = left.Substring(0, verSep) + "_" + folder.Substring(hashSep + 2);
                packageRoot = path.Substring(0, start) + folder;
                return true;
            }
            catch { return false; }
        }

        public static string GuessAumidFromPackagedPath(string path, string appIdHint)
        {
            string pfn, root;
            if (!TryGetPackageFamilyName(path, out pfn, out root)) return "";
            var ids = ReadManifestAppIds(root);
            var appId = ids.Count > 0 ? ids[0] : "";
            if (string.IsNullOrWhiteSpace(appId))
            {
                appId = (appIdHint ?? "").Trim();
                if (appId.Length == 0 || EqualsIgnoreCase(appId, "App"))
                {
                    var exe = Path.GetFileName(path ?? "");
                    if (EqualsIgnoreCase(exe, "Spotify.exe")) appId = "Spotify";
                    else
                    {
                        appId = exe;
                        var dot = appId.LastIndexOf('.');
                        if (dot > 0) appId = appId.Substring(0, dot);
                    }
                }
            }
            if (string.IsNullOrWhiteSpace(appId)) appId = "App";
            return pfn + "!" + appId;
        }

        /// <summary>列出可能的 AUMID：优先保存时记录的，其次按包清单与 exe 名推导。</summary>
        public static List<string> ResolveAumidCandidates(LayoutItem item)
        {
            var result = new List<string>();
            if (item == null) return result;
            Action<string> add = delegate(string value)
            {
                if (!IsValidAumid(value)) return;
                if (result.Any(x => EqualsIgnoreCase(x, value))) return;
                result.Add(value);
            };

            add(item.Aumid);
            if (IsPackagedAppPath(item.ExePath))
            {
                string pfn, root;
                if (TryGetPackageFamilyName(item.ExePath, out pfn, out root))
                {
                    foreach (var manifestId in ReadManifestAppIds(root)) add(pfn + "!" + manifestId);
                    var exeName = string.IsNullOrWhiteSpace(item.ProcessName) ? Path.GetFileName(item.ExePath) : item.ProcessName;
                    var stem = exeName ?? "";
                    var dot = stem.LastIndexOf('.');
                    if (dot > 0) stem = stem.Substring(0, dot);
                    add(pfn + "!" + stem);
                    add(pfn + "!App");
                }
            }
            return result;
        }

        private static bool TryActivateWithCom(string aumid, out uint processId)
        {
            processId = 0;
            object comObject = null;
            try
            {
                comObject = new ApplicationActivationManager();
                var manager = comObject as IApplicationActivationManager;
                if (manager == null) return false;
                int hr = manager.ActivateApplication(aumid, null, 0, out processId);
                return hr >= 0;
            }
            catch
            {
                return false;
            }
            finally
            {
                if (comObject != null)
                {
                    try { Marshal.ReleaseComObject(comObject); } catch { }
                }
            }
        }

        private static bool ActivateViaAppsFolder(string aumid)
        {
            if (!IsValidAumid(aumid)) return false;
            try
            {
                var info = new SHELLEXECUTEINFO();
                info.cbSize = Marshal.SizeOf(typeof(SHELLEXECUTEINFO));
                info.fMask = SeeMaskFlagNoUI | SeeMaskNoCloseProcess;
                info.lpVerb = "open";
                info.lpFile = "shell:AppsFolder\\" + aumid;
                info.nShow = SwShowNormal;
                if (!ShellExecuteEx(ref info)) return false;
                if (info.hProcess != IntPtr.Zero) CloseHandle(info.hProcess);
                return true;
            }
            catch { return false; }
        }

        public static bool LaunchPackagedApp(string aumid)
        {
            if (!IsValidAumid(aumid)) return false;
            uint pid;
            if (TryActivateWithCom(aumid, out pid)) return true;
            return ActivateViaAppsFolder(aumid);
        }

        public static bool LaunchPackagedAppForItem(LayoutItem item, out string error)
        {
            error = null;
            var candidates = ResolveAumidCandidates(item);
            if (candidates.Count == 0)
            {
                error = "没有可用的应用标识（AUMID），请在应用打开时重新保存这个布局";
                return false;
            }
            for (int i = 0; i < candidates.Count; i++)
            {
                uint pid;
                if (TryActivateWithCom(candidates[i], out pid)) return true;
            }
            for (int i = 0; i < candidates.Count; i++)
            {
                if (ActivateViaAppsFolder(candidates[i])) return true;
            }
            error = "无法启动应用（AUMID: " + candidates[0] + "）";
            return false;
        }

        // ───────────── Obsidian 仓库链接 ─────────────

        public static bool IsObsidianExe(string exeOrPath)
        {
            if (string.IsNullOrWhiteSpace(exeOrPath)) return false;
            try { return EqualsIgnoreCase(Path.GetFileName(exeOrPath.Trim()), "Obsidian.exe"); }
            catch { return false; }
        }

        public static bool IsObsidianApp(string exeOrPath, string processName)
        {
            return IsObsidianExe(exeOrPath) || EqualsIgnoreCase(processName, "obsidian");
        }

        private static string UnescapeJson(string value)
        {
            if (string.IsNullOrEmpty(value)) return "";
            return Regex.Replace(value, "\\\\(u[0-9a-fA-F]{4}|.)", delegate(Match m)
            {
                var token = m.Groups[1].Value;
                if (token.Length > 1 && token[0] == 'u') return ((char)Convert.ToInt32(token.Substring(1), 16)).ToString();
                switch (token)
                {
                    case "n": return "\n";
                    case "r": return "\r";
                    case "t": return "\t";
                    default: return token;
                }
            });
        }

        private static List<ObsidianVaultInfo> LoadObsidianVaults()
        {
            var vaults = new List<ObsidianVaultInfo>();
            try
            {
                var appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
                var configPath = Path.Combine(appData, "obsidian", "obsidian.json");
                if (!File.Exists(configPath)) return vaults;
                var json = File.ReadAllText(configPath, Encoding.UTF8);
                var vaultsMatch = Regex.Match(json, "\"vaults\"\\s*:\\s*\\{(.*)\\}", RegexOptions.Singleline);
                if (!vaultsMatch.Success) return vaults;
                var body = vaultsMatch.Groups[1].Value;
                foreach (Match entry in Regex.Matches(body, "\"([^\"]+)\"\\s*:\\s*\\{([^{}]*)\\}", RegexOptions.Singleline))
                {
                    var id = UnescapeJson(entry.Groups[1].Value);
                    var obj = entry.Groups[2].Value;
                    var pathMatch = Regex.Match(obj, "\"path\"\\s*:\\s*\"((?:\\\\.|[^\"\\\\])*)\"");
                    if (!pathMatch.Success) continue;
                    var vault = new ObsidianVaultInfo { Id = id, Path = UnescapeJson(pathMatch.Groups[1].Value) };
                    var tsMatch = Regex.Match(obj, "\"ts\"\\s*:\\s*(\\d+)");
                    long ts;
                    if (tsMatch.Success && long.TryParse(tsMatch.Groups[1].Value, out ts)) vault.Ts = ts;
                    vault.Open = Regex.IsMatch(obj, "\"open\"\\s*:\\s*true");
                    try { vault.Name = Path.GetFileName(vault.Path.TrimEnd('\\', '/')); } catch { vault.Name = ""; }
                    if (vault.Id.Length > 0) vaults.Add(vault);
                }
                vaults = vaults.OrderByDescending(v => v.Ts).ToList();
            }
            catch { }
            return vaults;
        }

        private static bool LooksLikeObsidianAppLabel(string value)
        {
            var lower = (value ?? "").Trim().ToLowerInvariant();
            if (lower == "obsidian") return true;
            if (lower.StartsWith("obsidian ", StringComparison.Ordinal))
            {
                var rest = lower.Substring(9).Trim();
                if (rest.Length == 0) return true;
                return rest.All(c => char.IsDigit(c) || c == '.');
            }
            return false;
        }

        private static string StripObsidianAppSuffix(string title)
        {
            title = (title ?? "").Trim();
            var lower = title.ToLowerInvariant();
            var marker = " - obsidian";
            var pos = lower.LastIndexOf(marker, StringComparison.Ordinal);
            if (pos < 0) return title;
            var after = lower.Substring(pos + marker.Length);
            if (after.Length == 0 || after[0] == ' ')
            {
                var rest = after.Trim();
                if (rest.Length == 0 || rest.All(c => char.IsDigit(c) || c == '.'))
                    return title.Substring(0, pos).Trim();
            }
            return title;
        }

        private static string ExtractVaultCandidateFromTitle(string windowTitle)
        {
            var core = StripObsidianAppSuffix(windowTitle);
            if (core.Length == 0) return "";
            var dash = core.LastIndexOf(" - ", StringComparison.Ordinal);
            if (dash >= 0 && dash + 3 < core.Length) return core.Substring(dash + 3).Trim();
            return core.Trim();
        }

        private static string UriFromVault(ObsidianVaultInfo vault)
        {
            if (vault == null) return "";
            if (!string.IsNullOrEmpty(vault.Id)) return "obsidian://open?vault=" + Uri.EscapeDataString(vault.Id);
            if (!string.IsNullOrEmpty(vault.Name)) return "obsidian://open?vault=" + Uri.EscapeDataString(vault.Name);
            return "";
        }

        private static string ExtractVaultParam(string uri)
        {
            if (string.IsNullOrEmpty(uri)) return "";
            var key = "vault=";
            var pos = uri.IndexOf(key, StringComparison.OrdinalIgnoreCase);
            if (pos < 0) return "";
            var start = pos + key.Length;
            var end = uri.IndexOf('&', start);
            var raw = end < 0 ? uri.Substring(start) : uri.Substring(start, end - start);
            try { return Uri.UnescapeDataString(raw.Replace("+", " ")).Trim(); }
            catch { return raw.Trim(); }
        }

        private static bool VaultParamIsKnown(string vaultParam, List<ObsidianVaultInfo> vaults)
        {
            if (string.IsNullOrWhiteSpace(vaultParam) || LooksLikeObsidianAppLabel(vaultParam)) return false;
            for (int i = 0; i < vaults.Count; i++)
            {
                if (EqualsIgnoreCase(vaultParam, vaults[i].Id) || EqualsIgnoreCase(vaultParam, vaults[i].Name)) return true;
            }
            return false;
        }

        private static string MatchVaultUriFromTitle(string windowTitle, List<ObsidianVaultInfo> vaults)
        {
            if (string.IsNullOrWhiteSpace(windowTitle)) return "";
            if (vaults == null) vaults = new List<ObsidianVaultInfo>();
            if (vaults.Count == 0)
            {
                var candidateOnly = ExtractVaultCandidateFromTitle(windowTitle);
                if (candidateOnly.Length > 0 && !LooksLikeObsidianAppLabel(candidateOnly))
                    return "obsidian://open?vault=" + Uri.EscapeDataString(candidateOnly);
                return "";
            }

            // 优先匹配已注册仓库：先去掉标题末尾的 "- Obsidian 1.x" 应用后缀，
            // 避免仓库名恰好叫 Obsidian 时误把应用名当仓库名（最长匹配优先）
            var titleCore = StripObsidianAppSuffix(windowTitle);
            ObsidianVaultInfo best = null;
            var bestLen = 0;
            for (int i = 0; i < vaults.Count; i++)
            {
                var v = vaults[i];
                if (string.IsNullOrEmpty(v.Name)) continue;
                if (ContainsIgnoreCase(titleCore, v.Name) && v.Name.Length > bestLen)
                {
                    best = v;
                    bestLen = v.Name.Length;
                }
            }
            if (best != null) return UriFromVault(best);

            var candidate = ExtractVaultCandidateFromTitle(windowTitle);
            if (candidate.Length > 0 && !LooksLikeObsidianAppLabel(candidate))
            {
                for (int i = 0; i < vaults.Count; i++)
                {
                    if (EqualsIgnoreCase(candidate, vaults[i].Name) || EqualsIgnoreCase(candidate, vaults[i].Id))
                        return UriFromVault(vaults[i]);
                }
                return "obsidian://open?vault=" + Uri.EscapeDataString(candidate);
            }

            // 兜底：当前打开的仓库，其次最近使用的仓库
            for (int i = 0; i < vaults.Count; i++)
            {
                if (vaults[i].Open && Directory.Exists(vaults[i].Path)) return UriFromVault(vaults[i]);
            }
            for (int i = 0; i < vaults.Count; i++)
            {
                if (Directory.Exists(vaults[i].Path)) return UriFromVault(vaults[i]);
            }
            if (vaults.Count > 0) return UriFromVault(vaults[0]);
            return "";
        }

        /// <summary>按窗口标题生成 Obsidian 仓库链接（保存布局时记录）。</summary>
        public static string BuildObsidianLaunchUri(string windowTitle)
        {
            if (string.IsNullOrWhiteSpace(windowTitle)) return null;
            var uri = MatchVaultUriFromTitle(windowTitle, LoadObsidianVaults());
            return string.IsNullOrWhiteSpace(uri) ? null : uri;
        }

        /// <summary>恢复时决定用哪个 Obsidian 仓库链接：优先验证保存的链接，其次按标题重算。</summary>
        public static string ResolveObsidianLaunchUri(LayoutItem item)
        {
            if (item == null) return "";
            var vaults = LoadObsidianVaults();
            if (!string.IsNullOrWhiteSpace(item.LaunchUri))
            {
                var param = ExtractVaultParam(item.LaunchUri);
                if (VaultParamIsKnown(param, vaults)) return item.LaunchUri;
                // 旧版错误链接（把“Obsidian 1.13.6”当仓库名）忽略；配置为空时保留原链接
                if (!string.IsNullOrWhiteSpace(param) && !LooksLikeObsidianAppLabel(param) && vaults.Count == 0)
                    return item.LaunchUri;
            }
            if (!string.IsNullOrWhiteSpace(item.Title))
            {
                var built = MatchVaultUriFromTitle(item.Title, vaults);
                if (built.Length > 0) return built;
            }
            for (int i = 0; i < vaults.Count; i++)
            {
                if (vaults[i].Open && Directory.Exists(vaults[i].Path)) return UriFromVault(vaults[i]);
            }
            for (int i = 0; i < vaults.Count; i++)
            {
                if (Directory.Exists(vaults[i].Path)) return UriFromVault(vaults[i]);
            }
            return "";
        }

        public static bool LaunchObsidianWithUri(string launchUri, string preferredExe, out string error)
        {
            error = null;
            if (string.IsNullOrWhiteSpace(launchUri))
            {
                error = "没有可用的 Obsidian 仓库链接";
                return false;
            }
            var exe = "";
            if (IsObsidianExe(preferredExe) && File.Exists(preferredExe)) exe = preferredExe;
            if (exe.Length == 0)
            {
                var local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                var candidates = new List<string>
                {
                    Path.Combine(local, "Programs", "Obsidian", "Obsidian.exe"),
                    Path.Combine(local, "Obsidian", "Obsidian.exe")
                };
                for (int i = 0; i < candidates.Count; i++)
                {
                    if (File.Exists(candidates[i])) { exe = candidates[i]; break; }
                }
            }
            if (exe.Length == 0)
            {
                error = "找不到 Obsidian 程序（%LocalAppData%\\Programs\\Obsidian\\Obsidian.exe）";
                return false;
            }
            try
            {
                var psi = new ProcessStartInfo
                {
                    FileName = exe,
                    Arguments = "\"" + launchUri + "\"",
                    UseShellExecute = false,
                    WorkingDirectory = Path.GetDirectoryName(exe) ?? ""
                };
                Process.Start(psi);
                return true;
            }
            catch (Exception ex)
            {
                error = "启动 Obsidian 失败: " + ex.Message;
                return false;
            }
        }

        // ───────────── 慢启动应用 ─────────────

        /// <summary>Electron / Chromium 宿主启动慢、窗口出现晚，需要多等一会儿。</summary>
        public static bool IsFragileElectronHost(string exeOrPath)
        {
            if (string.IsNullOrWhiteSpace(exeOrPath)) return false;
            string name;
            try { name = Path.GetFileName(exeOrPath.Trim()); } catch { return false; }
            var fragile = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "notion.exe", "obsidian.exe", "code.exe", "cursor.exe", "discord.exe",
                "slack.exe", "spotify.exe", "ms-teams.exe", "teams.exe", "figma.exe",
                "whatsapp.exe", "localsend_app.exe",
                "ticktick.exe", "qq.exe", "weixin.exe", "wechat.exe", "wxwork.exe",
                "dingtalk.exe", "feishu.exe", "lark.exe", "telegram.exe"
            };
            return fragile.Contains(name);
        }

        public static int LaunchWaitTimeoutMs(LayoutItem item, string exePath, bool packaged)
        {
            // biomes 最多会等两分钟；这里保持耐心又不至于拖慢恢复：普通程序 15 秒，Store / Electron 慢启动 30 秒
            if (packaged || IsFragileElectronHost(exePath)) return 30000;
            return 15000;
        }
    }

    public static class Native
    {
        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        public struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }

        [DllImport("user32.dll")]
        public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        public static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int x, int y, int cx, int cy, uint uFlags);

        public static readonly IntPtr HWND_TOP = IntPtr.Zero;
        public const uint SWP_NOSIZE = 0x0001;
        public const uint SWP_NOMOVE = 0x0002;
        public const uint SWP_SHOWWINDOW = 0x0040;

        [DllImport("user32.dll")]
        public static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);

        [DllImport("user32.dll")]
        public static extern int GetWindowLong(IntPtr hWnd, int nIndex);

        public const uint GW_OWNER = 4;
        public const int GWL_EXSTYLE = -20;
        public const int WS_EX_TOOLWINDOW = 0x00000080;

        [DllImport("user32.dll")]
        public static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

        [DllImport("user32.dll")]
        public static extern int GetWindowTextLength(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll")]
        public static extern bool MoveWindow(IntPtr hWnd, int X, int Y, int nWidth, int nHeight, bool bRepaint);

        [DllImport("user32.dll")]
        public static extern bool ShowWindowAsync(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool RegisterHotKey(IntPtr hWnd, int id, uint fsModifiers, uint vk);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool UnregisterHotKey(IntPtr hWnd, int id);

        [DllImport("user32.dll")]
        public static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        public static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool fAttach);

        [DllImport("user32.dll")]
        public static extern IntPtr SetFocus(IntPtr hWnd);

        /// <summary>把窗口拉到前台；抢不到焦点就返回 false，避免后面的键盘输入打到别的程序里。</summary>
        public static bool ForceForeground(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return false;
            try
            {
                if (GetForegroundWindow() == hwnd) return true;
                SetForegroundWindow(hwnd);
                if (GetForegroundWindow() == hwnd) return true;

                uint pid;
                var targetThread = GetWindowThreadProcessId(hwnd, out pid);
                var foreground = GetForegroundWindow();
                var foregroundThread = foreground == IntPtr.Zero ? 0 : GetWindowThreadProcessId(foreground, out pid);
                if (targetThread != 0 && foregroundThread != 0 && targetThread != foregroundThread)
                {
                    AttachThreadInput(foregroundThread, targetThread, true);
                    SetForegroundWindow(hwnd);
                    SetFocus(hwnd);
                    AttachThreadInput(foregroundThread, targetThread, false);
                }
            }
            catch
            {
            }
            return GetForegroundWindow() == hwnd;
        }

        /// <summary>把弹出面板切到前台。系统通常不允许后台进程抢焦点，失败时轻敲一次 ALT 再试（模拟输入后允许切换前台）。</summary>
        public static bool ForcePopupForeground(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return false;
            if (ForceForeground(hwnd)) return true;
            try
            {
                const byte vkMenu = 0x12;
                const uint keyUp = 0x0002;
                keybd_event(vkMenu, 0, 0u, UIntPtr.Zero);
                bool ok = ForceForeground(hwnd);
                keybd_event(vkMenu, 0, keyUp, UIntPtr.Zero);
                return ok;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>把窗口激活后，用地址栏打开一个网址（比特浏览器等无法用命令行加标签时使用）。</summary>
        public static void NavigateInWindow(IntPtr hwnd, string url)
        {
            NavigateInWindow(hwnd, url, false);
        }

        /// <summary>在窗口里打开网址。newTab=true 时先 Ctrl+T 开新标签，避免把当前页顶掉。</summary>
        public static void NavigateInWindow(IntPtr hwnd, string url, bool newTab)
        {
            if (hwnd == IntPtr.Zero || string.IsNullOrWhiteSpace(url)) return;
            try
            {
                ShowWindowAsync(hwnd, 9);
                Thread.Sleep(140);
                if (!ForceForeground(hwnd)) return;
                Thread.Sleep(80);
                if (newTab)
                {
                    SendKeys.SendWait("^t");
                    Thread.Sleep(280);
                }
                SendKeys.SendWait("^l");
                Thread.Sleep(130);

                bool pasted = false;
                for (int i = 0; i < 3 && !pasted; i++)
                {
                    try
                    {
                        Clipboard.SetText(url);
                        pasted = true;
                    }
                    catch
                    {
                        Thread.Sleep(100);
                    }
                }

                if (pasted) SendKeys.SendWait("^v");
                else SendKeys.SendWait(EscapeSendKeys(url));
                Thread.Sleep(100);
                SendKeys.SendWait("{ENTER}");
                Thread.Sleep(260);
            }
            catch
            {
            }
        }

        private static string EscapeSendKeys(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            var builder = new StringBuilder(text.Length + 8);
            foreach (var c in text)
            {
                if ("+^%~(){}[]".IndexOf(c) >= 0) builder.Append('{').Append(c).Append('}');
                else builder.Append(c);
            }
            return builder.ToString();
        }

        [DllImport("user32.dll")]
        public static extern int RegisterWindowMessage(string lpString);

        [DllImport("user32.dll")]
        public static extern bool PostMessage(IntPtr hWnd, int Msg, IntPtr wParam, IntPtr lParam);

        [DllImport("dwmapi.dll")]
        public static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        [DllImport("user32.dll")]
        public static extern bool SetProcessDPIAware();

        [DllImport("shcore.dll")]
        public static extern int SetProcessDpiAwareness(int awareness);

        public delegate IntPtr HookProc(int nCode, IntPtr wParam, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        public struct POINT
        {
            public int X;
            public int Y;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct MSLLHOOKSTRUCT
        {
            public POINT pt;
            public uint mouseData;
            public uint flags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct KBDLLHOOKSTRUCT
        {
            public uint vkCode;
            public uint scanCode;
            public uint flags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr SetWindowsHookEx(int idHook, HookProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        public static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern IntPtr GetModuleHandle(string lpModuleName);

        [DllImport("user32.dll")]
        public static extern short GetAsyncKeyState(int vKey);

        [StructLayout(LayoutKind.Sequential)]
        public struct MSG
        {
            public IntPtr hwnd;
            public uint message;
            public IntPtr wParam;
            public IntPtr lParam;
            public uint time;
            public POINT pt;
        }

        [DllImport("user32.dll")]
        public static extern int GetMessage(out MSG lpMsg, IntPtr hWnd, uint wMsgFilterMin, uint wMsgFilterMax);

        [DllImport("user32.dll")]
        public static extern bool TranslateMessage(ref MSG lpMsg);

        [DllImport("user32.dll")]
        public static extern IntPtr DispatchMessage(ref MSG lpMsg);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool PostThreadMessage(uint idThread, uint msg, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll")]
        public static extern uint GetCurrentThreadId();

        [StructLayout(LayoutKind.Sequential)]
        public struct WINDOWPLACEMENT
        {
            public int length;
            public int flags;
            public int showCmd;
            public POINT ptMinPosition;
            public POINT ptMaxPosition;
            public RECT rcNormalPosition;
        }

        [DllImport("user32.dll")]
        public static extern bool GetWindowPlacement(IntPtr hWnd, ref WINDOWPLACEMENT lpwndpl);

        [DllImport("user32.dll")]
        public static extern bool GetCursorPos(out POINT lpPoint);

        [DllImport("user32.dll")]
        public static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo);

        [DllImport("user32.dll")]
        public static extern uint MapVirtualKey(uint uCode, uint uMapType);

        [DllImport("user32.dll")]
        public static extern void mouse_event(uint dwFlags, uint dx, uint dy, uint dwData, UIntPtr dwExtraInfo);
    }

    public static class TaskbarIntegration
    {
        private const string AppId = "Zwm.WindowLayoutLauncher";

        private static readonly PropertyKey AppIdKey = new PropertyKey(
            new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3"), 5);
        private static readonly PropertyKey TitleKey = new PropertyKey(
            new Guid("F29F85E0-4FF9-1068-AB91-08002B27B3D9"), 2);

        public static void Initialize()
        {
            try
            {
                SetCurrentProcessExplicitAppUserModelID(AppId);
            }
            catch
            {
            }
        }

        public static void UpdateJumpList(IEnumerable<LayoutSummary> layouts)
        {
            try
            {
                EnsureShortcutIdentities();

                ICustomDestinationList destination = (ICustomDestinationList)new DestinationList();
                destination.SetAppID(AppId);
                uint maxSlots;
                object removed;
                Guid objectArrayId = typeof(IObjectArray).GUID;
                destination.BeginList(out maxSlots, ref objectArrayId, out removed);
                ReleaseComObject(removed);

                var layoutList = (layouts ?? Enumerable.Empty<LayoutSummary>())
                    .Where(x => x != null && !string.IsNullOrWhiteSpace(x.Name))
                    .Take(maxSlots == 0 ? 12 : (int)maxSlots)
                    .ToList();
                if (layoutList.Count > 0)
                {
                    IObjectCollection collection = (IObjectCollection)new EnumerableObjectCollection();
                    foreach (var layout in layoutList)
                    {
                        string label = string.IsNullOrWhiteSpace(layout.TaskMode)
                            ? layout.Name
                            : layout.TaskMode + "  |  " + layout.Name;
                        collection.AddObject(CreateLink(label, "--restore \"" + layout.Name.Replace("\"", "\\\"") + "\""));
                    }
                    destination.AppendCategory("已保存布局", (IObjectArray)collection);
                    ReleaseComObject(collection);
                }

                IObjectCollection tasks = (IObjectCollection)new EnumerableObjectCollection();
                tasks.AddObject(CreateLink("打开窗口管理器", ""));
                destination.AddUserTasks((IObjectArray)tasks);
                ReleaseComObject(tasks);

                destination.CommitList();
                ReleaseComObject(destination);
            }
            catch
            {
            }
        }

        private static object CreateLink(string title, string arguments)
        {
            IShellLinkW link = (IShellLinkW)new ShellLink();
            string exe = Application.ExecutablePath;
            link.SetPath(exe);
            link.SetArguments(arguments ?? "");
            link.SetWorkingDirectory(AppDomain.CurrentDomain.BaseDirectory);
            link.SetIconLocation(exe, 0);
            link.SetDescription(title);
            SetStringProperty((IPropertyStore)link, TitleKey, title);
            return link;
        }

        private static void EnsureShortcutIdentities()
        {
            var folders = new List<string>();
            folders.Add(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory));
            folders.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "Microsoft", "Internet Explorer", "Quick Launch", "User Pinned", "TaskBar"));

            foreach (var folder in folders.Distinct(StringComparer.OrdinalIgnoreCase))
            {
                if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder)) continue;
                foreach (var shortcut in Directory.GetFiles(folder, "*.lnk"))
                {
                    UpdateShortcutIdentity(shortcut);
                }
            }
        }

        private static void UpdateShortcutIdentity(string shortcutPath)
        {
            IShellLinkW link = null;
            try
            {
                link = (IShellLinkW)new ShellLink();
                IPersistFile file = (IPersistFile)link;
                file.Load(shortcutPath, 2);
                var target = new StringBuilder(1024);
                link.GetPath(target, target.Capacity, IntPtr.Zero, 0);
                if (!string.Equals(FullPath(target.ToString()), FullPath(Application.ExecutablePath), StringComparison.OrdinalIgnoreCase))
                    return;

                SetStringProperty((IPropertyStore)link, AppIdKey, AppId);
                file.Save(shortcutPath, true);
            }
            catch
            {
            }
            finally
            {
                ReleaseComObject(link);
            }
        }

        private static string FullPath(string path)
        {
            try { return Path.GetFullPath(path ?? "").TrimEnd('\\'); }
            catch { return path ?? ""; }
        }

        private static void SetStringProperty(IPropertyStore store, PropertyKey key, string value)
        {
            PropVariant variant = PropVariant.FromString(value ?? "");
            try
            {
                store.SetValue(ref key, ref variant);
                store.Commit();
            }
            finally
            {
                variant.Clear();
            }
        }

        private static void ReleaseComObject(object value)
        {
            if (value != null && Marshal.IsComObject(value))
            {
                try { Marshal.FinalReleaseComObject(value); }
                catch { }
            }
        }

        [DllImport("shell32.dll")]
        private static extern int SetCurrentProcessExplicitAppUserModelID([MarshalAs(UnmanagedType.LPWStr)] string appId);

        [StructLayout(LayoutKind.Sequential, Pack = 4)]
        private struct PropertyKey
        {
            public Guid FormatId;
            public uint PropertyId;

            public PropertyKey(Guid formatId, uint propertyId)
            {
                FormatId = formatId;
                PropertyId = propertyId;
            }
        }

        [StructLayout(LayoutKind.Explicit)]
        private struct PropVariant
        {
            [FieldOffset(0)] public ushort VariantType;
            [FieldOffset(8)] public IntPtr PointerValue;

            public static PropVariant FromString(string value)
            {
                return new PropVariant
                {
                    VariantType = 31,
                    PointerValue = Marshal.StringToCoTaskMemUni(value)
                };
            }

            public void Clear()
            {
                PropVariantClear(ref this);
            }
        }

        [DllImport("ole32.dll")]
        private static extern int PropVariantClear(ref PropVariant value);

        [ComImport, Guid("6332DEBF-87B5-4670-90C0-5E57B408A49E"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface ICustomDestinationList
        {
            void SetAppID([MarshalAs(UnmanagedType.LPWStr)] string appId);
            void BeginList(out uint maxSlots, ref Guid interfaceId, [MarshalAs(UnmanagedType.Interface)] out object removedItems);
            void AppendCategory([MarshalAs(UnmanagedType.LPWStr)] string category, IObjectArray items);
            void AppendKnownCategory(uint category);
            void AddUserTasks(IObjectArray tasks);
            void CommitList();
            void GetRemovedDestinations(ref Guid interfaceId, [MarshalAs(UnmanagedType.Interface)] out object removedItems);
            void DeleteList([MarshalAs(UnmanagedType.LPWStr)] string appId);
            void AbortList();
        }

        [ComImport, Guid("92CA9DCD-5622-4BBA-A805-5E9F541BD8C9"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IObjectArray
        {
            void GetCount(out uint count);
            void GetAt(uint index, ref Guid interfaceId, [MarshalAs(UnmanagedType.Interface)] out object value);
        }

        [ComImport, Guid("5632B1A4-E38A-400A-928A-D4CD63230295"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IObjectCollection
        {
            void GetCount(out uint count);
            void GetAt(uint index, ref Guid interfaceId, [MarshalAs(UnmanagedType.Interface)] out object value);
            void AddObject([MarshalAs(UnmanagedType.IUnknown)] object value);
            void AddFromArray(IObjectArray source);
            void RemoveObjectAt(uint index);
            void Clear();
        }

        [ComImport, Guid("000214F9-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IShellLinkW
        {
            void GetPath([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder path, int pathLength, IntPtr findData, uint flags);
            void GetIDList(out IntPtr itemIdList);
            void SetIDList(IntPtr itemIdList);
            void GetDescription([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder description, int maxLength);
            void SetDescription([MarshalAs(UnmanagedType.LPWStr)] string description);
            void GetWorkingDirectory([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder directory, int maxLength);
            void SetWorkingDirectory([MarshalAs(UnmanagedType.LPWStr)] string directory);
            void GetArguments([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder arguments, int maxLength);
            void SetArguments([MarshalAs(UnmanagedType.LPWStr)] string arguments);
            void GetHotkey(out short hotkey);
            void SetHotkey(short hotkey);
            void GetShowCmd(out int showCommand);
            void SetShowCmd(int showCommand);
            void GetIconLocation([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder iconPath, int iconPathLength, out int iconIndex);
            void SetIconLocation([MarshalAs(UnmanagedType.LPWStr)] string iconPath, int iconIndex);
            void SetRelativePath([MarshalAs(UnmanagedType.LPWStr)] string path, uint reserved);
            void Resolve(IntPtr window, uint flags);
            void SetPath([MarshalAs(UnmanagedType.LPWStr)] string path);
        }

        [ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IPropertyStore
        {
            void GetCount(out uint propertyCount);
            void GetAt(uint propertyIndex, out PropertyKey key);
            void GetValue(ref PropertyKey key, out PropVariant value);
            void SetValue(ref PropertyKey key, ref PropVariant value);
            void Commit();
        }

        [ComImport, Guid("77F10CF0-3DB5-4966-B520-B7C54FD35ED6")]
        private class DestinationList { }

        [ComImport, Guid("2D3468C1-36A7-43B6-AC24-D3F02FD9607A")]
        private class EnumerableObjectCollection { }

        [ComImport, Guid("00021401-0000-0000-C000-000000000046")]
        private class ShellLink { }
    }

    public static class UiTheme
    {
        public static readonly Color WindowTop = Color.FromArgb(249, 251, 254);
        public static readonly Color WindowBottom = Color.FromArgb(235, 240, 247);
        public static readonly Color Panel = Color.FromArgb(255, 255, 255);
        public static readonly Color PanelLight = Color.FromArgb(244, 247, 251);
        public static readonly Color Ink = Color.FromArgb(22, 32, 46);
        public static readonly Color Muted = Color.FromArgb(100, 116, 139);
        public static readonly Color Blue = Color.FromArgb(37, 99, 235);
        public static readonly Color BlueDark = Color.FromArgb(29, 78, 216);
        public static readonly Color Cyan = Color.FromArgb(20, 184, 166);
        public static readonly Color Amber = Color.FromArgb(245, 158, 11);
        public static readonly Color Border = Color.FromArgb(226, 232, 240);
        public static readonly Color BorderStrong = Color.FromArgb(203, 213, 225);
        public static readonly Color Selection = Color.FromArgb(235, 242, 252);
        public static readonly Color SoftBlue = Color.FromArgb(239, 246, 255);
        public static readonly Color Red = Color.FromArgb(220, 38, 38);
        public static readonly Color Green = Color.FromArgb(22, 163, 74);

        public static GraphicsPath RoundedRect(Rectangle rect, int radius)
        {
            var path = new GraphicsPath();
            if (rect.Width <= 0 || rect.Height <= 0)
            {
                return path;
            }
            radius = Math.Max(1, Math.Min(radius, Math.Min(rect.Width, rect.Height) / 2));
            int d = radius * 2;
            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        public static int Dpi(int value)
        {
            try
            {
                using (var g = Graphics.FromHwnd(IntPtr.Zero))
                {
                    return (int)Math.Round(value * g.DpiX / 96F);
                }
            }
            catch
            {
                return value;
            }
        }

        public static Size DpiSize(int width, int height)
        {
            return new Size(Dpi(width), Dpi(height));
        }
    }

    /// <summary>白色圆角面板：多层柔和投影 + 浅灰描边，替代旧版半透明玻璃底板。</summary>
    public class GlassPanel : Panel
    {
        public int Radius { get; set; }

        public GlassPanel()
        {
            Radius = 18;
            FillColor = UiTheme.Panel;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
            BackColor = Color.Transparent;
        }

        public Color FillColor { get; set; }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var rect = new Rectangle(8, 7, Width - 16, Height - 15);
            using (var path = UiTheme.RoundedRect(rect, Radius))
            {
                // 柔和的多层投影
                for (int i = 3; i >= 1; i--)
                {
                    var shadowRect = new Rectangle(rect.X - i, rect.Y + 1 + i, rect.Width + i * 2, rect.Height + i);
                    using (var shadowPath = UiTheme.RoundedRect(shadowRect, Radius + i))
                    using (var shadow = new SolidBrush(Color.FromArgb(i == 3 ? 10 : i == 2 ? 14 : 18, 30, 50, 80)))
                    {
                        g.FillPath(shadow, shadowPath);
                    }
                }
                using (var fill = new SolidBrush(FillColor))
                using (var pen = new Pen(Color.FromArgb(226, 232, 240), 1F))
                {
                    g.FillPath(fill, path);
                    g.DrawPath(pen, path);
                }
            }
            base.OnPaint(e);
        }
    }

    /// <summary>统一风格的圆角输入/卡片容器：白底、浅灰描边，聚焦时描边变蓝。</summary>
    public class FieldPanel : Panel
    {
        private bool focused;

        public int Radius { get; set; }
        public Color BorderColor { get; set; }
        public Color FocusBorderColor { get; set; }
        public Color FillColor { get; set; }

        public bool IsFocused
        {
            get { return focused; }
            set
            {
                if (focused == value) return;
                focused = value;
                Invalidate();
            }
        }

        public FieldPanel()
        {
            Radius = 8;
            BorderColor = Color.FromArgb(212, 222, 233);
            FocusBorderColor = UiTheme.Blue;
            FillColor = Color.White;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = FillColor;
        }

        protected override void OnPaintBackground(PaintEventArgs pevent)
        {
            // 背景与描边在 OnPaint 中一次画完，避免圆角外出现方块
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            Color outer = Parent != null ? Parent.BackColor : UiTheme.WindowTop;
            if (outer.A == 0) outer = UiTheme.WindowTop;
            g.Clear(outer);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var rect = new Rectangle(0, 0, Width - 1, Height - 1);
            using (var path = UiTheme.RoundedRect(rect, Radius))
            using (var fill = new SolidBrush(FillColor))
            using (var pen = new Pen(focused ? FocusBorderColor : BorderColor, focused ? 1.6F : 1F))
            {
                g.FillPath(fill, path);
                g.DrawPath(pen, path);
            }
        }
    }

    /// <summary>把系统输入控件套进统一的圆角白底边框里。</summary>
    public static class UiStyle
    {
        public static FieldPanel AddTextBox(Control parent, TextBox box, int x, int y, int width, int height)
        {
            var frame = new FieldPanel();
            frame.SetBounds(x, y, width, height);
            int padTop = Math.Max(3, (height - 24) / 2);
            frame.Padding = new Padding(9, padTop, 9, 3);
            box.BorderStyle = BorderStyle.None;
            box.BackColor = Color.White;
            box.ForeColor = UiTheme.Ink;
            box.Dock = DockStyle.Fill;
            box.Enter += (s, e) => frame.IsFocused = true;
            box.Leave += (s, e) => frame.IsFocused = false;
            frame.Controls.Add(box);
            parent.Controls.Add(frame);
            return frame;
        }

        public static FieldPanel AddMultilineBox(Control parent, TextBox box, int x, int y, int width, int height)
        {
            var frame = new FieldPanel();
            frame.SetBounds(x, y, width, height);
            frame.Padding = new Padding(8, 5, 4, 5);
            box.Multiline = true;
            box.ScrollBars = ScrollBars.Vertical;
            box.BorderStyle = BorderStyle.None;
            box.BackColor = Color.White;
            box.ForeColor = UiTheme.Ink;
            box.Dock = DockStyle.Fill;
            box.Enter += (s, e) => frame.IsFocused = true;
            box.Leave += (s, e) => frame.IsFocused = false;
            frame.Controls.Add(box);
            parent.Controls.Add(frame);
            return frame;
        }

        public static FieldPanel AddListBox(Control parent, ListBox list, int x, int y, int width, int height)
        {
            var frame = new FieldPanel();
            frame.SetBounds(x, y, width, height);
            frame.Padding = new Padding(3, 3, 3, 3);
            list.BorderStyle = BorderStyle.None;
            list.BackColor = Color.White;
            list.ForeColor = UiTheme.Ink;
            list.DrawMode = DrawMode.OwnerDrawFixed;
            list.ItemHeight = 30;
            list.IntegralHeight = false;
            list.Dock = DockStyle.Fill;
            list.DrawItem += DrawListItem;
            list.Enter += (s, e) => { frame.IsFocused = true; list.Invalidate(); };
            list.Leave += (s, e) => { frame.IsFocused = false; list.Invalidate(); };
            frame.Controls.Add(list);
            parent.Controls.Add(frame);
            return frame;
        }

        public static FieldPanel AddCard(Control parent, int x, int y, int width, int height)
        {
            var frame = new FieldPanel();
            frame.SetBounds(x, y, width, height);
            frame.Radius = 10;
            frame.BorderColor = Color.FromArgb(226, 232, 240);
            frame.FocusBorderColor = Color.FromArgb(226, 232, 240);
            frame.FillColor = Color.White;
            frame.Padding = new Padding(0);
            parent.Controls.Add(frame);
            return frame;
        }

        public static void StyleComboBox(ComboBox combo)
        {
            combo.FlatStyle = FlatStyle.Flat;
            combo.BackColor = Color.White;
            combo.ForeColor = UiTheme.Ink;
        }

        public static FieldPanel AddComboBox(Control parent, ComboBox combo, int x, int y, int width, int height)
        {
            var frame = new FieldPanel();
            frame.SetBounds(x, y, width, height);
            frame.Padding = new Padding(8, Math.Max(2, (height - 24) / 2), 4, 2);
            combo.FlatStyle = FlatStyle.Flat;
            combo.BackColor = Color.White;
            combo.ForeColor = UiTheme.Ink;
            combo.Dock = DockStyle.Fill;
            frame.Controls.Add(combo);
            parent.Controls.Add(frame);
            return frame;
        }

        private static void DrawListItem(object sender, DrawItemEventArgs e)
        {
            var list = sender as ListBox;
            if (list == null) return;
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var back = new SolidBrush(Color.White))
            {
                g.FillRectangle(back, e.Bounds);
            }
            if (e.Index < 0 || e.Index >= list.Items.Count) return;
            bool selected = (e.State & DrawItemState.Selected) == DrawItemState.Selected;
            if (selected)
            {
                var pill = new Rectangle(e.Bounds.X + 2, e.Bounds.Y + 2, Math.Max(8, e.Bounds.Width - 5), Math.Max(8, e.Bounds.Height - 4));
                using (var path = UiTheme.RoundedRect(pill, 6))
                using (var fill = new SolidBrush(list.Focused ? Color.FromArgb(233, 242, 255) : Color.FromArgb(241, 245, 249)))
                {
                    g.FillPath(fill, path);
                }
            }
            string text = list.GetItemText(list.Items[e.Index]);
            var textRect = new Rectangle(e.Bounds.X + 10, e.Bounds.Y, Math.Max(10, e.Bounds.Width - 16), e.Bounds.Height);
            TextRenderer.DrawText(g, text, list.Font, textRect, selected ? UiTheme.BlueDark : UiTheme.Ink,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
        }
    }

    /// <summary>自绘的双缓冲卡片列表：整块一次绘制完成，避免系统 ListBox 选中/悬停重绘时卡片闪烁。</summary>
    public class LayoutCardList : Control
    {
        public readonly List<LayoutSummary> Items = new List<LayoutSummary>();
        public int ItemHeight { get; set; }
        /// <summary>绘制单张卡片：(Graphics, index, itemBounds, selected)。</summary>
        public Action<Graphics, int, Rectangle, bool> DrawCard { get; set; }
        public event EventHandler SelectedIndexChanged;

        private int selectedIndex = -1;
        private int scrollY;
        private bool draggingThumb;
        private int dragStartY;
        private int dragStartScroll;

        public LayoutCardList()
        {
            ItemHeight = 104;
            BackColor = UiTheme.Panel;
            TabStop = true;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw |
                     ControlStyles.Selectable | ControlStyles.StandardClick |
                     ControlStyles.StandardDoubleClick, true);
        }

        public int SelectedIndex
        {
            get { return selectedIndex; }
            set
            {
                int next = value;
                if (next < -1) next = -1;
                if (next >= Items.Count) next = Items.Count - 1;
                if (next == selectedIndex) return;
                selectedIndex = next;
                EnsureSelectionVisible();
                Invalidate();
                var handler = SelectedIndexChanged;
                if (handler != null) handler(this, EventArgs.Empty);
            }
        }

        public LayoutSummary SelectedItem
        {
            get { return selectedIndex >= 0 && selectedIndex < Items.Count ? Items[selectedIndex] : null; }
        }

        private int MaxScroll
        {
            get { return Math.Max(0, Items.Count * ItemHeight - ClientSize.Height); }
        }

        private bool NeedsScrollbar
        {
            get { return Items.Count * ItemHeight > ClientSize.Height; }
        }

        public void RefreshItems()
        {
            if (selectedIndex >= Items.Count) selectedIndex = Items.Count - 1;
            if (Items.Count == 0) selectedIndex = -1;
            if (scrollY > MaxScroll) scrollY = MaxScroll;
            if (scrollY < 0) scrollY = 0;
            Invalidate();
        }

        public Rectangle GetItemRectangle(int index)
        {
            if (index < 0 || index >= Items.Count) return Rectangle.Empty;
            return new Rectangle(0, index * ItemHeight - scrollY, ClientSize.Width, ItemHeight);
        }

        public int IndexFromPoint(Point location)
        {
            int y = location.Y + scrollY;
            if (y < 0) return -1;
            int index = y / ItemHeight;
            if (index < 0 || index >= Items.Count) return -1;
            if (location.X < 0 || location.X > ClientSize.Width) return -1;
            return index;
        }

        public void EnsureSelectionVisible()
        {
            EnsureVisible(selectedIndex);
        }

        private void EnsureVisible(int index)
        {
            if (index < 0 || index >= Items.Count) return;
            int top = index * ItemHeight;
            int bottom = top + ItemHeight;
            if (top < scrollY) scrollY = top;
            else if (bottom > scrollY + ClientSize.Height) scrollY = bottom - ClientSize.Height;
            scrollY = Math.Max(0, Math.Min(scrollY, MaxScroll));
        }

        private void MoveSelection(int delta)
        {
            if (Items.Count == 0) return;
            int next = selectedIndex < 0 ? 0 : selectedIndex + delta;
            if (next < 0) next = 0;
            if (next > Items.Count - 1) next = Items.Count - 1;
            SelectedIndex = next;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            // 背景在 OnPaint 里一次画完，这里不擦除，避免闪白
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(BackColor);
            var clip = e.ClipRectangle;
            int first = Math.Max(0, (clip.Top + scrollY) / ItemHeight);
            int last = Math.Min(Items.Count - 1, (clip.Bottom + scrollY) / ItemHeight);
            var render = DrawCard;
            for (int i = first; i <= last; i++)
            {
                if (i < 0 || i >= Items.Count) continue;
                var bounds = GetItemRectangle(i);
                if (render != null) render(g, i, bounds, i == selectedIndex);
            }
            if (NeedsScrollbar) DrawScrollbar(g);
        }

        private void DrawScrollbar(Graphics g)
        {
            int trackHeight = ClientSize.Height;
            if (trackHeight <= 0) return;
            int total = Items.Count * ItemHeight;
            int thumbHeight = Math.Max(28, (int)Math.Round(trackHeight * (double)trackHeight / total));
            if (thumbHeight > trackHeight) thumbHeight = trackHeight;
            int maxScroll = MaxScroll;
            int thumbTop = maxScroll <= 0 ? 0 : (int)Math.Round((trackHeight - thumbHeight) * (double)scrollY / maxScroll);
            int x = ClientSize.Width - 7;
            using (var track = new SolidBrush(Color.FromArgb(235, 240, 247)))
            using (var thumb = new SolidBrush(Color.FromArgb(196, 208, 222)))
            {
                g.FillRectangle(track, x, 2, 3, trackHeight - 4);
                g.FillRectangle(thumb, x, thumbTop + 2, 3, Math.Max(10, thumbHeight - 4));
            }
        }

        private void ScrollBy(int delta)
        {
            int next = Math.Max(0, Math.Min(MaxScroll, scrollY + delta));
            if (next == scrollY) return;
            scrollY = next;
            Invalidate();
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            if (!NeedsScrollbar) return;
            int steps = e.Delta / 120;
            if (steps == 0) steps = e.Delta > 0 ? 1 : -1;
            ScrollBy(-steps * (ItemHeight / 2));
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            Focus();
            if (!NeedsScrollbar) return;
            if (e.X < ClientSize.Width - 10) return;
            int total = Items.Count * ItemHeight;
            int thumbHeight = Math.Max(28, (int)Math.Round(ClientSize.Height * (double)ClientSize.Height / total));
            int maxScroll = MaxScroll;
            int thumbTop = maxScroll <= 0 ? 0 : (int)Math.Round((ClientSize.Height - thumbHeight) * (double)scrollY / maxScroll);
            if (e.Y >= thumbTop && e.Y <= thumbTop + thumbHeight)
            {
                draggingThumb = true;
                dragStartY = e.Y;
                dragStartScroll = scrollY;
            }
            else
            {
                // 点到轨道空白处：直接翻页定位
                int want = e.Y < thumbTop ? scrollY - ClientSize.Height : scrollY + ClientSize.Height;
                ScrollBy(want - scrollY);
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (!draggingThumb || !NeedsScrollbar) return;
            int total = Items.Count * ItemHeight;
            int thumbHeight = Math.Max(28, (int)Math.Round(ClientSize.Height * (double)ClientSize.Height / total));
            int range = Math.Max(1, ClientSize.Height - thumbHeight);
            int maxScroll = MaxScroll;
            int dy = e.Y - dragStartY;
            int wantScroll = dragStartScroll + (int)Math.Round(dy * (double)maxScroll / range);
            int next = Math.Max(0, Math.Min(maxScroll, wantScroll));
            if (next != scrollY)
            {
                scrollY = next;
                Invalidate();
            }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            draggingThumb = false;
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (!draggingThumb) Cursor = Cursors.Default;
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            if (scrollY > MaxScroll) scrollY = MaxScroll;
            Invalidate();
        }

        protected override bool IsInputKey(Keys keyData)
        {
            var key = keyData & Keys.KeyCode;
            if (key == Keys.Up || key == Keys.Down || key == Keys.PageUp || key == Keys.PageDown ||
                key == Keys.Home || key == Keys.End || key == Keys.Enter)
            {
                return true;
            }
            return base.IsInputKey(keyData);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.Handled) return;
            switch (e.KeyCode)
            {
                case Keys.Up:
                    MoveSelection(-1);
                    e.Handled = true;
                    break;
                case Keys.Down:
                    MoveSelection(1);
                    e.Handled = true;
                    break;
                case Keys.PageUp:
                    MoveSelection(-Math.Max(1, ClientSize.Height / ItemHeight));
                    e.Handled = true;
                    break;
                case Keys.PageDown:
                    MoveSelection(Math.Max(1, ClientSize.Height / ItemHeight));
                    e.Handled = true;
                    break;
                case Keys.Home:
                    MoveSelection(-Items.Count);
                    e.Handled = true;
                    break;
                case Keys.End:
                    MoveSelection(Items.Count);
                    e.Handled = true;
                    break;
            }
        }
    }

    public class GlassButton : Button
    {
        private bool hover;
        private bool down;

        public bool Primary { get; set; }
        public bool Ghost { get; set; }
        public Color SurfaceColor { get; set; }

        public GlassButton()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            UseVisualStyleBackColor = false;
            SurfaceColor = UiTheme.Panel;
            BackColor = SurfaceColor;
            Cursor = Cursors.Hand;
            Height = 36;
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            hover = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            hover = false;
            down = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            down = true;
            Invalidate();
            base.OnMouseDown(e);
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            down = false;
            Invalidate();
            base.OnMouseUp(e);
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            base.OnEnabledChanged(e);
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs pevent)
        {
            var g = pevent.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            if (SurfaceColor.A == 0)
            {
                // 透明底：按主窗口的竖向渐变填充按钮背景，避免出现矩形色块或透明绘制伪影。
                PaintWindowGradient(g);
            }
            else
            {
                g.Clear(SurfaceColor);
            }

            var rect = new Rectangle(1, 1, Math.Max(1, Width - 3), Math.Max(1, Height - 3));
            int radius = Math.Min(10, Math.Max(4, rect.Height / 3));
            Color fill;
            Color text;
            Color border;
            if (!Enabled)
            {
                if (Ghost)
                {
                    fill = Color.FromArgb(0, 0, 0, 0);
                    text = Color.FromArgb(165, 175, 190);
                    border = Color.FromArgb(0, 0, 0, 0);
                }
                else if (Primary)
                {
                    fill = Color.FromArgb(188, 206, 242);
                    text = Color.White;
                    border = Color.FromArgb(0, 0, 0, 0);
                }
                else
                {
                    fill = Color.FromArgb(244, 247, 251);
                    text = Color.FromArgb(165, 175, 190);
                    border = Color.FromArgb(226, 232, 240);
                }
            }
            else if (Primary)
            {
                fill = down ? Color.FromArgb(30, 64, 175) : hover ? UiTheme.BlueDark : UiTheme.Blue;
                text = Color.White;
                border = Color.FromArgb(0, 0, 0, 0);
            }
            else if (Ghost)
            {
                fill = down ? Color.FromArgb(226, 234, 244) : hover ? Color.FromArgb(236, 242, 249) : Color.FromArgb(0, 0, 0, 0);
                text = UiTheme.Ink;
                border = Color.FromArgb(0, 0, 0, 0);
            }
            else
            {
                fill = down ? Color.FromArgb(233, 240, 248) : hover ? Color.FromArgb(246, 249, 253) : Color.White;
                text = UiTheme.Ink;
                border = hover ? Color.FromArgb(190, 203, 218) : Color.FromArgb(212, 222, 233);
            }

            using (var path = UiTheme.RoundedRect(rect, radius))
            using (var brush = new SolidBrush(fill))
            using (var pen = new Pen(border, 1F))
            {
                if (fill.A > 0) g.FillPath(brush, path);
                if (border.A > 0) g.DrawPath(pen, path);
            }
            TextRenderer.DrawText(g, Text, Font, rect, text,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        }

        /// <summary>用主窗口同款竖向渐变填充当前按钮区域（按按钮在主窗口客户区中的纵向位置取样）。</summary>
        private void PaintWindowGradient(Graphics g)
        {
            var form = FindForm();
            if (form == null)
            {
                g.Clear(UiTheme.WindowBottom);
                return;
            }
            int offsetY = 0;
            try
            {
                var screen = PointToScreen(Point.Empty);
                offsetY = form.PointToClient(screen).Y;
            }
            catch
            {
                offsetY = 0;
            }
            int formHeight = Math.Max(1, form.ClientSize.Height);
            using (var brush = new LinearGradientBrush(
                new Rectangle(0, -offsetY, Math.Max(1, Width), formHeight),
                UiTheme.WindowTop, UiTheme.WindowBottom, 90F))
            {
                g.FillRectangle(brush, ClientRectangle);
            }
        }
    }

    public class MainForm : Form
    {
        private readonly LayoutManager manager;
        private Label titleLabel;
        private Label sectionLabel;
        private Label hintLabel;
        private LayoutCardList listBox;
        private Label statusLabel;
        private GlassPanel card;
        private GlassButton moreButton;
        private NotifyIcon trayIcon;
        private ContextMenuStrip trayMenu;
        private ToolTip listTip;
        private Font listNameFont;
        private Font listMetaFont;
        private int hoverIconIndex = -1;
        private int pressedIconIndex = -1;
        private DateTime suppressIconDoubleClickUntil = DateTime.MinValue;
        private bool allowExit;
        private string pendingTaskMode;
        private DateTime ignoreMinimizeUntilUtc;
        private const int HotkeyIdBase = 0x4C00;
        private const int QuickPanelHotkeyId = HotkeyIdBase - 1;
        private const int WhMouseLl = 14;
        private const int WmMouseMove = 0x0200;
        private const int WmRButtonDown = 0x0204;
        private const int WmRButtonUp = 0x0205;
        private const int WmMButtonDown = 0x0207;
        private const int WmMButtonUp = 0x0208;
        private const int VkRButton = 0x02;
        private const int VkMButton = 0x04;
        private const int VkShift = 0x10;
        private const int VkControl = 0x11;
        private const int VkMenu = 0x12;
        private const int WhKeyboardLl = 13;
        private const int WmKeyDown = 0x0100;
        private const int WmKeyUp = 0x0101;
        private const int WmSysKeyDown = 0x0104;
        private const int WmSysKeyUp = 0x0105;
        private const int VkLWin = 0x5B;
        private const int VkRWin = 0x5C;
        private const int MouseHoldMilliseconds = 420;
        private const int MouseHoldMoveTolerance = 9;
        private readonly Dictionary<int, string> hotkeyMap = new Dictionary<int, string>();
        private QuickPanelForm quickPanel;
        private string quickPanelTriggerText = "";
        private ToolStripMenuItem trayPanelItem;
        private string panelHotkeyFailed = "";
        private string panelHotkeyError = "";
        private const uint WmKeyboardHookStop = 0x8001;
        private const byte KeyEventKeyUp = 0x0002;
        private Thread panelKeyboardHookThread;
        private uint panelKeyboardHookThreadId;
        private Native.HookProc panelKeyboardHookProc;
        private IntPtr panelKeyboardHookHandle = IntPtr.Zero;
        private uint panelHotkeyModifiers;
        private uint panelHotkeyVk;
        // Win 键被钩子暂时“按”住（不交给系统），用来安全地截获 Win+1 之类的组合：
        // 命中面板快捷键时全程不交给系统；否则补发 Win 键，让 Win+W、Win+D 等组合照常生效。
        private bool winHeldHooked;
        private int winHeldVk;
        private bool winHeldConsumed;
        private bool swallowHotkeyUp;
        private const uint WmMouseHookStop = 0x8000;
        private Thread mouseHookThread;
        private uint mouseHookThreadId;
        private Native.HookProc mouseHookProc;
        private IntPtr mouseHookHandle = IntPtr.Zero;
        private volatile string mouseHookButton = "";
        private volatile bool mouseHookNeedCtrl;
        private volatile bool mouseHookHoldMode;
        private volatile bool mouseHookActive;
        private volatile string mouseHookError = "";
        private volatile bool mousePanelOpen;
        private volatile bool mouseTriggerAllowed = true;
        private readonly object mouseHoldLock = new object();
        private System.Threading.Timer mouseHoldTimer;
        private bool mouseHoldPending;
        private bool mouseHoldTriggered;
        private string mouseHoldButton = "";
        private Point mouseHoldStart;

        public MainForm(LayoutManager manager)
        {
            this.manager = manager;
            ignoreMinimizeUntilUtc = DateTime.UtcNow.AddMilliseconds(1200);
            Initialize();
            RefreshLayouts();
            InitializeTray();
        }

        private void Initialize()
        {
            AutoScaleMode = AutoScaleMode.None;
            Text = Program.AppName;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(820, 650);
            MinimumSize = new Size(640, 500);
            BackColor = UiTheme.WindowBottom;
            Font = new Font("Microsoft YaHei UI", 9F);
            DoubleBuffered = true;
            KeyPreview = true;
            TrySetWindowIcon();
            Shown += (s, e) => CenterOnPrimaryScreen();

            var root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.BackColor = Color.Transparent;
            root.Padding = new Padding(34, 24, 34, 20);
            root.ColumnCount = 1;
            root.RowCount = 5;
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 44F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 26F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 32F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 28F));
            Controls.Add(root);

            var titleBar = new TableLayoutPanel();
            titleBar.Dock = DockStyle.Fill;
            titleBar.BackColor = Color.Transparent;
            titleBar.Margin = new Padding(0);
            titleBar.ColumnCount = 4;
            titleBar.RowCount = 1;
            titleBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            titleBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 136F));
            titleBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 104F));
            titleBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90F));
            titleBar.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.Controls.Add(titleBar, 0, 0);

            titleLabel = new Label();
            titleLabel.Text = "窗口管理器";
            titleLabel.Dock = DockStyle.Fill;
            titleLabel.Font = new Font("Microsoft YaHei UI", 17F, FontStyle.Bold);
            titleLabel.ForeColor = UiTheme.Ink;
            titleLabel.BackColor = Color.Transparent;
            titleLabel.TextAlign = ContentAlignment.MiddleLeft;
            titleLabel.Margin = new Padding(0);
            titleBar.Controls.Add(titleLabel, 0, 0);

            var saveButton = AddButton(titleBar, "保存为新布局", 0, 0, true, (s, e) => SaveNew());
            saveButton.Dock = DockStyle.Fill;
            saveButton.Margin = new Padding(8, 4, 0, 6);
            titleBar.Controls.Add(saveButton, 1, 0);

            var quickButton = AddButton(titleBar, "快速保存", 0, 0, false, (s, e) => SaveNewQuick());
            quickButton.Dock = DockStyle.Fill;
            quickButton.Margin = new Padding(8, 4, 0, 6);
            titleBar.Controls.Add(quickButton, 2, 0);

            moreButton = AddButton(titleBar, "更多 ▾", 0, 0, false, (s, e) => ShowMoreMenu());
            moreButton.Ghost = true;
            moreButton.Dock = DockStyle.Fill;
            moreButton.Margin = new Padding(6, 4, 0, 6);
            titleBar.Controls.Add(moreButton, 3, 0);

            sectionLabel = new Label();
            sectionLabel.Text = "选择一个工作布局";
            sectionLabel.Dock = DockStyle.Fill;
            sectionLabel.Font = new Font("Microsoft YaHei UI", 10.5F, FontStyle.Bold);
            sectionLabel.ForeColor = UiTheme.Ink;
            sectionLabel.BackColor = Color.Transparent;
            sectionLabel.TextAlign = ContentAlignment.MiddleLeft;
            root.Controls.Add(sectionLabel, 0, 1);

            hintLabel = new Label();
            hintLabel.Text = "保存不同工作流的窗口位置和大小，下次一键恢复。";
            hintLabel.Dock = DockStyle.Fill;
            hintLabel.ForeColor = UiTheme.Muted;
            hintLabel.BackColor = Color.Transparent;
            hintLabel.TextAlign = ContentAlignment.TopLeft;
            root.Controls.Add(hintLabel, 0, 2);

            var body = new TableLayoutPanel();
            body.Dock = DockStyle.Fill;
            body.BackColor = Color.Transparent;
            body.ColumnCount = 1;
            body.RowCount = 1;
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            body.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            body.Margin = new Padding(0, 10, 0, 12);
            root.Controls.Add(body, 0, 3);

            card = new GlassPanel();
            card.Dock = DockStyle.Fill;
            card.Margin = new Padding(0);
            card.Padding = new Padding(16, 14, 16, 12);
            card.FillColor = UiTheme.Panel;
            body.Controls.Add(card, 0, 0);

            listNameFont = new Font("Microsoft YaHei UI", 10.5F, FontStyle.Bold);
            listMetaFont = new Font("Microsoft YaHei UI", 8.5F);

            listBox = new LayoutCardList();
            listBox.Dock = DockStyle.Fill;
            listBox.BackColor = UiTheme.Panel;
            listBox.ItemHeight = 104;
            listBox.DrawCard = DrawLayoutCard;
            listBox.MouseMove += LayoutListMouseMove;
            listBox.MouseLeave += (s, e) => { SetHoverIcon(-1); listBox.Cursor = Cursors.Default; };
            listBox.MouseDown += LayoutListMouseDown;
            listBox.MouseUp += LayoutListMouseUp;
            listBox.DoubleClick += LayoutListDoubleClick;
            listBox.SelectedIndexChanged += (s, e) => UpdateSelectedLayoutUi();
            listTip = new ToolTip();
            listTip.InitialDelay = 350;
            listTip.ReshowDelay = 150;
            listTip.SetToolTip(listBox, "点击卡片右侧的蓝色播放图标可直接开始该布局；在卡片上单击右键可打开操作菜单");
            listBox.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    RestoreSelected();
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                }
                else if (e.KeyCode == Keys.F5)
                {
                    RefreshLayouts();
                    e.Handled = true;
                }
                else if (e.KeyCode == Keys.Apps || (e.KeyCode == Keys.F10 && e.Shift))
                {
                    var cardRect = listBox.GetItemRectangle(listBox.SelectedIndex);
                    if (!cardRect.IsEmpty)
                    {
                        ShowCardMenuAt(listBox.PointToScreen(new Point(cardRect.X + 48, cardRect.Y + 36)));
                    }
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                }
            };
            card.Controls.Add(listBox);

            // 卡片右键菜单与“更多”菜单均改为自绘弹层（PopupMenuForm），在显示时按当前状态构建菜单项。

            var footer = new TableLayoutPanel();
            footer.Dock = DockStyle.Fill;
            footer.BackColor = Color.Transparent;
            footer.Margin = new Padding(0);
            footer.ColumnCount = 2;
            footer.RowCount = 1;
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footer.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.Controls.Add(footer, 0, 4);

            statusLabel = new Label();
            statusLabel.Dock = DockStyle.Fill;
            statusLabel.ForeColor = UiTheme.Muted;
            statusLabel.BackColor = Color.Transparent;
            statusLabel.AutoEllipsis = true;
            statusLabel.TextAlign = ContentAlignment.MiddleLeft;
            statusLabel.Margin = new Padding(0);
            footer.Controls.Add(statusLabel, 0, 0);

            var rightClickHint = new Label();
            rightClickHint.Text = "在布局卡片上单击右键可打开菜单 · 双击可开始工作";
            rightClickHint.AutoSize = true;
            rightClickHint.Anchor = AnchorStyles.Right;
            rightClickHint.ForeColor = UiTheme.Muted;
            rightClickHint.BackColor = Color.Transparent;
            rightClickHint.Font = new Font("Microsoft YaHei UI", 8.5F);
            rightClickHint.TextAlign = ContentAlignment.MiddleRight;
            rightClickHint.Margin = new Padding(12, 0, 0, 0);
            footer.Controls.Add(rightClickHint, 1, 0);

            Shown += OnFirstShown;
            KeyDown += (s, e) =>
            {
                if (e.Control && e.KeyCode == Keys.N)
                {
                    SaveNew();
                    e.Handled = true;
                    e.SuppressKeyPress = true;
                }
                else if (e.KeyCode == Keys.F5)
                {
                    RefreshLayouts();
                    e.Handled = true;
                }
            };
        }

        private void OnFirstShown(object sender, EventArgs e)
        {
            Shown -= OnFirstShown;
            if (listBox.Items.Count == 0)
            {
                using (var wizard = new SetupWizardForm())
                {
                    if (wizard.ShowDialog(this) == DialogResult.OK)
                    {
                        pendingTaskMode = wizard.TaskMode;
                        hintLabel.Text = "先打开需要的窗口并摆好位置，然后保存为“" + pendingTaskMode + "”布局。";
                        statusLabel.Text = "准备好了以后，点击“保存为新布局”。";
                    }
                }
            }
        }

        private void ShowMoreMenu()
        {
            if (moreButton == null) return;
            // 菜单由本次点击收起时不再重新弹出，实现“再次点击收起”的开关效果
            if (PopupMenuForm.WasJustDismissed("more", 260)) return;
            var entries = BuildMoreMenuEntries();
            var anchor = moreButton.PointToScreen(new Point(moreButton.Width, moreButton.Height + 4));
            PopupMenuForm.ShowMenu(this, entries, anchor, true, "more");
        }

        /// <summary>“更多”菜单项：全局操作（与单张布局无关）。</summary>
        private List<PopupMenuEntry> BuildMoreMenuEntries()
        {
            var entries = new List<PopupMenuEntry>();
            entries.Add(PopupMenuEntry.Item("导入布局 JSON…", "import", (Action)(() => ImportLayout())));
            entries.Add(PopupMenuEntry.Item("打开布局文件夹", "folder", (Action)(() => Process.Start("explorer.exe", manager.LayoutDir))));
            entries.Add(PopupMenuEntry.Item("刷新布局", "refresh", (Action)(() => RefreshLayouts())).WithHint("F5"));
            entries.Add(PopupMenuEntry.Separator());
            entries.Add(PopupMenuEntry.Item("快捷布局面板…", "panel", (Action)(() => ShowQuickPanelSettings())).WithHint(quickPanelTriggerText));
            entries.Add(PopupMenuEntry.Item("布局快捷键…", "keyboard", (Action)(() => ShowHotkeys())));
            entries.Add(PopupMenuEntry.Item("不保存的窗口…", "ban", (Action)(() => ShowExcludedWindows())));
            entries.Add(PopupMenuEntry.Separator());
            entries.Add(PopupMenuEntry.Item("关于 / 检查更新", "info", (Action)(() => ShowAbout())));
            return entries;
        }

        /// <summary>在指定屏幕坐标弹出布局卡片右键菜单。</summary>
        private void ShowCardMenuAt(Point screenPoint)
        {
            var selected = SelectedLayout();
            if (selected == null) return;
            var entries = BuildCardMenuEntries(selected);
            PopupMenuForm.ShowMenu(this, entries, screenPoint, false, "card");
        }

        /// <summary>按选中的布局构建右键菜单项（开始、覆盖、重命名、网页地址、导出、快捷键、删除）。</summary>
        private List<PopupMenuEntry> BuildCardMenuEntries(LayoutSummary selected)
        {
            var entries = new List<PopupMenuEntry>();
            if (selected == null) return entries;

            var mode = string.IsNullOrWhiteSpace(selected.TaskMode) ? "工作" : selected.TaskMode;
            string hotkey = string.IsNullOrWhiteSpace(selected.Hotkey) ? "" : HotkeyUtil.Normalize(selected.Hotkey);
            entries.Add(PopupMenuEntry.Primary("开始" + mode, "play", (Action)(() => RestoreSelected())).WithHint(hotkey));
            entries.Add(PopupMenuEntry.Item("用当前窗口覆盖此布局…", "refresh", (Action)(() => OverwriteSelected())));
            entries.Add(PopupMenuEntry.Item("重命名布局…", "edit", (Action)(() => RenameSelected())));

            var urls = PopupMenuEntry.Item("网页地址…", "globe", (Action)(() => EditBrowserUrls()));
            if (selected.Quick)
            {
                urls.Enabled = false;
                urls.Hint = "快速模式不含网址";
            }
            entries.Add(urls);

            entries.Add(PopupMenuEntry.Item("导出 JSON…", "export", (Action)(() => ExportSelected())));
            entries.Add(PopupMenuEntry.Separator());
            entries.Add(PopupMenuEntry.Item("布局快捷键…", "keyboard", (Action)(() => ShowHotkeys())));
            entries.Add(PopupMenuEntry.Separator());
            entries.Add(PopupMenuEntry.Danger("删除布局…", "trash", (Action)(() => DeleteSelected())));
            return entries;
        }

        private void ShowAbout()
        {
            using (var about = new AboutForm())
            {
                about.ShowDialog(this);
            }
        }

        private void ShowExcludedWindows()
        {
            using (var form = new ExcludedWindowsForm(manager))
            {
                form.ShowDialog(this);
            }
            var count = manager.GetExcludedWindows().Count;
            statusLabel.Text = count > 0
                ? "当前有 " + count + " 条“不保存的窗口”规则，保存布局时会自动跳过匹配的窗口。"
                : "当前没有“不保存的窗口”规则，所有窗口都会正常保存。";
        }

        private void ShowHotkeys()
        {
            var selected = SelectedLayout();
            string selectName = selected == null ? null : selected.Name;
            using (var form = new HotkeyForm(manager))
            {
                if (form.ShowDialog(this) != DialogResult.OK)
                {
                    statusLabel.Text = "已取消快捷键设置。";
                    return;
                }
            }

            var failures = RefreshHotkeys();
            RefreshLayouts(selectName, false);
            if (failures.Count > 0)
            {
                statusLabel.Text = "快捷键已保存，但有 " + failures.Count + " 个暂时无法生效（可能已被系统或其他程序占用）。";
                MessageBox.Show(this,
                    "以下快捷键被系统或其他程序占用，暂时无法生效：\n\n" + string.Join("\n", failures.Select(x => "• " + x).ToArray()) + "\n\n请重新打开“布局快捷键”更换组合键。",
                    "快捷键未生效", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            else
            {
                statusLabel.Text = "快捷键已保存并生效。";
            }
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            if (manager != null)
            {
                RefreshHotkeys();
            }
        }

        /// <summary>按当前布局文件重新注册全局快捷键（含快捷布局面板的键盘/鼠标触发），返回注册失败的布局说明（被占用等）。</summary>
        private List<string> RefreshHotkeys()
        {
            var failures = new List<string>();
            if (!IsHandleCreated) return failures;
            foreach (var id in hotkeyMap.Keys.ToList())
            {
                try { Native.UnregisterHotKey(Handle, id); }
                catch { }
            }
            hotkeyMap.Clear();
            try { Native.UnregisterHotKey(Handle, QuickPanelHotkeyId); }
            catch { }

            // 快捷布局面板：先注册它自己的键盘快捷键，再注册各布局的快捷键
            var panelConfig = manager.GetQuickPanelConfig();
            panelHotkeyFailed = "";
            panelHotkeyError = "";
            mouseHookError = "";
            UpdateQuickPanelKeyboardHook(panelConfig);
            UpdateQuickPanelMouseHook(panelConfig);
            UpdateQuickPanelMenuLabels(panelConfig);

            int nextId = HotkeyIdBase;
            foreach (var layout in manager.GetLayouts())
            {
                uint modifiers, vk;
                if (!HotkeyUtil.TryParse(layout.Hotkey, out modifiers, out vk)) continue;
                int id = nextId++;
                if (Native.RegisterHotKey(Handle, id, modifiers | HotkeyUtil.ModNoRepeat, vk))
                {
                    hotkeyMap[id] = layout.Name;
                }
                else
                {
                    failures.Add("“" + layout.Name + "”的 " + HotkeyUtil.Normalize(layout.Hotkey));
                }
            }
            return failures;
        }

        /// <summary>为快捷面板的键盘触发注册全局快捷键；被系统占用（例如 Win+1 被任务栏占用）时退回低级键盘钩子接管。</summary>
        private void UpdateQuickPanelKeyboardHook(QuickPanelConfig config)
        {
            UninstallPanelKeyboardHook();
            try { Native.UnregisterHotKey(Handle, QuickPanelHotkeyId); } catch { }
            panelHotkeyModifiers = 0;
            panelHotkeyVk = 0;

            var hotkey = QuickPanelTrigger.NormalizeHotkey(config == null ? null : config.Hotkey) ?? "";
            if (hotkey.Length == 0) return;
            uint mods, vk;
            if (!HotkeyUtil.TryParse(hotkey, out mods, out vk)) return;

            if (Native.RegisterHotKey(Handle, QuickPanelHotkeyId, mods | HotkeyUtil.ModNoRepeat, vk))
            {
                return;
            }

            // 系统或其它程序已占用这个组合键（Win+1 就是任务栏的快捷键）：用低级键盘钩子截获
            panelHotkeyModifiers = mods;
            panelHotkeyVk = vk;
            StartPanelKeyboardHookThread();
        }

        private void StartPanelKeyboardHookThread()
        {
            try
            {
                var ready = new ManualResetEvent(false);
                var thread = new Thread(delegate() { PanelKeyboardHookThreadProc(ready); });
                thread.IsBackground = true;
                thread.Name = "WindowLayoutLauncher Keyboard Hook";
                panelKeyboardHookThread = thread;
                panelKeyboardHookThreadId = 0;
                thread.Start();
                ready.WaitOne(1500);
                ready.Close();
                if (panelKeyboardHookHandle == IntPtr.Zero)
                {
                    if (panelHotkeyError.Length == 0) panelHotkeyError = "键盘钩子线程启动失败";
                    panelHotkeyFailed = QuickPanelTrigger.NormalizeHotkey(panelHotkeyModifiers == 0 && panelHotkeyVk == 0 ? "" : HotkeyNameFromParsed(panelHotkeyModifiers, panelHotkeyVk));
                    if (panelHotkeyFailed.Length == 0) panelHotkeyFailed = "快捷键";
                }
            }
            catch (Exception ex)
            {
                panelHotkeyError = ex.Message;
                panelHotkeyFailed = "快捷键";
            }
        }

        private static string HotkeyNameFromParsed(uint mods, uint vk)
        {
            var parts = new List<string>();
            if ((mods & HotkeyUtil.ModControl) != 0) parts.Add("Ctrl");
            if ((mods & HotkeyUtil.ModAlt) != 0) parts.Add("Alt");
            if ((mods & HotkeyUtil.ModShift) != 0) parts.Add("Shift");
            if ((mods & HotkeyUtil.ModWin) != 0) parts.Add("Win");
            var key = (Keys)vk;
            parts.Add(key == Keys.None ? vk.ToString() : key.ToString());
            return string.Join("+", parts.ToArray());
        }

        /// <summary>键盘钩子线程：安装 WH_KEYBOARD_LL 并泵消息，保证界面线程繁忙时钩子也不会被系统悄悄移除。</summary>
        private void PanelKeyboardHookThreadProc(ManualResetEvent ready)
        {
            try
            {
                panelKeyboardHookThreadId = Native.GetCurrentThreadId();
                panelKeyboardHookProc = PanelKeyboardHookCallback;
                panelKeyboardHookHandle = Native.SetWindowsHookEx(WhKeyboardLl, panelKeyboardHookProc, Native.GetModuleHandle(null), 0);
                if (panelKeyboardHookHandle == IntPtr.Zero)
                {
                    panelHotkeyError = "SetWindowsHookEx 失败，错误码 " + Marshal.GetLastWin32Error();
                    ready.Set();
                    return;
                }
                ready.Set();
                Native.MSG msg;
                while (Native.GetMessage(out msg, IntPtr.Zero, 0, 0) > 0)
                {
                    if (msg.message == WmKeyboardHookStop) break;
                    Native.TranslateMessage(ref msg);
                    Native.DispatchMessage(ref msg);
                }
            }
            catch (Exception ex)
            {
                panelHotkeyError = ex.Message;
                if (ready != null && !ready.SafeWaitHandle.IsClosed)
                {
                    try { ready.Set(); } catch { }
                }
            }
            finally
            {
                var hook = panelKeyboardHookHandle;
                panelKeyboardHookHandle = IntPtr.Zero;
                if (hook != IntPtr.Zero)
                {
                    try { Native.UnhookWindowsHookEx(hook); } catch { }
                }
                panelKeyboardHookThreadId = 0;
                winHeldHooked = false;
                winHeldVk = 0;
                winHeldConsumed = false;
                swallowHotkeyUp = false;
            }
        }

        private void UninstallPanelKeyboardHook()
        {
            winHeldHooked = false;
            winHeldVk = 0;
            winHeldConsumed = false;
            swallowHotkeyUp = false;
            var thread = panelKeyboardHookThread;
            var tid = panelKeyboardHookThreadId;
            panelKeyboardHookThread = null;
            if (thread != null && thread.IsAlive)
            {
                if (tid != 0)
                {
                    try { Native.PostThreadMessage(tid, WmKeyboardHookStop, IntPtr.Zero, IntPtr.Zero); } catch { }
                }
                try { thread.Join(800); } catch { }
            }
            panelKeyboardHookHandle = IntPtr.Zero;
        }

        private static void InjectKey(int vk, bool up)
        {
            byte scan = (byte)Native.MapVirtualKey((uint)vk, 0);
            Native.keybd_event((byte)vk, scan, up ? KeyEventKeyUp : 0u, UIntPtr.Zero);
        }

        private bool PanelHotkeyModifiersMatch(bool winDown)
        {
            bool ctrl = (Native.GetAsyncKeyState(VkControl) & 0x8000) != 0;
            bool alt = (Native.GetAsyncKeyState(VkMenu) & 0x8000) != 0;
            bool shift = (Native.GetAsyncKeyState(VkShift) & 0x8000) != 0;
            return ((panelHotkeyModifiers & HotkeyUtil.ModControl) != 0) == ctrl &&
                   ((panelHotkeyModifiers & HotkeyUtil.ModAlt) != 0) == alt &&
                   ((panelHotkeyModifiers & HotkeyUtil.ModShift) != 0) == shift &&
                   ((panelHotkeyModifiers & HotkeyUtil.ModWin) != 0) == winDown;
        }

        private IntPtr PanelKeyboardHookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            IntPtr hook = panelKeyboardHookHandle;
            try
            {
                if (nCode >= 0 && panelHotkeyVk != 0)
                {
                    int message = wParam.ToInt32();
                    if (message == WmKeyDown || message == WmSysKeyDown || message == WmKeyUp || message == WmSysKeyUp)
                    {
                        var info = (Native.KBDLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(Native.KBDLLHOOKSTRUCT));
                        // 钩子自己补发的按键（LLKHF_INJECTED）直接放行，避免递归处理
                        if ((info.flags & 0x10) != 0) return Native.CallNextHookEx(hook, nCode, wParam, lParam);

                        int vk = (int)info.vkCode;
                        bool isDown = message == WmKeyDown || message == WmSysKeyDown;
                        bool isWinKey = vk == VkLWin || vk == VkRWin;

                        if (isDown)
                        {
                            if (isWinKey)
                            {
                                // 先把 Win 键“按住”不交给系统，等下一个键决定是组合还是单击
                                if (!winHeldHooked)
                                {
                                    winHeldHooked = true;
                                    winHeldVk = vk;
                                    winHeldConsumed = false;
                                }
                                return (IntPtr)1;
                            }

                            if (winHeldHooked)
                            {
                                if ((uint)vk == panelHotkeyVk && PanelHotkeyModifiersMatch(true))
                                {
                                    // 命中面板快捷键（如 Win+1）：吞掉这个键，系统从未收到 Win 或 1，不会切任务栏、不会弹开始菜单，也不会卡住 Win 键
                                    if (!winHeldConsumed && Enabled)
                                    {
                                        winHeldConsumed = true;
                                        swallowHotkeyUp = true;
                                        BeginInvoke((Action)(() => ShowQuickPanelAt(Cursor.Position)));
                                    }
                                    return (IntPtr)1;
                                }

                                // 不是面板快捷键：把刚才扣下的 Win 键补发给系统，再把当前这个键也补发一份，Win+W、Win+D 等组合原样生效
                                int winVk = winHeldVk;
                                winHeldHooked = false;
                                winHeldVk = 0;
                                winHeldConsumed = false;
                                InjectKey(winVk, false);
                                InjectKey(vk, false);
                                return (IntPtr)1;
                            }

                            if ((uint)vk == panelHotkeyVk && Enabled && PanelHotkeyModifiersMatch(false))
                            {
                                // 不依赖 Win 的组合键被占用时也走钩子
                                if (!swallowHotkeyUp)
                                {
                                    swallowHotkeyUp = true;
                                    BeginInvoke((Action)(() => ShowQuickPanelAt(Cursor.Position)));
                                }
                                return (IntPtr)1;
                            }
                            return Native.CallNextHookEx(hook, nCode, wParam, lParam);
                        }

                        // 按键抬起
                        if (isWinKey)
                        {
                            if (winHeldHooked && vk == winHeldVk)
                            {
                                bool consumed = winHeldConsumed;
                                winHeldHooked = false;
                                winHeldVk = 0;
                                winHeldConsumed = false;
                                if (!consumed)
                                {
                                    // 单独按了一下 Win 键：补发一次 Win 按下+抬起，开始菜单照常弹出
                                    InjectKey(vk, false);
                                    InjectKey(vk, true);
                                }
                                return (IntPtr)1;
                            }
                            return Native.CallNextHookEx(hook, nCode, wParam, lParam);
                        }
                        if ((uint)vk == panelHotkeyVk && swallowHotkeyUp)
                        {
                            swallowHotkeyUp = false;
                            return (IntPtr)1;
                        }
                    }
                }
            }
            catch
            {
            }
            return Native.CallNextHookEx(hook, nCode, wParam, lParam);
        }

        private void UpdateQuickPanelMenuLabels(QuickPanelConfig config)
        {
            var trigger = QuickPanelTrigger.Describe(config);
            quickPanelTriggerText = trigger == "未设置" ? "" : trigger;
            if (trayPanelItem != null)
            {
                // 菜单宽度由最长的项决定：触发方式放悬浮提示，不撑宽整个菜单
                trayPanelItem.Text = "打开快捷布局面板";
                trayPanelItem.ToolTipText = trigger == "未设置" ? "" : "触发方式：" + trigger;
            }
        }

        private void ShowQuickPanelSettings()
        {
            using (var form = new QuickPanelSettingsForm(manager))
            {
                if (form.ShowDialog(this) != DialogResult.OK)
                {
                    statusLabel.Text = "已取消快捷布局面板设置。";
                    return;
                }
            }

            RefreshHotkeys();
            var trigger = QuickPanelTrigger.Describe(manager.GetQuickPanelConfig());
            if (panelHotkeyFailed.Length > 0)
            {
                statusLabel.Text = "快捷布局面板已保存，但 " + panelHotkeyFailed + " 未能生效。";
                MessageBox.Show(this,
                    "触发方式已保存：" + trigger + "。\n\n但键盘快捷键 " + panelHotkeyFailed + " 无法注册（" + panelHotkeyError + "），暂时无法生效。\n请重新打开“快捷布局面板”换一个组合键，或改用鼠标触发。",
                    "快捷面板快捷键未生效", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            else if (mouseHookError.Length > 0)
            {
                statusLabel.Text = "快捷布局面板已保存，但鼠标触发未能生效。";
                MessageBox.Show(this,
                    "触发方式已保存：" + trigger + "。\n\n但鼠标钩子安装失败（" + mouseHookError + "），鼠标触发暂时无法生效。",
                    "鼠标触发未生效", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            else
            {
                statusLabel.Text = "快捷布局面板已保存并生效：" + trigger + "。";
            }
        }

        /// <summary>按光标位置显示（或收起）快捷布局面板。</summary>
        private void ShowQuickPanelAtCursor()
        {
            ShowQuickPanelAt(Cursor.Position);
        }

        private void ShowQuickPanelAt(Point screenPoint)
        {
            if (!Enabled) return;
            if (quickPanel != null && !quickPanel.IsDisposed && quickPanel.Visible)
            {
                quickPanel.Close();
                return;
            }
            var layouts = manager.GetLayouts();
            var panel = new QuickPanelForm(layouts, screenPoint, manager);
            panel.LayoutChosen += (s, layout) =>
            {
                if (layout == null) return;
                BeginInvoke((Action)(() =>
                {
                    if (Visible && WindowState != FormWindowState.Minimized)
                    {
                        statusLabel.Text = "快捷面板触发：" + layout.Name;
                    }
                    RestoreLayout(layout);
                }));
            };
            quickPanel = panel;
            mousePanelOpen = true;
            panel.FormClosed += (s, e) =>
            {
                if (ReferenceEquals(quickPanel, panel))
                {
                    quickPanel = null;
                    mousePanelOpen = false;
                }
            };
            panel.Show();
            Native.ForcePopupForeground(panel.Handle);
            if (Visible && WindowState != FormWindowState.Minimized)
            {
                statusLabel.Text = "快捷布局面板已打开：" + layouts.Count + " 个布局。点击或回车即可恢复。";
            }
        }

        /// <summary>按配置更新鼠标触发（仅 Ctrl+鼠标按键、长按鼠标按键）；低级鼠标钩子运行在独立线程，避免界面繁忙时被系统移除。</summary>
        private void UpdateQuickPanelMouseHook(QuickPanelConfig config)
        {
            var mouse = QuickPanelTrigger.NormalizeMouse(config == null ? null : config.MouseTrigger) ?? QuickPanelTrigger.MouseNone;
            if (mouse == QuickPanelTrigger.MouseNone)
            {
                UninstallQuickPanelMouseHook();
                return;
            }
            mouseHookHoldMode = QuickPanelTrigger.IsHoldMouse(mouse);
            mouseHookButton = (mouse == QuickPanelTrigger.MouseCtrlRight || mouse == QuickPanelTrigger.MouseHoldRight) ? "right" : "middle";
            mouseHookNeedCtrl = mouse == QuickPanelTrigger.MouseCtrlMiddle || mouse == QuickPanelTrigger.MouseCtrlRight;
            mouseHookActive = true;
            CancelMouseHold();
            if (mouseHookThread != null && mouseHookThread.IsAlive) return;
            StartMouseHookThread();
        }

        private void StartMouseHookThread()
        {
            try
            {
                var ready = new ManualResetEvent(false);
                var thread = new Thread(delegate() { MouseHookThreadProc(ready); });
                thread.IsBackground = true;
                thread.Name = "WindowLayoutLauncher Mouse Hook";
                mouseHookThread = thread;
                mouseHookThreadId = 0;
                thread.Start();
                ready.WaitOne(1500);
                ready.Close();
                if (mouseHookThreadId == 0)
                {
                    mouseHookError = "鼠标钩子线程启动超时";
                }
            }
            catch (Exception ex)
            {
                mouseHookError = ex.Message;
            }
        }

        /// <summary>鼠标钩子线程：安装 WH_MOUSE_LL 并泵消息，钩子回调全部在本线程执行，不依赖界面线程是否空闲。</summary>
        private void MouseHookThreadProc(ManualResetEvent ready)
        {
            try
            {
                mouseHookThreadId = Native.GetCurrentThreadId();
                mouseHookProc = QuickPanelMouseHookCallback;
                mouseHookHandle = Native.SetWindowsHookEx(WhMouseLl, mouseHookProc, Native.GetModuleHandle(null), 0);
                if (mouseHookHandle == IntPtr.Zero)
                {
                    mouseHookError = "SetWindowsHookEx 失败，错误码 " + Marshal.GetLastWin32Error();
                    ready.Set();
                    return;
                }
                ready.Set();
                Native.MSG msg;
                while (Native.GetMessage(out msg, IntPtr.Zero, 0, 0) > 0)
                {
                    if (msg.message == WmMouseHookStop) break;
                    Native.TranslateMessage(ref msg);
                    Native.DispatchMessage(ref msg);
                }
            }
            catch (Exception ex)
            {
                mouseHookError = ex.Message;
                if (ready != null && !ready.SafeWaitHandle.IsClosed)
                {
                    try { ready.Set(); } catch { }
                }
            }
            finally
            {
                var hook = mouseHookHandle;
                mouseHookHandle = IntPtr.Zero;
                if (hook != IntPtr.Zero)
                {
                    try { Native.UnhookWindowsHookEx(hook); } catch { }
                }
                mouseHookThreadId = 0;
            }
        }

        private void UninstallQuickPanelMouseHook()
        {
            mouseHookActive = false;
            mouseHookButton = "";
            mouseHookNeedCtrl = false;
            mouseHookHoldMode = false;
            CancelMouseHold();
            var thread = mouseHookThread;
            var tid = mouseHookThreadId;
            mouseHookThread = null;
            if (thread != null && thread.IsAlive)
            {
                if (tid != 0)
                {
                    try { Native.PostThreadMessage(tid, WmMouseHookStop, IntPtr.Zero, IntPtr.Zero); } catch { }
                }
                try { thread.Join(800); } catch { }
            }
            mouseHookHandle = IntPtr.Zero;
        }

        private void EnsureMouseHoldTimer()
        {
            if (mouseHoldTimer != null) return;
            mouseHoldTimer = new System.Threading.Timer(MouseHoldTimerCallback, null, Timeout.Infinite, Timeout.Infinite);
        }

        private void CancelMouseHold()
        {
            lock (mouseHoldLock)
            {
                mouseHoldPending = false;
                mouseHoldTriggered = false;
                mouseHoldButton = "";
                if (mouseHoldTimer != null)
                {
                    try { mouseHoldTimer.Change(Timeout.Infinite, Timeout.Infinite); } catch { }
                }
            }
        }

        private const uint MouseEventRightDown = 0x0008;
        private const uint MouseEventRightUp = 0x0010;
        private const uint MouseEventMiddleDown = 0x0020;
        private const uint MouseEventMiddleUp = 0x0040;

        /// <summary>补发一次真实的鼠标按键（按下或抬起 / 或完整点击）。钩子看到注入标记会直接放行。</summary>
        private static void InjectMouseButton(string button, bool down, bool up, bool isClick)
        {
            uint downFlag = button == "right" ? MouseEventRightDown : MouseEventMiddleDown;
            uint upFlag = button == "right" ? MouseEventRightUp : MouseEventMiddleUp;
            if (isClick)
            {
                Native.mouse_event(downFlag, 0, 0, 0, UIntPtr.Zero);
                Native.mouse_event(upFlag, 0, 0, 0, UIntPtr.Zero);
            }
            else if (down)
            {
                Native.mouse_event(downFlag, 0, 0, 0, UIntPtr.Zero);
            }
            else if (up)
            {
                Native.mouse_event(upFlag, 0, 0, 0, UIntPtr.Zero);
            }
        }

        /// <summary>长按计时到点（线程池线程）：确认按键仍按住、未移动、面板未打开后才弹出面板。</summary>
        private void MouseHoldTimerCallback(object state)
        {
            Point point = Point.Empty;
            string injectClick = null;
            string injectDown = null;
            bool fire = false;
            lock (mouseHoldLock)
            {
                if (!mouseHoldPending || mouseHoldTriggered) return;
                string button = mouseHoldButton;
                if (!mouseHookActive || button.Length == 0)
                {
                    mouseHoldPending = false;
                    mouseHoldButton = "";
                    return;
                }
                bool stationary = true;
                Native.POINT cur;
                if (Native.GetCursorPos(out cur))
                {
                    if (Math.Abs(cur.X - mouseHoldStart.X) > MouseHoldMoveTolerance ||
                        Math.Abs(cur.Y - mouseHoldStart.Y) > MouseHoldMoveTolerance)
                    {
                        stationary = false;
                    }
                }
                if (!stationary)
                {
                    // 已经移动：属于拖拽，补发按下事件让拖拽继续
                    mouseHoldPending = false;
                    mouseHoldButton = "";
                    injectDown = button;
                }
                else if (!mouseTriggerAllowed || mousePanelOpen)
                {
                    // 不满足触发条件：补发一次普通点击，不能让用户白点
                    mouseHoldPending = false;
                    mouseHoldButton = "";
                    injectClick = button;
                }
                else
                {
                    mouseHoldPending = false;
                    mouseHoldTriggered = true;
                    point = mouseHoldStart;
                    fire = true;
                }
            }
            if (injectClick != null)
            {
                InjectMouseButton(injectClick, false, false, true);
                return;
            }
            if (injectDown != null)
            {
                InjectMouseButton(injectDown, true, false, false);
                return;
            }
            if (fire) ShowQuickPanelFromHook(point);
        }

        private void ShowQuickPanelFromHook(Point screenPoint)
        {
            try
            {
                if (IsDisposed || !IsHandleCreated) return;
                BeginInvoke((Action)(() => ShowQuickPanelAt(screenPoint)));
            }
            catch
            {
            }
        }

        private IntPtr QuickPanelMouseHookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            IntPtr hook = mouseHookHandle;
            try
            {
                if (nCode >= 0 && mouseHookActive)
                {
                    var info = (Native.MSLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(Native.MSLLHOOKSTRUCT));
                    // 钩子自己补发的鼠标事件直接放行，避免递归
                    if ((info.flags & 0x01) == 0)
                    {
                        int message = wParam.ToInt32();
                        string button = mouseHookButton;
                        bool isDown = (button == "middle" && message == WmMButtonDown) ||
                                      (button == "right" && message == WmRButtonDown);
                        bool isUp = (button == "middle" && message == WmMButtonUp) ||
                                    (button == "right" && message == WmRButtonUp);
                        bool ctrlDown = (Native.GetAsyncKeyState(VkControl) & 0x8000) != 0;

                        if (mouseHookHoldMode)
                        {
                            if (isDown && button.Length > 0)
                            {
                                if (ctrlDown == mouseHookNeedCtrl && mouseTriggerAllowed && !mousePanelOpen)
                                {
                                    bool start = false;
                                    lock (mouseHoldLock)
                                    {
                                        if (!mouseHoldPending && !mouseHoldTriggered)
                                        {
                                            mouseHoldStart = new Point(info.pt.X, info.pt.Y);
                                            mouseHoldButton = button;
                                            mouseHoldPending = true;
                                            mouseHoldTriggered = false;
                                            start = true;
                                        }
                                    }
                                    if (start)
                                    {
                                        EnsureMouseHoldTimer();
                                        try { mouseHoldTimer.Change(MouseHoldMilliseconds, Timeout.Infinite); } catch { }
                                        // 先吞掉按下事件：系统不知道键被按下，释放时就不会留下“按键卡住”的状态
                                        return (IntPtr)1;
                                    }
                                }
                            }
                            else if (message == WmMouseMove)
                            {
                                bool replayDrag = false;
                                string dragButton = "";
                                lock (mouseHoldLock)
                                {
                                    if (mouseHoldPending && !mouseHoldTriggered)
                                    {
                                        if (Math.Abs(info.pt.X - mouseHoldStart.X) > MouseHoldMoveTolerance ||
                                            Math.Abs(info.pt.Y - mouseHoldStart.Y) > MouseHoldMoveTolerance)
                                        {
                                            // 按住后移动了：说明是在拖拽，不是长按；补发按下事件，后续移动/抬起照常生效
                                            dragButton = mouseHoldButton;
                                            mouseHoldPending = false;
                                            mouseHoldButton = "";
                                            if (mouseHoldTimer != null)
                                            {
                                                try { mouseHoldTimer.Change(Timeout.Infinite, Timeout.Infinite); } catch { }
                                            }
                                            replayDrag = dragButton.Length > 0;
                                        }
                                    }
                                }
                                if (replayDrag) InjectMouseButton(dragButton, true, false, false);
                            }
                            else if (isUp && button.Length > 0)
                            {
                                bool consumedTriggered = false;
                                bool consumedPending = false;
                                lock (mouseHoldLock)
                                {
                                    if (mouseHoldTriggered && mouseHoldButton == button)
                                    {
                                        consumedTriggered = true;
                                        mouseHoldTriggered = false;
                                        mouseHoldButton = "";
                                    }
                                    else if (mouseHoldPending && mouseHoldButton == button)
                                    {
                                        consumedPending = true;
                                        mouseHoldPending = false;
                                        mouseHoldButton = "";
                                    }
                                    if (mouseHoldTimer != null)
                                    {
                                        try { mouseHoldTimer.Change(Timeout.Infinite, Timeout.Infinite); } catch { }
                                    }
                                }
                                if (consumedTriggered)
                                {
                                    // 长按已触发：抬起事件也吞掉，系统从未收到按下，状态保持干净
                                    return (IntPtr)1;
                                }
                                if (consumedPending)
                                {
                                    // 短按（没到长按时间）：补发一次普通点击，右键菜单 / 中键行为照常
                                    InjectMouseButton(button, false, false, true);
                                    return (IntPtr)1;
                                }
                            }
                        }
                        else if (isDown && button.Length > 0)
                        {
                            // Ctrl + 鼠标按键：按下立即弹出，并拦截这次按下，避免触发系统右键菜单/中键行为
                            if (ctrlDown && mouseHookNeedCtrl && mouseTriggerAllowed && !mousePanelOpen)
                            {
                                var point = new Point(info.pt.X, info.pt.Y);
                                ShowQuickPanelFromHook(point);
                                return (IntPtr)1;
                            }
                        }
                    }
                }
            }
            catch
            {
            }
            return Native.CallNextHookEx(hook, nCode, wParam, lParam);
        }

        private void RestoreByHotkey(string layoutName)
        {
            var selected = manager.GetLayouts().FirstOrDefault(x => string.Equals(x.Name, layoutName, StringComparison.OrdinalIgnoreCase));
            if (selected == null)
            {
                statusLabel.Text = "快捷键对应的布局已不存在：" + layoutName;
                RefreshHotkeys();
                return;
            }
            if (Visible && WindowState != FormWindowState.Minimized)
            {
                statusLabel.Text = "快捷键触发：" + selected.Name;
                Refresh();
            }
            RestoreLayout(selected);
        }

        private void CenterOnPrimaryScreen()
        {
            var area = Screen.PrimaryScreen.WorkingArea;
            int x = area.Left + Math.Max(0, (area.Width - Width) / 2);
            int y = area.Top + Math.Max(0, (area.Height - Height) / 2);
            Location = new Point(x, y);
        }

        private void TrySetWindowIcon()
        {
            try
            {
                var iconPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "assets", "app.ico");
                if (File.Exists(iconPath))
                {
                    Icon = new Icon(iconPath);
                    return;
                }

                var associated = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
                if (associated != null)
                {
                    Icon = associated;
                }
            }
            catch
            {
            }
        }

        private void InitializeTray()
        {
            trayMenu = new ContextMenuStrip();
            trayMenu.Font = new Font("Microsoft YaHei UI", 9F);
            trayIcon = new NotifyIcon();
            trayIcon.Text = Program.AppName;
            trayIcon.Icon = Icon ?? Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            trayIcon.ContextMenuStrip = trayMenu;
            trayIcon.Visible = true;
            trayIcon.DoubleClick += (s, e) => ShowMainWindow();
            // 左键单击托盘图标直接打开主窗口（右键仍弹出菜单）
            trayIcon.MouseClick += (s, e) =>
            {
                if (e.Button == MouseButtons.Left) ShowMainWindow();
            };
            // 每次右键打开菜单时重建：布局列表从磁盘现读，刚删掉的布局不会残留
            trayMenu.Opening += (s, e) => RebuildTrayMenu();
            RebuildTrayMenu();
        }

        private void RebuildTrayMenu()
        {
            if (trayMenu == null) return;
            trayMenu.Items.Clear();
            trayMenu.Items.Add("打开窗口管理器", null, (s, e) => ShowMainWindow());
            trayPanelItem = new ToolStripMenuItem("打开快捷布局面板");
            trayPanelItem.Click += (s, e) => ShowQuickPanelAt(Cursor.Position);
            trayMenu.Items.Add(trayPanelItem);
            trayMenu.Items.Add(new ToolStripSeparator());
            var layouts = manager.GetLayouts();
            foreach (var layout in layouts)
            {
                var captured = layout;
                trayMenu.Items.Add("开始" + (string.IsNullOrWhiteSpace(captured.TaskMode) ? captured.Name : captured.TaskMode) + " · " + captured.Name,
                    null, (s, e) => RestoreLayout(captured));
            }
            if (layouts.Count == 0)
            {
                var empty = trayMenu.Items.Add("还没有保存布局");
                empty.Enabled = false;
            }
            trayMenu.Items.Add(new ToolStripSeparator());
            trayMenu.Items.Add("退出", null, (s, e) => { allowExit = true; Close(); });
            TaskbarIntegration.UpdateJumpList(layouts);
            UpdateQuickPanelMenuLabels(manager.GetQuickPanelConfig());
        }

        private void ShowMainWindow()
        {
            ignoreMinimizeUntilUtc = DateTime.UtcNow.AddMilliseconds(1200);
            ShowInTaskbar = true;
            WindowState = FormWindowState.Normal;
            Show();
            BringToFront();
            Activate();
        }

        private void HideToTray()
        {
            // 点"关闭"= 彻底藏进托盘：任务栏不占位，只留托盘图标（热键、托盘菜单继续工作）。
            // 顺序很重要：先 Hide 立即消失（无最小化动画、无停顿），ShowInTaskbar 切换会重建窗口句柄，
            // 放在隐藏之后做就看不到闪烁；从托盘重新打开走 ShowMainWindow 恢复正常显示。
            Hide();
            ShowInTaskbar = false;
            WindowState = FormWindowState.Minimized;
        }

        protected override void WndProc(ref Message m)
        {
            const int WmSysCommand = 0x0112;
            const int ScClose = 0xF060;
            const int ScMinimize = 0xF020;
            int systemCommand = m.Msg == WmSysCommand ? ((int)m.WParam & 0xFFF0) : 0;
            if (!allowExit && systemCommand == ScClose)
            {
                HideToTray();
                return;
            }
            if (systemCommand == ScMinimize && DateTime.UtcNow < ignoreMinimizeUntilUtc)
            {
                return;
            }
            if (m.Msg == Program.ShowMainWindowMessage)
            {
                BeginInvoke((Action)(() => ShowMainWindow()));
            }
            if (m.Msg == 0x0312)
            {
                int hotkeyId = m.WParam.ToInt32();
                if (hotkeyId == QuickPanelHotkeyId)
                {
                    BeginInvoke((Action)(() => ShowQuickPanelAt(Cursor.Position)));
                }
                else
                {
                    string layoutName;
                    if (hotkeyMap.TryGetValue(hotkeyId, out layoutName))
                    {
                        BeginInvoke((Action)(() => RestoreByHotkey(layoutName)));
                    }
                }
            }
            base.WndProc(ref m);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            // 只在窗口可见时保证任务栏按钮；HideToTray 隐藏后置 Minimized 也会走到这里，
            // 不能把 ShowInTaskbar 又改回 true（否则任务栏按钮会重新出现）
            if (WindowState == FormWindowState.Minimized && Visible)
            {
                ShowInTaskbar = true;
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (!allowExit && e.CloseReason != CloseReason.WindowsShutDown &&
                e.CloseReason != CloseReason.TaskManagerClosing &&
                e.CloseReason != CloseReason.ApplicationExitCall)
            {
                e.Cancel = true;
                HideToTray();
                return;
            }
            if (trayIcon != null) trayIcon.Visible = false;
            if (quickPanel != null && !quickPanel.IsDisposed)
            {
                try { quickPanel.Close(); } catch { }
            }
            UninstallPanelKeyboardHook();
            UninstallQuickPanelMouseHook();
            base.OnFormClosing(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                UninstallPanelKeyboardHook();
                UninstallQuickPanelMouseHook();
                if (mouseHoldTimer != null)
                {
                    try { mouseHoldTimer.Change(Timeout.Infinite, Timeout.Infinite); } catch { }
                    mouseHoldTimer.Dispose();
                    mouseHoldTimer = null;
                }
                if (trayIcon != null)
                {
                    trayIcon.Visible = false;
                    trayIcon.Dispose();
                    trayIcon = null;
                }
                if (trayMenu != null)
                {
                    trayMenu.Dispose();
                    trayMenu = null;
                }
            }
            base.Dispose(disposing);
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            base.OnEnabledChanged(e);
            mouseTriggerAllowed = Enabled;
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            using (var brush = new LinearGradientBrush(ClientRectangle, UiTheme.WindowTop, UiTheme.WindowBottom, 90F))
            {
                e.Graphics.FillRectangle(brush, ClientRectangle);
            }
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
        }

        private GlassButton AddButton(Control parent, string text, int left, int top, bool primary, EventHandler handler)
        {
            var button = new GlassButton();
            button.Text = text;
            button.Left = left;
            button.Top = top;
            button.Width = 136;
            button.Height = 34;
            button.Primary = primary;
            if (parent is MainForm)
            {
                button.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            }
            var panel = parent as GlassPanel;
            var surface = panel == null ? parent.BackColor : panel.FillColor;
            if (surface == Color.Transparent || surface.A == 0)
            {
                surface = Color.Transparent;
            }
            button.SurfaceColor = surface;
            // BackColor 保持不透明，透明底由 OnPaint 里的渐变自己画，避免 WinForms 透明背景的绘制伪影。
            button.BackColor = surface.A == 0 ? UiTheme.WindowBottom : surface;
            button.Font = new Font("Microsoft YaHei UI", 9F, primary ? FontStyle.Bold : FontStyle.Regular);
            button.Click += handler;
            if (!(parent is TableLayoutPanel))
            {
                parent.Controls.Add(button);
            }
            return button;
        }

        private int HitTestStartIcon(Point location)
        {
            int index = listBox.IndexFromPoint(location);
            if (index < 0 || index >= listBox.Items.Count) return -1;
            return GetStartIconRect(index).Contains(location) ? index : -1;
        }

        private void InvalidateLayoutItem(int index)
        {
            if (index < 0 || index >= listBox.Items.Count) return;
            var bounds = listBox.GetItemRectangle(index);
            listBox.Invalidate(new Rectangle(bounds.Left, bounds.Top, bounds.Width, bounds.Height));
        }

        private void SetHoverIcon(int index)
        {
            if (hoverIconIndex == index) return;
            int old = hoverIconIndex;
            hoverIconIndex = index;
            InvalidateLayoutItem(old);
            InvalidateLayoutItem(index);
            if (listTip != null)
            {
                listTip.SetToolTip(listBox, index >= 0
                    ? "开始工作：直接切换到“" + ((listBox.Items[index] as LayoutSummary) != null ? ((LayoutSummary)listBox.Items[index]).Name : "") + "”布局"
                    : "点击卡片右侧的蓝色播放图标可直接开始；右键卡片打开操作菜单");
            }
        }

        private void LayoutListMouseMove(object sender, MouseEventArgs e)
        {
            int index = HitTestStartIcon(e.Location);
            SetHoverIcon(index);
            var want = index >= 0 ? Cursors.Hand : Cursors.Default;
            if (listBox.Cursor != want) listBox.Cursor = want;
        }

        private void LayoutListMouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Right)
            {
                // 右键时先选中指针下的卡片，菜单里的操作就以它为准
                int rightIndex = listBox.IndexFromPoint(e.Location);
                if (rightIndex >= 0 && rightIndex < listBox.Items.Count && listBox.SelectedIndex != rightIndex)
                {
                    listBox.SelectedIndex = rightIndex;
                }
                return;
            }
            if (e.Button != MouseButtons.Left) return;
            int clickedCard = listBox.IndexFromPoint(e.Location);
            if (clickedCard >= 0 && clickedCard < listBox.Items.Count && listBox.SelectedIndex != clickedCard)
            {
                listBox.SelectedIndex = clickedCard;
            }
            int index = HitTestStartIcon(e.Location);
            if (index < 0)
            {
                if (pressedIconIndex != -1)
                {
                    int old = pressedIconIndex;
                    pressedIconIndex = -1;
                    InvalidateLayoutItem(old);
                }
                return;
            }
            pressedIconIndex = index;
            InvalidateLayoutItem(index);
            if (listBox.SelectedIndex != index) listBox.SelectedIndex = index;
            var item = listBox.Items[index] as LayoutSummary;
            if (item != null)
            {
                var target = item;
                // 延迟到鼠标事件处理完再恢复，避免恢复耗时阻塞按下/抬起状态
                BeginInvoke((Action)(() => RestoreLayout(target)));
            }
        }

        private void LayoutListMouseUp(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Right)
            {
                // 右键抬起时在指针位置弹出卡片菜单；只有点在卡片上才弹出
                if (listBox.IndexFromPoint(e.Location) >= 0)
                {
                    ShowCardMenuAt(listBox.PointToScreen(e.Location));
                }
                return;
            }
            if (pressedIconIndex == -1) return;
            int old = pressedIconIndex;
            pressedIconIndex = -1;
            InvalidateLayoutItem(old);
        }

        private void LayoutListDoubleClick(object sender, EventArgs e)
        {
            var me = e as MouseEventArgs;
            if (me != null && HitTestStartIcon(me.Location) >= 0) return;
            var pt = listBox.PointToClient(Cursor.Position);
            if (HitTestStartIcon(pt) >= 0) return;
            RestoreSelected();
        }

        private void DrawLayoutCard(Graphics g, int index, Rectangle bounds, bool selected)
        {
            if (index < 0 || index >= listBox.Items.Count) return;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var item = listBox.Items[index];
            var rect = GetCardRect(bounds);

            if (selected)
            {
                // 选中态：柔和蓝色光晕 + 投影，让当前卡片明显“浮”起来
                for (int i = 3; i >= 1; i--)
                {
                    var glowRect = new Rectangle(rect.X - i, rect.Y - i + 1, rect.Width + i * 2, rect.Height + i * 2 + 1);
                    using (var glowPath = UiTheme.RoundedRect(glowRect, 13 + i))
                    using (var glow = new SolidBrush(Color.FromArgb(i == 3 ? 14 : i == 2 ? 22 : 30, UiTheme.Blue)))
                    {
                        g.FillPath(glow, glowPath);
                    }
                }
                using (var shadowPath = UiTheme.RoundedRect(new Rectangle(rect.X + 1, rect.Y + 4, rect.Width - 2, rect.Height - 1), 12))
                using (var shadow = new SolidBrush(Color.FromArgb(36, UiTheme.BlueDark)))
                {
                    g.FillPath(shadow, shadowPath);
                }
            }
            else
            {
                using (var shadowPath = UiTheme.RoundedRect(new Rectangle(rect.X + 1, rect.Y + 2, rect.Width - 2, rect.Height - 1), 12))
                using (var shadow = new SolidBrush(Color.FromArgb(14, 30, 50, 80)))
                {
                    g.FillPath(shadow, shadowPath);
                }
            }

            using (var path = UiTheme.RoundedRect(rect, 12))
            using (var fillBrush = selected
                ? (Brush)new LinearGradientBrush(new Rectangle(rect.X, rect.Y, rect.Width, rect.Height + 1), Color.FromArgb(245, 250, 255), Color.FromArgb(232, 242, 255), LinearGradientMode.Vertical)
                : new SolidBrush(Color.White))
            using (var border = new Pen(selected ? Color.FromArgb(150, UiTheme.Blue) : Color.FromArgb(226, 232, 240), selected ? 1.6F : 1F))
            {
                g.FillPath(fillBrush, path);
                g.DrawPath(border, path);
            }

            // 左侧强调条：非选中为浅灰，选中为品牌蓝
            using (var accent = new SolidBrush(selected ? UiTheme.Blue : Color.FromArgb(219, 227, 237)))
            using (var accentPath = UiTheme.RoundedRect(new Rectangle(rect.Left + 8, rect.Top + 16, 4, rect.Height - 32), 2))
            {
                g.FillPath(accent, accentPath);
            }

            var name = item == null ? listBox.Items[index].ToString() : item.Name;
            var browserPages = item == null || item.Quick || item.Items == null
                ? 0
                : item.Items.Where(x => string.Equals(x.Kind, "browser", StringComparison.OrdinalIgnoreCase)).Sum(x => Math.Max(1, x.UrlList.Count));
            var meta = item == null
                ? ""
                : (item.Count + " 个窗口"
                   + (item.Quick ? "｜快速模式" : (browserPages > 0 ? "｜" + browserPages + " 个网页" : ""))
                   + "｜" + FormatSavedAt(item.SavedAt)
                   + (string.IsNullOrWhiteSpace(item.Hotkey) ? "" : "｜快捷键 " + item.Hotkey));
            var mode = item == null ? "工作" : (string.IsNullOrWhiteSpace(item.TaskMode) ? "工作" : item.TaskMode);
            int textLeft = rect.Left + 24;
            int previewWidth = rect.Width >= 330 ? Math.Min(112, rect.Width / 3) : 0;
            var iconRect = ComputeStartIconRect(bounds);
            int nameWidth = Math.Max(40, iconRect.Left - 10 - textLeft);
            int textWidth = nameWidth;
            TextRenderer.DrawText(g, name, listNameFont, new Rectangle(textLeft, rect.Top + 12, nameWidth, 24), UiTheme.Ink, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);
            TextRenderer.DrawText(g, "开始" + mode, listMetaFont, new Rectangle(textLeft, rect.Top + 39, textWidth, 20), UiTheme.Blue, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);
            TextRenderer.DrawText(g, meta, listMetaFont, new Rectangle(textLeft, rect.Top + 61, textWidth, 20), selected ? Color.FromArgb(71, 85, 105) : UiTheme.Muted, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);
            if (previewWidth > 0 && item != null)
            {
                DrawLayoutPreview(g, item, new Rectangle(rect.Right - previewWidth - 12, rect.Top + 13, previewWidth, rect.Height - 26));
            }
            if (item != null)
            {
                DrawStartIcon(g, iconRect, index == hoverIconIndex, index == pressedIconIndex);
            }
        }

        private static Rectangle GetCardRect(Rectangle bounds)
        {
            return new Rectangle(bounds.Left + 4, bounds.Top + 6, bounds.Width - 8, bounds.Height - 12);
        }

        /// <summary>卡片右侧的“开始工作”图标按钮区域（靠右对齐，位于预览图左侧；与 DrawLayoutItem 保持一致）。</summary>
        private Rectangle GetStartIconRect(int index)
        {
            if (index < 0 || index >= listBox.Items.Count) return Rectangle.Empty;
            return ComputeStartIconRect(listBox.GetItemRectangle(index));
        }

        private static Rectangle ComputeStartIconRect(Rectangle bounds)
        {
            var rect = GetCardRect(bounds);
            int previewWidth = rect.Width >= 330 ? Math.Min(112, rect.Width / 3) : 0;
            int contentRight = previewWidth > 0 ? rect.Right - previewWidth - 12 - 12 : rect.Right - 14;
            const int size = 30;
            // 统一贴在内容区最右侧并垂直居中，所有卡片的播放按钮纵向对齐成一列
            return new Rectangle(contentRight - size, rect.Top + (rect.Height - size) / 2, size, size);
        }

        private void DrawStartIcon(Graphics g, Rectangle r, bool hover, bool pressed)
        {
            int size = r.Width;
            var circle = new Rectangle(r.X, r.Y + (pressed ? 1 : 0), size, size);
            if (hover && !pressed)
            {
                using (var haloPath = UiTheme.RoundedRect(Rectangle.Inflate(circle, 4, 4), (size + 8) / 2))
                using (var halo = new SolidBrush(Color.FromArgb(44, UiTheme.Blue)))
                {
                    g.FillPath(halo, haloPath);
                }
            }
            using (var shadowPath = UiTheme.RoundedRect(new Rectangle(circle.X, circle.Y + 2, circle.Width, circle.Height), size / 2))
            using (var shadow = new SolidBrush(Color.FromArgb(pressed ? 16 : 42, UiTheme.BlueDark)))
            {
                g.FillPath(shadow, shadowPath);
            }
            using (var circlePath = UiTheme.RoundedRect(circle, size / 2))
            using (var circleBrush = new SolidBrush(pressed ? Color.FromArgb(30, 64, 175) : (hover ? UiTheme.BlueDark : UiTheme.Blue)))
            {
                g.FillPath(circleBrush, circlePath);
            }
            // 白色播放三角：表示“开始 / 切换到这个布局”
            float cx = circle.X + size / 2F + 1F;
            float cy = circle.Y + size / 2F;
            using (var triangle = new GraphicsPath())
            using (var playBrush = new SolidBrush(Color.White))
            {
                float h = size * 0.22F;
                triangle.AddPolygon(new[]
                {
                    new PointF(cx - size * 0.12F, cy - h),
                    new PointF(cx - size * 0.12F, cy + h),
                    new PointF(cx + size * 0.19F, cy)
                });
                g.FillPath(playBrush, triangle);
            }
        }

        private void DrawLayoutPreview(Graphics g, LayoutSummary summary, Rectangle bounds)
        {
            // 迷你桌面预览：浅色窗口底 + 三颗圆点 + 彩色窗口块
            using (var framePath = UiTheme.RoundedRect(bounds, 8))
            using (var frameBrush = new LinearGradientBrush(new Rectangle(bounds.X, bounds.Y, bounds.Width, bounds.Height + 1), Color.FromArgb(243, 247, 252), Color.FromArgb(232, 239, 248), LinearGradientMode.Vertical))
            using (var framePen = new Pen(Color.FromArgb(214, 223, 234), 1F))
            {
                g.FillPath(frameBrush, framePath);
                g.DrawPath(framePen, framePath);
            }
            using (var dotBrush = new SolidBrush(Color.FromArgb(203, 213, 225)))
            {
                g.FillEllipse(dotBrush, bounds.X + 9, bounds.Y + 7, 3, 3);
                g.FillEllipse(dotBrush, bounds.X + 15, bounds.Y + 7, 3, 3);
                g.FillEllipse(dotBrush, bounds.X + 21, bounds.Y + 7, 3, 3);
            }
            var items = summary.Items ?? new List<LayoutItem>();
            if (items.Count == 0) return;
            var content = new Rectangle(bounds.X + 6, bounds.Y + 15, bounds.Width - 12, bounds.Height - 21);
            if (content.Width < 8 || content.Height < 8) return;
            int minX = items.Min(x => x.X);
            int minY = items.Min(x => x.Y);
            int maxX = items.Max(x => x.X + Math.Max(1, x.W));
            int maxY = items.Max(x => x.Y + Math.Max(1, x.H));
            double scaleX = (content.Width - 2) / (double)Math.Max(1, maxX - minX);
            double scaleY = (content.Height - 2) / (double)Math.Max(1, maxY - minY);
            double scale = Math.Min(scaleX, scaleY);
            int usedW = (int)Math.Round((maxX - minX) * scale);
            int usedH = (int)Math.Round((maxY - minY) * scale);
            int offsetX = content.X + (content.Width - usedW) / 2;
            int offsetY = content.Y + (content.Height - usedH) / 2;
            for (int i = 0; i < items.Count; i++)
            {
                var item = items[i];
                var r = new Rectangle(
                    offsetX + (int)Math.Round((item.X - minX) * scale),
                    offsetY + (int)Math.Round((item.Y - minY) * scale),
                    Math.Max(4, (int)Math.Round(item.W * scale)),
                    Math.Max(4, (int)Math.Round(item.H * scale)));
                r.Intersect(content);
                if (r.Width <= 0 || r.Height <= 0) continue;
                var fill = string.Equals(item.Kind, "explorer", StringComparison.OrdinalIgnoreCase)
                    ? Color.FromArgb(147, 197, 253)
                    : string.Equals(item.Kind, "browser", StringComparison.OrdinalIgnoreCase)
                        ? Color.FromArgb(94, 220, 205)
                        : Color.FromArgb(203, 213, 225);
                using (var itemPath = UiTheme.RoundedRect(r, 2))
                using (var brush = new SolidBrush(fill))
                using (var pen = new Pen(Color.FromArgb(210, 255, 255, 255), 1F))
                {
                    g.FillPath(brush, itemPath);
                    g.DrawPath(pen, itemPath);
                }
            }
        }

        private static string FormatSavedAt(string value)
        {
            DateTime parsed;
            if (DateTime.TryParse(value, out parsed))
            {
                return parsed.ToString("yyyy-MM-dd HH:mm");
            }
            return value ?? "";
        }

        private void RefreshLayouts(string selectName = null, bool refreshHotkeys = true)
        {
            listBox.Items.Clear();
            foreach (var layout in manager.GetLayouts())
            {
                listBox.Items.Add(layout);
            }
            listBox.RefreshItems();

            if (listBox.Items.Count > 0)
            {
                var selectedIndex = 0;
                if (!string.IsNullOrWhiteSpace(selectName))
                {
                    for (int i = 0; i < listBox.Items.Count; i++)
                    {
                        var item = listBox.Items[i] as LayoutSummary;
                        if (item != null && string.Equals(item.Name, selectName, StringComparison.OrdinalIgnoreCase))
                        {
                            selectedIndex = i;
                            break;
                        }
                    }
                }
                listBox.SelectedIndex = selectedIndex;
            }
            statusLabel.Text = listBox.Items.Count > 0 ? "已加载 " + listBox.Items.Count + " 个布局。" : "还没有布局。先摆好窗口，然后点“保存为新布局”。";
            UpdateSelectedLayoutUi();
            if (refreshHotkeys) RefreshHotkeys();
            RebuildTrayMenu();
        }

        private void UpdateSelectedLayoutUi()
        {
            if (listBox != null) listBox.Invalidate();
        }

        private LayoutSummary SelectedLayout()
        {
            return listBox.SelectedItem as LayoutSummary;
        }

        private void RestoreSelected()
        {
            var selected = SelectedLayout();
            if (selected == null)
            {
                statusLabel.Text = "先选一个布局。";
                return;
            }

            RestoreLayout(selected);
        }

        private bool restoring;

        private void RestoreLayout(LayoutSummary selected)
        {
            if (selected == null || restoring) return;
            var health = manager.CheckHealth(selected);
            var visibleIssues = health.Issues
                .Where(x => !string.Equals(x.Level, "info", StringComparison.OrdinalIgnoreCase))
                .Select(x => "• " + x.Message)
                .Distinct()
                .ToList();
            if (visibleIssues.Count > 0)
            {
                ShowMainWindow();
                var answer = MessageBox.Show(this,
                    "打开前发现以下情况：\n\n" + string.Join("\n", visibleIssues.ToArray()) + "\n\n仍然继续吗？",
                    "布局健康检查",
                    MessageBoxButtons.YesNo,
                    health.HasBlockingIssues ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
                if (answer != DialogResult.Yes)
                {
                    statusLabel.Text = "已取消，先处理布局健康检查中的问题。";
                    return;
                }
            }

            statusLabel.Text = "正在恢复：" + selected.Name;
            statusLabel.Refresh();
            restoring = true;
            try
            {
                var sw = Stopwatch.StartNew();
                var result = manager.Restore(selected.Name, message =>
                {
                    statusLabel.Text = message;
                    statusLabel.Refresh();
                });
                sw.Stop();

                if (result.Failed > 0 && result.FailDetails != null && result.FailDetails.Count > 0)
                {
                    statusLabel.Text = result.Message + "，用时 " + sw.Elapsed.TotalSeconds.ToString("0.0") + " 秒。详情已写入日志。";
                    NotificationToastForm.ShowRestoreResult(result);
                }
                else
                {
                    statusLabel.Text = result.Message + "，用时 " + sw.Elapsed.TotalSeconds.ToString("0.0") + " 秒。";
                }
            }
            finally
            {
                restoring = false;
            }
        }

        private void EditBrowserUrls()
        {
            var selected = SelectedLayout();
            if (selected == null)
            {
                statusLabel.Text = "先选一个布局。";
                return;
            }

            var layout = manager.GetLayout(selected);
            if (layout != null && layout.Quick)
            {
                statusLabel.Text = "这个布局是快速模式保存的，只记录窗口位置，没有保存网页地址。";
                return;
            }
            var browserItems = (layout == null ? new List<LayoutItem>() : (layout.Items ?? new List<LayoutItem>()))
                .Where(x => string.Equals(x.Kind, "browser", StringComparison.OrdinalIgnoreCase))
                .ToList();
            if (browserItems.Count == 0)
            {
                statusLabel.Text = "这个布局里没有浏览器窗口。";
                return;
            }

            using (var form = new BrowserUrlsForm(browserItems))
            {
                if (form.ShowDialog(this) != DialogResult.OK)
                {
                    statusLabel.Text = "已取消。";
                    return;
                }
            }

            manager.SaveLayout(selected.Name, layout);
            RefreshLayouts(selected.Name);
            statusLabel.Text = "已更新网页地址：" + selected.Name + "（" + browserItems.Count + " 个浏览器窗口）。";
        }

        private void SaveNew()
        {            var name = PromptForm.Ask("保存为新布局", "给这个布局起个名字：", "新布局");
            if (string.IsNullOrWhiteSpace(name))
            {
                statusLabel.Text = "已取消。";
                return;
            }
            var taskMode = string.IsNullOrWhiteSpace(pendingTaskMode) ? LayoutManager.InferTaskMode(name) : pendingTaskMode;
            var layout = manager.SaveCurrent(name, taskMode);
            pendingTaskMode = null;
            RefreshLayouts(layout.Name);
            statusLabel.Text = "已保存：" + layout.Name + "（" + layout.Items.Count + " 个窗口）。";
        }

        /// <summary>快速保存：只记窗口位置和大小，不记录网页；点一次按钮即可保存为新布局。</summary>
        private void SaveNewQuick()
        {
            var name = PromptForm.Ask("快速保存", "给这个布局起个名字（只保存窗口布局，不记录网页）：", "快速布局");
            if (string.IsNullOrWhiteSpace(name))
            {
                statusLabel.Text = "已取消。";
                return;
            }
            var taskMode = string.IsNullOrWhiteSpace(pendingTaskMode) ? LayoutManager.InferTaskMode(name) : pendingTaskMode;
            var layout = manager.SaveCurrent(name, taskMode, null, true);
            pendingTaskMode = null;
            RefreshLayouts(layout.Name);
            statusLabel.Text = "已快速保存：" + layout.Name + "（" + layout.Items.Count + " 个窗口，只记窗口位置，不记网页）。";
        }

        private void OverwriteSelected()
        {
            var selected = SelectedLayout();
            if (selected == null)
            {
                statusLabel.Text = "先选一个要覆盖的布局。";
                return;
            }
            var confirm = MessageBox.Show(this,
                "用当前打开的窗口覆盖布局“" + selected.Name + "”？\n\n覆盖后，这个布局原来记录的窗口位置和网页会被当前窗口替换。",
                "确认覆盖", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (confirm != DialogResult.OK)
            {
                statusLabel.Text = "已取消覆盖。";
                return;
            }
            // 覆盖时沿用这个布局原来的模式：快速布局仍快速保存，普通布局仍记录网页
            var layout = manager.SaveCurrent(selected.Name, selected.TaskMode, selected.Hotkey, selected.Quick);
            RefreshLayouts(layout.Name);
            statusLabel.Text = "已覆盖：" + layout.Name + "（" + layout.Items.Count + " 个窗口" + (layout.Quick ? "，快速模式只存了窗口位置" : "") + "）。";
        }

        private void RenameSelected()
        {
            var selected = SelectedLayout();
            if (selected == null)
            {
                statusLabel.Text = "先选一个要重命名的布局。";
                return;
            }

            var name = PromptForm.Ask("重命名布局", "新的布局名称：", selected.Name);
            if (string.IsNullOrWhiteSpace(name))
            {
                statusLabel.Text = "已取消。";
                return;
            }

            try
            {
                var layout = manager.RenameLayout(selected, name);
                RefreshLayouts(layout.Name);
                statusLabel.Text = "已重命名：" + layout.Name;
            }
            catch (Exception ex)
            {
                statusLabel.Text = "重命名失败：" + ex.Message;
            }
        }

        private void DeleteSelected()
        {
            var selected = SelectedLayout();
            if (selected == null)
            {
                statusLabel.Text = "先选一个要删除的布局。";
                return;
            }
            var ok = MessageBox.Show(this, "删除布局“" + selected.Name + "”？", "确认删除", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (ok != DialogResult.OK) return;
            manager.DeleteLayout(selected);
            RefreshLayouts();
            statusLabel.Text = "已删除：" + selected.Name;
        }

        private void ExportSelected()
        {
            var selected = SelectedLayout();
            if (selected == null)
            {
                statusLabel.Text = "先选一个要导出的布局。";
                return;
            }
            try
            {
                var json = manager.ExportLayoutJson(selected);
                statusLabel.Text = "已导出 JSON：" + json;
            }
            catch (Exception ex)
            {
                statusLabel.Text = "导出失败：" + ex.Message;
            }
        }

        private void ImportLayout()
        {
            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = "导入布局 JSON";
                dialog.Filter = "布局 JSON (*.json)|*.json|所有文件 (*.*)|*.*";
                dialog.Multiselect = false;
                dialog.CheckFileExists = true;
                dialog.InitialDirectory = Directory.Exists(manager.LayoutDir) ? manager.LayoutDir : AppDomain.CurrentDomain.BaseDirectory;
                if (dialog.ShowDialog(this) != DialogResult.OK)
                {
                    statusLabel.Text = "已取消。";
                    return;
                }

                try
                {
                    var layout = manager.ImportLayoutJson(dialog.FileName);
                    RefreshLayouts(layout.Name);
                    statusLabel.Text = "已导入：" + layout.Name;
                }
                catch (Exception ex)
                {
                    statusLabel.Text = "导入失败：" + ex.Message;
                }
            }
        }

    }

    [DataContract]
    public class VersionInfo
    {
        [DataMember(Name = "version")]
        public string Version { get; set; }

        [DataMember(Name = "download_url")]
        public string DownloadUrl { get; set; }

        [DataMember(Name = "release_notes")]
        public string ReleaseNotes { get; set; }

        [DataMember(Name = "published_at")]
        public string PublishedAt { get; set; }
    }

    public static class UpdateChecker
    {
        public static VersionInfo CheckForUpdate(out string error)
        {
            error = null;
            try
            {
                EnableModernTls();
                var url = Program.VersionCheckUrl + "?t=" + DateTime.UtcNow.Ticks;
                var request = (System.Net.HttpWebRequest)System.Net.WebRequest.Create(url);
                request.Timeout = 8000;
                request.ReadWriteTimeout = 8000;
                request.Method = "GET";
                request.UserAgent = "WindowLayoutLauncher/" + Program.Version;
                request.AutomaticDecompression = System.Net.DecompressionMethods.GZip | System.Net.DecompressionMethods.Deflate;
                request.CachePolicy = new System.Net.Cache.RequestCachePolicy(System.Net.Cache.RequestCacheLevel.NoCacheNoStore);
                request.Headers.Add("Cache-Control", "no-cache");
                request.Headers.Add("Pragma", "no-cache");

                using (var response = request.GetResponse())
                using (var stream = response.GetResponseStream())
                using (var reader = new StreamReader(stream, Encoding.UTF8))
                {
                    var json = reader.ReadToEnd();
                    if (string.IsNullOrWhiteSpace(json))
                    {
                        error = "版本信息为空";
                        return null;
                    }

                    using (var ms = new MemoryStream(Encoding.UTF8.GetBytes(json)))
                    {
                        var serializer = new DataContractJsonSerializer(typeof(VersionInfo));
                        var info = (VersionInfo)serializer.ReadObject(ms);
                        if (info == null || string.IsNullOrWhiteSpace(info.Version))
                        {
                            error = "版本信息格式错误";
                            return null;
                        }
                        return info;
                    }
                }
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return null;
            }
        }

        public static bool IsNewerVersion(string remoteVersion, string currentVersion)
        {
            try
            {
                var r = NormalizeVersion(remoteVersion);
                var c = NormalizeVersion(currentVersion);
                if (r == null || c == null) return false;
                return r > c;
            }
            catch
            {
                return false;
            }
        }

        private static Version NormalizeVersion(string v)
        {
            if (string.IsNullOrWhiteSpace(v)) return null;
            var cleaned = new StringBuilder();
            foreach (var ch in v)
            {
                if (char.IsDigit(ch) || ch == '.')
                    cleaned.Append(ch);
            }
            var parts = cleaned.ToString().Split(new[] { '.' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0) return null;
            var nums = new List<int>();
            for (int i = 0; i < 4; i++)
            {
                nums.Add(i < parts.Length ? int.Parse(parts[i]) : 0);
            }
            return new Version(nums[0], nums[1], nums[2], nums[3]);
        }

        public static string DownloadUpdate(string url, string targetPath, Action<int> progressCallback)
        {
            try
            {
                EnableModernTls();
                using (var client = new System.Net.WebClient())
                {
                    client.Headers[System.Net.HttpRequestHeader.UserAgent] = "WindowLayoutLauncher/" + Program.Version;
                    var done = false;
                    client.DownloadProgressChanged += (s, e) =>
                    {
                        if (progressCallback != null) progressCallback(e.ProgressPercentage);
                    };
                    client.DownloadFileCompleted += (s, e) =>
                    {
                        done = true;
                    };
                    client.DownloadFileAsync(new Uri(url), targetPath);
                    while (!done)
                    {
                        Application.DoEvents();
                        Thread.Sleep(50);
                    }
                }
                if (File.Exists(targetPath) && new FileInfo(targetPath).Length > 0)
                {
                    return null;
                }
                return "下载文件为空";
            }
            catch (Exception ex)
            {
                return ex.Message;
            }
        }

        private static void EnableModernTls()
        {
            const System.Net.SecurityProtocolType tls12 = (System.Net.SecurityProtocolType)3072;
            System.Net.ServicePointManager.SecurityProtocol = System.Net.ServicePointManager.SecurityProtocol | tls12;
        }

        public static bool ApplyUpdate(string newExePath)
        {
            try
            {
                var currentExe = Application.ExecutablePath;
                var dir = Path.GetDirectoryName(currentExe);
                var batPath = Path.Combine(dir, "update.bat");
                var oldExeBackup = Path.Combine(dir, "窗口管理器_old.exe");

                var sb = new StringBuilder();
                sb.AppendLine("@echo off");
                sb.AppendLine("echo 正在更新窗口管理器...");
                sb.AppendLine("timeout /t 2 /nobreak >nul");
                sb.AppendLine("if exist \"" + oldExeBackup + "\" del \"" + oldExeBackup + "\"");
                sb.AppendLine("ren \"" + currentExe + "\" \"" + Path.GetFileName(oldExeBackup) + "\"");
                sb.AppendLine("move /Y \"" + newExePath + "\" \"" + currentExe + "\"");
                sb.AppendLine("echo 更新完成，正在启动新版本...");
                sb.AppendLine("start \"\" \"" + currentExe + "\"");
                sb.AppendLine("del \"%~f0\"");
                File.WriteAllText(batPath, sb.ToString(), Encoding.Default);

                Process.Start(new ProcessStartInfo
                {
                    FileName = batPath,
                    WorkingDirectory = dir,
                    WindowStyle = ProcessWindowStyle.Hidden,
                    CreateNoWindow = true
                });

                return true;
            }
            catch
            {
                return false;
            }
        }
    }

    public class NotificationToastForm : Form
    {
        private readonly System.Windows.Forms.Timer closeTimer;

        public static NotificationToastForm ForRestoreResult(RestoreResult result)
        {
            int ok = result == null ? 0 : result.Ok;
            int failed = result == null ? 0 : result.Failed;
            string message = "已恢复 " + ok + " 个窗口，" + failed + " 个未恢复\n详情已自动保存到日志";
            return new NotificationToastForm("布局恢复完成", message);
        }

        public static void ShowRestoreResult(RestoreResult result)
        {
            var toast = ForRestoreResult(result);
            toast.FormClosed += (s, e) => toast.Dispose();
            toast.Show();
        }

        private NotificationToastForm(string title, string message)
        {
            AutoScaleMode = AutoScaleMode.None;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ClientSize = new Size(420, 108);
            ShowInTaskbar = false;
            TopMost = true;
            BackColor = Color.White;
            Opacity = 0.98;
            Font = new Font("Microsoft YaHei UI", 9F);

            var accent = new Panel
            {
                Dock = DockStyle.Left,
                Width = 4,
                BackColor = UiTheme.Blue
            };
            Controls.Add(accent);

            var titleLabel = new Label
            {
                Text = title,
                Left = 24,
                Top = 17,
                Width = 370,
                Height = 26,
                Font = new Font("Microsoft YaHei UI", 10.5F, FontStyle.Bold),
                ForeColor = UiTheme.Ink,
                BackColor = Color.Transparent
            };
            Controls.Add(titleLabel);

            var messageLabel = new Label
            {
                Text = message,
                Left = 24,
                Top = 47,
                Width = 370,
                Height = 45,
                Font = new Font("Microsoft YaHei UI", 9F),
                ForeColor = UiTheme.Muted,
                BackColor = Color.Transparent
            };
            Controls.Add(messageLabel);

            closeTimer = new System.Windows.Forms.Timer { Interval = 2100 };
            closeTimer.Tick += (s, e) =>
            {
                closeTimer.Stop();
                Close();
            };
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                const int CsDropShadow = 0x00020000;
                const int WsExToolWindow = 0x00000080;
                const int WsExNoActivate = 0x08000000;
                var parameters = base.CreateParams;
                parameters.ClassStyle |= CsDropShadow;
                parameters.ExStyle |= WsExToolWindow | WsExNoActivate;
                return parameters;
            }
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            var area = Screen.FromPoint(Cursor.Position).WorkingArea;
            Location = new Point(
                area.Left + Math.Max(0, (area.Width - Width) / 2),
                area.Top + Math.Max(0, (area.Height - Height) / 2));
            using (var path = UiTheme.RoundedRect(new Rectangle(0, 0, Width, Height), 12))
            {
                Region = new Region(path);
            }
            closeTimer.Start();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && closeTimer != null)
            {
                closeTimer.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    public class AboutForm : Form
    {
        private Label titleLabel;
        private Label versionLabel;
        private Label descLabel;
        private GlassButton checkUpdateButton;
        private GlassButton closeButton;
        private Label updateStatusLabel;

        public AboutForm()
        {
            AutoScaleMode = AutoScaleMode.None;
            Text = "关于 " + Program.AppName;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(620, 470);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            Font = new Font("Microsoft YaHei UI", 9F);
            BackColor = UiTheme.WindowTop;

            var root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.Padding = new Padding(34, 26, 34, 24);
            root.ColumnCount = 1;
            root.RowCount = 10;
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 40F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 26F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 60F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 26F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 60F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 26F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 82F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 30F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 42F));
            Controls.Add(root);

            titleLabel = new Label
            {
                Text = Program.AppName,
                Dock = DockStyle.Fill,
                Font = new Font("Microsoft YaHei UI", 16F, FontStyle.Bold),
                ForeColor = UiTheme.Ink,
                BackColor = Color.Transparent,
                TextAlign = ContentAlignment.MiddleLeft
            };
            root.Controls.Add(titleLabel, 0, 0);

            versionLabel = new Label
            {
                Text = "版本 v" + Program.Version + "  ·  窗口 · 浏览器配置 · 网页一键还原",
                Dock = DockStyle.Fill,
                Font = new Font("Microsoft YaHei UI", 9.5F),
                ForeColor = UiTheme.Muted,
                BackColor = Color.Transparent,
                TextAlign = ContentAlignment.MiddleLeft
            };
            root.Controls.Add(versionLabel, 0, 1);

            descLabel = new Label
            {
                Text = "把一组文件夹、网页和软件窗口保存成工作布局。下次开始工作时，直接恢复已经打开的窗口，并把它们放回对应屏幕和位置。",
                Dock = DockStyle.Fill,
                Font = new Font("Microsoft YaHei UI", 9.5F),
                ForeColor = UiTheme.Ink,
                BackColor = Color.Transparent,
                TextAlign = ContentAlignment.MiddleLeft
            };
            root.Controls.Add(descLabel, 0, 2);

            root.Controls.Add(SectionLabel("设计思路"), 0, 3);
            root.Controls.Add(BodyLabel("少开窗口、少找入口、尽量复用已经打开的内容。布局只记录窗口位置和启动规则，不上传个人文件；主界面、任务栏和托盘共用同一套布局。"), 0, 4);
            root.Controls.Add(SectionLabel("怎么使用"), 0, 5);
            root.Controls.Add(BodyLabel("1. 打开工作需要的文件夹、网页和软件，摆好位置。\n2. 回到主界面，选择“保存为新布局”。\n3. 以后从主界面、任务栏右键或托盘菜单直接开始工作。"), 0, 6);

            updateStatusLabel = new Label
            {
                Text = "更新由你主动检查，程序启动时不会打扰你。",
                Dock = DockStyle.Fill,
                Font = new Font("Microsoft YaHei UI", 9F),
                ForeColor = UiTheme.Muted,
                BackColor = Color.Transparent,
                TextAlign = ContentAlignment.MiddleLeft
            };
            root.Controls.Add(updateStatusLabel, 0, 8);

            var buttons = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 3,
                RowCount = 1,
                BackColor = Color.Transparent
            };
            buttons.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120F));
            buttons.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            buttons.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90F));
            root.Controls.Add(buttons, 0, 9);

            checkUpdateButton = new GlassButton
            {
                Text = "检查更新",
                Dock = DockStyle.Fill,
                Primary = false,
                SurfaceColor = UiTheme.WindowTop,
                BackColor = UiTheme.WindowTop
            };
            checkUpdateButton.Click += CheckUpdateButton_Click;
            buttons.Controls.Add(checkUpdateButton, 0, 0);

            closeButton = new GlassButton
            {
                Text = "关闭",
                Dock = DockStyle.Fill,
                Primary = true,
                SurfaceColor = UiTheme.WindowTop,
                BackColor = UiTheme.WindowTop,
                DialogResult = DialogResult.OK
            };
            buttons.Controls.Add(closeButton, 2, 0);

            AcceptButton = closeButton;
            CancelButton = closeButton;
        }

        private static Label SectionLabel(string text)
        {
            return new Label
            {
                Text = text,
                Dock = DockStyle.Fill,
                Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold),
                ForeColor = UiTheme.Ink,
                BackColor = Color.Transparent,
                TextAlign = ContentAlignment.BottomLeft
            };
        }

        private static Label BodyLabel(string text)
        {
            return new Label
            {
                Text = text,
                Dock = DockStyle.Fill,
                Font = new Font("Microsoft YaHei UI", 9.3F),
                ForeColor = UiTheme.Muted,
                BackColor = Color.Transparent,
                TextAlign = ContentAlignment.TopLeft
            };
        }

        private void CheckUpdateButton_Click(object sender, EventArgs e)
        {
            checkUpdateButton.Enabled = false;
            updateStatusLabel.Text = "正在检查更新...";
            updateStatusLabel.ForeColor = UiTheme.Muted;
            Refresh();

            string error;
            var info = UpdateChecker.CheckForUpdate(out error);

            if (info == null)
            {
                updateStatusLabel.Text = "检查失败：" + (error ?? "未知错误");
                updateStatusLabel.ForeColor = Color.FromArgb(220, 80, 80);
                checkUpdateButton.Enabled = true;
                return;
            }

            if (UpdateChecker.IsNewerVersion(info.Version, Program.Version))
            {
                updateStatusLabel.Text = "发现新版本 v" + info.Version;
                updateStatusLabel.ForeColor = UiTheme.Blue;
                using (var prompt = new UpdatePromptForm(info))
                {
                    if (prompt.ShowDialog(this) == DialogResult.OK)
                    {
                        DoUpdate(info);
                    }
                    else
                    {
                        updateStatusLabel.Text = "已跳过版本 v" + info.Version;
                        updateStatusLabel.ForeColor = UiTheme.Muted;
                    }
                }
            }
            else
            {
                updateStatusLabel.Text = "当前已是最新版本";
                updateStatusLabel.ForeColor = Color.FromArgb(60, 160, 100);
            }
            checkUpdateButton.Enabled = true;
        }

        private void DoUpdate(VersionInfo info)
        {
            var tempDir = Path.Combine(Path.GetTempPath(), "WLL_Update");
            Directory.CreateDirectory(tempDir);
            var newExe = Path.Combine(tempDir, "窗口管理器_new.exe");

            var progressForm = new Form();
            progressForm.Text = "正在下载更新";
            progressForm.Size = UiTheme.DpiSize(360, 120);
            progressForm.StartPosition = FormStartPosition.CenterParent;
            progressForm.FormBorderStyle = FormBorderStyle.FixedDialog;
            progressForm.MaximizeBox = false;
            progressForm.MinimizeBox = false;
            progressForm.BackColor = UiTheme.WindowTop;
            progressForm.Font = new Font("Microsoft YaHei UI", 9F);

            var progressLabel = new Label();
            progressLabel.Text = "正在下载新版本...";
            progressLabel.Left = 25;
            progressLabel.Top = 20;
            progressLabel.Width = 300;
            progressLabel.ForeColor = UiTheme.Ink;
            progressLabel.BackColor = Color.Transparent;
            progressForm.Controls.Add(progressLabel);

            var progressBar = new ProgressBar();
            progressBar.Left = 25;
            progressBar.Top = 50;
            progressBar.Width = 300;
            progressBar.Height = 20;
            progressBar.Style = ProgressBarStyle.Continuous;
            progressForm.Controls.Add(progressBar);

            progressForm.Shown += (s, e) =>
            {
                var error = UpdateChecker.DownloadUpdate(info.DownloadUrl, newExe, p =>
                {
                    try
                    {
                        progressBar.Value = Math.Max(0, Math.Min(100, p));
                        progressLabel.Text = "正在下载... " + p + "%";
                    }
                    catch { }
                });

                progressForm.DialogResult = string.IsNullOrEmpty(error) ? DialogResult.OK : DialogResult.Abort;
                progressForm.Close();
            };

            var result = progressForm.ShowDialog(this);
            if (result != DialogResult.OK)
            {
                updateStatusLabel.Text = "下载失败";
                updateStatusLabel.ForeColor = Color.FromArgb(220, 80, 80);
                return;
            }

            if (UpdateChecker.ApplyUpdate(newExe))
            {
                Application.Exit();
            }
            else
            {
                MessageBox.Show(this, "更新失败，请稍后重试。", "更新失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }

    public class UpdatePromptForm : Form
    {
        public UpdatePromptForm(VersionInfo info)
        {
            AutoScaleMode = AutoScaleMode.None;
            Text = "发现新版本";
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(480, 260);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            Font = new Font("Microsoft YaHei UI", 9F);
            BackColor = UiTheme.WindowTop;

            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(28, 24, 28, 22),
                ColumnCount = 1,
                RowCount = 4,
                BackColor = Color.Transparent
            };
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 42F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 32F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 40F));
            Controls.Add(root);

            root.Controls.Add(new Label
            {
                Text = "发现新版本 v" + (info == null ? "" : info.Version),
                Dock = DockStyle.Fill,
                Font = new Font("Microsoft YaHei UI", 14F, FontStyle.Bold),
                ForeColor = UiTheme.Ink,
                BackColor = Color.Transparent,
                TextAlign = ContentAlignment.MiddleLeft
            }, 0, 0);

            root.Controls.Add(new Label
            {
                Text = "本次更新内容",
                Dock = DockStyle.Fill,
                Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold),
                ForeColor = UiTheme.Muted,
                BackColor = Color.Transparent,
                TextAlign = ContentAlignment.BottomLeft
            }, 0, 1);

            root.Controls.Add(new Label
            {
                Text = info == null || string.IsNullOrWhiteSpace(info.ReleaseNotes) ? "体验优化与问题修复。" : info.ReleaseNotes,
                Dock = DockStyle.Fill,
                Font = new Font("Microsoft YaHei UI", 9.3F),
                ForeColor = UiTheme.Ink,
                BackColor = Color.Transparent,
                TextAlign = ContentAlignment.TopLeft
            }, 0, 2);

            var buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = false,
                BackColor = Color.Transparent
            };
            var update = new GlassButton
            {
                Text = "立刻更新",
                Width = 105,
                Height = 36,
                Primary = true,
                SurfaceColor = UiTheme.WindowTop,
                BackColor = UiTheme.WindowTop,
                DialogResult = DialogResult.OK
            };
            var skip = new GlassButton
            {
                Text = "跳过本次版本",
                Width = 130,
                Height = 36,
                Primary = false,
                SurfaceColor = UiTheme.WindowTop,
                BackColor = UiTheme.WindowTop,
                DialogResult = DialogResult.Cancel
            };
            buttons.Controls.Add(update);
            buttons.Controls.Add(skip);
            root.Controls.Add(buttons, 0, 3);

            AcceptButton = update;
            CancelButton = skip;
        }
    }

    public class SetupWizardForm : Form
    {
        private ComboBox modeBox;
        public string TaskMode { get { return Convert.ToString(modeBox.SelectedItem); } }

        public SetupWizardForm()
        {
            AutoScaleMode = AutoScaleMode.None;
            Text = "第一次使用";
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(500, 310);
            MinimumSize = new Size(460, 290);
            Font = new Font("Microsoft YaHei UI", 9F);
            BackColor = UiTheme.WindowTop;

            var root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.Padding = new Padding(34, 28, 34, 24);
            root.ColumnCount = 1;
            root.RowCount = 6;
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 42F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 52F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 28F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 42F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 42F));
            Controls.Add(root);

            var title = new Label { Text = "你要创建哪种工作布局？", Dock = DockStyle.Fill, Font = new Font("Microsoft YaHei UI", 14F, FontStyle.Bold), ForeColor = UiTheme.Ink };
            root.Controls.Add(title, 0, 0);
            var guide = new Label { Text = "选择工作类型后，打开需要的文件夹、网页和软件，把窗口摆好，再回到这里保存。", Dock = DockStyle.Fill, ForeColor = UiTheme.Muted };
            root.Controls.Add(guide, 0, 1);
            var label = new Label { Text = "工作类型", Dock = DockStyle.Fill, ForeColor = UiTheme.Ink, TextAlign = ContentAlignment.BottomLeft };
            root.Controls.Add(label, 0, 2);

            modeBox = new ComboBox();
            modeBox.Dock = DockStyle.Top;
            modeBox.DropDownStyle = ComboBoxStyle.DropDownList;
            modeBox.Font = new Font("Microsoft YaHei UI", 10F);
            UiStyle.StyleComboBox(modeBox);
            modeBox.Items.AddRange(new object[] { "素材处理", "GPT 双开", "剪辑", "写小红书", "运营", "客服工作", "做团建方案", "其他工作" });
            modeBox.SelectedIndex = 0;
            root.Controls.Add(modeBox, 0, 3);

            var tip = new Label { Text = "这一步不会自动打开软件，只决定布局以后显示成“开始什么工作”。", Dock = DockStyle.Fill, ForeColor = UiTheme.Muted, TextAlign = ContentAlignment.TopLeft };
            root.Controls.Add(tip, 0, 4);

            var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
            var ok = new GlassButton { Text = "开始准备", Width = 110, Height = 36, Primary = true, SurfaceColor = UiTheme.WindowTop, BackColor = UiTheme.WindowTop, DialogResult = DialogResult.OK };
            var cancel = new GlassButton { Text = "稍后再说", Width = 100, Height = 36, SurfaceColor = UiTheme.WindowTop, BackColor = UiTheme.WindowTop, DialogResult = DialogResult.Cancel };
            buttons.Controls.Add(ok);
            buttons.Controls.Add(cancel);
            root.Controls.Add(buttons, 0, 5);
            AcceptButton = ok;
            CancelButton = cancel;
        }
    }

    public class PromptForm : Form
    {
        private TextBox textBox;
        public string Value { get { return textBox.Text; } }

        public static string Ask(string title, string message, string defaultValue)
        {
            using (var form = new PromptForm(title, message, defaultValue))
            {
                return form.ShowDialog() == DialogResult.OK ? form.Value : null;
            }
        }

        private PromptForm(string title, string message, string defaultValue)
        {
            AutoScaleMode = AutoScaleMode.None;
            Text = title;
            StartPosition = FormStartPosition.CenterParent;
            Size = UiTheme.DpiSize(420, 178);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            Font = new Font("Microsoft YaHei UI", 9F);
            BackColor = UiTheme.WindowTop;

            var label = new Label();
            label.Text = message;
            label.Left = 24;
            label.Top = 22;
            label.Width = 350;
            label.Height = 24;
            label.ForeColor = UiTheme.Ink;
            label.BackColor = Color.Transparent;
            Controls.Add(label);

            textBox = new TextBox();
            textBox.Text = defaultValue;
            UiStyle.AddTextBox(this, textBox, 24, 52, 354, 34);

            var ok = new GlassButton();
            ok.Text = "确定";
            ok.Left = 212;
            ok.Top = 100;
            ok.Width = 78;
            ok.Height = 34;
            ok.Primary = true;
            ok.SurfaceColor = UiTheme.WindowTop;
            ok.BackColor = UiTheme.WindowTop;
            ok.DialogResult = DialogResult.OK;
            Controls.Add(ok);

            var cancel = new GlassButton();
            cancel.Text = "取消";
            cancel.Left = 300;
            cancel.Top = 100;
            cancel.Width = 78;
            cancel.Height = 34;
            cancel.SurfaceColor = UiTheme.WindowTop;
            cancel.BackColor = UiTheme.WindowTop;
            cancel.DialogResult = DialogResult.Cancel;
            Controls.Add(cancel);

            AcceptButton = ok;
            CancelButton = cancel;
            Shown += (s, e) => { textBox.SelectAll(); textBox.Focus(); };
        }
    }

    /// <summary>编辑布局里每个浏览器窗口保存的网址（一行一个）。</summary>
    public class BrowserUrlsForm : Form
    {
        private readonly List<LayoutItem> items;
        private readonly List<TextBox> boxes = new List<TextBox>();

        public BrowserUrlsForm(List<LayoutItem> browserItems)
        {
            items = browserItems ?? new List<LayoutItem>();

            AutoScaleMode = AutoScaleMode.None;
            Text = "网页地址";
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(700, 610);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            Font = new Font("Microsoft YaHei UI", 9F);
            BackColor = UiTheme.WindowTop;

            var header = new Label();
            header.Text = "每个浏览器配置可以保存多个网址：一行一个，恢复布局时按顺序在这个配置里打开。";
            header.SetBounds(24, 16, ClientSize.Width - 48, 24);
            header.ForeColor = UiTheme.Muted;
            header.BackColor = Color.Transparent;
            Controls.Add(header);

            var hint = new Label();
            hint.Text = "留空则只打开这个配置的窗口，不指定网页。";
            hint.SetBounds(24, 40, ClientSize.Width - 48, 22);
            hint.ForeColor = UiTheme.Muted;
            hint.BackColor = Color.Transparent;
            Controls.Add(hint);

            var scrollFrame = UiStyle.AddCard(this, 20, 70, ClientSize.Width - 40, ClientSize.Height - 148);
            scrollFrame.Padding = new Padding(2);
            var scroll = new Panel();
            scroll.Dock = DockStyle.Fill;
            scroll.AutoScroll = true;
            scroll.BackColor = Color.White;
            scrollFrame.Controls.Add(scroll);

            int top = 12;
            int boxWidth = ClientSize.Width - 40 - 4 - 46;
            foreach (var item in items)
            {
                var title = new Label();
                title.Text = BrowserProbe.FamilyLabel(item.Browser) + "  ·  " + Caption(item);
                title.SetBounds(14, top, boxWidth, 22);
                title.ForeColor = UiTheme.Ink;
                title.BackColor = Color.Transparent;
                title.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold);
                scroll.Controls.Add(title);

                var box = new TextBox();
                box.Text = string.Join("\r\n", item.UrlList.ToArray());
                UiStyle.AddMultilineBox(scroll, box, 14, top + 26, boxWidth, 84);
                boxes.Add(box);

                top += 126;
            }

            var ok = new GlassButton();
            ok.Text = "保存";
            ok.SetBounds(ClientSize.Width - 208, ClientSize.Height - 58, 84, 34);
            ok.Primary = true;
            ok.SurfaceColor = UiTheme.WindowTop;
            ok.BackColor = UiTheme.WindowTop;
            ok.Click += (s, e) =>
            {
                Apply();
                DialogResult = DialogResult.OK;
                Close();
            };
            Controls.Add(ok);

            var cancel = new GlassButton();
            cancel.Text = "取消";
            cancel.SetBounds(ClientSize.Width - 112, ClientSize.Height - 58, 84, 34);
            cancel.SurfaceColor = UiTheme.WindowTop;
            cancel.BackColor = UiTheme.WindowTop;
            cancel.DialogResult = DialogResult.Cancel;
            Controls.Add(cancel);

            AcceptButton = ok;
            CancelButton = cancel;
        }

        private static string Caption(LayoutItem item)
        {
            if (!string.IsNullOrWhiteSpace(item.ProfileName)) return item.ProfileName;
            if (!string.IsNullOrWhiteSpace(item.Profile)) return item.Profile;
            return string.IsNullOrWhiteSpace(item.Title) ? "未识别配置" : item.Title;
        }

        private void Apply()
        {
            for (int i = 0; i < items.Count && i < boxes.Count; i++)
            {
                var urls = boxes[i].Text
                    .Replace("\r\n", "\n")
                    .Split('\n')
                    .Select(x => x.Trim())
                    .Where(x => x.Length > 0)
                    .ToList();
                items[i].Urls = urls;
                items[i].Url = urls.Count > 0 ? urls[0] : null;
            }
        }
    }

    /// <summary>管理全局“不保存的窗口”：命中的窗口在保存任何布局时都会被跳过；取消规则后恢复正常保存。</summary>
    public class ExcludedWindowsForm : Form
    {
        private readonly LayoutManager manager;
        private readonly ListBox ruleList = new ListBox();
        private readonly ListBox windowList = new ListBox();
        private readonly TextBox processBox = new TextBox();
        private readonly TextBox titleBox = new TextBox();
        private readonly TextBox pathBox = new TextBox();
        private readonly Label ruleCountLabel = new Label();
        private readonly Label statusLabel = new Label();
        private List<WindowExclusionRule> rules = new List<WindowExclusionRule>();
        private List<WindowChoice> windowChoices = new List<WindowChoice>();

        private class WindowChoice
        {
            public WindowInfo Window { get; set; }
            public string Display { get; set; }
        }

        public ExcludedWindowsForm(LayoutManager manager)
        {
            this.manager = manager;

            AutoScaleMode = AutoScaleMode.None;
            Text = "不保存的窗口";
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(780, 640);
            MinimumSize = new Size(780, 640);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            Font = new Font("Microsoft YaHei UI", 9F);
            BackColor = UiTheme.WindowTop;

            var title = new Label();
            title.Text = "不保存的窗口";
            title.Font = new Font("Microsoft YaHei UI", 14F, FontStyle.Bold);
            title.ForeColor = UiTheme.Ink;
            title.BackColor = Color.Transparent;
            title.SetBounds(24, 16, 400, 32);
            Controls.Add(title);

            var guide = new Label();
            guide.Text = "命中规则的窗口在保存任何布局时都会被跳过（新布局、覆盖保存、命令行保存都生效）；删除规则后即可恢复正常保存。\r\n多条规则命中任意一条就不保存；同一条规则里的多项条件需要同时满足，留空的条件表示不限。";
            guide.ForeColor = UiTheme.Muted;
            guide.BackColor = Color.Transparent;
            guide.SetBounds(24, 50, 732, 40);
            Controls.Add(guide);

            ruleCountLabel.Text = "已排除的窗口（0 条）";
            ruleCountLabel.ForeColor = UiTheme.Ink;
            ruleCountLabel.BackColor = Color.Transparent;
            ruleCountLabel.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold);
            ruleCountLabel.SetBounds(24, 96, 350, 22);
            Controls.Add(ruleCountLabel);

            var windowTitle = new Label();
            windowTitle.Text = "当前打开的窗口（点选填入条件，双击直接添加）";
            windowTitle.ForeColor = UiTheme.Ink;
            windowTitle.BackColor = Color.Transparent;
            windowTitle.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold);
            windowTitle.SetBounds(406, 96, 360, 22);
            Controls.Add(windowTitle);

            ruleList.DisplayMember = "Display";
            ruleList.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Delete)
                {
                    RemoveSelectedRule();
                    e.Handled = true;
                }
            };
            UiStyle.AddListBox(this, ruleList, 24, 122, 350, 196);

            windowList.DisplayMember = "Display";
            windowList.SelectedIndexChanged += WindowListSelected;
            windowList.DoubleClick += (s, e) => AddRule();
            UiStyle.AddListBox(this, windowList, 406, 122, 350, 196);

            var removeButton = MakeButton("删除所选规则", 24, 328, 130, false);
            removeButton.Click += (s, e) => RemoveSelectedRule();

            var refreshButton = MakeButton("刷新窗口列表", 406, 328, 130, false);
            refreshButton.Click += (s, e) => ReloadWindows();

            var conditionTitle = new Label();
            conditionTitle.Text = "添加规则（进程名 / 标题关键词 / 程序路径至少填写一项）";
            conditionTitle.ForeColor = UiTheme.Ink;
            conditionTitle.BackColor = Color.Transparent;
            conditionTitle.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold);
            conditionTitle.SetBounds(24, 378, 720, 22);
            Controls.Add(conditionTitle);

            AddFieldRow(408, "进程名", "如 msedge、WeChat、notepad；.exe 后缀可省略", processBox, 406);
            AddFieldRow(442, "标题包含", "不区分大小写的包含匹配；资源管理器也可填文件夹路径片段", titleBox, 440);
            AddFieldRow(476, "程序路径", "可选：完整路径精确匹配，留空表示不限", pathBox, 474);

            statusLabel.Text = "";
            statusLabel.ForeColor = UiTheme.Muted;
            statusLabel.BackColor = Color.Transparent;
            statusLabel.AutoEllipsis = true;
            statusLabel.SetBounds(24, 522, 732, 24);
            Controls.Add(statusLabel);

            var addButton = MakeButton("添加规则", 530, 576, 110, true);
            addButton.Click += (s, e) => AddRule();

            var closeButton = MakeButton("关闭", 652, 576, 104, false);
            closeButton.DialogResult = DialogResult.Cancel;

            CancelButton = closeButton;
            Shown += (s, e) =>
            {
                ReloadRules();
                ReloadWindows();
            };
        }

        private GlassButton MakeButton(string text, int x, int y, int width, bool primary)
        {
            var button = new GlassButton();
            button.Text = text;
            button.SetBounds(x, y, width, 34);
            button.Primary = primary;
            button.SurfaceColor = UiTheme.WindowTop;
            button.BackColor = UiTheme.WindowTop;
            Controls.Add(button);
            return button;
        }

        private void AddFieldRow(int labelTop, string labelText, string hintText, TextBox box, int boxTop)
        {
            var label = new Label();
            label.Text = labelText;
            label.ForeColor = UiTheme.Ink;
            label.BackColor = Color.Transparent;
            label.SetBounds(24, labelTop, 80, 24);
            label.TextAlign = ContentAlignment.MiddleLeft;
            Controls.Add(label);

            UiStyle.AddTextBox(this, box, 108, boxTop - 3, 196, 32);

            var hint = new Label();
            hint.Text = hintText;
            hint.ForeColor = UiTheme.Muted;
            hint.BackColor = Color.Transparent;
            hint.SetBounds(314, labelTop, 442, 24);
            hint.TextAlign = ContentAlignment.MiddleLeft;
            hint.AutoEllipsis = true;
            Controls.Add(hint);
        }

        private void ReloadRules()
        {
            try { rules = manager.GetExcludedWindows(); }
            catch { rules = new List<WindowExclusionRule>(); }
            ruleList.BeginUpdate();
            ruleList.Items.Clear();
            foreach (var rule in rules) ruleList.Items.Add(rule);
            ruleList.EndUpdate();
            ruleCountLabel.Text = "已排除的窗口（" + rules.Count + " 条）";
        }

        private void ReloadWindows()
        {
            var choices = new List<WindowChoice>();
            try
            {
                int ownPid = Process.GetCurrentProcess().Id;
                foreach (var w in WindowTools.GetTopLevelWindows())
                {
                    if (w.ProcessId == ownPid) continue;
                    if (string.IsNullOrWhiteSpace(w.Title)) continue;
                    if (string.Equals(w.Title, "Program Manager", StringComparison.OrdinalIgnoreCase)) continue;
                    var proc = WindowExclusions.NormalizeProcess(w.ProcessName);
                    var windowTitle = w.Title.Trim();
                    if (windowTitle.Length > 46) windowTitle = windowTitle.Substring(0, 46) + "…";
                    var display = (proc.Length > 0 ? proc : "未知进程") + "  ·  " + windowTitle;
                    if (w.IsMinimized) display += "（最小化）";
                    choices.Add(new WindowChoice { Window = w, Display = display });
                }
                choices = choices.OrderBy(c => c.Display, StringComparer.CurrentCultureIgnoreCase).ToList();
            }
            catch { }
            windowChoices = choices;
            windowList.BeginUpdate();
            windowList.Items.Clear();
            foreach (var choice in windowChoices) windowList.Items.Add(choice);
            windowList.EndUpdate();
        }

        private void WindowListSelected(object sender, EventArgs e)
        {
            var choice = windowList.SelectedItem as WindowChoice;
            if (choice == null) return;
            var window = choice.Window;
            processBox.Text = WindowExclusions.NormalizeProcess(window.ProcessName);
            titleBox.Text = (window.Title ?? "").Trim();
            var exePath = "";
            try { exePath = WindowTools.GetProcessPath(window.ProcessId); }
            catch { exePath = ""; }
            pathBox.Text = exePath ?? "";
            SetStatus("已填入「" + choice.Display + "」的条件，可以按需修改后点“添加规则”。", false);
        }

        private void AddRule()
        {
            var rule = WindowExclusions.Create(processBox.Text, titleBox.Text, pathBox.Text);
            if (!WindowExclusions.HasCriteria(rule))
            {
                SetStatus("请先填写进程名、标题关键词或程序路径（也可以从右侧点选一个当前窗口自动填入）。", true);
                return;
            }
            if (rules.Any(r => WindowExclusions.SameRule(r, rule)))
            {
                SetStatus("这条规则已经在列表里了，无需重复添加。", true);
                return;
            }
            rules.Add(rule);
            try
            {
                manager.SaveExcludedWindows(rules);
            }
            catch (Exception ex)
            {
                rules.Remove(rule);
                SetStatus("保存规则失败：" + ex.Message, true);
                return;
            }
            ReloadRules();
            processBox.Text = "";
            titleBox.Text = "";
            pathBox.Text = "";
            SetStatus("已设为不保存：" + WindowExclusions.Describe(rule) + "。之后保存布局都会跳过这个窗口。", false);
        }

        private void RemoveSelectedRule()
        {
            var rule = ruleList.SelectedItem as WindowExclusionRule;
            if (rule == null)
            {
                SetStatus("先在左侧选中一条要取消的规则，再点“删除所选规则”。", true);
                return;
            }
            rules.RemoveAll(r => WindowExclusions.SameRule(r, rule));
            try
            {
                manager.SaveExcludedWindows(rules);
            }
            catch (Exception ex)
            {
                SetStatus("保存规则失败：" + ex.Message, true);
                ReloadRules();
                return;
            }
            ReloadRules();
            SetStatus("已取消不保存设置：" + WindowExclusions.Describe(rule) + "。之后的保存会恢复包含这个窗口。", false);
        }

        private void SetStatus(string text, bool warn)
        {
            statusLabel.Text = text ?? "";
            statusLabel.ForeColor = warn ? Color.FromArgb(182, 72, 58) : UiTheme.Muted;
        }
    }

    /// <summary>为每个布局单独设置全局快捷键：按下组合键即可恢复对应布局。</summary>
    public class HotkeyForm : Form
    {
        private readonly LayoutManager manager;
        private readonly ListBox layoutList = new ListBox();
        private readonly TextBox hotkeyBox = new TextBox();
        private readonly Label selectedLabel = new Label();
        private readonly Label statusLabel = new Label();
        private List<HotkeyItem> items = new List<HotkeyItem>();
        private bool loadingSelection;

        private class HotkeyItem
        {
            public LayoutSummary Summary { get; set; }
            public string Hotkey { get; set; }
            public string OriginalHotkey { get; set; }

            public string Display
            {
                get
                {
                    var key = string.IsNullOrWhiteSpace(Hotkey) ? "未设置" : Hotkey;
                    return Summary.Name + "    [" + key + "]";
                }
            }
        }

        public HotkeyForm(LayoutManager manager)
        {
            this.manager = manager;

            AutoScaleMode = AutoScaleMode.None;
            Text = "布局快捷键";
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(640, 500);
            MinimumSize = new Size(640, 500);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            Font = new Font("Microsoft YaHei UI", 9F);
            BackColor = UiTheme.WindowTop;

            var title = new Label();
            title.Text = "布局快捷键";
            title.Font = new Font("Microsoft YaHei UI", 14F, FontStyle.Bold);
            title.ForeColor = UiTheme.Ink;
            title.BackColor = Color.Transparent;
            title.SetBounds(24, 16, 300, 32);
            Controls.Add(title);

            var guide = new Label();
            guide.Text = "为每个布局单独设置全局快捷键：程序保持在托盘运行时，在任意窗口按下组合键就能恢复该布局。\r\n先在上方列表选中布局，再点击下方输入框直接按下组合键（例如 Ctrl+Alt+1、Ctrl+Shift+Q、F9）。";
            guide.ForeColor = UiTheme.Muted;
            guide.BackColor = Color.Transparent;
            guide.SetBounds(24, 50, 592, 44);
            Controls.Add(guide);

            layoutList.DisplayMember = "Display";
            layoutList.SelectedIndexChanged += (s, e) =>
            {
                if (loadingSelection) return;
                UpdateSelected();
                SetStatus("点下方输入框后直接按下组合键；按 Esc 可取消本次录制。", false);
            };
            UiStyle.AddListBox(this, layoutList, 24, 104, 592, 184);

            selectedLabel.Text = "所选布局：未选择";
            selectedLabel.ForeColor = UiTheme.Ink;
            selectedLabel.BackColor = Color.Transparent;
            selectedLabel.SetBounds(24, 296, 592, 22);
            Controls.Add(selectedLabel);

            hotkeyBox.ReadOnly = true;
            hotkeyBox.ShortcutsEnabled = false;
            hotkeyBox.TextAlign = HorizontalAlignment.Center;
            hotkeyBox.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            hotkeyBox.KeyDown += HotkeyBoxKeyDown;
            hotkeyBox.Enter += (s, e) => SetStatus("正在等待按键：直接按下组合键（例如 Ctrl+Alt+1 或 F9）；按 Esc 取消录制。", false);
            UiStyle.AddTextBox(this, hotkeyBox, 24, 318, 260, 36);

            var hint = new Label();
            hint.Text = "点选输入框后按下组合键开始录制；\r\n仅按 Shift 或单个字母不允许，以免影响正常打字。";
            hint.ForeColor = UiTheme.Muted;
            hint.BackColor = Color.Transparent;
            hint.SetBounds(296, 318, 320, 42);
            Controls.Add(hint);

            statusLabel.Text = "";
            statusLabel.ForeColor = UiTheme.Muted;
            statusLabel.BackColor = Color.Transparent;
            statusLabel.AutoEllipsis = true;
            statusLabel.SetBounds(24, 362, 592, 24);
            Controls.Add(statusLabel);

            var clearButton = MakeButton("清除所选", 24, 436, 120, false);
            clearButton.Click += (s, e) => ClearSelected();

            var applyButton = MakeButton("应用并保存", 398, 436, 130, true);
            applyButton.Click += (s, e) => ApplyAndSave();

            var closeButton = MakeButton("关闭", 538, 436, 78, false);
            closeButton.DialogResult = DialogResult.Cancel;

            AcceptButton = applyButton;
            CancelButton = closeButton;

            Shown += (s, e) => LoadLayouts();
        }

        private GlassButton MakeButton(string text, int x, int y, int width, bool primary)
        {
            var button = new GlassButton();
            button.Text = text;
            button.SetBounds(x, y, width, 34);
            button.Primary = primary;
            button.SurfaceColor = UiTheme.WindowTop;
            button.BackColor = UiTheme.WindowTop;
            Controls.Add(button);
            return button;
        }

        private void LoadLayouts()
        {
            items = manager.GetLayouts().Select(l => new HotkeyItem
            {
                Summary = l,
                Hotkey = string.IsNullOrWhiteSpace(l.Hotkey) ? "" : HotkeyUtil.Normalize(l.Hotkey),
                OriginalHotkey = string.IsNullOrWhiteSpace(l.Hotkey) ? "" : HotkeyUtil.Normalize(l.Hotkey)
            }).ToList();
            loadingSelection = true;
            layoutList.BeginUpdate();
            layoutList.Items.Clear();
            foreach (var item in items) layoutList.Items.Add(item);
            layoutList.EndUpdate();
            loadingSelection = false;
            if (layoutList.Items.Count > 0)
            {
                layoutList.SelectedIndex = 0;
                UpdateSelected();
            }
            else
            {
                UpdateSelected();
                SetStatus("还没有布局，请先在主界面保存一个布局，再回来设置快捷键。", true);
            }
        }

        private void UpdateSelected()
        {
            var item = layoutList.SelectedItem as HotkeyItem;
            if (item == null)
            {
                selectedLabel.Text = "所选布局：未选择";
                hotkeyBox.Text = "";
                hotkeyBox.Enabled = false;
                return;
            }
            hotkeyBox.Enabled = true;
            selectedLabel.Text = "所选布局：" + item.Summary.Name + "（已保存：" + (string.IsNullOrWhiteSpace(item.OriginalHotkey) ? "未设置" : item.OriginalHotkey) + "）";
            hotkeyBox.Text = item.Hotkey ?? "";
        }

        private void RefreshListKeepSelection()
        {
            int index = layoutList.SelectedIndex;
            loadingSelection = true;
            layoutList.BeginUpdate();
            layoutList.Items.Clear();
            foreach (var item in items) layoutList.Items.Add(item);
            layoutList.EndUpdate();
            if (index >= 0 && index < layoutList.Items.Count) layoutList.SelectedIndex = index;
            loadingSelection = false;
        }

        private void HotkeyBoxKeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
            e.SuppressKeyPress = true;
            var item = layoutList.SelectedItem as HotkeyItem;
            if (item == null)
            {
                SetStatus("先在列表里选中一个布局。", true);
                return;
            }
            var keyCode = e.KeyCode;
            if (keyCode == Keys.Escape)
            {
                item.Hotkey = item.OriginalHotkey ?? "";
                hotkeyBox.Text = item.Hotkey;
                RefreshListKeepSelection();
                UpdateSelected();
                SetStatus("已取消本次录制。", false);
                return;
            }
            if (IsModifierKey(keyCode))
            {
                SetStatus("继续按住 Ctrl / Alt / Shift，再按下一个主键（例如数字、字母或 F 键）。", false);
                return;
            }
            if (!HotkeyUtil.IsAcceptable(keyCode, e.Modifiers))
            {
                SetStatus("快捷键至少需要 Ctrl 或 Alt（也可以直接使用 F1–F24），仅 Shift 或单个按键不允许。", true);
                return;
            }
            var formatted = HotkeyUtil.Format(keyCode, e.Modifiers);
            if (string.IsNullOrWhiteSpace(formatted))
            {
                SetStatus("不支持这个按键，请换一个组合键。", true);
                return;
            }
            item.Hotkey = formatted;
            hotkeyBox.Text = formatted;
            RefreshListKeepSelection();
            UpdateSelected();
            SetStatus("已录制：" + formatted + "。点“应用并保存”生效；按 Esc 可恢复原快捷键。", false);
        }

        private static bool IsModifierKey(Keys key)
        {
            return key == Keys.ControlKey || key == Keys.LControlKey || key == Keys.RControlKey ||
                   key == Keys.ShiftKey || key == Keys.LShiftKey || key == Keys.RShiftKey ||
                   key == Keys.Menu || key == Keys.LMenu || key == Keys.RMenu ||
                   key == Keys.LWin || key == Keys.RWin;
        }

        private void ClearSelected()
        {
            var item = layoutList.SelectedItem as HotkeyItem;
            if (item == null)
            {
                SetStatus("先在列表里选中一个布局。", true);
                return;
            }
            if (string.IsNullOrWhiteSpace(item.Hotkey))
            {
                SetStatus("“" + item.Summary.Name + "”本来就没有设置快捷键。", false);
                return;
            }
            item.Hotkey = "";
            hotkeyBox.Text = "";
            RefreshListKeepSelection();
            UpdateSelected();
            SetStatus("已清除“" + item.Summary.Name + "”的快捷键，点“应用并保存”后生效。", false);
        }

        private void SetStatus(string text, bool warn)
        {
            statusLabel.Text = text ?? "";
            statusLabel.ForeColor = warn ? Color.FromArgb(182, 72, 58) : UiTheme.Muted;
        }

        private void ApplyAndSave()
        {
            var used = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var item in items)
            {
                if (string.IsNullOrWhiteSpace(item.Hotkey)) continue;
                var normalized = HotkeyUtil.Normalize(item.Hotkey);
                string other;
                if (used.TryGetValue(normalized, out other))
                {
                    var message = "快捷键 " + normalized + " 同时分配给了“" + other + "”和“" + item.Summary.Name + "”，请先改掉其中一个再保存。";
                    SetStatus(message, true);
                    MessageBox.Show(this, message, "快捷键重复", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                used[normalized] = item.Summary.Name;
            }

            try
            {
                foreach (var item in items)
                {
                    var newValue = string.IsNullOrWhiteSpace(item.Hotkey) ? null : HotkeyUtil.Normalize(item.Hotkey);
                    var oldValue = string.IsNullOrWhiteSpace(item.OriginalHotkey) ? null : HotkeyUtil.Normalize(item.OriginalHotkey);
                    if (string.Equals(newValue ?? "", oldValue ?? "", StringComparison.OrdinalIgnoreCase)) continue;
                    var layout = manager.GetLayout(item.Summary);
                    if (layout == null) continue;
                    layout.Hotkey = newValue;
                    manager.SaveLayout(item.Summary.Name, layout);
                }
            }
            catch (Exception ex)
            {
                SetStatus("保存快捷键失败：" + ex.Message, true);
                return;
            }
            DialogResult = DialogResult.OK;
            Close();
        }
    }

    public enum PopupMenuEntryKind
    {
        Normal,
        Primary,
        Danger,
        Separator
    }

    /// <summary>自绘弹层菜单中的一项：文本、右侧提示（如快捷键）、图标与点击动作。</summary>
    public class PopupMenuEntry
    {
        public string Text;
        public string Hint;
        public string Icon;
        public PopupMenuEntryKind Kind;
        public bool Enabled;
        public Action Action;

        public PopupMenuEntry()
        {
            Enabled = true;
            Kind = PopupMenuEntryKind.Normal;
        }

        public PopupMenuEntry WithHint(string hint)
        {
            Hint = hint ?? "";
            return this;
        }

        public static PopupMenuEntry Item(string text, string icon, Action action)
        {
            return new PopupMenuEntry { Text = text, Icon = icon, Action = action, Kind = PopupMenuEntryKind.Normal };
        }

        public static PopupMenuEntry Primary(string text, string icon, Action action)
        {
            return new PopupMenuEntry { Text = text, Icon = icon, Action = action, Kind = PopupMenuEntryKind.Primary };
        }

        public static PopupMenuEntry Danger(string text, string icon, Action action)
        {
            return new PopupMenuEntry { Text = text, Icon = icon, Action = action, Kind = PopupMenuEntryKind.Danger };
        }

        public static PopupMenuEntry Separator()
        {
            return new PopupMenuEntry { Kind = PopupMenuEntryKind.Separator };
        }
    }

    /// <summary>弹层菜单的线性小图标：在 16x16 网格上手绘，不依赖字体或图片资源。</summary>
    public static class PopupMenuIcons
    {
        public static void Draw(Graphics g, Rectangle box, string kind, Color color)
        {
            if (string.IsNullOrEmpty(kind)) return;
            var state = g.Save();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.TranslateTransform(box.X, box.Y);
            g.ScaleTransform(box.Width / 16F, box.Height / 16F);
            using (var pen = new Pen(color, 1.45F))
            using (var brush = new SolidBrush(color))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                pen.LineJoin = LineJoin.Round;
                switch (kind)
                {
                    case "play":
                        g.FillPolygon(brush, new[] { new PointF(5F, 3.4F), new PointF(12.6F, 8F), new PointF(5F, 12.6F) });
                        break;
                    case "refresh":
                        g.DrawArc(pen, 3F, 3F, 10F, 10F, 40F, 275F);
                        g.FillPolygon(brush, new[] { new PointF(9.8F, 5.8F), new PointF(12.9F, 2.7F), new PointF(13.7F, 6.6F) });
                        break;
                    case "import":
                        g.DrawLines(pen, new[] { new PointF(3.5F, 10F), new PointF(3.5F, 13F), new PointF(12.5F, 13F), new PointF(12.5F, 10F) });
                        g.DrawLine(pen, 8F, 2.8F, 8F, 9.4F);
                        g.DrawLines(pen, new[] { new PointF(5.6F, 7F), new PointF(8F, 9.4F), new PointF(10.4F, 7F) });
                        break;
                    case "export":
                        g.DrawLines(pen, new[] { new PointF(3.5F, 9.2F), new PointF(3.5F, 13F), new PointF(12.5F, 13F), new PointF(12.5F, 9.2F) });
                        g.DrawLine(pen, 8F, 10F, 8F, 3.4F);
                        g.DrawLines(pen, new[] { new PointF(5.6F, 5.8F), new PointF(8F, 3.4F), new PointF(10.4F, 5.8F) });
                        break;
                    case "edit":
                        using (var thick = new Pen(color, 2.2F))
                        {
                            thick.StartCap = LineCap.Round;
                            thick.EndCap = LineCap.Round;
                            g.DrawLine(thick, 5.7F, 10.3F, 11.3F, 4.7F);
                        }
                        g.FillPolygon(brush, new[] { new PointF(6.48F, 11.08F), new PointF(4.92F, 9.52F), new PointF(3.3F, 12.7F) });
                        break;
                    case "globe":
                        g.DrawEllipse(pen, 3F, 3F, 10F, 10F);
                        g.DrawEllipse(pen, 5.6F, 3F, 4.8F, 10F);
                        g.DrawLine(pen, 3F, 8F, 13F, 8F);
                        break;
                    case "keyboard":
                        g.DrawRectangle(pen, 2.2F, 4.4F, 11.6F, 7.2F);
                        g.FillEllipse(brush, 4F, 6.1F, 1.6F, 1.6F);
                        g.FillEllipse(brush, 7.2F, 6.1F, 1.6F, 1.6F);
                        g.FillEllipse(brush, 10.4F, 6.1F, 1.6F, 1.6F);
                        g.DrawLine(pen, 5.2F, 9.4F, 10.8F, 9.4F);
                        break;
                    case "trash":
                        g.DrawLine(pen, 3.2F, 4.7F, 12.8F, 4.7F);
                        g.DrawLines(pen, new[] { new PointF(6.2F, 4.7F), new PointF(6.2F, 3.5F), new PointF(9.8F, 3.5F), new PointF(9.8F, 4.7F) });
                        g.DrawLines(pen, new[] { new PointF(4.4F, 4.7F), new PointF(5.0F, 13F), new PointF(11.0F, 13F), new PointF(11.6F, 4.7F) });
                        g.DrawLine(pen, 6.8F, 6.9F, 6.8F, 10.9F);
                        g.DrawLine(pen, 9.2F, 6.9F, 9.2F, 10.9F);
                        break;
                    case "folder":
                        g.DrawPolygon(pen, new[]
                        {
                            new PointF(2.3F, 4.7F), new PointF(6.2F, 4.7F), new PointF(7.5F, 6.2F),
                            new PointF(13.7F, 6.2F), new PointF(13.7F, 12.3F), new PointF(2.3F, 12.3F)
                        });
                        break;
                    case "panel":
                        g.DrawRectangle(pen, 2.4F, 3.4F, 11.2F, 9.2F);
                        g.FillEllipse(brush, 4.1F, 5.9F, 1.3F, 1.3F);
                        g.DrawLine(pen, 6.6F, 6.55F, 11F, 6.55F);
                        g.FillEllipse(brush, 4.1F, 7.55F, 1.3F, 1.3F);
                        g.DrawLine(pen, 6.6F, 8.2F, 11F, 8.2F);
                        g.FillEllipse(brush, 4.1F, 9.2F, 1.3F, 1.3F);
                        g.DrawLine(pen, 6.6F, 9.85F, 9.6F, 9.85F);
                        break;
                    case "ban":
                        g.DrawEllipse(pen, 3F, 3F, 10F, 10F);
                        g.DrawLine(pen, 4.6F, 11.4F, 11.4F, 4.6F);
                        break;
                    case "info":
                        g.DrawEllipse(pen, 3F, 3F, 10F, 10F);
                        g.FillEllipse(brush, 7.15F, 5.1F, 1.7F, 1.7F);
                        g.DrawLine(pen, 8F, 7.8F, 8F, 11.1F);
                        break;
                }
            }
            g.Restore(state);
        }
    }

    /// <summary>自绘弹层菜单：白底圆角、线性图标、右侧灰色提示、主操作蓝色加粗、删除项红色；支持鼠标与键盘操作。</summary>
    public class PopupMenuForm : Form
    {
        private const int MarginX = 6;
        private const int TopPad = 6;
        private const int BottomPad = 6;
        private const int RowHeight = 34;
        private const int SeparatorHeight = 9;
        private const int IconSize = 16;
        private const int TextLeft = 36;
        private const int HintGap = 22;
        private const int RightPad = 12;
        private const int MinWidth = 228;
        private const int MaxWidth = 420;

        private static readonly Color PaperColor = Color.White;
        private static readonly Color BorderColor = Color.FromArgb(219, 225, 232);
        private static readonly Color InkColor = Color.FromArgb(28, 41, 56);
        private static readonly Color HintColor = Color.FromArgb(128, 140, 153);
        private static readonly Color IconColor = Color.FromArgb(92, 106, 122);
        private static readonly Color DisabledColor = Color.FromArgb(170, 179, 189);
        private static readonly Color PrimaryColor = Color.FromArgb(28, 102, 224);
        private static readonly Color DangerColor = Color.FromArgb(209, 52, 52);
        private static readonly Color HoverColor = Color.FromArgb(243, 245, 248);
        private static readonly Color PrimaryHoverColor = Color.FromArgb(234, 242, 255);
        private static readonly Color DangerHoverColor = Color.FromArgb(253, 236, 236);
        private static readonly Color SeparatorColor = Color.FromArgb(233, 237, 241);

        private readonly List<PopupMenuEntry> entries;
        private readonly Font itemFont;
        private readonly Font primaryFont;
        private readonly Font hintFont;
        private int hoverIndex = -1;
        private bool closing;
        private bool shownReady;
        private PopupMenuEntry chosen;
        private string sourceTag = "";
        private static int lastDismissTick;
        private static string lastDismissSource = "";

        private PopupMenuForm(List<PopupMenuEntry> entries)
        {
            this.entries = entries ?? new List<PopupMenuEntry>();
            AutoScaleMode = AutoScaleMode.None;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            TopMost = true;
            KeyPreview = true;
            DoubleBuffered = true;
            Font = new Font("Microsoft YaHei UI", 9.5F);
            BackColor = PaperColor;
            ForeColor = InkColor;
            Text = "菜单";
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);

            itemFont = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Regular);
            primaryFont = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold);
            hintFont = new Font("Microsoft YaHei UI", 8.5F, FontStyle.Regular);

            int width = MinWidth;
            int height = TopPad + BottomPad;
            foreach (var entry in this.entries)
            {
                if (entry == null) continue;
                if (entry.Kind == PopupMenuEntryKind.Separator)
                {
                    height += SeparatorHeight;
                    continue;
                }
                height += RowHeight;
                var font = entry.Kind == PopupMenuEntryKind.Primary ? primaryFont : itemFont;
                int textWidth = TextRenderer.MeasureText(entry.Text ?? "", font, new Size(2000, RowHeight),
                    TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix).Width;
                int hintWidth = 0;
                if (!string.IsNullOrEmpty(entry.Hint))
                {
                    hintWidth = HintGap + TextRenderer.MeasureText(entry.Hint, hintFont, new Size(2000, RowHeight),
                        TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix).Width;
                }
                int needed = MarginX * 2 + TextLeft + textWidth + hintWidth + RightPad + 8;
                if (needed > width) width = needed;
            }
            if (width > MaxWidth) width = MaxWidth;
            ClientSize = new Size(width, height);

            using (var path = UiTheme.RoundedRect(new Rectangle(0, 0, Width, Height), 8))
            {
                Region = new Region(path);
            }

            MouseMove += (s, e) => UpdateHover(e.Location);
            MouseLeave += (s, e) =>
            {
                if (hoverIndex != -1)
                {
                    hoverIndex = -1;
                    Invalidate();
                }
                Cursor = Cursors.Default;
            };
            MouseDown += (s, e) =>
            {
                if (e.Button == MouseButtons.Right) Close();
            };
            MouseUp += (s, e) =>
            {
                if (e.Button != MouseButtons.Left) return;
                int index = IndexAt(e.Location);
                if (index >= 0)
                {
                    var entry = entries[index];
                    if (entry.Kind != PopupMenuEntryKind.Separator && entry.Enabled)
                    {
                        Accept(entry);
                    }
                }
            };
        }

        /// <summary>弹出菜单并等待选择；关闭后执行选中项的动作。alignRight 为 true 时菜单右边缘对齐锚点。</summary>
        public static void ShowMenu(IWin32Window owner, List<PopupMenuEntry> entries, Point screenAnchor, bool alignRight, string source = null)
        {
            if (entries == null || entries.Count == 0) return;
            var menu = new PopupMenuForm(entries);
            menu.sourceTag = source ?? "";
            menu.PositionAt(screenAnchor, alignRight);
            menu.FormClosed += (s, e) =>
            {
                var picked = menu.chosen;
                if (picked == null || picked.Action == null) return;
                // 菜单项常会打开对话框：延后到菜单完全关闭/释放之后的消息里再执行，避免菜单残留在对话框上方
                var ownerControl = owner as Control;
                if (ownerControl != null && ownerControl.IsHandleCreated && !ownerControl.IsDisposed)
                {
                    ownerControl.BeginInvoke((Action)(() => picked.Action()));
                }
                else
                {
                    picked.Action();
                }
            };
            menu.Show(owner);
        }

        /// <summary>菜单是否刚因为点击外部（失去焦点）而关闭，用于让触发按钮再次点击时只收起菜单。</summary>
        public static bool WasJustDismissed(string source, int windowMs)
        {
            if (string.IsNullOrEmpty(source) || lastDismissSource != source) return false;
            unchecked
            {
                int elapsed = Environment.TickCount - lastDismissTick;
                return lastDismissTick != 0 && elapsed >= 0 && elapsed <= windowMs;
            }
        }

        private void PositionAt(Point anchor, bool alignRight)
        {
            var area = Screen.FromPoint(anchor).WorkingArea;
            int x;
            int y;
            if (alignRight)
            {
                x = anchor.X - Width;
                y = anchor.Y;
                if (x < area.Left + 4) x = Math.Min(anchor.X, area.Right - Width - 4);
            }
            else
            {
                x = anchor.X + 2;
                y = anchor.Y + 2;
                if (x + Width > area.Right - 4) x = anchor.X - Width - 2;
                if (y + Height > area.Bottom - 4) y = anchor.Y - Height - 2;
            }
            if (x + Width > area.Right - 4) x = area.Right - Width - 4;
            if (y + Height > area.Bottom - 4) y = area.Bottom - Height - 4;
            if (x < area.Left + 4) x = area.Left + 4;
            if (y < area.Top + 4) y = area.Top + 4;
            Location = new Point(x, y);
        }

        protected override CreateParams CreateParams
        {
            get
            {
                const int CsDropShadow = 0x00020000;
                const int WsExToolWindow = 0x00000080;
                var cp = base.CreateParams;
                cp.ClassStyle |= CsDropShadow;
                cp.ExStyle |= WsExToolWindow;
                return cp;
            }
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            try { Native.ForceForeground(Handle); } catch { }
            shownReady = true;
        }

        protected override void OnDeactivate(EventArgs e)
        {
            base.OnDeactivate(e);
            if (shownReady && !closing && !IsDisposed)
            {
                closing = true;
                lastDismissSource = sourceTag;
                lastDismissTick = Environment.TickCount;
                Close();
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            closing = true;
            base.OnFormClosing(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (itemFont != null) itemFont.Dispose();
                if (primaryFont != null) primaryFont.Dispose();
                if (hintFont != null) hintFont.Dispose();
            }
            base.Dispose(disposing);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            var key = keyData & Keys.KeyCode;
            var modifiers = keyData & Keys.Modifiers;
            if (key == Keys.Escape)
            {
                Close();
                return true;
            }
            if (modifiers == Keys.None)
            {
                if (key == Keys.Up) { MoveSelection(-1); return true; }
                if (key == Keys.Down) { MoveSelection(1); return true; }
                if (key == Keys.Home) { MoveSelection(-(entries.Count + 1)); return true; }
                if (key == Keys.End) { MoveSelection(entries.Count + 1); return true; }
                if (key == Keys.Enter || key == Keys.Space)
                {
                    if (hoverIndex >= 0 && hoverIndex < entries.Count)
                    {
                        Accept(entries[hoverIndex]);
                    }
                    return true;
                }
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void MoveSelection(int delta)
        {
            if (delta == 0 || entries.Count == 0) return;
            int step = delta > 0 ? 1 : -1;
            int index = hoverIndex;
            if (index < 0) index = step > 0 ? -1 : entries.Count;
            while (true)
            {
                index += step;
                if (index < 0 || index >= entries.Count) return;
                var entry = entries[index];
                if (entry != null && entry.Kind != PopupMenuEntryKind.Separator && entry.Enabled)
                {
                    if (index != hoverIndex)
                    {
                        hoverIndex = index;
                        Invalidate();
                    }
                    return;
                }
            }
        }

        private void Accept(PopupMenuEntry entry)
        {
            if (entry == null || entry.Kind == PopupMenuEntryKind.Separator || !entry.Enabled) return;
            chosen = entry;
            closing = true;
            Hide();
            Close();
        }

        private void UpdateHover(Point location)
        {
            int index = IndexAt(location);
            bool overItem = index >= 0 && entries[index] != null &&
                            entries[index].Kind != PopupMenuEntryKind.Separator && entries[index].Enabled;
            int next = overItem ? index : -1;
            if (next != hoverIndex)
            {
                hoverIndex = next;
                Invalidate();
            }
            var want = overItem ? Cursors.Hand : Cursors.Default;
            if (Cursor != want) Cursor = want;
        }

        private int IndexAt(Point location)
        {
            if (location.Y < TopPad) return -1;
            int y = TopPad;
            for (int i = 0; i < entries.Count; i++)
            {
                var entry = entries[i];
                int h = entry == null || entry.Kind == PopupMenuEntryKind.Separator ? SeparatorHeight : RowHeight;
                if (location.Y >= y && location.Y < y + h) return i;
                y += h;
            }
            return -1;
        }

        private Rectangle GetRowRect(int index)
        {
            int y = TopPad;
            for (int i = 0; i < index; i++)
            {
                var entry = entries[i];
                y += entry == null || entry.Kind == PopupMenuEntryKind.Separator ? SeparatorHeight : RowHeight;
            }
            var current = entries[index];
            int h = current == null || current.Kind == PopupMenuEntryKind.Separator ? SeparatorHeight : RowHeight;
            return new Rectangle(0, y, Width, h);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(PaperColor);
            for (int i = 0; i < entries.Count; i++)
            {
                DrawEntry(g, i);
            }
            using (var pen = new Pen(BorderColor, 1F))
            using (var path = UiTheme.RoundedRect(new Rectangle(0, 0, Width - 1, Height - 1), 8))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.DrawPath(pen, path);
            }
        }

        private void DrawEntry(Graphics g, int index)
        {
            var entry = entries[index];
            if (entry == null) return;
            var rect = GetRowRect(index);
            if (entry.Kind == PopupMenuEntryKind.Separator)
            {
                using (var pen = new Pen(SeparatorColor, 1F))
                {
                    int y = rect.Y + rect.Height / 2;
                    g.DrawLine(pen, MarginX + 6, y, Width - MarginX - 6, y);
                }
                return;
            }

            var row = new Rectangle(MarginX, rect.Y + 1, Width - MarginX * 2, RowHeight - 2);
            if (index == hoverIndex && entry.Enabled)
            {
                Color fill = entry.Kind == PopupMenuEntryKind.Primary ? PrimaryHoverColor
                    : entry.Kind == PopupMenuEntryKind.Danger ? DangerHoverColor : HoverColor;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                using (var brush = new SolidBrush(fill))
                using (var path = UiTheme.RoundedRect(row, 6))
                {
                    g.FillPath(brush, path);
                }
            }

            Color textColor;
            Color iconColor;
            if (!entry.Enabled)
            {
                textColor = DisabledColor;
                iconColor = DisabledColor;
            }
            else if (entry.Kind == PopupMenuEntryKind.Primary)
            {
                textColor = PrimaryColor;
                iconColor = PrimaryColor;
            }
            else if (entry.Kind == PopupMenuEntryKind.Danger)
            {
                textColor = DangerColor;
                iconColor = DangerColor;
            }
            else
            {
                textColor = InkColor;
                iconColor = IconColor;
            }

            var iconBox = new Rectangle(row.X + 10, row.Y + (row.Height - IconSize) / 2, IconSize, IconSize);
            PopupMenuIcons.Draw(g, iconBox, entry.Icon, iconColor);

            int hintWidth = 0;
            if (!string.IsNullOrEmpty(entry.Hint))
            {
                hintWidth = TextRenderer.MeasureText(g, entry.Hint, hintFont, new Size(1000, RowHeight),
                    TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix).Width;
                var hintRect = new Rectangle(row.Right - RightPad - hintWidth, row.Y, hintWidth, row.Height);
                TextRenderer.DrawText(g, entry.Hint, hintFont, hintRect, entry.Enabled ? HintColor : DisabledColor,
                    TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                    TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
            }

            var font = entry.Kind == PopupMenuEntryKind.Primary ? primaryFont : itemFont;
            int textX = row.X + TextLeft;
            int textWidth = row.Right - RightPad - textX - (hintWidth > 0 ? hintWidth + HintGap : 0);
            var textRect = new Rectangle(textX, row.Y, Math.Max(20, textWidth), row.Height);
            TextRenderer.DrawText(g, entry.Text ?? "", font, textRect, textColor,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding |
                TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis);
        }
    }

    public delegate void LayoutChosenHandler(object sender, LayoutSummary layout);

    /// <summary>快捷布局面板：在鼠标附近弹出的小窗口，每行一个已保存布局，点击或回车立即切换。</summary>
    /// <summary>鼠标处的快捷布局面板：白底黑字、每行一个布局，点击或回车立即恢复。</summary>
    public class QuickPanelForm : Form
    {
        private const int PanelWidth = 300;
        private const int RowHeight = 34;
        private const int TopPad = 6;
        private const int BottomPad = 6;
        private const int MaxVisibleRows = 10;

        private static readonly Color PanelBack = Color.White;
        private static readonly Color TextColor = Color.FromArgb(20, 20, 20);
        private static readonly Color HotkeyColor = Color.FromArgb(110, 110, 110);
        private static readonly Color RowHover = Color.FromArgb(238, 238, 238);
        private static readonly Color BorderColor = Color.FromArgb(208, 208, 208);
        // 面板拿不到前台焦点时的兜底：轮询这些鼠标按键，检测“点击面板外部”后自动收起
        private static readonly int[] PollButtons = { 0x01, 0x02, 0x04, 0x05, 0x06 };

        private readonly List<LayoutSummary> layouts;
        private readonly int viewportHeight;
        private readonly int visibleRows;
        private readonly bool needsScrollbar;
        private int selectedIndex;
        private int scrollTop;
        private bool closing;
        private bool everActive;
        private bool[] buttonWasDown;
        private System.Windows.Forms.Timer presenceTimer;
        private Font nameFont;
        private Font hotkeyFont;

        public event LayoutChosenHandler LayoutChosen;

        public QuickPanelForm(List<LayoutSummary> layouts, Point screenPoint, LayoutManager manager)
        {
            this.layouts = layouts ?? new List<LayoutSummary>();

            AutoScaleMode = AutoScaleMode.None;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            TopMost = true;
            KeyPreview = true;
            DoubleBuffered = true;
            Font = new Font("Microsoft YaHei UI", 9.5F);
            BackColor = PanelBack;
            ForeColor = TextColor;
            Text = "切换布局";
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);

            nameFont = new Font("Microsoft YaHei UI", 9.5F);
            hotkeyFont = new Font("Microsoft YaHei UI", 9F);

            int count = this.layouts.Count;
            visibleRows = count == 0 ? 1 : Math.Max(1, Math.Min(MaxVisibleRows, count));
            needsScrollbar = count > visibleRows;
            viewportHeight = count == 0 ? RowHeight + 4 : visibleRows * RowHeight;
            int height = TopPad + viewportHeight + BottomPad;
            ClientSize = new Size(PanelWidth, height);
            selectedIndex = count == 0 ? -1 : 0;

            using (var path = UiTheme.RoundedRect(new Rectangle(0, 0, Width, Height), 8))
            {
                Region = new Region(path);
            }

            var area = Screen.FromPoint(screenPoint).WorkingArea;
            int x = screenPoint.X + 6;
            int y = screenPoint.Y + 8;
            if (x + Width > area.Right - 4) x = screenPoint.X - Width - 6;
            if (y + Height > area.Bottom - 4) y = screenPoint.Y - Height - 8;
            x = Math.Max(area.Left + 4, Math.Min(x, area.Right - Width - 4));
            y = Math.Max(area.Top + 4, Math.Min(y, area.Bottom - Height - 4));
            Location = new Point(x, y);

            MouseMove += (s, e) => UpdateHover(e.Location);
            MouseLeave += (s, e) => { Cursor = Cursors.Default; };
            MouseDown += (s, e) =>
            {
                if (e.Button != MouseButtons.Left) return;
                int index = RowIndexAt(e.Location);
                if (index >= 0) Choose(index);
            };
            MouseWheel += (s, e) =>
            {
                if (!needsScrollbar) return;
                int delta = e.Delta > 0 ? -1 : 1;
                scrollTop = Math.Max(0, Math.Min(layouts.Count - visibleRows, scrollTop + delta));
                Invalidate();
            };
        }

        protected override bool ShowWithoutActivation
        {
            get { return false; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                const int CsDropShadow = 0x00020000;
                const int WsExToolWindow = 0x00000080;
                var cp = base.CreateParams;
                cp.ClassStyle |= CsDropShadow;
                cp.ExStyle |= WsExToolWindow;
                return cp;
            }
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            try { Native.ForcePopupForeground(Handle); } catch { }
            try
            {
                if (IsDisposed || !IsHandleCreated) return;
                everActive = Native.GetForegroundWindow() == Handle;
                buttonWasDown = new bool[PollButtons.Length];
                for (int i = 0; i < PollButtons.Length; i++)
                {
                    buttonWasDown[i] = (Native.GetAsyncKeyState(PollButtons[i]) & 0x8000) != 0;
                }
                presenceTimer = new System.Windows.Forms.Timer { Interval = 50 };
                presenceTimer.Tick += (s, ev) => CheckPresence();
                presenceTimer.Start();
            }
            catch
            {
            }
        }

        /// <summary>兜底收起逻辑：焦点离开、或未拿到焦点时点击面板外部，都立即关闭面板。</summary>
        private void CheckPresence()
        {
            try
            {
                if (closing || IsDisposed || !IsHandleCreated) return;
                if (Native.GetForegroundWindow() == Handle)
                {
                    everActive = true;
                    for (int i = 0; i < PollButtons.Length; i++)
                    {
                        buttonWasDown[i] = (Native.GetAsyncKeyState(PollButtons[i]) & 0x8000) != 0;
                    }
                    return;
                }
                if (everActive)
                {
                    // 曾经激活过，现在焦点已经给了别的窗口（点击其他程序、桌面或任务栏）
                    closing = true;
                    Close();
                    return;
                }
                bool inside = Bounds.Contains(Cursor.Position);
                bool clickedOutside = false;
                for (int i = 0; i < PollButtons.Length; i++)
                {
                    bool down = (Native.GetAsyncKeyState(PollButtons[i]) & 0x8000) != 0;
                    if (down && !buttonWasDown[i] && !inside) clickedOutside = true;
                    buttonWasDown[i] = down;
                }
                if (clickedOutside)
                {
                    closing = true;
                    Close();
                }
            }
            catch
            {
                // 面板正在关闭/释放时忽略轮询异常
            }
        }

        protected override void OnDeactivate(EventArgs e)
        {
            base.OnDeactivate(e);
            if (!closing && !IsDisposed)
            {
                closing = true;
                Close();
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            closing = true;
            if (presenceTimer != null)
            {
                presenceTimer.Stop();
                presenceTimer.Dispose();
                presenceTimer = null;
            }
            base.OnFormClosing(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (presenceTimer != null)
                {
                    presenceTimer.Stop();
                    presenceTimer.Dispose();
                    presenceTimer = null;
                }
                if (nameFont != null) nameFont.Dispose();
                if (hotkeyFont != null) hotkeyFont.Dispose();
            }
            base.Dispose(disposing);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            var key = keyData & Keys.KeyCode;
            var modifiers = keyData & Keys.Modifiers;
            if (key == Keys.Escape)
            {
                Close();
                return true;
            }
            if (layouts.Count == 0) return base.ProcessCmdKey(ref msg, keyData);
            if (modifiers == Keys.None)
            {
                if (key == Keys.Up) { MoveSelection(-1); return true; }
                if (key == Keys.Down) { MoveSelection(1); return true; }
                if (key == Keys.PageUp) { MoveSelection(-visibleRows); return true; }
                if (key == Keys.PageDown) { MoveSelection(visibleRows); return true; }
                if (key == Keys.Home) { selectedIndex = 0; EnsureSelectionVisible(); Invalidate(); return true; }
                if (key == Keys.End) { selectedIndex = layouts.Count - 1; EnsureSelectionVisible(); Invalidate(); return true; }
                if (key == Keys.Enter || key == Keys.Space)
                {
                    Choose(selectedIndex);
                    return true;
                }
                if (key >= Keys.D1 && key <= Keys.D9)
                {
                    int index = (int)key - (int)Keys.D1;
                    if (index < layouts.Count)
                    {
                        selectedIndex = index;
                        EnsureSelectionVisible();
                        Invalidate();
                    }
                    return true;
                }
                if (key >= Keys.NumPad1 && key <= Keys.NumPad9)
                {
                    int index = (int)key - (int)Keys.NumPad1;
                    if (index < layouts.Count)
                    {
                        selectedIndex = index;
                        EnsureSelectionVisible();
                        Invalidate();
                    }
                    return true;
                }
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void MoveSelection(int delta)
        {
            if (layouts.Count == 0) return;
            int next = selectedIndex + delta;
            if (next < 0) next = 0;
            if (next > layouts.Count - 1) next = layouts.Count - 1;
            if (next == selectedIndex)
            {
                EnsureSelectionVisible();
                return;
            }
            selectedIndex = next;
            EnsureSelectionVisible();
            Invalidate();
        }

        private void EnsureSelectionVisible()
        {
            if (selectedIndex < 0) return;
            if (selectedIndex < scrollTop) scrollTop = selectedIndex;
            else if (selectedIndex >= scrollTop + visibleRows) scrollTop = selectedIndex - visibleRows + 1;
            int maxScroll = Math.Max(0, layouts.Count - visibleRows);
            scrollTop = Math.Max(0, Math.Min(scrollTop, maxScroll));
        }

        private void UpdateHover(Point location)
        {
            if (layouts.Count == 0) return;
            int index = RowIndexAt(location);
            if (index >= 0 && index != selectedIndex)
            {
                selectedIndex = index;
                Invalidate();
            }
            Cursor = index >= 0 ? Cursors.Hand : Cursors.Default;
        }

        private Rectangle GetRowRect(int index)
        {
            return new Rectangle(0, TopPad + (index - scrollTop) * RowHeight, Width, RowHeight);
        }

        private int RowIndexAt(Point location)
        {
            if (layouts.Count == 0) return -1;
            if (location.Y < TopPad || location.Y >= TopPad + viewportHeight) return -1;
            int slot = (location.Y - TopPad) / RowHeight;
            int index = scrollTop + slot;
            if (index < scrollTop || index >= Math.Min(layouts.Count, scrollTop + visibleRows)) return -1;
            return index;
        }

        private void Choose(int index)
        {
            if (index < 0 || index >= layouts.Count) return;
            var layout = layouts[index];
            closing = true;
            Close();
            var handler = LayoutChosen;
            if (handler != null) handler(this, layout);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(PanelBack);
            if (layouts.Count == 0)
            {
                var emptyRect = new Rectangle(0, TopPad, Width, RowHeight);
                TextRenderer.DrawText(g, "还没有保存的布局", nameFont, emptyRect, Color.FromArgb(140, 140, 140),
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }
            else
            {
                int last = Math.Min(layouts.Count, scrollTop + visibleRows);
                for (int i = scrollTop; i < last; i++)
                {
                    DrawRow(g, i, GetRowRect(i));
                }
                if (needsScrollbar)
                {
                    int trackTop = TopPad + 2;
                    int trackHeight = viewportHeight - 4;
                    using (var track = new SolidBrush(Color.FromArgb(40, 0, 0, 0)))
                    {
                        g.FillRectangle(track, Width - 5, trackTop, 2, trackHeight);
                    }
                    float ratio = (float)visibleRows / layouts.Count;
                    int thumbHeight = Math.Max(18, (int)Math.Round(trackHeight * ratio));
                    int maxScroll = Math.Max(1, layouts.Count - visibleRows);
                    int thumbY = trackTop + (int)Math.Round((trackHeight - thumbHeight) * (float)scrollTop / maxScroll);
                    using (var thumb = new SolidBrush(Color.FromArgb(130, 0, 0, 0)))
                    {
                        g.FillRectangle(thumb, Width - 5, thumbY, 2, thumbHeight);
                    }
                }
            }
            // 外边框
            using (var pen = new Pen(BorderColor, 1F))
            using (var path = UiTheme.RoundedRect(new Rectangle(0, 0, Width - 1, Height - 1), 8))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.DrawPath(pen, path);
            }
        }

        private void DrawRow(Graphics g, int index, Rectangle rect)
        {
            var layout = layouts[index];
            bool selected = index == selectedIndex;

            if (selected)
            {
                using (var fill = new SolidBrush(RowHover))
                using (var path = UiTheme.RoundedRect(new Rectangle(rect.X + 4, rect.Y + 1, rect.Width - 8, rect.Height - 2), 5))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.FillPath(fill, path);
                }
            }

            string title = string.IsNullOrWhiteSpace(layout.Name) ? "未命名布局" : layout.Name;
            string hotkeyText = string.IsNullOrWhiteSpace(layout.Hotkey) ? "" : HotkeyUtil.Normalize(layout.Hotkey);
            int rightPad = needsScrollbar ? 14 : 12;
            int hotkeyWidth = 0;
            if (hotkeyText.Length > 0)
            {
                hotkeyWidth = TextRenderer.MeasureText(g, hotkeyText, hotkeyFont, new Size(200, RowHeight), TextFormatFlags.NoPadding).Width + 10;
                var hotkeyRect = new Rectangle(rect.Right - rightPad - hotkeyWidth, rect.Y, hotkeyWidth, rect.Height);
                TextRenderer.DrawText(g, hotkeyText, hotkeyFont, hotkeyRect, HotkeyColor,
                    TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }
            var nameRect = new Rectangle(rect.X + 14, rect.Y, Math.Max(40, rect.Width - 14 - rightPad - hotkeyWidth - 6), rect.Height);
            TextRenderer.DrawText(g, title, nameFont, nameRect, TextColor,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
        }
    }

    /// <summary>快捷布局面板的触发方式设置：录制键盘快捷键，选择鼠标触发（含长按中键/右键）。</summary>
    public class QuickPanelSettingsForm : Form
    {
        private const int WhKeyboardLl = 13;
        private const int WmKeyDown = 0x0100;
        private const int WmKeyUp = 0x0101;
        private const int WmSysKeyDown = 0x0104;
        private const int WmSysKeyUp = 0x0105;
        private const int VkShift = 0x10;
        private const int VkControl = 0x11;
        private const int VkMenu = 0x12;
        private const int VkEscape = 0x1B;
        private const int VkLWin = 0x5B;
        private const int VkRWin = 0x5C;

        private readonly LayoutManager manager;
        private readonly TextBox hotkeyBox = new TextBox();
        private readonly ComboBox mouseCombo = new ComboBox();
        private readonly Label statusLabel = new Label();
        private readonly Label currentLabel = new Label();
        private string hotkeyDraft = "";
        private string hotkeyBeforeRecording = "";
        private bool recording;
        private bool loading;
        private bool winKeyDown;
        private IntPtr keyboardHookHandle = IntPtr.Zero;
        private Native.HookProc keyboardHookProc;

        public QuickPanelSettingsForm(LayoutManager manager)
        {
            this.manager = manager;

            AutoScaleMode = AutoScaleMode.None;
            Text = "快捷布局面板";
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(640, 552);
            MinimumSize = new Size(640, 552);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            Font = new Font("Microsoft YaHei UI", 9F);
            BackColor = UiTheme.WindowTop;

            var title = new Label();
            title.Text = "快捷布局面板";
            title.Font = new Font("Microsoft YaHei UI", 14F, FontStyle.Bold);
            title.ForeColor = UiTheme.Ink;
            title.BackColor = Color.Transparent;
            title.SetBounds(24, 16, 300, 32);
            Controls.Add(title);

            var guide = new Label();
            guide.Text = "在鼠标附近弹出一个紧凑的小窗口，每行一个已保存布局，点击或按回车立即切换。\r\n触发方式可以是键盘快捷键、鼠标动作，或两者同时启用（至少保留一种）。";
            guide.ForeColor = UiTheme.Muted;
            guide.BackColor = Color.Transparent;
            guide.SetBounds(24, 50, 592, 42);
            Controls.Add(guide);

            var keyboardLabel = new Label();
            keyboardLabel.Text = "键盘快捷键";
            keyboardLabel.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold);
            keyboardLabel.ForeColor = UiTheme.Ink;
            keyboardLabel.BackColor = Color.Transparent;
            keyboardLabel.SetBounds(24, 102, 260, 22);
            Controls.Add(keyboardLabel);

            hotkeyBox.ReadOnly = true;
            hotkeyBox.ShortcutsEnabled = false;
            hotkeyBox.TextAlign = HorizontalAlignment.Center;
            hotkeyBox.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
            hotkeyBox.TabStop = true;
            hotkeyBox.Enter += (s, e) => StartRecording();
            hotkeyBox.Leave += (s, e) => StopRecording();
            hotkeyBox.MouseDown += (s, e) =>
            {
                if (!hotkeyBox.Focused) hotkeyBox.Focus();
                StartRecording();
            };
            UiStyle.AddTextBox(this, hotkeyBox, 24, 126, 280, 36);

            var clearButton = MakeButton("清除", 312, 127, 76, 34, false);
            clearButton.TabStop = false;
            clearButton.Click += (s, e) =>
            {
                hotkeyDraft = "";
                hotkeyBox.Text = "";
                UpdateCurrentPreview();
                SetStatus("已清除键盘快捷键；可以只保留鼠标触发，或重新点击输入框录制。", false);
            };

            var hotkeyHint = new Label();
            hotkeyHint.Text = "点击输入框直接按组合键；\r\n按 Esc 取消本次录制。";
            hotkeyHint.ForeColor = UiTheme.Muted;
            hotkeyHint.BackColor = Color.Transparent;
            hotkeyHint.SetBounds(400, 120, 216, 48);
            Controls.Add(hotkeyHint);

            statusLabel.Text = "";
            statusLabel.ForeColor = UiTheme.Muted;
            statusLabel.BackColor = Color.Transparent;
            statusLabel.AutoEllipsis = true;
            statusLabel.SetBounds(24, 170, 592, 24);
            Controls.Add(statusLabel);

            var mouseLabel = new Label();
            mouseLabel.Text = "鼠标触发（可选，可与键盘快捷键同时启用）";
            mouseLabel.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold);
            mouseLabel.ForeColor = UiTheme.Ink;
            mouseLabel.BackColor = Color.Transparent;
            mouseLabel.SetBounds(24, 206, 500, 22);
            Controls.Add(mouseLabel);

            mouseCombo.DropDownStyle = ComboBoxStyle.DropDownList;
            mouseCombo.Font = new Font("Microsoft YaHei UI", 9.5F);
            mouseCombo.DropDownWidth = 380;
            mouseCombo.Items.AddRange(QuickPanelTrigger.MouseLabels);
            mouseCombo.SelectedIndexChanged += (s, e) =>
            {
                UpdateCurrentPreview();
                if (!loading && !recording) SetStatus("鼠标触发已改为：" + QuickPanelTrigger.DescribeMouse(SelectedMouseValue()) + "。", false);
            };
            UiStyle.AddComboBox(this, mouseCombo, 24, 232, 320, 34);

            var mouseHint = new Label();
            mouseHint.Text = "Ctrl + 中键 / Ctrl + 右键：按下立即弹出。\r\n长按中键 / 长按右键：按住约 0.4 秒才弹出，\r\n短按保持系统原样。";
            mouseHint.ForeColor = UiTheme.Muted;
            mouseHint.BackColor = Color.Transparent;
            mouseHint.SetBounds(360, 230, 256, 58);
            Controls.Add(mouseHint);

            currentLabel.Text = "当前设置：未设置";
            currentLabel.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold);
            currentLabel.ForeColor = UiTheme.BlueDark;
            currentLabel.BackColor = Color.Transparent;
            currentLabel.SetBounds(24, 300, 592, 24);
            Controls.Add(currentLabel);

            var infoPanel = UiStyle.AddCard(this, 24, 336, 592, 108);

            var infoTitle = new Label();
            infoTitle.Text = "怎么用";
            infoTitle.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold);
            infoTitle.ForeColor = UiTheme.Ink;
            infoTitle.BackColor = Color.White;
            infoTitle.SetBounds(14, 10, 200, 20);
            infoPanel.Controls.Add(infoTitle);

            AddInfoLine(infoPanel, "• 触发后在鼠标附近弹出小窗口，每行一个已保存布局，点击或按 Enter 立即切换，按 Esc 关闭。", 30);
            AddInfoLine(infoPanel, "• 默认快捷键是 Win+1；在输入框里直接按下新的组合键即可改成别的（也支持 F1–F24）。", 52);
            AddInfoLine(infoPanel, "• 面板打开后会独占键盘焦点；点任意其他窗口或按 Esc 就会收起。", 74);

            var saveButton = MakeButton("保存并应用", 398, 498, 130, true);
            saveButton.Click += (s, e) => SaveAndApply();

            var cancelButton = MakeButton("取消", 538, 498, 78, false);
            cancelButton.DialogResult = DialogResult.Cancel;

            AcceptButton = saveButton;
            CancelButton = cancelButton;
            // 初始焦点给“保存并应用”，避免一打开窗口焦点落在快捷键输入框上直接进入录制状态
            ActiveControl = saveButton;

            Shown += (s, e) => LoadCurrent();
            Deactivate += (s, e) => StopRecording();
            FormClosing += (s, e) => StopRecording();
        }

        private static void AddInfoLine(Panel panel, string text, int top)
        {
            var label = new Label();
            label.Text = text;
            label.ForeColor = UiTheme.Muted;
            label.BackColor = Color.White;
            label.SetBounds(14, top + 2, 562, 20);
            panel.Controls.Add(label);
        }

        private GlassButton MakeButton(string text, int x, int y, int width, bool primary)
        {
            return MakeButton(text, x, y, width, 34, primary);
        }

        private GlassButton MakeButton(string text, int x, int y, int width, int height, bool primary)
        {
            var button = new GlassButton();
            button.Text = text;
            button.SetBounds(x, y, width, height);
            button.Primary = primary;
            button.SurfaceColor = UiTheme.WindowTop;
            button.BackColor = UiTheme.WindowTop;
            Controls.Add(button);
            return button;
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            StopRecording();
            base.OnFormClosed(e);
        }

        private void LoadCurrent()
        {
            loading = true;
            try
            {
                var config = manager.GetQuickPanelConfig();
                hotkeyDraft = QuickPanelTrigger.NormalizeHotkey(config == null ? null : config.Hotkey) ?? "";
                hotkeyBox.Text = hotkeyDraft;
                var mouse = QuickPanelTrigger.NormalizeMouse(config == null ? null : config.MouseTrigger) ?? QuickPanelTrigger.MouseNone;
                int index = Array.IndexOf(QuickPanelTrigger.MouseValues, mouse);
                if (index < 0) index = 0;
                mouseCombo.SelectedIndex = index;
                UpdateCurrentPreview();
            }
            finally
            {
                loading = false;
            }
        }

        private string SelectedMouseValue()
        {
            int index = mouseCombo.SelectedIndex;
            if (index < 0 || index >= QuickPanelTrigger.MouseValues.Length) return QuickPanelTrigger.MouseNone;
            return QuickPanelTrigger.MouseValues[index];
        }

        private void UpdateCurrentPreview()
        {
            var preview = new QuickPanelConfig { Hotkey = hotkeyDraft, MouseTrigger = SelectedMouseValue() };
            currentLabel.Text = "当前设置：" + QuickPanelTrigger.Describe(preview);
        }

        private void SetStatus(string text, bool warn)
        {
            statusLabel.Text = text ?? "";
            statusLabel.ForeColor = warn ? Color.FromArgb(182, 72, 58) : UiTheme.Muted;
        }

        private void StartRecording()
        {
            if (recording || IsDisposed) return;
            if (keyboardHookHandle == IntPtr.Zero)
            {
                try
                {
                    if (keyboardHookProc == null) keyboardHookProc = KeyboardHookCallback;
                    keyboardHookHandle = Native.SetWindowsHookEx(WhKeyboardLl, keyboardHookProc, Native.GetModuleHandle(null), 0);
                    if (keyboardHookHandle == IntPtr.Zero)
                    {
                        SetStatus("无法安装键盘钩子，暂时无法录制（错误码 " + Marshal.GetLastWin32Error() + "）。仍可手动使用默认值或选择鼠标触发。", true);
                        return;
                    }
                }
                catch (Exception ex)
                {
                    keyboardHookHandle = IntPtr.Zero;
                    SetStatus("录制快捷键失败：" + ex.Message, true);
                    return;
                }
            }
            recording = true;
            winKeyDown = false;
            hotkeyBeforeRecording = hotkeyDraft ?? "";
            try { hotkeyBox.BackColor = Color.FromArgb(255, 249, 224); } catch { }
            SetStatus("正在录制：直接按下组合键（例如 Win+1、Ctrl+Alt+Space）；按 Esc 取消本次录制。", false);
        }

        private void StopRecording()
        {
            bool wasRecording = recording;
            recording = false;
            winKeyDown = false;
            if (keyboardHookHandle != IntPtr.Zero)
            {
                try { Native.UnhookWindowsHookEx(keyboardHookHandle); } catch { }
                keyboardHookHandle = IntPtr.Zero;
            }
            if (!IsDisposed && !Disposing)
            {
                try
                {
                    hotkeyBox.BackColor = Color.White;
                    if (wasRecording) SetStatus("已停止录制；点击快捷键输入框可继续录制。", false);
                }
                catch
                {
                }
            }
        }

        private IntPtr KeyboardHookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (nCode >= 0 && recording && keyboardHookHandle != IntPtr.Zero)
                {
                    int message = wParam.ToInt32();
                    if (message == WmKeyDown || message == WmSysKeyDown)
                    {
                        var info = (Native.KBDLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(Native.KBDLLHOOKSTRUCT));
                        int vk = (int)info.vkCode;
                        if (vk == VkLWin || vk == VkRWin)
                        {
                            winKeyDown = true;
                            return (IntPtr)1;
                        }
                        if (IsModifierVirtualKey(vk))
                        {
                            // 修饰键本身不拦截，主键到达时用 GetAsyncKeyState 读取其状态
                            return Native.CallNextHookEx(keyboardHookHandle, nCode, wParam, lParam);
                        }
                        if (vk == VkEscape)
                        {
                            BeginInvoke((Action)(CancelRecordingByEscape));
                            return (IntPtr)1;
                        }

                        bool ctrl = (Native.GetAsyncKeyState(VkControl) & 0x8000) != 0;
                        bool alt = (Native.GetAsyncKeyState(VkMenu) & 0x8000) != 0;
                        bool shift = (Native.GetAsyncKeyState(VkShift) & 0x8000) != 0;
                        bool win = winKeyDown ||
                                   (Native.GetAsyncKeyState(VkLWin) & 0x8000) != 0 ||
                                   (Native.GetAsyncKeyState(VkRWin) & 0x8000) != 0;
                        string formatted = QuickPanelTrigger.FormatHotkey((Keys)vk, ctrl, alt, shift, win);
                        BeginInvoke((Action)(() => HandleCapturedKey(formatted)));
                        return (IntPtr)1;
                    }
                    if (message == WmKeyUp || message == WmSysKeyUp)
                    {
                        var info = (Native.KBDLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(Native.KBDLLHOOKSTRUCT));
                        int vk = (int)info.vkCode;
                        if (vk == VkLWin || vk == VkRWin)
                        {
                            winKeyDown = false;
                            return (IntPtr)1;
                        }
                    }
                }
            }
            catch
            {
            }
            return Native.CallNextHookEx(keyboardHookHandle, nCode, wParam, lParam);
        }

        private static bool IsModifierVirtualKey(int vk)
        {
            return vk == VkShift || vk == VkControl || vk == VkMenu ||
                   vk == 0xA0 || vk == 0xA1 || vk == 0xA2 || vk == 0xA3 || vk == 0xA4 || vk == 0xA5;
        }

        private void HandleCapturedKey(string formatted)
        {
            if (IsDisposed || !recording) return;
            if (string.IsNullOrEmpty(formatted))
            {
                SetStatus("这个按键不可用：至少需要 Ctrl / Alt / Win 之一，或使用 F1–F24 功能键；仅 Shift 或单个字母不允许。", true);
                return;
            }
            hotkeyDraft = formatted;
            hotkeyBox.Text = formatted;
            UpdateCurrentPreview();
            SetStatus("已录制：" + formatted + "。继续按键可重新录制；点“保存并应用”后生效，按 Esc 可恢复原值。", false);
        }

        private void CancelRecordingByEscape()
        {
            if (IsDisposed || !recording) return;
            hotkeyDraft = hotkeyBeforeRecording ?? "";
            hotkeyBox.Text = hotkeyDraft;
            UpdateCurrentPreview();
            SetStatus("已取消本次录制，恢复为：" + (hotkeyDraft.Length == 0 ? "未设置" : hotkeyDraft) + "。", false);
        }

        private void SaveAndApply()
        {
            string hotkey = QuickPanelTrigger.NormalizeHotkey(hotkeyDraft);
            if (hotkey == null)
            {
                SetStatus("快捷键格式无效，请重新录制。", true);
                return;
            }
            string mouse = SelectedMouseValue();
            if (hotkey.Length == 0 && mouse == QuickPanelTrigger.MouseNone)
            {
                SetStatus("至少保留一种触发方式：请设置键盘快捷键，或选择一个鼠标触发。", true);
                return;
            }
            if (hotkey.Length > 0)
            {
                var conflict = manager.GetLayouts().FirstOrDefault(l =>
                    !string.IsNullOrWhiteSpace(l.Hotkey) &&
                    string.Equals(QuickPanelTrigger.NormalizeHotkey(l.Hotkey), hotkey, StringComparison.OrdinalIgnoreCase));
                if (conflict != null)
                {
                    string message = "快捷键 " + hotkey + " 已经分配给了布局“" + conflict.Name + "”，请换一个组合键，或先修改该布局的快捷键。";
                    SetStatus(message, true);
                    MessageBox.Show(this, message, "快捷键冲突", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }
            try
            {
                manager.SaveQuickPanelConfig(new QuickPanelConfig { Hotkey = hotkey, MouseTrigger = mouse });
            }
            catch (Exception ex)
            {
                SetStatus("保存失败：" + ex.Message, true);
                return;
            }
            StopRecording();
            DialogResult = DialogResult.OK;
            Close();
        }
    }
}

