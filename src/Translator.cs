using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Automation;
using System.Windows.Automation.Text;
using System.Windows.Forms;
using DrawingPoint = System.Drawing.Point;
using DrawingRectangle = System.Drawing.Rectangle;
using DrawingSize = System.Drawing.Size;
using UIPoint = System.Windows.Point;

namespace SystemTranslator
{
    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            bool createdNew;
            using (Mutex mutex = new Mutex(true, "SystemTranslator_SingleInstance_v1", out createdNew))
            {
                if (!createdNew)
                {
                    MessageBox.Show("划词翻译已经在运行，请查看系统托盘图标。", "划词翻译", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                try
                {
                    ServicePointManager.SecurityProtocol = (SecurityProtocolType)3072; // TLS 1.2
                    ServicePointManager.DefaultConnectionLimit = 8;
                    Application.EnableVisualStyles();
                    Application.SetCompatibleTextRenderingDefault(false);
                    Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
                    Application.ThreadException += delegate(object s, ThreadExceptionEventArgs e)
                    {
                        Log.Error("UI thread", e.Exception);
                    };
                    AppDomain.CurrentDomain.UnhandledException += delegate(object s, UnhandledExceptionEventArgs e)
                    {
                        Log.Error("AppDomain", e.ExceptionObject as Exception);
                    };

                    using (TranslatorContext context = new TranslatorContext())
                    {
                        Application.Run(context);
                    }
                }
                catch (Exception ex)
                {
                    Log.Error("Main", ex);
                    MessageBox.Show("划词翻译启动失败：" + ex.Message, "划词翻译", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }
    }

    internal static class NativeMethods
    {
        public const int WH_KEYBOARD_LL = 13;
        public const int WH_MOUSE_LL = 14;
        public const int WM_KEYDOWN = 0x0100;
        public const int WM_KEYUP = 0x0101;
        public const int WM_SYSKEYDOWN = 0x0104;
        public const int WM_SYSKEYUP = 0x0105;
        public const int WM_MOUSEMOVE = 0x0200;
        public const int WM_LBUTTONDOWN = 0x0201;
        public const int WM_LBUTTONUP = 0x0202;
        public const int WM_RBUTTONDOWN = 0x0204;
        public const int WM_RBUTTONUP = 0x0205;
        public const int WM_MOUSEWHEEL = 0x020A;
        public const int WM_MOUSEHWHEEL = 0x020E;
        public const int VK_ESCAPE = 0x1B;
        public const int VK_MENU = 0x12;
        public const int VK_CONTROL = 0x11;
        public const int VK_C = 0x43;
        public const int VK_T = 0x54;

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

        [StructLayout(LayoutKind.Sequential)]
        public struct MINMAXINFO
        {
            public POINT ptReserved;
            public POINT ptMaxSize;
            public POINT ptMaxPosition;
            public POINT ptMinTrackSize;
            public POINT ptMaxTrackSize;
        }

        public delegate IntPtr HookProc(int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr SetWindowsHookEx(int idHook, HookProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll")]
        public static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        public static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll", CharSet = CharSet.Auto)]
        public static extern IntPtr GetModuleHandle(string lpModuleName);

        [DllImport("user32.dll")]
        public static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll")]
        public static extern short GetAsyncKeyState(int vKey);

        [DllImport("user32.dll")]
        public static extern bool DestroyIcon(IntPtr hIcon);

        [DllImport("user32.dll")]
        public static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo);

        [DllImport("user32.dll")]
        public static extern int GetClipboardSequenceNumber();
    }

    internal static class Paths
    {
        public static readonly string BaseDir = AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\');
        public static readonly string Config = Path.Combine(BaseDir, "translator.config.json");
        public static readonly string Cache = Path.Combine(BaseDir, "translator.cache.json");
        public static readonly string LogFile = Path.Combine(BaseDir, "translator.log");
    }

    internal sealed class AppConfig
    {
        public int hoverDelayMs { get; set; }
        public bool hoverEnabled { get; set; }
        public bool selectionPillEnabled { get; set; }
        public bool rightClickPillEnabled { get; set; }
        public string myMemoryEmail { get; set; }
        public bool deepSeekEnabled { get; set; }
        public string deepSeekApiKey { get; set; }
        public string deepSeekBaseUrl { get; set; }
        public string deepSeekModel { get; set; }
        public bool debug { get; set; }

        public AppConfig()
        {
            hoverDelayMs = 550;
            hoverEnabled = true;
            selectionPillEnabled = true;
            rightClickPillEnabled = true;
            myMemoryEmail = "";
            deepSeekEnabled = false;
            deepSeekApiKey = "";
            deepSeekBaseUrl = "https://api.deepseek.com";
            deepSeekModel = "deepseek-chat";
            debug = false;
        }

        private const string Template =
            "{\r\n" +
            "  \"hoverDelayMs\": 550,\r\n" +
            "  \"hoverEnabled\": true,\r\n" +
            "  \"selectionPillEnabled\": true,\r\n" +
            "  \"rightClickPillEnabled\": true,\r\n" +
            "  \"myMemoryEmail\": \"\",\r\n" +
            "  \"deepSeekEnabled\": false,\r\n" +
            "  \"deepSeekApiKey\": \"\",\r\n" +
            "  \"deepSeekBaseUrl\": \"https://api.deepseek.com\",\r\n" +
            "  \"deepSeekModel\": \"deepseek-chat\",\r\n" +
            "  \"debug\": false\r\n" +
            "}\r\n";

        public static AppConfig Load()
        {
            try
            {
                if (!File.Exists(Paths.Config))
                {
                    File.WriteAllText(Paths.Config, Template, new UTF8Encoding(false));
                    return new AppConfig();
                }
                string json = File.ReadAllText(Paths.Config, Encoding.UTF8);
                JavaScriptSerializer serializer = new JavaScriptSerializer();
                AppConfig cfg = serializer.Deserialize<AppConfig>(json) ?? new AppConfig();
                if (cfg.hoverDelayMs < 200) cfg.hoverDelayMs = 200;
                if (cfg.hoverDelayMs > 5000) cfg.hoverDelayMs = 5000;
                if (cfg.myMemoryEmail == null) cfg.myMemoryEmail = "";
                if (cfg.deepSeekApiKey == null) cfg.deepSeekApiKey = "";
                if (string.IsNullOrWhiteSpace(cfg.deepSeekBaseUrl)) cfg.deepSeekBaseUrl = "https://api.deepseek.com";
                if (string.IsNullOrWhiteSpace(cfg.deepSeekModel)) cfg.deepSeekModel = "deepseek-chat";
                return cfg;
            }
            catch (Exception ex)
            {
                Log.Error("config load", ex);
                return new AppConfig();
            }
        }
    }

    internal static class Log
    {
        public static bool Enabled;
        private static readonly object Sync = new object();

        public static void Info(string message)
        {
            if (!Enabled) return;
            try
            {
                lock (Sync)
                {
                    File.AppendAllText(Paths.LogFile, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + "  " + message + "\r\n", Encoding.UTF8);
                }
            }
            catch
            {
            }
        }

        public static void Error(string where, Exception ex)
        {
            Info("ERROR [" + where + "] " + (ex == null ? "(null)" : ex.ToString()));
        }

        public static void Trim()
        {
            try
            {
                FileInfo fi = new FileInfo(Paths.LogFile);
                if (fi.Exists && fi.Length > 1024 * 1024)
                {
                    File.WriteAllText(Paths.LogFile, "", Encoding.UTF8);
                }
            }
            catch
            {
            }
        }
    }

    internal static class Theme
    {
        public static readonly float Scale;
        public static readonly Color Accent = Color.FromArgb(37, 99, 235);
        public static readonly Color AccentHover = Color.FromArgb(29, 78, 216);
        public static readonly Color AccentSoft = Color.FromArgb(219, 234, 254);
        public static readonly Color AccentText = Color.FromArgb(29, 78, 216);
        public static readonly Color Text = Color.FromArgb(17, 24, 39);
        public static readonly Color Muted = Color.FromArgb(107, 114, 128);
        public static readonly Color Border = Color.FromArgb(226, 232, 240);
        public static readonly Color Soft = Color.FromArgb(248, 250, 252);
        public static readonly Color SoftBorder = Color.FromArgb(238, 242, 247);
        public static readonly Color ErrorColor = Color.FromArgb(220, 38, 38);
        public static readonly Color ChipBack = Color.FromArgb(243, 244, 246);
        public static readonly Color DisabledBack = Color.FromArgb(229, 231, 235);

        public static readonly Font TitleFont;
        public static readonly Font BodyFont;
        public static readonly Font OrigFont;
        public static readonly Font SmallFont;
        public static readonly Font ChipFont;
        public static readonly Font ButtonFont;
        public static readonly Font PillFont;

        static Theme()
        {
            float dpi = 96f;
            try
            {
                using (Graphics g = Graphics.FromHwnd(IntPtr.Zero))
                {
                    dpi = g.DpiX;
                }
            }
            catch
            {
            }
            Scale = Math.Max(1f, dpi / 96f);

            string family = "Microsoft YaHei UI";
            TitleFont = new Font(family, 15f * Scale, FontStyle.Bold, GraphicsUnit.Pixel);
            BodyFont = new Font(family, 14f * Scale, FontStyle.Regular, GraphicsUnit.Pixel);
            OrigFont = new Font(family, 13f * Scale, FontStyle.Regular, GraphicsUnit.Pixel);
            SmallFont = new Font(family, 11.5f * Scale, FontStyle.Regular, GraphicsUnit.Pixel);
            ChipFont = new Font(family, 12f * Scale, FontStyle.Regular, GraphicsUnit.Pixel);
            ButtonFont = new Font(family, 13f * Scale, FontStyle.Regular, GraphicsUnit.Pixel);
            PillFont = new Font(family, 17f * Scale, FontStyle.Bold, GraphicsUnit.Pixel);
        }

        public static int S(float value)
        {
            return (int)Math.Round(value * Scale);
        }

        public static int LineHeight(Font font)
        {
            return TextRenderer.MeasureText("国Ag", font).Height;
        }

        public static GraphicsPath Rounded(RectangleF rect, float radius)
        {
            GraphicsPath path = new GraphicsPath();
            if (radius <= 0.1f)
            {
                path.AddRectangle(rect);
                return path;
            }
            float d = radius * 2f;
            if (d > rect.Width) d = rect.Width;
            if (d > rect.Height) d = rect.Height;
            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }

    internal static class Language
    {
        private static readonly Regex Spaces = new Regex(@"[\s\u00A0]+", RegexOptions.Compiled);
        private static readonly Regex Controls = new Regex(@"[\x00-\x08\x0B\x0C\x0E-\x1F]", RegexOptions.Compiled);

        public static string CleanText(string text, int maxLength)
        {
            if (string.IsNullOrEmpty(text)) return "";
            text = Controls.Replace(text, "");
            text = Spaces.Replace(text, " ").Trim();
            if (maxLength > 0 && text.Length > maxLength)
            {
                text = text.Substring(0, maxLength).TrimEnd();
            }
            return text;
        }

        private static bool IsCjk(char c)
        {
            return (c >= 0x4E00 && c <= 0x9FFF) || (c >= 0x3400 && c <= 0x4DBF) ||
                   (c >= 0xF900 && c <= 0xFAFF);
        }

        private static bool IsKana(char c)
        {
            return (c >= 0x3040 && c <= 0x30FF) || (c >= 0x31F0 && c <= 0x31FF) || (c >= 0xFF66 && c <= 0xFF9D);
        }

        private static bool IsHangul(char c)
        {
            return (c >= 0xAC00 && c <= 0xD7AF) || (c >= 0x1100 && c <= 0x11FF) || (c >= 0x3130 && c <= 0x318F);
        }

        public static bool HasTranslatable(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            for (int i = 0; i < text.Length; i++)
            {
                if (char.IsLetter(text[i])) return true;
            }
            return false;
        }

        public static bool LooksChinese(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            int cjk = 0, kana = 0, hangul = 0, latin = 0;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (IsKana(c)) kana++;
                else if (IsHangul(c)) hangul++;
                else if (IsCjk(c) || (c >= 0x3000 && c <= 0x303F) || (c >= 0xFF00 && c <= 0xFFEF))
                {
                    if (IsCjk(c)) cjk++;
                }
                else if ((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z')) latin++;
            }
            if (kana > 0 || hangul > 0) return false;
            if (cjk == 0) return false;
            return cjk >= latin;
        }
    }

    internal sealed class HoverTarget
    {
        public string Word = "";
        public string Line = "";
        public string Paragraph = "";
    }

    internal static class TextExtractor
    {
        public static HoverTarget ExtractAt(DrawingPoint p)
        {
            try
            {
                AutomationElement hit = AutomationElement.FromPoint(new UIPoint(p.X, p.Y));
                if (hit == null) return null;
                try
                {
                    if (hit.Current.IsPassword) return null;
                }
                catch
                {
                }

                // Walk up to the element that offers TextPattern (Chromium pages can need many levels).
                AutomationElement current = hit;
                TextPattern pattern = null;
                int levels = -1;
                for (int depth = 0; current != null && depth < 50; depth++)
                {
                    try
                    {
                        object pat;
                        if (current.TryGetCurrentPattern(TextPattern.Pattern, out pat))
                        {
                            pattern = pat as TextPattern;
                            if (pattern != null) { levels = depth; break; }
                        }
                    }
                    catch
                    {
                    }
                    try
                    {
                        current = TreeWalker.ControlViewWalker.GetParent(current);
                    }
                    catch
                    {
                        break;
                    }
                }
                if (pattern == null) return null;

                // RangeFromPoint is only used as a fast hint and as a fallback for controls without
                // bounding rectangles. On Chromium it can point at unrelated text, so the result is
                // accepted only when its word box actually contains the pointer.
                TextPatternRange seed = null;
                try { seed = pattern.RangeFromPoint(new UIPoint(p.X, p.Y)); } catch { seed = null; }
                HoverTarget fallback = seed != null ? BuildFallback(seed) : null;

                TextPatternRange scope = null;
                try
                {
                    if (levels == 0) scope = pattern.DocumentRange;
                    else scope = pattern.RangeFromChild(hit);
                }
                catch
                {
                    scope = null;
                }
                if (scope == null)
                {
                    try { scope = pattern.DocumentRange; } catch { scope = null; }
                }
                if (scope == null) return fallback;

                if (seed != null)
                {
                    try
                    {
                        TextPatternRange word = seed.Clone();
                        word.ExpandToEnclosingUnit(TextUnit.Word);
                        if (BoxContains(word, p))
                        {
                            HoverTarget t = BuildTarget(word);
                            if (HasAny(t)) return t;
                        }
                    }
                    catch
                    {
                    }
                }

                try
                {
                    TextPatternRange cursor = scope.Clone();
                    cursor.ExpandToEnclosingUnit(TextUnit.Word);
                    for (int walked = 0; walked < 400; walked++)
                    {
                        if (BoxContains(cursor, p))
                        {
                            HoverTarget t = BuildTarget(cursor);
                            if (HasAny(t)) return t;
                        }
                        int moved = 0;
                        try { moved = cursor.Move(TextUnit.Word, 1); } catch { break; }
                        if (moved == 0) break;
                        try { cursor.ExpandToEnclosingUnit(TextUnit.Word); } catch { break; }
                        int order = 1;
                        try { order = scope.CompareEndpoints(TextPatternRangeEndpoint.End, cursor, TextPatternRangeEndpoint.Start); } catch { order = 1; }
                        if (order <= 0) break;
                    }
                }
                catch
                {
                }
                return fallback;
            }
            catch (Exception ex)
            {
                Log.Error("ExtractAt", ex);
            }
            return null;
        }

        private static bool HasAny(HoverTarget t)
        {
            return t != null && (t.Word.Length > 0 || t.Line.Length > 0 || t.Paragraph.Length > 0);
        }

        private static HoverTarget BuildFallback(TextPatternRange baseRange)
        {
            HoverTarget target = new HoverTarget();
            target.Word = Language.CleanText(Expand(baseRange, TextUnit.Word), 120);
            target.Line = Language.CleanText(Expand(baseRange, TextUnit.Line), 500);
            target.Paragraph = Language.CleanText(Expand(baseRange, TextUnit.Paragraph), 700);
            return HasAny(target) ? target : null;
        }

        private static HoverTarget BuildTarget(TextPatternRange wordRange)
        {
            HoverTarget target = new HoverTarget();
            try { target.Word = Language.CleanText(wordRange.GetText(100) ?? "", 120); } catch { }
            try
            {
                TextPatternRange line = wordRange.Clone();
                line.ExpandToEnclosingUnit(TextUnit.Line);
                target.Line = Language.CleanText(line.GetText(-1) ?? "", 500);
            }
            catch
            {
            }
            try
            {
                TextPatternRange paragraph = wordRange.Clone();
                paragraph.ExpandToEnclosingUnit(TextUnit.Paragraph);
                target.Paragraph = Language.CleanText(paragraph.GetText(-1) ?? "", 700);
            }
            catch
            {
            }
            if (target.Line.Length == 0) target.Line = target.Word;
            if (target.Paragraph.Length == 0) target.Paragraph = target.Line;
            return target;
        }

        private static bool BoxContains(TextPatternRange wordRange, DrawingPoint p)
        {
            System.Windows.Rect[] rects = null;
            try { rects = wordRange.GetBoundingRectangles(); } catch { return false; }
            if (rects == null) return false;
            for (int i = 0; i < rects.Length; i++)
            {
                System.Windows.Rect rect = rects[i];
                if (rect.Width <= 0 || rect.Height <= 0) continue;
                const double tolerance = 1.0;
                if (p.X >= rect.X - tolerance && p.X <= rect.Right + tolerance && p.Y >= rect.Y - tolerance && p.Y <= rect.Bottom + tolerance)
                {
                    return true;
                }
            }
            return false;
        }

        private static string Expand(TextPatternRange range, TextUnit unit)
        {
            try
            {
                TextPatternRange clone = range.Clone();
                clone.ExpandToEnclosingUnit(unit);
                return clone.GetText(-1) ?? "";
            }
            catch
            {
                return "";
            }
        }

        public static string GetSelectedText(DrawingPoint p)
        {
            try
            {
                AutomationElement el = AutomationElement.FromPoint(new UIPoint(p.X, p.Y));
                string text = SelectionFromElement(el);
                if (!string.IsNullOrWhiteSpace(text)) return text;
            }
            catch
            {
            }
            try
            {
                string text = SelectionFromElement(AutomationElement.FocusedElement);
                if (!string.IsNullOrWhiteSpace(text)) return text;
            }
            catch
            {
            }
            return "";
        }

        private static string SelectionFromElement(AutomationElement el)
        {
            for (int depth = 0; el != null && depth < 8; depth++)
            {
                try
                {
                    object pat;
                    if (el.TryGetCurrentPattern(TextPattern.Pattern, out pat))
                    {
                        TextPattern tp = pat as TextPattern;
                        if (tp != null)
                        {
                            try
                            {
                                TextPatternRange[] ranges = tp.GetSelection();
                                if (ranges != null && ranges.Length > 0)
                                {
                                    StringBuilder sb = new StringBuilder();
                                    for (int i = 0; i < ranges.Length; i++)
                                    {
                                        string part = ranges[i].GetText(-1);
                                        if (!string.IsNullOrEmpty(part))
                                        {
                                            if (sb.Length > 0) sb.Append("\n");
                                            sb.Append(part);
                                        }
                                    }
                                    if (sb.Length > 0 && sb.ToString().Trim().Length > 0) return sb.ToString();
                                }
                            }
                            catch
                            {
                            }
                        }
                    }
                    el = TreeWalker.ControlViewWalker.GetParent(el);
                }
                catch
                {
                    break;
                }
            }
            return "";
        }
    }

    internal sealed class TranslationResult
    {
        public string Text = "";
        public string Provider = "";
        public bool Cached;
    }

    internal sealed class CacheEntry
    {
        public string text { get; set; }
        public string provider { get; set; }
    }

    internal static class TranslationService
    {
        static TranslationService()
        {
            try
            {
                ServicePointManager.SecurityProtocol |= (SecurityProtocolType)3072; // TLS 1.2
                ServicePointManager.Expect100Continue = false;
            }
            catch
            {
            }
        }

        private static AppConfig _cfg;
        private static readonly object Sync = new object();
        private static readonly Dictionary<string, CacheEntry> Cache = new Dictionary<string, CacheEntry>();
        private static readonly JavaScriptSerializer Json = new JavaScriptSerializer();
        private static DateTime _lastSave = DateTime.MinValue;
        private static bool _dirty = false;

        public static void Init(AppConfig cfg)
        {
            _cfg = cfg;
            LoadCache();
        }

        public static bool DeepSeekConfigured
        {
            get
            {
                return _cfg != null && _cfg.deepSeekEnabled && !string.IsNullOrWhiteSpace(_cfg.deepSeekApiKey);
            }
        }

        public static string GetCached(string key)
        {
            lock (Sync)
            {
                CacheEntry entry;
                if (Cache.TryGetValue(key, out entry) && entry != null) return entry.text;
            }
            return null;
        }

        private static void Store(string key, string text, string provider)
        {
            lock (Sync)
            {
                Cache[key] = new CacheEntry { text = text, provider = provider };
                if (Cache.Count > 800)
                {
                    List<string> keys = new List<string>(Cache.Keys);
                    for (int i = 0; i < 200 && i < keys.Count; i++) Cache.Remove(keys[i]);
                }
                _dirty = true;
                if ((DateTime.UtcNow - _lastSave).TotalSeconds >= 1)
                {
                    SaveCacheLocked();
                }
            }
        }

        private static void SaveCacheLocked()
        {
            try
            {
                string json = Json.Serialize(Cache);
                File.WriteAllText(Paths.Cache, json, new UTF8Encoding(false));
                _lastSave = DateTime.UtcNow;
                _dirty = false;
            }
            catch (Exception ex)
            {
                Log.Error("save cache", ex);
            }
        }

        public static void Shutdown()
        {
            lock (Sync)
            {
                if (_dirty) SaveCacheLocked();
            }
        }

        private static void LoadCache()
        {
            try
            {
                if (!File.Exists(Paths.Cache)) return;
                string json = File.ReadAllText(Paths.Cache, Encoding.UTF8);
                Dictionary<string, CacheEntry> loaded = Json.Deserialize<Dictionary<string, CacheEntry>>(json);
                if (loaded != null)
                {
                    lock (Sync)
                    {
                        foreach (KeyValuePair<string, CacheEntry> kv in loaded)
                        {
                            if (kv.Value != null && !string.IsNullOrEmpty(kv.Value.text)) Cache[kv.Key] = kv.Value;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Log.Error("load cache", ex);
            }
        }

        private static List<string> SplitText(string text, int maxLength)
        {
            List<string> parts = new List<string>();
            if (string.IsNullOrEmpty(text)) return parts;
            int i = 0;
            while (i < text.Length)
            {
                if (text.Length - i <= maxLength)
                {
                    string tail = text.Substring(i).Trim();
                    if (tail.Length > 0) parts.Add(tail);
                    break;
                }
                int min = i + maxLength / 2;
                int max = i + maxLength;
                int cut = -1;
                for (int j = max - 1; j >= min; j--)
                {
                    char c = text[j];
                    if (c == '。' || c == '！' || c == '？' || c == '!' || c == '?' || c == ';' || c == '；' || c == '.' || c == '\n')
                    {
                        cut = j + 1;
                        break;
                    }
                }
                if (cut < 0)
                {
                    for (int j = max - 1; j >= min; j--)
                    {
                        if (char.IsWhiteSpace(text[j]))
                        {
                            cut = j + 1;
                            break;
                        }
                    }
                }
                if (cut < 0) cut = max;
                string part = text.Substring(i, cut - i).Trim();
                if (part.Length > 0) parts.Add(part);
                i = cut;
            }
            return parts;
        }

        public static async Task<TranslationResult> TranslateMyMemoryAsync(string text, string from, string to)
        {
            string fullKey = "mm|" + from + "|" + to + "|" + text;
            string cached = GetCached(fullKey);
            if (cached != null)
            {
                return new TranslationResult { Text = cached, Provider = "MyMemory", Cached = true };
            }

            List<string> parts = SplitText(text, 480);
            if (parts.Count == 0) throw new Exception("没有可翻译的文本。");
            List<string> translated = new List<string>();
            bool allCached = true;
            for (int i = 0; i < parts.Count; i++)
            {
                string part = parts[i];
                string partKey = "mm|" + from + "|" + to + "|" + part;
                string partCached = GetCached(partKey);
                string result;
                if (partCached != null)
                {
                    result = partCached;
                }
                else
                {
                    allCached = false;
                    string reqFrom = from;
                    string reqTo = to;
                    string reqPart = part;
                    result = await Task.Run(() => RequestMyMemory(reqPart, reqFrom, reqTo));
                    Store(partKey, result, "MyMemory");
                }
                translated.Add(result.Trim());
            }
            string joinWith = to.StartsWith("zh", StringComparison.OrdinalIgnoreCase) ? "" : " ";
            string joined = string.Join(joinWith, translated.ToArray()).Trim();
            Store(fullKey, joined, "MyMemory");
            return new TranslationResult { Text = joined, Provider = "MyMemory", Cached = allCached };
        }

        private static string RequestMyMemory(string text, string from, string to)
        {
            string url = "https://api.mymemory.translated.net/get?q=" + Uri.EscapeDataString(text) +
                         "&langpair=" + Uri.EscapeDataString(from + "|" + to);
            if (_cfg != null && !string.IsNullOrWhiteSpace(_cfg.myMemoryEmail))
            {
                url += "&de=" + Uri.EscapeDataString(_cfg.myMemoryEmail.Trim());
            }
            Log.Info("MyMemory request len=" + text.Length + " pair=" + from + "|" + to);
            string body = HttpGet(url, 20000);
            Dictionary<string, object> root = null;
            try
            {
                root = Json.DeserializeObject(body) as Dictionary<string, object>;
            }
            catch
            {
            }
            if (root == null) throw new Exception("MyMemory 返回了无法解析的内容。");

            int status = 0;
            object statusObj;
            if (root.TryGetValue("responseStatus", out statusObj))
            {
                try { status = Convert.ToInt32(statusObj); } catch { status = 0; }
            }
            string details = "";
            object detailsObj;
            if (root.TryGetValue("responseDetails", out detailsObj) && detailsObj != null)
            {
                details = Convert.ToString(detailsObj);
            }
            string translated = "";
            object dataObj;
            if (root.TryGetValue("responseData", out dataObj))
            {
                Dictionary<string, object> data = dataObj as Dictionary<string, object>;
                if (data != null)
                {
                    object tObj;
                    if (data.TryGetValue("translatedText", out tObj) && tObj != null) translated = Convert.ToString(tObj);
                }
            }
            string decoded = WebUtility.HtmlDecode(translated ?? "").Trim();
            if (status != 200 || decoded.Length == 0 || IsMyMemoryErrorText(decoded))
            {
                throw new Exception(MyMemoryError(status, details, decoded));
            }
            Log.Info("MyMemory response len=" + decoded.Length);
            return decoded;
        }

        private static bool IsMyMemoryErrorText(string text)
        {
            return text.StartsWith("MYMEMORY WARNING", StringComparison.OrdinalIgnoreCase) ||
                   text.StartsWith("QUERY LENGTH LIMIT", StringComparison.OrdinalIgnoreCase) ||
                   text.StartsWith("PLEASE SELECT TWO DISTINCT", StringComparison.OrdinalIgnoreCase) ||
                   text.StartsWith("INVALID LANGUAGE PAIR", StringComparison.OrdinalIgnoreCase);
        }

        private static string MyMemoryError(int status, string details, string text)
        {
            string all = (details + " " + text).ToUpperInvariant();
            if (all.Contains("QUERY LENGTH LIMIT")) return "文本过长，MyMemory 单次请求超出限制。";
            if (all.Contains("ALL AVAILABLE FREE TRANSLATIONS") || all.Contains("QUOTA") || status == 429)
            {
                return "MyMemory 今日免费额度可能已用完。可在配置中填写 myMemoryEmail 提升到 50,000 字符/天，或改用 DeepSeek 精译。";
            }
            if (all.Contains("INVALID LANGUAGE PAIR") || all.Contains("PLEASE SELECT TWO DISTINCT"))
            {
                return "MyMemory 不支持该语言组合（原文可能已经是目标语言）。";
            }
            string info = string.IsNullOrWhiteSpace(details) ? text : details;
            info = Language.CleanText(info, 160);
            return "MyMemory 请求失败（" + status + (info.Length > 0 ? "：" + info : "") + "）。可点击重试，或检查网络。";
        }

        public static async Task<TranslationResult> TranslateDeepSeekAsync(string text, string targetName, string targetCode)
        {
            if (!DeepSeekConfigured) throw new Exception("DeepSeek 尚未启用，请在 translator.config.json 中填写 deepSeekApiKey 并把 deepSeekEnabled 设为 true，然后重启程序。");
            string key = "ds|" + targetName + "|" + text;
            string cached = GetCached(key);
            if (cached != null)
            {
                return new TranslationResult { Text = cached, Provider = "DeepSeek", Cached = true };
            }
            string apiKey = _cfg.deepSeekApiKey.Trim();
            string baseUrl = _cfg.deepSeekBaseUrl.Trim().TrimEnd('/');
            string model = _cfg.deepSeekModel.Trim();
            string reqText = text;
            string reqTarget = targetName;
            string result = await Task.Run(() => RequestDeepSeek(baseUrl, apiKey, model, reqText, reqTarget));
            Store(key, result, "DeepSeek");
            return new TranslationResult { Text = result, Provider = "DeepSeek", Cached = false };
        }

        private static string RequestDeepSeek(string baseUrl, string apiKey, string model, string text, string targetName)
        {
            string url = baseUrl + "/chat/completions";
            int maxTokens = Math.Min(2048, Math.Max(512, text.Length * 2));
            Dictionary<string, object> payload = new Dictionary<string, object>();
            payload["model"] = model;
            payload["stream"] = false;
            payload["temperature"] = 0.2;
            payload["max_tokens"] = maxTokens;
            payload["messages"] = new object[]
            {
                new Dictionary<string, object>
                {
                    { "role", "system" },
                    { "content", "You are a professional translation engine. Translate the user's text accurately and naturally into " + targetName + ". Output only the translation, with no explanations, notes, quotes, or the original text." }
                },
                new Dictionary<string, object> { { "role", "user" }, { "content", text } }
            };
            string json = Json.Serialize(payload);
            byte[] data = Encoding.UTF8.GetBytes(json);
            Log.Info("DeepSeek request len=" + text.Length + " target=" + targetName);
            HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
            req.Method = "POST";
            req.ContentType = "application/json; charset=utf-8";
            req.Accept = "application/json";
            req.UserAgent = "SystemTranslator/1.0";
            req.Timeout = 45000;
            req.ReadWriteTimeout = 45000;
            req.ContentLength = data.Length;
            req.Headers["Authorization"] = "Bearer " + apiKey;
            using (Stream rs = req.GetRequestStream())
            {
                rs.Write(data, 0, data.Length);
            }
            string body;
            try
            {
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                {
                    body = sr.ReadToEnd();
                }
            }
            catch (WebException we)
            {
                string detail = "";
                try
                {
                    if (we.Response != null)
                    {
                        using (StreamReader sr = new StreamReader(we.Response.GetResponseStream(), Encoding.UTF8))
                        {
                            detail = sr.ReadToEnd();
                        }
                    }
                }
                catch
                {
                }
                detail = Language.CleanText(detail, 240);
                throw new Exception("DeepSeek 请求失败：" + we.Message + (detail.Length > 0 ? " " + detail : ""));
            }

            Dictionary<string, object> root = null;
            try { root = Json.DeserializeObject(body) as Dictionary<string, object>; } catch { }
            if (root == null) throw new Exception("DeepSeek 返回了无法解析的内容。");
            try
            {
                object[] choices = root["choices"] as object[];
                if (choices != null && choices.Length > 0)
                {
                    Dictionary<string, object> first = choices[0] as Dictionary<string, object>;
                    if (first != null)
                    {
                        Dictionary<string, object> message = first["message"] as Dictionary<string, object>;
                        if (message != null)
                        {
                            string content = Convert.ToString(message["content"]);
                            content = (content ?? "").Trim();
                            if (content.Length > 0)
                            {
                                Log.Info("DeepSeek response len=" + content.Length);
                                return content;
                            }
                        }
                    }
                }
            }
            catch
            {
            }
            throw new Exception("DeepSeek 返回内容为空或格式异常。");
        }

        private static string HttpGet(string url, int timeoutMs)
        {
            try
            {
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                req.Method = "GET";
                req.Accept = "application/json";
                req.UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) SystemTranslator/1.0";
                req.Timeout = timeoutMs;
                req.ReadWriteTimeout = timeoutMs;
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                {
                    return sr.ReadToEnd();
                }
            }
            catch (WebException we)
            {
                string detail = "";
                try
                {
                    if (we.Response != null)
                    {
                        using (StreamReader sr = new StreamReader(we.Response.GetResponseStream(), Encoding.UTF8))
                        {
                            detail = sr.ReadToEnd();
                        }
                    }
                }
                catch
                {
                }
                Dictionary<string, object> root = null;
                try { root = Json.DeserializeObject(detail) as Dictionary<string, object>; } catch { }
                if (root != null)
                {
                    object dObj, sObj;
                    string details = root.TryGetValue("responseDetails", out dObj) && dObj != null ? Convert.ToString(dObj) : "";
                    int status = 0;
                    if (root.TryGetValue("responseStatus", out sObj)) { try { status = Convert.ToInt32(sObj); } catch { } }
                    if (status != 0 || details.Length > 0) throw new Exception(MyMemoryError(status, details, ""));
                }
                throw new Exception("网络请求失败：" + we.Message + "。请检查网络或代理设置。");
            }
            catch (Exception ex)
            {
                if (ex is WebException) throw;
                throw new Exception("网络请求失败：" + ex.Message);
            }
        }
    }

    internal sealed class GlobalMouseHook : IDisposable
    {
        private readonly NativeMethods.HookProc _proc;
        private IntPtr _hook;
        private readonly Action<int, DrawingPoint> _handler;

        public GlobalMouseHook(Action<int, DrawingPoint> handler)
        {
            _handler = handler;
            _proc = Callback;
            IntPtr module = NativeMethods.GetModuleHandle(Process.GetCurrentProcess().MainModule.ModuleName);
            _hook = NativeMethods.SetWindowsHookEx(NativeMethods.WH_MOUSE_LL, _proc, module, 0);
            if (_hook == IntPtr.Zero) throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
        }

        private IntPtr Callback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode >= 0)
            {
                try
                {
                    NativeMethods.MSLLHOOKSTRUCT info = (NativeMethods.MSLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(NativeMethods.MSLLHOOKSTRUCT));
                    if (_handler != null) _handler(wParam.ToInt32(), new DrawingPoint(info.pt.X, info.pt.Y));
                }
                catch (Exception ex)
                {
                    Log.Error("mouse hook", ex);
                }
            }
            return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);
        }

        public void Dispose()
        {
            if (_hook != IntPtr.Zero)
            {
                NativeMethods.UnhookWindowsHookEx(_hook);
                _hook = IntPtr.Zero;
            }
        }
    }

    internal sealed class GlobalKeyboardHook : IDisposable
    {
        private readonly NativeMethods.HookProc _proc;
        private IntPtr _hook;
        private readonly Func<int, uint, bool> _handler;

        public GlobalKeyboardHook(Func<int, uint, bool> handler)
        {
            _handler = handler;
            _proc = Callback;
            IntPtr module = NativeMethods.GetModuleHandle(Process.GetCurrentProcess().MainModule.ModuleName);
            _hook = NativeMethods.SetWindowsHookEx(NativeMethods.WH_KEYBOARD_LL, _proc, module, 0);
            if (_hook == IntPtr.Zero) throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
        }

        private IntPtr Callback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode >= 0)
            {
                try
                {
                    NativeMethods.KBDLLHOOKSTRUCT info = (NativeMethods.KBDLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(NativeMethods.KBDLLHOOKSTRUCT));
                    if (_handler != null && _handler(wParam.ToInt32(), info.vkCode))
                    {
                        return (IntPtr)1;
                    }
                }
                catch (Exception ex)
                {
                    Log.Error("keyboard hook", ex);
                }
            }
            return NativeMethods.CallNextHookEx(_hook, nCode, wParam, lParam);
        }

        public void Dispose()
        {
            if (_hook != IntPtr.Zero)
            {
                NativeMethods.UnhookWindowsHookEx(_hook);
                _hook = IntPtr.Zero;
            }
        }
    }

    internal sealed class PillForm : Form
    {
        private readonly Action _onClick;
        private bool _hover;

        public PillForm(Action onClick)
        {
            _onClick = onClick;
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            Text = "翻译";
            Size = new DrawingSize(Theme.S(44), Theme.S(40));
            BackColor = Color.White;
            Cursor = Cursors.Hand;
            DoubleBuffered = true;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            UpdateRegion();
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x08000000; // WS_EX_NOACTIVATE
                cp.ExStyle |= 0x00000080; // WS_EX_TOOLWINDOW
                cp.ClassStyle |= 0x00020000; // CS_DROPSHADOW
                return cp;
            }
        }

        private void UpdateRegion()
        {
            if (Width <= 0 || Height <= 0) return;
            using (GraphicsPath path = Theme.Rounded(new RectangleF(0, 0, Width, Height), Theme.S(12)))
            {
                Region old = Region;
                Region = new Region(path);
                if (old != null) old.Dispose();
            }
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            UpdateRegion();
        }

        protected override void WndProc(ref Message m)
        {
            // Windows enforces a minimum top-level window width (about 136 px);
            // the small translate button needs to be narrower than that.
            if (m.Msg == 0x0024)
            {
                NativeMethods.MINMAXINFO info = (NativeMethods.MINMAXINFO)Marshal.PtrToStructure(m.LParam, typeof(NativeMethods.MINMAXINFO));
                info.ptMinTrackSize.X = 1;
                info.ptMinTrackSize.Y = 1;
                Marshal.StructureToPtr(info, m.LParam, false);
                m.Result = IntPtr.Zero;
                return;
            }
            base.WndProc(ref m);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Color.White);
            Color bg = _hover ? Theme.AccentHover : Theme.Accent;
            using (GraphicsPath path = Theme.Rounded(new RectangleF(1, 1, Width - 2, Height - 2), Theme.S(11)))
            using (SolidBrush b = new SolidBrush(bg))
            {
                g.FillPath(b, path);
            }
            TextRenderer.DrawText(g, "译", Theme.PillFont, new DrawingRectangle(0, 0, Width, Height), Color.White,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding);
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            _hover = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            _hover = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button == MouseButtons.Left)
            {
                Action a = _onClick;
                if (a != null) a();
            }
        }
    }

    internal sealed class HitZone
    {
        public DrawingRectangle Rect;
        public string Action = "";
        public string Kind = "";
        public bool Enabled = true;
        public bool Primary = false;
    }

    internal sealed class TranslationForm : Form
    {
        private sealed class ScopeOption
        {
            public string Label = "";
            public string Text = "";
        }

        private readonly AppConfig _cfg;
        private readonly bool _hoverMode;
        private readonly List<ScopeOption> _scopes = new List<ScopeOption>();
        private readonly List<HitZone> _zones = new List<HitZone>();
        private readonly string _from;
        private readonly string _to;
        private readonly string _targetName;
        private readonly DrawingPoint _anchor;
        private readonly bool _hasAi;

        private int _scopeIndex;
        private int _requestId;
        private bool _loading;
        private bool _useDeepSeek;
        private bool _copied;
        private string _result = "";
        private string _error = "";
        private string _providerLabel = "";
        private DrawingPoint _mousePoint;
        private string _hoverZoneAction = "";
        private readonly System.Windows.Forms.Timer _copiedTimer = new System.Windows.Forms.Timer();

        private DrawingRectangle _origBox;
        private DrawingRectangle _origTextRect;
        private DrawingRectangle _resultTextRect;

        public TranslationForm(AppConfig cfg, bool hoverMode, HoverTarget hover, string selectedText, string from, string to, DrawingPoint anchor)
        {
            _cfg = cfg;
            _hoverMode = hoverMode;
            _from = from;
            _to = to;
            _anchor = anchor;
            _targetName = to.StartsWith("zh", StringComparison.OrdinalIgnoreCase) ? "Simplified Chinese (简体中文)" :
                          (to.StartsWith("en", StringComparison.OrdinalIgnoreCase) ? "English" : to);
            _hasAi = TranslationService.DeepSeekConfigured;

            if (hoverMode && hover != null)
            {
                _scopes.Add(new ScopeOption { Label = "单词", Text = Language.CleanText(hover.Word, 120) });
                _scopes.Add(new ScopeOption { Label = "句子", Text = Language.CleanText(hover.Line, 500) });
                _scopes.Add(new ScopeOption { Label = "段落", Text = Language.CleanText(hover.Paragraph, 700) });
                _scopeIndex = -1;
                for (int i = 0; i < _scopes.Count; i++)
                {
                    if (_scopes[i].Label == "句子" && _scopes[i].Text.Length > 0) { _scopeIndex = i; break; }
                }
                if (_scopeIndex < 0)
                {
                    for (int i = 0; i < _scopes.Count; i++)
                    {
                        if (_scopes[i].Text.Length > 0) { _scopeIndex = i; break; }
                    }
                }
                if (_scopeIndex < 0) _scopeIndex = 0;
            }
            else
            {
                _scopes.Add(new ScopeOption { Label = "已选文本", Text = selectedText ?? "" });
                _scopeIndex = 0;
            }

            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            Text = "划词翻译";
            BackColor = Color.White;
            Width = Theme.S(448);
            Height = Theme.S(200);
            DoubleBuffered = true;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            _copiedTimer.Interval = 1500;
            _copiedTimer.Tick += delegate(object s, EventArgs e)
            {
                _copiedTimer.Stop();
                _copied = false;
                Invalidate();
            };

            LayoutUI();
            StartTranslation(false);
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x08000000; // WS_EX_NOACTIVATE
                cp.ExStyle |= 0x00000080; // WS_EX_TOOLWINDOW
                cp.ClassStyle |= 0x00020000; // CS_DROPSHADOW
                return cp;
            }
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            UpdateRegion();
        }

        private void UpdateRegion()
        {
            if (Width <= 0 || Height <= 0) return;
            using (GraphicsPath path = Theme.Rounded(new RectangleF(0, 0, Width, Height), Theme.S(12)))
            {
                Region old = Region;
                Region = new Region(path);
                if (old != null) old.Dispose();
            }
        }

        private static int MeasureWrapped(string text, Font font, int width, int maxHeight)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            TextFormatFlags flags = TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix | TextFormatFlags.Left | TextFormatFlags.Top | TextFormatFlags.NoPadding;
            DrawingSize size = TextRenderer.MeasureText(text, font, new DrawingSize(Math.Max(10, width), int.MaxValue), flags);
            return Math.Min(size.Height, maxHeight);
        }

        private int CurrentTextLength()
        {
            if (_scopeIndex >= 0 && _scopeIndex < _scopes.Count) return _scopes[_scopeIndex].Text.Length;
            return 0;
        }

        private void LayoutUI()
        {
            int w = Width;
            int pad = Theme.S(16);
            _zones.Clear();
            int y = Theme.S(10);
            int closeSize = Theme.S(24);
            _zones.Add(new HitZone { Rect = new DrawingRectangle(w - pad - closeSize, y - Theme.S(2), closeSize, closeSize), Action = "close", Kind = "close", Enabled = true });
            y += Theme.S(26) + Theme.S(6);

            if (_hoverMode)
            {
                int x = pad;
                for (int i = 0; i < _scopes.Count; i++)
                {
                    int tw = TextRenderer.MeasureText(_scopes[i].Label, Theme.ChipFont).Width + Theme.S(22);
                    int th = Theme.S(26);
                    bool enabled = _scopes[i].Text.Length > 0;
                    _zones.Add(new HitZone { Rect = new DrawingRectangle(x, y, tw, th), Action = "scope:" + i, Kind = "chip", Enabled = enabled });
                    x += tw + Theme.S(6);
                }
                y += Theme.S(26) + Theme.S(10);
            }

            string orig = (_scopeIndex >= 0 && _scopeIndex < _scopes.Count) ? _scopes[_scopeIndex].Text : "";
            int origInnerW = w - 2 * pad - Theme.S(20);
            int lineH = Theme.LineHeight(Theme.OrigFont);
            int origTextH = MeasureWrapped(orig, Theme.OrigFont, origInnerW, lineH * 3);
            if (origTextH <= 0) origTextH = lineH;
            if (origTextH > lineH * 3) origTextH = lineH * 3;
            int labelH = Theme.S(16);
            int boxH = Theme.S(10) + labelH + Theme.S(4) + origTextH + Theme.S(10);
            _origBox = new DrawingRectangle(pad, y, w - 2 * pad, boxH);
            _origTextRect = new DrawingRectangle(_origBox.X + Theme.S(10), _origBox.Y + Theme.S(10) + labelH + Theme.S(4), origInnerW, origTextH);
            y = _origBox.Bottom + Theme.S(10);

            y += Theme.S(18) + Theme.S(4);
            string resText = _loading ? "翻译中…" : (_error.Length > 0 ? _error : _result);
            int bodyLineH = Theme.LineHeight(Theme.BodyFont);
            int resH;
            if (_loading) resH = bodyLineH;
            else resH = MeasureWrapped(resText, Theme.BodyFont, w - 2 * pad, bodyLineH * 16);
            if (resH < bodyLineH) resH = bodyLineH;
            if (resH > bodyLineH * 16) resH = bodyLineH * 16;
            _resultTextRect = new DrawingRectangle(pad, y, w - 2 * pad, resH);
            y += resH + Theme.S(12);

            int btnH = Theme.S(32);
            int gap = Theme.S(8);
            int bx = w - pad;
            string copyLabel = _copied ? "已复制" : "复制译文";
            int copyW = TextRenderer.MeasureText(copyLabel, Theme.ButtonFont).Width + Theme.S(28);
            bx -= copyW;
            _zones.Add(new HitZone { Rect = new DrawingRectangle(bx, y, copyW, btnH), Action = "copy", Kind = "copy", Enabled = !string.IsNullOrEmpty(_result), Primary = true });
            if (_hasAi)
            {
                string aiLabel = "AI 精译";
                int aiW = TextRenderer.MeasureText(aiLabel, Theme.ButtonFont).Width + Theme.S(28);
                bx -= gap + aiW;
                _zones.Add(new HitZone { Rect = new DrawingRectangle(bx, y, aiW, btnH), Action = "ai", Kind = "ai", Enabled = true });
            }
            if (_error.Length > 0)
            {
                string retryLabel = "重试";
                int rw = TextRenderer.MeasureText(retryLabel, Theme.ButtonFont).Width + Theme.S(28);
                bx -= gap + rw;
                _zones.Add(new HitZone { Rect = new DrawingRectangle(bx, y, rw, btnH), Action = "retry", Kind = "retry", Enabled = true });
            }
            y += btnH + Theme.S(12);

            int newHeight = y;
            if (Height != newHeight) Height = newHeight;
            UpdateRegion();
            PlaceAtAnchor();
            Invalidate();
        }

        private void PlaceAtAnchor()
        {
            DrawingRectangle area = Screen.FromPoint(_anchor).WorkingArea;
            int margin = Theme.S(8);
            int x = _anchor.X + Theme.S(18);
            int y = _anchor.Y + Theme.S(22);
            if (x + Width > area.Right - margin) x = _anchor.X - Width - Theme.S(12);
            if (x < area.Left + margin) x = area.Left + margin;
            if (x + Width > area.Right - margin) x = Math.Max(area.Left + margin, area.Right - margin - Width);
            if (y + Height > area.Bottom - margin) y = area.Bottom - margin - Height;
            if (y < area.Top + margin) y = area.Top + margin;
            Location = new DrawingPoint(x, y);
        }

        private int FindScope(string label)
        {
            for (int i = 0; i < _scopes.Count; i++)
            {
                if (_scopes[i].Label == label) return i;
            }
            return -1;
        }

        private void StartTranslation(bool useDeepSeek)
        {
            if (_scopeIndex < 0 || _scopeIndex >= _scopes.Count) return;
            string text = _scopes[_scopeIndex].Text;
            if (string.IsNullOrWhiteSpace(text)) return;
            int id = ++_requestId;
            _loading = true;
            _error = "";
            _result = "";
            _copied = false;
            _useDeepSeek = useDeepSeek;
            _providerLabel = useDeepSeek ? "DeepSeek" : "MyMemory";
            LayoutUI();
            RunTranslationAsync(id, text, useDeepSeek);
        }

        private async void RunTranslationAsync(int id, string text, bool useDeepSeek)
        {
            TranslationResult res = null;
            Exception error = null;
            try
            {
                if (useDeepSeek)
                {
                    res = await TranslationService.TranslateDeepSeekAsync(text, _targetName, _to);
                }
                else
                {
                    res = await TranslationService.TranslateMyMemoryAsync(text, _from, _to);
                }
            }
            catch (Exception ex)
            {
                error = ex;
            }
            if (IsDisposed || Disposing || id != _requestId) return;
            _loading = false;
            if (error != null)
            {
                _error = error.Message;
                _result = "";
                Log.Error("translate", error);
            }
            else
            {
                _result = res.Text ?? "";
                _error = "";
                _providerLabel = res.Provider + (res.Cached ? " · 缓存" : "");
            }
            LayoutUI();
        }

        private HitZone ZoneAt(DrawingPoint p)
        {
            for (int i = _zones.Count - 1; i >= 0; i--)
            {
                HitZone z = _zones[i];
                if (z.Enabled && z.Rect.Contains(p)) return z;
            }
            return null;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            _mousePoint = e.Location;
            HitZone z = ZoneAt(e.Location);
            string action = z != null ? z.Action : "";
            Cursor = z != null ? Cursors.Hand : Cursors.Default;
            if (action != _hoverZoneAction)
            {
                _hoverZoneAction = action;
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hoverZoneAction = "";
            Cursor = Cursors.Default;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            HitZone z = ZoneAt(e.Location);
            if (z == null) return;
            if (z.Kind == "close")
            {
                Close();
            }
            else if (z.Kind == "chip")
            {
                int idx;
                if (z.Action.StartsWith("scope:") && int.TryParse(z.Action.Substring(6), out idx))
                {
                    if (idx >= 0 && idx < _scopes.Count && idx != _scopeIndex && _scopes[idx].Text.Length > 0)
                    {
                        _scopeIndex = idx;
                        _copied = false;
                        StartTranslation(false);
                    }
                }
            }
            else if (z.Kind == "copy")
            {
                CopyResult();
            }
            else if (z.Kind == "ai")
            {
                StartTranslation(true);
            }
            else if (z.Kind == "retry")
            {
                StartTranslation(_useDeepSeek);
            }
        }

        private void CopyResult()
        {
            if (string.IsNullOrEmpty(_result)) return;
            try
            {
                Clipboard.SetText(_result);
                _copied = true;
                _copiedTimer.Stop();
                _copiedTimer.Start();
                Invalidate();
            }
            catch (Exception ex)
            {
                Log.Error("copy", ex);
            }
        }

        private void DrawTextSafe(Graphics g, string text, Font font, DrawingRectangle rect, Color color, TextFormatFlags flags)
        {
            TextRenderer.DrawText(g, text ?? "", font, rect, color, flags);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Color.White);
            using (GraphicsPath outline = Theme.Rounded(new RectangleF(0.5f, 0.5f, Width - 1f, Height - 1f), Theme.S(12)))
            using (Pen pen = new Pen(Theme.Border, 1f))
            {
                g.DrawPath(pen, outline);
            }

            int pad = Theme.S(16);
            DrawTextSafe(g, "划词翻译", Theme.TitleFont, new DrawingRectangle(pad, Theme.S(8), Width - 2 * pad, Theme.S(26)), Theme.Text,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);

            for (int i = 0; i < _zones.Count; i++)
            {
                HitZone z = _zones[i];
                if (z.Kind == "close")
                {
                    Color c = z.Action == _hoverZoneAction ? Theme.Text : Theme.Muted;
                    DrawTextSafe(g, "×", Theme.BodyFont, z.Rect, c, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
                }
                else if (z.Kind == "chip")
                {
                    int idx;
                    int.TryParse(z.Action.Substring(6), out idx);
                    bool active = idx == _scopeIndex;
                    Color back = active ? Theme.AccentSoft : (z.Enabled ? (z.Action == _hoverZoneAction ? Theme.DisabledBack : Theme.ChipBack) : Color.FromArgb(249, 250, 251));
                    Color fore = active ? Theme.AccentText : (z.Enabled ? Theme.Text : Color.FromArgb(156, 163, 175));
                    using (GraphicsPath p = Theme.Rounded(new RectangleF(z.Rect.X, z.Rect.Y, z.Rect.Width, z.Rect.Height), Theme.S(13)))
                    using (SolidBrush b = new SolidBrush(back))
                    {
                        g.FillPath(b, p);
                    }
                    if (idx >= 0 && idx < _scopes.Count)
                    {
                        DrawTextSafe(g, _scopes[idx].Label, Theme.ChipFont, z.Rect, fore, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
                    }
                }
            }

            using (GraphicsPath p = Theme.Rounded(new RectangleF(_origBox.X, _origBox.Y, _origBox.Width, _origBox.Height), Theme.S(8)))
            using (SolidBrush b = new SolidBrush(Theme.Soft))
            using (Pen pen = new Pen(Theme.SoftBorder, 1f))
            {
                g.FillPath(b, p);
                g.DrawPath(pen, p);
            }
            DrawTextSafe(g, "原文", Theme.SmallFont, new DrawingRectangle(_origBox.X + Theme.S(10), _origBox.Y + Theme.S(9), _origBox.Width - Theme.S(20), Theme.S(16)), Theme.Muted,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            string orig = (_scopeIndex >= 0 && _scopeIndex < _scopes.Count) ? _scopes[_scopeIndex].Text : "";
            DrawTextSafe(g, orig, Theme.OrigFont, _origTextRect, Theme.Text,
                TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix | TextFormatFlags.Left | TextFormatFlags.Top | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);

            int headerY = _origBox.Bottom + Theme.S(10);
            DrawTextSafe(g, "译文", Theme.SmallFont, new DrawingRectangle(pad, headerY, Theme.S(60), Theme.S(18)), Theme.Muted,
                TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            string provider = _loading ? "" : _providerLabel;
            if (provider.Length > 0)
            {
                DrawTextSafe(g, provider, Theme.SmallFont, new DrawingRectangle(Width - pad - Theme.S(220), headerY, Theme.S(220), Theme.S(18)), Theme.Muted,
                    TextFormatFlags.Right | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }

            if (_loading)
            {
                DrawTextSafe(g, "翻译中…", Theme.BodyFont, _resultTextRect, Theme.Accent,
                    TextFormatFlags.Left | TextFormatFlags.Top | TextFormatFlags.NoPrefix);
            }
            else if (_error.Length > 0)
            {
                DrawTextSafe(g, _error, Theme.BodyFont, _resultTextRect, Theme.ErrorColor,
                    TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix | TextFormatFlags.Left | TextFormatFlags.Top | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);
            }
            else
            {
                DrawTextSafe(g, _result, Theme.BodyFont, _resultTextRect, Theme.Text,
                    TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix | TextFormatFlags.Left | TextFormatFlags.Top | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);
            }

            for (int i = 0; i < _zones.Count; i++)
            {
                HitZone z = _zones[i];
                if (z.Kind == "copy" || z.Kind == "ai" || z.Kind == "retry")
                {
                    bool hover = z.Action == _hoverZoneAction;
                    Color back, fore, border;
                    if (z.Kind == "copy")
                    {
                        if (!z.Enabled) { back = Theme.DisabledBack; fore = Color.FromArgb(156, 163, 175); border = Theme.DisabledBack; }
                        else { back = hover ? Theme.AccentHover : Theme.Accent; fore = Color.White; border = back; }
                    }
                    else if (z.Kind == "ai")
                    {
                        back = hover ? Theme.AccentSoft : Color.White;
                        fore = Theme.AccentText;
                        border = Theme.AccentSoft;
                    }
                    else
                    {
                        back = hover ? Theme.Soft : Color.White;
                        fore = Theme.Text;
                        border = Theme.Border;
                    }
                    using (GraphicsPath p = Theme.Rounded(new RectangleF(z.Rect.X, z.Rect.Y, z.Rect.Width, z.Rect.Height), Theme.S(8)))
                    using (SolidBrush b = new SolidBrush(back))
                    using (Pen pen = new Pen(border, 1f))
                    {
                        g.FillPath(b, p);
                        g.DrawPath(pen, p);
                    }
                    string label = z.Kind == "copy" ? (_copied ? "已复制" : "复制译文") : (z.Kind == "ai" ? "AI 精译" : "重试");
                    DrawTextSafe(g, label, Theme.ButtonFont, z.Rect, fore, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
                }
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _requestId++;
                _copiedTimer.Stop();
                _copiedTimer.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    internal sealed class TranslatorContext : ApplicationContext
    {
        private readonly AppConfig _cfg;
        private readonly NotifyIcon _tray;
        private readonly System.Windows.Forms.Timer _hoverTimer = new System.Windows.Forms.Timer();
        private readonly System.Windows.Forms.Timer _pillHideTimer = new System.Windows.Forms.Timer();
        private readonly int _myPid = Process.GetCurrentProcess().Id;
        private readonly PillForm _pill;
        private GlobalMouseHook _mouseHook;
        private GlobalKeyboardHook _keyHook;
        private TranslationForm _popup;
        private bool _paused;
        private bool _altTHeld;
        private bool _leftDown;
        private bool _dragging;
        private DrawingPoint _dragStart;
        private DrawingPoint _hoverAnchor;
        private DateTime _hoverAnchorStart = DateTime.UtcNow;
        private bool _hoverTriggered;
        private int _hoverVersion;
        private int _selectionVersion;
        private HoverTarget _currentHover;
        private string _selectionText = "";
        private string _pillMode = "";
        private DrawingPoint _pillAnchor;
        private bool _exiting;

        public TranslatorContext()
        {
            _cfg = AppConfig.Load();
            Log.Enabled = _cfg.debug;
            Log.Trim();
            Log.Info("startup; exe=" + Application.ExecutablePath + "; config=" + Paths.Config);
            TranslationService.Init(_cfg);

            _pill = new PillForm(OnPillClick);
            _tray = CreateTray();

            _hoverTimer.Interval = 80;
            _hoverTimer.Tick += OnHoverTick;
            _hoverTimer.Start();
            _pillHideTimer.Tick += OnPillHideTick;

            try
            {
                _mouseHook = new GlobalMouseHook(OnRawMouse);
                _keyHook = new GlobalKeyboardHook(OnRawKey);
                Log.Info("hooks installed");
            }
            catch (Exception ex)
            {
                Log.Error("install hooks", ex);
                MessageBox.Show("无法安装全局鼠标或键盘钩子，可能被安全软件拦截：\r\n" + ex.Message, "划词翻译", MessageBoxButtons.OK, MessageBoxIcon.Error);
                ExitApplication();
                return;
            }

            try
            {
                NotifyIcon tray = _tray;
                tray.ShowBalloonTip(2500, "划词翻译已启动", "悬停非中文文字，或选中文字后点击「译」。系统右键菜单保持原样，Alt+T 可翻译当前选中内容。", ToolTipIcon.Info);
            }
            catch
            {
            }
        }

        private NotifyIcon CreateTray()
        {
            ContextMenuStrip menu = new ContextMenuStrip();
            ToolStripMenuItem pauseItem = new ToolStripMenuItem("启用划词翻译");
            pauseItem.Checked = true;
            pauseItem.Click += delegate { TogglePause(); };
            menu.Items.Add(pauseItem);
            menu.Items.Add(new ToolStripSeparator());

            ToolStripMenuItem openConfig = new ToolStripMenuItem("打开配置文件");
            openConfig.Click += delegate { OpenConfigFile(); };
            menu.Items.Add(openConfig);

            ToolStripMenuItem openFolder = new ToolStripMenuItem("打开程序目录");
            openFolder.Click += delegate
            {
                try { Process.Start("explorer.exe", "\"" + Paths.BaseDir + "\""); }
                catch (Exception ex) { Log.Error("open folder", ex); }
            };
            menu.Items.Add(openFolder);
            menu.Items.Add(new ToolStripSeparator());

            ToolStripMenuItem exitItem = new ToolStripMenuItem("退出");
            exitItem.Click += delegate { ExitApplication(); };
            menu.Items.Add(exitItem);

            NotifyIcon tray = new NotifyIcon();
            tray.Icon = CreateTrayIcon();
            tray.Text = "划词翻译 · 运行中";
            tray.ContextMenuStrip = menu;
            tray.Visible = true;
            tray.DoubleClick += delegate { OpenConfigFile(); };
            // Keep the menu and the checkable item alive with the tray.
            tray.Tag = menu;
            _pauseField = pauseItem;
            return tray;
        }

        private ToolStripMenuItem _pauseField;

        private static Icon CreateTrayIcon()
        {
            try
            {
                int size = Theme.S(32);
                using (Bitmap bmp = new Bitmap(size, size))
                {
                    using (Graphics g = Graphics.FromImage(bmp))
                    {
                        g.SmoothingMode = SmoothingMode.AntiAlias;
                        g.Clear(Color.Transparent);
                        using (GraphicsPath path = Theme.Rounded(new RectangleF(1, 1, size - 2, size - 2), size * 0.25f))
                        using (SolidBrush b = new SolidBrush(Theme.Accent))
                        {
                            g.FillPath(b, path);
                        }
                        using (Font f = new Font("Microsoft YaHei UI", size * 0.52f, FontStyle.Bold, GraphicsUnit.Pixel))
                        using (StringFormat sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                        {
                            g.DrawString("译", f, Brushes.White, new RectangleF(0, size * 0.03f, size, size), sf);
                        }
                    }
                    IntPtr hIcon = bmp.GetHicon();
                    try
                    {
                        using (Icon tmp = Icon.FromHandle(hIcon))
                        {
                            return (Icon)tmp.Clone();
                        }
                    }
                    finally
                    {
                        NativeMethods.DestroyIcon(hIcon);
                    }
                }
            }
            catch
            {
                return (Icon)SystemIcons.Application.Clone();
            }
        }

        private void TogglePause()
        {
            bool newPaused = !_paused;
            _paused = newPaused;
            if (_pauseField != null) _pauseField.Checked = !_paused;
            if (_tray != null) _tray.Text = _paused ? "划词翻译 · 已暂停" : "划词翻译 · 运行中";
            if (_paused) HideAll();
            Log.Info("paused=" + _paused);
        }

        private void OpenConfigFile()
        {
            try
            {
                if (!File.Exists(Paths.Config)) AppConfig.Load();
                Process.Start(new ProcessStartInfo("notepad.exe", "\"" + Paths.Config + "\"") { UseShellExecute = false });
            }
            catch (Exception ex)
            {
                Log.Error("open config", ex);
            }
        }

        private static double Distance(DrawingPoint a, DrawingPoint b)
        {
            double dx = a.X - b.X;
            double dy = a.Y - b.Y;
            return Math.Sqrt(dx * dx + dy * dy);
        }

        private bool IsOwnProcessForeground()
        {
            try
            {
                IntPtr fg = NativeMethods.GetForegroundWindow();
                uint pid;
                NativeMethods.GetWindowThreadProcessId(fg, out pid);
                return pid == _myPid;
            }
            catch
            {
                return false;
            }
        }

        private void OnRawMouse(int msg, DrawingPoint pt)
        {
            try
            {
                switch (msg)
                {
                    case NativeMethods.WM_MOUSEMOVE:
                        if (_paused) return;
                        if (_pill.Visible)
                        {
                            if (_pill.Bounds.Contains(pt))
                            {
                                _pillHideTimer.Stop();
                            }
                            else
                            {
                                if (_pillMode == "hover")
                                {
                                    _pillHideTimer.Stop();
                                    _pillHideTimer.Interval = 450;
                                    _pillHideTimer.Start();
                                }
                                else if (!_pillHideTimer.Enabled)
                                {
                                    _pillHideTimer.Interval = 6000;
                                    _pillHideTimer.Start();
                                }
                            }
                        }
                        if (_leftDown && !_dragging && Distance(pt, _dragStart) > 6)
                        {
                            _dragging = true;
                            HidePill();
                            _hoverVersion++;
                        }
                        if (Distance(pt, _hoverAnchor) > 4)
                        {
                            _hoverAnchor = pt;
                            _hoverAnchorStart = DateTime.UtcNow;
                            _hoverTriggered = false;
                            _hoverVersion++;
                        }
                        break;

                    case NativeMethods.WM_LBUTTONDOWN:
                        _leftDown = true;
                        _dragging = false;
                        _dragStart = pt;
                        _hoverVersion++;
                        _selectionVersion++;
                        if (_popup != null && _popup.Visible && !_popup.Bounds.Contains(pt)) HidePopup();
                        if (_pill.Visible && _pillMode == "hover" && !_pill.Bounds.Contains(pt)) HidePill();
                        break;

                    case NativeMethods.WM_LBUTTONUP:
                        _leftDown = false;
                        if (_dragging)
                        {
                            _dragging = false;
                            HidePill();
                            StartSelectionCapture(pt, 140, false);
                        }
                        break;

                    case NativeMethods.WM_RBUTTONDOWN:
                        _selectionVersion++;
                        if (_popup != null && _popup.Visible && !_popup.Bounds.Contains(pt)) HidePopup();
                        if (!_paused && _cfg.rightClickPillEnabled)
                        {
                            StartSelectionCapture(pt, 0, true);
                        }
                        break;

                    case NativeMethods.WM_MOUSEWHEEL:
                    case NativeMethods.WM_MOUSEHWHEEL:
                        if (_pill.Visible) HidePill();
                        _hoverTriggered = false;
                        _hoverVersion++;
                        break;
                }
            }
            catch (Exception ex)
            {
                Log.Error("OnRawMouse", ex);
            }
        }

        private bool OnRawKey(int msg, uint vk)
        {
            try
            {
                if (msg == NativeMethods.WM_KEYDOWN || msg == NativeMethods.WM_SYSKEYDOWN)
                {
                    if (vk == NativeMethods.VK_ESCAPE)
                    {
                        if (_popup != null && _popup.Visible)
                        {
                            HideAll();
                            return true;
                        }
                        if (_pill.Visible)
                        {
                            HidePill();
                            _hoverTriggered = true;
                            return false;
                        }
                    }
                    if (vk == NativeMethods.VK_T)
                    {
                        short alt = NativeMethods.GetAsyncKeyState(NativeMethods.VK_MENU);
                        if ((alt & 0x8000) != 0)
                        {
                            if (!_altTHeld)
                            {
                                _altTHeld = true;
                                if (!_paused) StartHotkeyCapture();
                            }
                            return true;
                        }
                    }
                }
                else if (msg == NativeMethods.WM_KEYUP || msg == NativeMethods.WM_SYSKEYUP)
                {
                    if (vk == NativeMethods.VK_T) _altTHeld = false;
                }
            }
            catch (Exception ex)
            {
                Log.Error("OnRawKey", ex);
            }
            return false;
        }

        private void OnHoverTick(object sender, EventArgs e)
        {
            try
            {
                if (_paused || !_cfg.hoverEnabled || _leftDown || _hoverTriggered) return;
                if (_popup != null && _popup.Visible) return;
                if (_pill.Visible) return;
                if (IsOwnProcessForeground()) return;
                DrawingPoint cur = Cursor.Position;
                if (Distance(cur, _hoverAnchor) > 3) return;
                if ((DateTime.UtcNow - _hoverAnchorStart).TotalMilliseconds < _cfg.hoverDelayMs) return;
                _hoverTriggered = true;
                int ver = ++_hoverVersion;
                QueryHoverAsync(_hoverAnchor, ver);
            }
            catch (Exception ex)
            {
                Log.Error("hover tick", ex);
            }
        }

        private bool IsForegroundProcess(IntPtr hwnd, int expectedPid)
        {
            try
            {
                uint pid;
                NativeMethods.GetWindowThreadProcessId(hwnd, out pid);
                return (int)pid == expectedPid;
            }
            catch
            {
                return false;
            }
        }

        private async void QueryHoverAsync(DrawingPoint pt, int ver)
        {
            IntPtr fg = NativeMethods.GetForegroundWindow();
            uint fgPid;
            NativeMethods.GetWindowThreadProcessId(fg, out fgPid);
            if ((int)fgPid == _myPid) return;
            HoverTarget target = null;
            try
            {
                target = await Task.Run(() => TextExtractor.ExtractAt(pt));
            }
            catch (Exception ex)
            {
                Log.Error("QueryHover", ex);
            }
            if (ver != _hoverVersion || _paused || _leftDown) return;
            if (_popup != null && _popup.Visible) return;
            if (_pill.Visible) return;
            if (Distance(Cursor.Position, pt) > 4) return;
            if (!IsForegroundProcess(NativeMethods.GetForegroundWindow(), (int)fgPid)) return;
            if (target == null) { Log.Info("hover: no text at " + pt.X + "," + pt.Y); return; }
            string trigger = target.Word.Length > 0 ? target.Word : target.Line;
            if (trigger.Length == 0) { Log.Info("hover: empty target"); return; }
            if (!Language.HasTranslatable(trigger) || Language.LooksChinese(trigger))
            {
                Log.Info("hover: skip Chinese/non-text [" + trigger + "]");
                return;
            }
            _currentHover = target;
            _selectionText = "";
            FillTargetFallbacks(target);
            ShowPill("hover", pt);
            Log.Info("hover pill shown at " + pt.X + "," + pt.Y + " word=[" + target.Word + "] lineLen=" + target.Line.Length + " paraLen=" + target.Paragraph.Length);
        }

        private static void FillTargetFallbacks(HoverTarget target)
        {
            if (target.Word.Length == 0) target.Word = "";
            if (target.Line.Length == 0 && target.Word.Length > 0) target.Line = target.Word;
            if (target.Paragraph.Length == 0 && target.Line.Length > 0) target.Paragraph = target.Line;
        }

        private void PositionPill(DrawingPoint anchor)
        {
            DrawingRectangle area = Screen.FromPoint(anchor).WorkingArea;
            int margin = Theme.S(6);
            int x = anchor.X + Theme.S(14);
            int y = anchor.Y + Theme.S(16);
            if (x + _pill.Width > area.Right - margin) x = anchor.X - _pill.Width - Theme.S(10);
            if (y + _pill.Height > area.Bottom - margin) y = anchor.Y - _pill.Height - Theme.S(10);
            if (x < area.Left + margin) x = area.Left + margin;
            if (y < area.Top + margin) y = area.Top + margin;
            _pill.Location = new DrawingPoint(x, y);
        }

        private void ShowPill(string mode, DrawingPoint anchor)
        {
            _pillMode = mode;
            _pillAnchor = anchor;
            PositionPill(anchor);
            _pillHideTimer.Stop();
            if (!_pill.Visible) _pill.Show();
            _pill.BringToFront();
            if (mode == "selection")
            {
                _pillHideTimer.Interval = 6000;
                _pillHideTimer.Start();
            }
        }

        private void HidePill()
        {
            _pillHideTimer.Stop();
            if (_pill.Visible) _pill.Hide();
            _pillMode = "";
        }

        private void OnPillHideTick(object sender, EventArgs e)
        {
            _pillHideTimer.Stop();
            if (_pill.Visible && !_pill.Bounds.Contains(Cursor.Position)) HidePill();
        }

        private static readonly HashSet<string> ClipboardAllowedApps = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "msedge", "chrome", "firefox", "winword", "notepad", "notepad++", "wps", "wordpad"
        };

        private bool IsClipboardFallbackAllowed()
        {
            try
            {
                IntPtr fg = NativeMethods.GetForegroundWindow();
                uint pid;
                NativeMethods.GetWindowThreadProcessId(fg, out pid);
                if ((int)pid == _myPid) return false;
                using (Process p = Process.GetProcessById((int)pid))
                {
                    return ClipboardAllowedApps.Contains(p.ProcessName);
                }
            }
            catch
            {
                return false;
            }
        }

        private string ClipboardCopySelection()
        {
            if (!IsClipboardFallbackAllowed()) return "";
            IDataObject oldData = null;
            string oldText = null;
            try
            {
                oldData = Clipboard.GetDataObject();
                if (Clipboard.ContainsText()) oldText = Clipboard.GetText();
            }
            catch
            {
            }
            string result = "";
            try
            {
                int before = NativeMethods.GetClipboardSequenceNumber();
                NativeMethods.keybd_event((byte)NativeMethods.VK_CONTROL, 0, 0, UIntPtr.Zero);
                NativeMethods.keybd_event((byte)NativeMethods.VK_C, 0, 0, UIntPtr.Zero);
                NativeMethods.keybd_event((byte)NativeMethods.VK_C, 0, 2, UIntPtr.Zero);
                NativeMethods.keybd_event((byte)NativeMethods.VK_CONTROL, 0, 2, UIntPtr.Zero);
                for (int i = 0; i < 15; i++)
                {
                    Thread.Sleep(20);
                    if (NativeMethods.GetClipboardSequenceNumber() != before)
                    {
                        try
                        {
                            if (Clipboard.ContainsText()) result = Clipboard.GetText() ?? "";
                        }
                        catch
                        {
                        }
                        if (result.Length > 0) break;
                    }
                }
            }
            catch (Exception ex)
            {
                Log.Error("clipboard copy", ex);
            }
            finally
            {
                try
                {
                    if (oldData != null) Clipboard.SetDataObject(oldData, true);
                    else if (oldText != null) Clipboard.SetText(oldText);
                }
                catch (Exception ex)
                {
                    try
                    {
                        if (oldText != null) Clipboard.SetText(oldText);
                    }
                    catch
                    {
                    }
                    Log.Error("restore clipboard", ex);
                }
            }
            return result;
        }

        private async void StartSelectionCapture(DrawingPoint pt, int delayMs, bool rightClick)
        {
            int ver = ++_selectionVersion;
            try
            {
                if (delayMs > 0)
                {
                    await Task.Delay(delayMs);
                    if (ver != _selectionVersion || _paused) return;
                }
                string text = "";
                try
                {
                    DrawingPoint p = pt;
                    text = await Task.Run(() => TextExtractor.GetSelectedText(p));
                }
                catch (Exception ex)
                {
                    Log.Error("capture selection", ex);
                }
                if (ver != _selectionVersion || _paused) return;
                if (rightClick && !_cfg.rightClickPillEnabled) return;
                if (!rightClick && !_cfg.selectionPillEnabled) return;
                if (_popup != null && _popup.Visible) return;
                if (!rightClick && string.IsNullOrWhiteSpace(text))
                {
                    // UIA does not expose every browser page or Office document; fall back to
                    // Ctrl+C for well-known text applications and put the old clipboard back.
                    // Right-click never falls back here: a plain right-click without a selection
                    // must stay instant rather than waiting for the clipboard to change.
                    text = ClipboardCopySelection();
                    if (text.Length > 0) Log.Info("selection captured by clipboard fallback");
                }
                text = Language.CleanText(text, 1200);
                if (!Language.HasTranslatable(text))
                {
                    Log.Info("selection capture: empty (right=" + rightClick + ")");
                    return;
                }
                Log.Info("selection captured right=" + rightClick + " len=" + text.Length + " text=[" + Language.CleanText(text, 80) + "]");
                HidePill();
                _selectionText = text;
                ShowPill("selection", pt);
            }
            catch (Exception ex)
            {
                Log.Error("StartSelectionCapture", ex);
            }
        }

        private async void StartHotkeyCapture()
        {
            int ver = ++_selectionVersion;
            DrawingPoint pt = Cursor.Position;
            string text = "";
            try
            {
                text = await Task.Run(() => TextExtractor.GetSelectedText(pt));
            }
            catch (Exception ex)
            {
                Log.Error("hotkey capture", ex);
            }
            if (ver != _selectionVersion || _paused) return;
            if (string.IsNullOrWhiteSpace(text))
            {
                text = ClipboardCopySelection();
                if (text.Length > 0) Log.Info("Alt+T captured by clipboard fallback");
            }
            text = Language.CleanText(text, 1200);
            if (!Language.HasTranslatable(text))
            {
                Log.Info("Alt+T: no selected text");
                return;
            }
            HideAll();
            Log.Info("Alt+T captured len=" + text.Length);
            OpenSelectionPopup(text, pt);
        }

        private void OnPillClick()
        {
            try
            {
                string mode = _pillMode;
                HoverTarget hover = _currentHover;
                string selection = _selectionText;
                DrawingPoint anchor = _pillAnchor;
                HidePill();
                if (mode == "hover" && hover != null)
                {
                    OpenHoverPopup(hover, anchor);
                }
                else if (mode == "selection" && !string.IsNullOrEmpty(selection))
                {
                    OpenSelectionPopup(selection, anchor);
                }
            }
            catch (Exception ex)
            {
                Log.Error("OnPillClick", ex);
            }
        }

        private void OpenHoverPopup(HoverTarget hover, DrawingPoint anchor)
        {
            HidePopup();
            _hoverTriggered = true;
            TranslationForm form = new TranslationForm(_cfg, true, hover, null, "Autodetect", "zh-CN", anchor);
            form.FormClosed += delegate
            {
                if (_popup == form) _popup = null;
                _hoverTriggered = true;
                _hoverAnchorStart = DateTime.UtcNow;
            };
            _popup = form;
            form.Show();
            Log.Info("hover popup opened; bounds=" + form.Bounds);
        }

        private void OpenSelectionPopup(string text, DrawingPoint anchor)
        {
            HidePopup();
            _hoverTriggered = true;
            bool zh = Language.LooksChinese(text);
            string from = zh ? "zh-CN" : "Autodetect";
            string to = zh ? "en-GB" : "zh-CN";
            TranslationForm form = new TranslationForm(_cfg, false, null, text, from, to, anchor);
            form.FormClosed += delegate
            {
                if (_popup == form) _popup = null;
                _hoverTriggered = true;
                _hoverAnchorStart = DateTime.UtcNow;
            };
            _popup = form;
            form.Show();
            Log.Info("selection popup opened; bounds=" + form.Bounds + "; pair=" + from + "|" + to);
        }

        private void HidePopup()
        {
            if (_popup != null)
            {
                TranslationForm p = _popup;
                _popup = null;
                try { p.Close(); } catch { }
                try { p.Dispose(); } catch { }
            }
        }

        private void HideAll()
        {
            HidePopup();
            HidePill();
            _selectionVersion++;
            _hoverVersion++;
            _hoverTriggered = true;
            _hoverAnchorStart = DateTime.UtcNow;
        }

        private void ExitApplication()
        {
            if (_exiting) return;
            _exiting = true;
            Log.Info("exit requested");
            _hoverTimer.Stop();
            _pillHideTimer.Stop();
            HideAll();
            if (_mouseHook != null) { try { _mouseHook.Dispose(); } catch { } _mouseHook = null; }
            if (_keyHook != null) { try { _keyHook.Dispose(); } catch { } _keyHook = null; }
            try
            {
                if (_popup != null) { _popup.Close(); _popup.Dispose(); _popup = null; }
                if (_pill != null) { _pill.Close(); _pill.Dispose(); }
                if (_tray != null) { _tray.Visible = false; _tray.Dispose(); }
            }
            catch (Exception ex)
            {
                Log.Error("cleanup", ex);
            }
            TranslationService.Shutdown();
            ExitThread();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _hoverTimer.Dispose();
                _pillHideTimer.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
