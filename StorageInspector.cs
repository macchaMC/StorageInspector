using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.VisualBasic.FileIO;

namespace StorageInspector
{
    public enum ThemeColor { Cyan = 0, Amber = 1, Emerald = 2, Rose = 3 }

    public class ThemePalette
    {
        public Color Edge;
        public Color Base;
        public static ThemePalette Get(ThemeColor t)
        {
            switch (t)
            {
                case ThemeColor.Amber:   return new ThemePalette { Edge = Color.FromArgb(255, 215, 100), Base = Color.FromArgb(245, 135, 20) };
                case ThemeColor.Emerald: return new ThemePalette { Edge = Color.FromArgb(140, 255, 180), Base = Color.FromArgb(16, 210, 110) };
                case ThemeColor.Rose:    return new ThemePalette { Edge = Color.FromArgb(255, 155, 210), Base = Color.FromArgb(244, 55, 135) };
                default:                 return new ThemePalette { Edge = Color.FromArgb(150, 245, 255), Base = Color.FromArgb(14, 185, 245) };
            }
        }
    }

    public class AppConfig
    {
        public ThemeColor Theme = ThemeColor.Cyan;
        public string LastRoot = "";
        public int MinLargeFileMB = 100;
        public List<string> RecentPaths = new List<string>();
    }
    public class CleanTargetItem
    {
        public string Category;
        public string Name;
        public string FullPath;
        public long SizeBytes;
        public int FileCount;
        public bool IsDirectory;
        public bool Checked;
    }

    public class FileRecord
    {
        public string FullPath;
        public string Name;
        public long SizeBytes;
        public DateTime LastWrite;
    }

    public class DuplicateItem
    {
        public int GroupId;
        public string Name;
        public string FullPath;
        public long SizeBytes;
        public DateTime LastWrite;
        public bool IsOriginal;
        public bool Checked;
    }

    public class DirNode
    {
        public string Name;
        public string FullPath;
        public DirNode Parent;
        public long SelfSize;
        public long TotalSize;
        public int SelfFileCount;
        public int FileCount;
        public DateTime LatestWrite = DateTime.MinValue;
        public Dictionary<string, DirNode> Children = new Dictionary<string, DirNode>(StringComparer.OrdinalIgnoreCase);
    }

    public class ScanResult
    {
        public string RootPath;
        public long TotalBytes;
        public long TotalFiles;
        public long TotalDirs;
        public long CacheBytes;
        public long MediaBytes;
        public long ArchiveBytes;
        public double ElapsedSec;
        public DirNode RootNode;
        public List<CleanTargetItem> CleanItems = new List<CleanTargetItem>();
        public List<FileRecord> LargeFiles = new List<FileRecord>();
        public List<DuplicateItem> Duplicates = new List<DuplicateItem>();
    }
    internal static class ModernFolderPicker
    {
        [ComImport, Guid("DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7")]
        private class FileOpenDialogRCW { }

        [ComImport, Guid("42f85136-db7e-439c-85f1-e4075d135fc8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IFileOpenDialog
        {
            [PreserveSig] int Show(IntPtr parent);
            void SetFileTypes(uint cFileTypes, IntPtr rgFilterSpec);
            void SetFileTypeIndex(uint iFileType);
            void GetFileTypeIndex(out uint piFileType);
            void Advise(IntPtr pfde, out uint pdwCookie);
            void Unadvise(uint dwCookie);
            void SetOptions(uint fos);
            void GetOptions(out uint pfos);
            void SetDefaultFolder(IShellItem psi);
            void SetFolder(IShellItem psi);
            void GetFolder(out IShellItem ppsi);
            void GetCurrentSelection(out IShellItem ppsi);
            void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string pszName);
            void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string pszName);
            void SetTitle([MarshalAs(UnmanagedType.LPWStr)] string pszTitle);
            void SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string pszText);
            void SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string pszLabel);
            void GetResult(out IShellItem ppsi);
            void AddPlace(IShellItem psi, int alignment);
            void SetDefaultExtension([MarshalAs(UnmanagedType.LPWStr)] string pszDefaultExtension);
            void Close(int hr);
            void SetClientGuid(ref Guid guid);
            void ClearClientData();
            void SetFilter(IntPtr pFilter);
        }

        [ComImport, Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IShellItem
        {
            void BindToHandler(IntPtr pbc, ref Guid bhid, ref Guid riid, out IntPtr ppv);
            void GetParent(out IShellItem ppsi);
            void GetDisplayName(uint sigdnName, [MarshalAs(UnmanagedType.LPWStr)] out string ppszName);
            void GetAttributes(uint sfgaoMask, out uint psfgaoAttribs);
            void Compare(IShellItem psi, uint hint, out int piOrder);
        }

        public static string ShowDialog(IntPtr owner, string title)
        {
            var dlg = (IFileOpenDialog)new FileOpenDialogRCW();
            try
            {
                uint opts;
                dlg.GetOptions(out opts);
                dlg.SetOptions(opts | 0x00000020 | 0x00000040);
                dlg.SetTitle(title);
                if (dlg.Show(owner) == 0)
                {
                    IShellItem item;
                    dlg.GetResult(out item);
                    if (item != null)
                    {
                        string path;
                        item.GetDisplayName(0x80058000, out path);
                        Marshal.ReleaseComObject(item);
                        return path;
                    }
                }
            }
            catch { }
            finally { Marshal.ReleaseComObject(dlg); }
            return null;
        }
    }
    internal static class AppIconBuilder
    {
        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool DestroyIcon(IntPtr hIcon);

        public static Icon CreateModernIcon(ThemePalette pal)
        {
            using (var bmp = new Bitmap(128, 128, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.Clear(Color.Transparent);

                // ベースプレート（角丸スクワークル＋深層グラデーション）
                var outer = new Rectangle(8, 8, 112, 112);
                using (var bgPath = AccentButton.CreateRoundRect(outer, 28))
                using (var bgBr = new LinearGradientBrush(outer, Color.FromArgb(44, 49, 62), Color.FromArgb(18, 20, 26), 55f))
                using (var glowPen = new Pen(Color.FromArgb(90, pal.Base), 5f))
                using (var edgePen = new Pen(pal.Edge, 3.2f))
                {
                    g.FillPath(bgBr, bgPath);
                    g.DrawPath(glowPen, bgPath);
                    g.DrawPath(edgePen, bgPath);
                }

                // インナーガラスパネル
                using (var inPath = AccentButton.CreateRoundRect(new Rectangle(16, 16, 96, 96), 22))
                using (var inPen = new Pen(Color.FromArgb(45, 255, 255, 255), 1.5f))
                    g.DrawPath(inPen, inPath);

                // ドーナツリング型ストレージ解析ゲージ
                var ringRect = new Rectangle(30, 30, 68, 68);
                using (var trackPen = new Pen(Color.FromArgb(52, 58, 72), 11f))
                    g.DrawEllipse(trackPen, ringRect);

                using (var arcPen = new Pen(pal.Base, 11f))
                {
                    arcPen.StartCap = LineCap.Round; arcPen.EndCap = LineCap.Round;
                    g.DrawArc(arcPen, ringRect, -90f, 245f);
                }
                using (var hiPen = new Pen(pal.Edge, 4.5f))
                {
                    hiPen.StartCap = LineCap.Round; hiPen.EndCap = LineCap.Round;
                    g.DrawArc(hiPen, ringRect, -86f, 235f);
                }

                // 中央コア（ストレージプラッタ＆解析アクセント）
                using (var coreBr = new SolidBrush(Color.FromArgb(26, 29, 36)))
                    g.FillEllipse(coreBr, 46, 46, 36, 36);
                using (var dotBr = new SolidBrush(pal.Edge))
                    g.FillEllipse(dotBr, 57, 57, 14, 14);

                IntPtr hIcon = bmp.GetHicon();
                try { using (var tmp = Icon.FromHandle(hIcon)) return (Icon)tmp.Clone(); }
                finally { DestroyIcon(hIcon); }
            }
        }
    }
    internal static class Native
    {
        [DllImport("user32.dll")] public static extern bool SetProcessDpiAwarenessContext(IntPtr value);
        [DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);
        [DllImport("psapi.dll")] public static extern bool EmptyWorkingSet(IntPtr hProcess);
        [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)] public static extern int StrCmpLogicalW(string x, string y);

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        public struct WIN32_FIND_DATA
        {
            public uint dwFileAttributes;
            public System.Runtime.InteropServices.ComTypes.FILETIME ftCreationTime, ftLastAccessTime, ftLastWriteTime;
            public uint nFileSizeHigh, nFileSizeLow, dwReserved0, dwReserved1;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string cFileName;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 14)] public string cAlternateFileName;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern IntPtr FindFirstFileEx(string lpFileName, int fInfoLevelId, out WIN32_FIND_DATA lpFindFileData, int fSearchOp, IntPtr lpSearchFilter, int dwAdditionalFlags);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        public static extern bool FindNextFile(IntPtr hFindFile, out WIN32_FIND_DATA lpFindFileData);
        [DllImport("kernel32.dll", SetLastError = true)]
        public static extern bool FindClose(IntPtr hFindFile);

        public static void ApplyDarkWindow(IntPtr hwnd, Color edgeColor)
        {
            int dark = 1;
            DwmSetWindowAttribute(hwnd, 20, ref dark, 4);
            DwmSetWindowAttribute(hwnd, 19, ref dark, 4);
            int cap = (28) | (30 << 8) | (35 << 16);
            int txt = (235) | (238 << 8) | (245 << 16);
            int brd = (edgeColor.R) | (edgeColor.G << 8) | (edgeColor.B << 16);
            DwmSetWindowAttribute(hwnd, 35, ref cap, 4);
            DwmSetWindowAttribute(hwnd, 36, ref txt, 4);
            DwmSetWindowAttribute(hwnd, 34, ref brd, 4);
        }
    }
    internal static class NtfsHardLinkHelper
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct BY_HANDLE_FILE_INFORMATION
        {
            public uint dwFileAttributes;
            public System.Runtime.InteropServices.ComTypes.FILETIME ftCreationTime, ftLastAccessTime, ftLastWriteTime;
            public uint dwVolumeSerialNumber, nFileSizeHigh, nFileSizeLow, nNumberOfLinks, nFileIndexHigh, nFileIndexLow;
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr CreateFile(string lpFileName, uint dwDesiredAccess, uint dwShareMode, IntPtr lpSecurityAttributes, uint dwCreationDisposition, uint dwFlagsAndAttributes, IntPtr hTemplateFile);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GetFileInformationByHandle(IntPtr hFile, out BY_HANDLE_FILE_INFORMATION lpFileInformation);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool CloseHandle(IntPtr hObject);

        public static string GetNtfsFileIdentity(string path)
        {
            IntPtr h = CreateFile(path, 0, 7, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero);
            if (h == new IntPtr(-1)) return null;
            try
            {
                BY_HANDLE_FILE_INFORMATION info;
                if (GetFileInformationByHandle(h, out info) && info.nNumberOfLinks > 1)
                    return string.Format("{0:X8}:{1:X8}{2:X8}", info.dwVolumeSerialNumber, info.nFileIndexHigh, info.nFileIndexLow);
            }
            finally { CloseHandle(h); }
            return null;
        }
    }
    static class Program
    {
        public static string CfgPath { get { return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "StorageInspector.cfg"); } }

        [STAThread]
        static void Main()
        {
            try { Native.SetProcessDpiAwarenessContext(new IntPtr(-4)); } catch { }
            int curPid = Process.GetCurrentProcess().Id;
            foreach (var p in Process.GetProcessesByName(Process.GetCurrentProcess().ProcessName))
            {
                if (p.Id != curPid) { try { p.Kill(); p.WaitForExit(1500); } catch { } }
                p.Dispose();
            }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
        }

        public static AppConfig LoadConfig()
        {
            var cfg = new AppConfig();
            try
            {
                if (!File.Exists(CfgPath)) { SaveConfig(cfg); return cfg; }
                foreach (string line in File.ReadAllLines(CfgPath, Encoding.UTF8))
                {
                    int idx = line.IndexOf('=');
                    if (idx <= 0) continue;
                    string k = line.Substring(0, idx).Trim(), v = line.Substring(idx + 1).Trim();
                    int iv;
                    if (k == "Theme" && int.TryParse(v, out iv) && iv >= 0 && iv <= 3) cfg.Theme = (ThemeColor)iv;
                    else if (k == "LastRoot") cfg.LastRoot = v;
                    else if (k == "MinLargeFileMB" && int.TryParse(v, out iv) && iv >= 10) cfg.MinLargeFileMB = iv;
                    else if (k == "History" && !string.IsNullOrEmpty(v)) cfg.RecentPaths = v.Split('|').Where(x => !string.IsNullOrEmpty(x)).Distinct(StringComparer.OrdinalIgnoreCase).Take(5).ToList();
                }
            }
            catch { }
            return cfg;
        }

        public static void SaveConfig(AppConfig cfg)
        {
            try
            {
                string hist = string.Join("|", (cfg.RecentPaths ?? new List<string>()).Where(x => !string.IsNullOrEmpty(x)).Distinct(StringComparer.OrdinalIgnoreCase).Take(5));
                File.WriteAllLines(CfgPath, new[]
                {
                    "Theme=" + (int)cfg.Theme,
                    "LastRoot=" + (cfg.LastRoot ?? ""),
                    "MinLargeFileMB=" + cfg.MinLargeFileMB,
                    "History=" + hist
                }, Encoding.UTF8);
            }
            catch { }
        }

        public static string FormatSize(long bytes)
        {
            string[] u = { "B", "KB", "MB", "GB", "TB" };
            double val = bytes;
            int idx = 0;
            while (val >= 1024.0 && idx < u.Length - 1) { val /= 1024.0; idx++; }
            return idx == 0 ? string.Format("{0} B", bytes) : string.Format("{0:F2} {1}", val, u[idx]);
        }

        public static void TrimMemory()
        {
            try { GC.Collect(); GC.WaitForPendingFinalizers(); Native.EmptyWorkingSet(Process.GetCurrentProcess().Handle); } catch { }
        }
    }
    public static class StorageScanner
    {
        static readonly HashSet<string> SysSkipFull = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            Environment.GetFolderPath(Environment.SpecialFolder.Windows).TrimEnd('\\'),
            Path.Combine(Path.GetPathRoot(Environment.SystemDirectory), "$Recycle.Bin"),
            Path.Combine(Path.GetPathRoot(Environment.SystemDirectory), "System Volume Information"),
            Path.Combine(Path.GetPathRoot(Environment.SystemDirectory), "Recovery")
        };

        static readonly Dictionary<string, string> DevCacheDirs = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "node_modules", "Node.js 依存パッケージ" }, { "npm-cache", "npm キャッシュ" }, { "NuGet", "NuGet パッケージ" },
            { "pip", "Python pip キャッシュ" }, { ".vs", "VS 内部キャッシュ" }, { "obj", "ビルド中間生成物" },
            { "bin", "ビルド出力物" }, { "ShaderCache", "GPU シェーダー" }, { "GPUCache", "GPU 描画キャッシュ" },
            { "Code Cache", "ブラウザ・アプリキャッシュ" }, { "Cache", "一般キャッシュ" }, { "Crashpad", "クラッシュダンプ" }, { "Temp", "一時作業フォルダ" }
        };

        static readonly HashSet<string> TempJunkExts = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".tmp", ".temp", ".dmp", ".bak", ".old", ".etl", ".log" };
        static readonly HashSet<string> InstallerExts = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".msi", ".msix", ".cab", ".iso", ".exe" };
        static readonly HashSet<string> ProtectedDbExts = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".sqlite", ".sqlite3", ".db", ".mdf", ".ldf", ".accdb", ".pst" };
        static readonly string DownloadsDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads");
        static readonly string LocalAppDir = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);

        private static bool IsLikelyInstallerExe(string path, string fileName)
        {
            string low = fileName.ToLowerInvariant();
            if (low.Contains("setup") || low.Contains("install") || low.Contains("redist") || low.Contains("update") || low.Contains("bootstrap")) return true;
            try
            {
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    int len = (int)Math.Min(65536, fs.Length);
                    byte[] buf = new byte[len];
                    int read = fs.Read(buf, 0, len);
                    string head = Encoding.ASCII.GetString(buf, 0, read);
                    if (head.Contains("Inno Setup") || head.Contains("Nullsoft") || head.Contains("NSIS") || head.Contains("InstallShield") || head.Contains("WiX Toolset")) return true;
                }
            }
            catch { }
            return false;
        }

        static bool IsCloudOnly(uint attr) { return ((attr & 0x1000) != 0) || ((attr & 0x0400) != 0) || ((attr & 0x00040000) != 0) || ((attr & 0x00400000) != 0); }
        static DateTime ToDateTime(System.Runtime.InteropServices.ComTypes.FILETIME ft) { long h = (((long)ft.dwHighDateTime) << 32) | (uint)ft.dwLowDateTime; return h > 0 ? DateTime.FromFileTime(h) : DateTime.MinValue; }
        public static ScanResult Scan(string rootPath, long minLargeBytes, CancellationToken ct, Action<string, long, long> onProgress)
        {
            var sw = Stopwatch.StartNew();
            string cleanRoot = rootPath.TrimEnd('\\');
            if (cleanRoot.Length == 2 && cleanRoot[1] == ':') cleanRoot += "\\";
            var rootNode = new DirNode { Name = cleanRoot, FullPath = cleanRoot };
            var cleanList = new List<CleanTargetItem>();
            var largeList = new List<FileRecord>();
            var sizeBuckets = new Dictionary<long, List<FileRecord>>();
            var seenHardLinks = new HashSet<string>(StringComparer.Ordinal);
            long totalBytes = 0, totalFiles = 0, totalDirs = 0, cacheBytes = 0, mediaBytes = 0, archiveBytes = 0;

            var stack = new Stack<DirNode>();
            stack.Push(rootNode);
            var postOrder = new List<DirNode>();
            var swProg = Stopwatch.StartNew();

            while (stack.Count > 0 && !ct.IsCancellationRequested)
            {
                var node = stack.Pop();
                postOrder.Add(node);
                string dir = node.FullPath.TrimEnd('\\');
                if (SysSkipFull.Contains(dir)) continue;

                Native.WIN32_FIND_DATA fd;
                IntPtr hFind = Native.FindFirstFileEx(dir + "\\*", 1, out fd, 0, IntPtr.Zero, 2);
                if (hFind == new IntPtr(-1)) continue;
                try
                {
                    do
                    {
                        string name = fd.cFileName;
                        if (name == "." || name == ".." || (fd.dwFileAttributes & 0x0400) != 0) continue;
                        string childPath = dir + "\\" + name;
                        if ((fd.dwFileAttributes & 0x0010) != 0)
                        {
                            totalDirs++;
                            var childNode = new DirNode { Name = name, FullPath = childPath, Parent = node };
                            node.Children[name] = childNode;
                            stack.Push(childNode);
                            continue;
                        }
                        if (IsCloudOnly(fd.dwFileAttributes)) continue;
                        long size = (((long)fd.nFileSizeHigh) << 32) | fd.nFileSizeLow;
                        DateTime lw = ToDateTime(fd.ftLastWriteTime);
                        if (lw > node.LatestWrite) node.LatestWrite = lw;
                        node.SelfSize += size; node.SelfFileCount++; node.FileCount++;

                        bool isDupHardLink = false;
                        if (size >= 65536) { string hlId = NtfsHardLinkHelper.GetNtfsFileIdentity(childPath); if (hlId != null && !seenHardLinks.Add(hlId)) isDupHardLink = true; }
                        if (!isDupHardLink) totalBytes += size;
                        totalFiles++;
                        if ((totalFiles & 511) == 0 && swProg.ElapsedMilliseconds >= 80) { swProg.Restart(); if (onProgress != null) onProgress(dir, totalBytes, totalFiles); }

                        string ext = Path.GetExtension(name);
                        string extLow = ext.ToLowerInvariant();
                        if (!isDupHardLink)
                        {
                            if (extLow == ".mp4" || extLow == ".mkv" || extLow == ".avi" || extLow == ".mov" || extLow == ".wmv" || extLow == ".webm" || extLow == ".wav" || extLow == ".flac") mediaBytes += size;
                            else if (extLow == ".zip" || extLow == ".7z" || extLow == ".rar" || extLow == ".iso" || extLow == ".tar" || extLow == ".gz" || extLow == ".pak") archiveBytes += size;
                        }

                        var fRec = new FileRecord { FullPath = childPath, Name = name, SizeBytes = size, LastWrite = lw };
                        if (size >= minLargeBytes) largeList.Add(fRec);
                        if (!isDupHardLink && size >= 1024L * 1024) { List<FileRecord> sb; if (!sizeBuckets.TryGetValue(size, out sb)) { sb = new List<FileRecord>(); sizeBuckets[size] = sb; } sb.Add(fRec); }

                        if (!ProtectedDbExts.Contains(ext) && childPath.IndexOf("\\.git\\", StringComparison.OrdinalIgnoreCase) < 0)
                        {
                            double ageDays = lw > DateTime.MinValue ? (DateTime.Now - lw).TotalDays : 0;
                            if (size >= 1024 * 1024 && TempJunkExts.Contains(ext)) { cacheBytes += size; cleanList.Add(new CleanTargetItem { Category = "一時・ログ (" + ext + ")", Name = name, FullPath = childPath, SizeBytes = size, FileCount = 1, IsDirectory = false, Checked = (ageDays >= 3) }); }
                            else if (size >= 15L * 1024 * 1024 && InstallerExts.Contains(ext))
                            {
                                string parentDir = Path.GetDirectoryName(childPath) ?? "";
                                bool isDirectInDownloads = parentDir.Equals(DownloadsDir.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase);
                                if (extLow == ".exe" && (!isDirectInDownloads || !IsLikelyInstallerExe(childPath, name))) continue;
                                bool oldDl = isDirectInDownloads && ageDays >= 30;
                                cleanList.Add(new CleanTargetItem { Category = oldDl ? "放置インストーラー (30日超)" : "インストーラー (" + ext + ")", Name = name, FullPath = childPath, SizeBytes = size, FileCount = 1, IsDirectory = false, Checked = oldDl });
                            }
                        }
                    } while (Native.FindNextFile(hFind, out fd));
                }
                finally { Native.FindClose(hFind); }
                if (swProg.ElapsedMilliseconds >= 120) { swProg.Restart(); if (onProgress != null) onProgress(dir, totalBytes, totalFiles); }
            }
            int emptyAdded = 0;
            for (int i = postOrder.Count - 1; i >= 0; i--)
            {
                var n = postOrder[i];
                long sum = n.SelfSize; int fSum = n.FileCount; DateTime latest = n.LatestWrite;
                foreach (var c in n.Children.Values) { sum += c.TotalSize; fSum += c.FileCount; if (c.LatestWrite > latest) latest = c.LatestWrite; }
                n.TotalSize = sum; n.FileCount = fSum; n.LatestWrite = latest;

                if (n.Parent != null && n.TotalSize == 0 && n.FileCount == 0 && emptyAdded < 120)
                {
                    bool parentEmpty = (n.Parent.Parent != null && n.Parent.SelfSize == 0 && n.Parent.SelfFileCount == 0 && n.Parent.Children.Values.All(ch => ch.TotalSize == 0 && ch.FileCount == 0));
                    if (!parentEmpty && !SysSkipFull.Contains(n.FullPath)) { emptyAdded++; cleanList.Add(new CleanTargetItem { Category = "空フォルダの残骸", Name = n.Name + "  (" + n.Parent.Name + ")", FullPath = n.FullPath, SizeBytes = 0, FileCount = 0, IsDirectory = true, Checked = false }); }
                }

                string cat;
                if (n.Parent != null && n.TotalSize >= 5L * 1024 * 1024 && DevCacheDirs.TryGetValue(n.Name, out cat))
                {
                    if (n.FullPath.IndexOf("\\.git", StringComparison.OrdinalIgnoreCase) >= 0) continue;
                    bool parentAlreadyMatched = false; var p = n.Parent;
                    while (p != null) { if (DevCacheDirs.ContainsKey(p.Name)) { parentAlreadyMatched = true; break; } p = p.Parent; }
                    if (!parentAlreadyMatched)
                    {
                        cacheBytes += n.TotalSize;
                        bool isAppData = n.FullPath.StartsWith(LocalAppDir, StringComparison.OrdinalIgnoreCase);
                        double idleDays = n.Parent.LatestWrite > DateTime.MinValue ? (DateTime.Now - n.Parent.LatestWrite).TotalDays : 999;
                        bool dormant = idleDays >= 30.0;
                        string badge = isAppData ? "アプリ安全キャッシュ" : (dormant ? string.Format("{0} (休眠{1:F0}日)", cat, idleDays) : string.Format("{0} (稼働中)", cat));
                        cleanList.Add(new CleanTargetItem { Category = badge, Name = n.Name + "  (" + n.Parent.Name + ")", FullPath = n.FullPath, SizeBytes = n.TotalSize, FileCount = n.FileCount, IsDirectory = true, Checked = isAppData || (dormant && !n.Name.Equals("bin", StringComparison.OrdinalIgnoreCase)) });
                    }
                }
            }
            if (onProgress != null) onProgress("重複候補のSHA256ハッシュを照合中...", totalBytes, totalFiles); var dupList = FindDuplicatesFast(sizeBuckets, ct, p => { if (onProgress != null) onProgress(p, totalBytes, totalFiles); });
            cleanList.Sort((a, b) => { int c = b.SizeBytes.CompareTo(a.SizeBytes); return c != 0 ? c : Native.StrCmpLogicalW(a.Name, b.Name); });
            largeList.Sort((a, b) => { int c = b.SizeBytes.CompareTo(a.SizeBytes); return c != 0 ? c : Native.StrCmpLogicalW(a.Name, b.Name); });
            sw.Stop();
            return new ScanResult { RootPath = cleanRoot, TotalBytes = totalBytes, TotalFiles = totalFiles, TotalDirs = totalDirs, CacheBytes = cacheBytes, MediaBytes = mediaBytes, ArchiveBytes = archiveBytes, ElapsedSec = Math.Round(sw.Elapsed.TotalSeconds, 2), RootNode = rootNode, CleanItems = cleanList, LargeFiles = largeList, Duplicates = dupList };
        }

        private static List<DuplicateItem> FindDuplicatesFast(Dictionary<long, List<FileRecord>> sizeBuckets, CancellationToken ct, Action<string> onStatus = null)
        {
            var result = new List<DuplicateItem>();
            int groupId = 1;
            foreach (var kv in sizeBuckets.Where(kv => kv.Value.Count >= 2).OrderByDescending(kv => kv.Key).Take(400))
            {
                if (ct.IsCancellationRequested || result.Count >= 600) break; if (onStatus != null && (groupId & 3) == 0) onStatus(string.Format("重複ファイル照合中 (グループ #{0} / 検出 {1}件)...", groupId, result.Count));
                var partialBag = new ConcurrentBag<KeyValuePair<string, FileRecord>>();
                Parallel.ForEach(kv.Value, new ParallelOptions { MaxDegreeOfParallelism = 6 }, f =>
                {
                    if (!ct.IsCancellationRequested) { string ph = ComputeHash(f.FullPath, true); if (ph != null) partialBag.Add(new KeyValuePair<string, FileRecord>(ph, f)); }
                });
                var partialMap = new Dictionary<string, List<FileRecord>>();
                foreach (var item in partialBag) { List<FileRecord> pl; if (!partialMap.TryGetValue(item.Key, out pl)) { pl = new List<FileRecord>(); partialMap[item.Key] = pl; } pl.Add(item.Value); }

                foreach (var pkv in partialMap.Where(x => x.Value.Count >= 2))
                {
                    var fullBag = new ConcurrentBag<KeyValuePair<string, FileRecord>>();
                    Parallel.ForEach(pkv.Value, new ParallelOptions { MaxDegreeOfParallelism = 6 }, f =>
                    {
                        if (!ct.IsCancellationRequested) { string fh = ComputeHash(f.FullPath, false); if (fh != null) fullBag.Add(new KeyValuePair<string, FileRecord>(fh, f)); }
                    });
                    var fullMap = new Dictionary<string, List<FileRecord>>();
                    foreach (var item in fullBag) { List<FileRecord> fl; if (!fullMap.TryGetValue(item.Key, out fl)) { fl = new List<FileRecord>(); fullMap[item.Key] = fl; } fl.Add(item.Value); }

                    foreach (var fkv in fullMap.Where(x => x.Value.Count >= 2))
                    {
                        var ordered = fkv.Value.OrderBy(x => x.LastWrite).ThenBy(x => x.FullPath.Length).ToList();
                        for (int i = 0; i < ordered.Count; i++)
                            result.Add(new DuplicateItem { GroupId = groupId, Name = ordered[i].Name, FullPath = ordered[i].FullPath, SizeBytes = ordered[i].SizeBytes, LastWrite = ordered[i].LastWrite, IsOriginal = (i == 0), Checked = (i > 0) });
                        groupId++;
                    }
                }
            }
            return result;
        }
        private static string ComputeHash(string path, bool partialOnly)
        {
            try { using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 65536)) using (var sha = SHA256.Create()) { if (partialOnly && fs.Length > 16384) { byte[] buf = new byte[8192]; int n1 = fs.Read(buf, 0, 4096); fs.Seek(-4096, SeekOrigin.End); int n2 = fs.Read(buf, n1, 4096); return BitConverter.ToString(sha.ComputeHash(buf, 0, n1 + n2)); } return BitConverter.ToString(sha.ComputeHash(fs)); } } catch { return null; }
        }
    }

    public class DarkColorTable : ProfessionalColorTable
    {
        public override Color ToolStripDropDownBackground { get { return Color.FromArgb(28, 30, 35); } }
        public override Color MenuBorder { get { return Color.FromArgb(60, 62, 68); } }
        public override Color MenuItemBorder { get { return Color.FromArgb(55, 55, 62); } }
        public override Color MenuItemSelected { get { return Color.FromArgb(55, 55, 62); } }
        public override Color ImageMarginGradientBegin { get { return Color.FromArgb(28, 30, 35); } }
        public override Color ImageMarginGradientMiddle { get { return Color.FromArgb(28, 30, 35); } }
        public override Color ImageMarginGradientEnd { get { return Color.FromArgb(28, 30, 35); } }
    }

    public class DarkComboBox : Control
    {
        public List<string> Items = new List<string>();
        public int SelectedIndex = -1;
        public Color AccentColor = Color.FromArgb(14, 185, 245);
        public Color EdgeColor = Color.FromArgb(150, 245, 255);
        public event EventHandler SelectedIndexChanged;
        private bool _hover = false;

        public DarkComboBox()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Cursor = Cursors.Hand;
            Font = new Font("Yu Gothic UI", 9.5f);
            Size = new Size(340, 30);
        }

        public string SelectedItem
        {
            get { return (SelectedIndex >= 0 && SelectedIndex < Items.Count) ? Items[SelectedIndex] : null; }
            set { int idx = Items.IndexOf(value); if (idx != SelectedIndex) { SelectedIndex = idx; Invalidate(); if (SelectedIndexChanged != null) SelectedIndexChanged(this, EventArgs.Empty); } }
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left && Items.Count > 0)
            {
                var menu = new ContextMenuStrip { Renderer = new ToolStripProfessionalRenderer(new DarkColorTable()), ForeColor = Color.FromArgb(235, 238, 245), ShowImageMargin = false };
                for (int i = 0; i < Items.Count; i++)
                {
                    int idx = i;
                    var mi = new ToolStripMenuItem(Items[i]) { ForeColor = (idx == SelectedIndex) ? EdgeColor : Color.FromArgb(235, 238, 245) };
                    mi.Click += (s, ev) => { SelectedIndex = idx; Invalidate(); if (SelectedIndexChanged != null) SelectedIndexChanged(this, EventArgs.Empty); };
                    menu.Items.Add(mi);
                }
                menu.Show(this, new Point(0, Height + 2));
            }
            base.OnMouseDown(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : Color.FromArgb(28, 30, 35));
            using (var path = AccentButton.CreateRoundRect(new Rectangle(1, 1, Width - 3, Height - 3), 6))
            using (var br = new SolidBrush(Color.FromArgb(36, 39, 46)))
            using (var pen = new Pen(_hover ? AccentColor : Color.FromArgb(62, 65, 74), 1.2f))
            {
                g.FillPath(br, path);
                g.DrawPath(pen, path);
            }
            TextRenderer.DrawText(g, SelectedItem ?? "解析対象を選択...", Font, new Rectangle(10, 0, Width - 36, Height), Color.FromArgb(235, 238, 245), TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.PathEllipsis);
            int cx = Width - 16, cy = Height / 2;
            using (var penArrow = new Pen(_hover ? EdgeColor : Color.FromArgb(175, 182, 195), 1.8f))
            {
                penArrow.StartCap = LineCap.Round; penArrow.EndCap = LineCap.Round;
                g.DrawLines(penArrow, new[] { new Point(cx - 4, cy - 2), new Point(cx, cy + 2), new Point(cx + 4, cy - 2) });
            }
        }
    }

    public class DarkTextBox : Control
    {
        private TextBox _inner;
        public Color AccentColor = Color.FromArgb(14, 185, 245);
        public string Placeholder = "ファイル名・パス・拡張子で絞り込み...";
        public event EventHandler InputChanged;

        public DarkTextBox()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Size = new Size(260, 28);
            _inner = new TextBox { BorderStyle = BorderStyle.None, BackColor = Color.FromArgb(36, 39, 46), ForeColor = Color.FromArgb(235, 238, 245), Font = new Font("Yu Gothic UI", 9.0f), Location = new Point(9, 6), Width = Width - 18 };
            _inner.TextChanged += (s, e) => { Invalidate(); if (InputChanged != null) InputChanged(this, EventArgs.Empty); };
            _inner.GotFocus += (s, e) => Invalidate();
            _inner.LostFocus += (s, e) => Invalidate();
            Controls.Add(_inner);
        }

        public string QueryText { get { return _inner.Text; } set { _inner.Text = value; } }
        protected override void OnResize(EventArgs e) { base.OnResize(e); if (_inner != null) _inner.Width = Math.Max(20, Width - 18); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : Color.FromArgb(24, 26, 31));
            using (var path = AccentButton.CreateRoundRect(new Rectangle(1, 1, Width - 3, Height - 3), 6))
            using (var br = new SolidBrush(Color.FromArgb(36, 39, 46)))
            using (var pen = new Pen(_inner.Focused ? AccentColor : Color.FromArgb(62, 65, 74), 1.2f))
            {
                g.FillPath(br, path);
                g.DrawPath(pen, path);
            }
            if (string.IsNullOrEmpty(_inner.Text) && !_inner.Focused)
                TextRenderer.DrawText(g, Placeholder, _inner.Font, new Rectangle(9, 0, Width - 18, Height), Color.FromArgb(120, 128, 140), TextFormatFlags.VerticalCenter | TextFormatFlags.Left);
        }
    }
    public class AccentButton : Control
    {
        public Color AccentColor = Color.FromArgb(14, 185, 245);
        public Color EdgeColor = Color.FromArgb(150, 245, 255);
        public bool IsPrimary = false;
        private bool _hover = false, _down = false;

        public AccentButton()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Cursor = Cursors.Hand;
            Font = new Font("Yu Gothic UI", 9.5f, FontStyle.Bold);
            Size = new Size(120, 30);
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; _down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { if (e.Button == MouseButtons.Left) { _down = true; Invalidate(); } base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { _down = false; Invalidate(); base.OnMouseUp(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Parent != null ? Parent.BackColor : Color.FromArgb(28, 30, 35));
            var rect = new Rectangle(1, 1, Width - 3, Height - 3);
            using (var path = CreateRoundRect(rect, 6))
            {
                Color bg = IsPrimary
                    ? (_down ? ControlPaint.Dark(AccentColor, 0.2f) : (_hover ? ControlPaint.Light(AccentColor, 0.1f) : AccentColor))
                    : (_down ? Color.FromArgb(45, 48, 56) : (_hover ? Color.FromArgb(55, 58, 68) : Color.FromArgb(38, 41, 48)));
                using (var br = new SolidBrush(bg)) g.FillPath(br, path);
                using (var pen = new Pen(IsPrimary ? EdgeColor : (_hover ? AccentColor : Color.FromArgb(65, 68, 76)), 1.2f)) g.DrawPath(pen, path);
            }
            Color fg = !Enabled ? Color.FromArgb(110, 115, 125) : (IsPrimary ? Color.FromArgb(18, 20, 24) : Color.FromArgb(235, 238, 245));
            TextRenderer.DrawText(g, Text, Font, rect, fg, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        }

        public static GraphicsPath CreateRoundRect(Rectangle r, int radius)
        {
            int d = radius * 2;
            var path = new GraphicsPath();
            if (d <= 0 || r.Width <= d || r.Height <= d) { path.AddRectangle(r); return path; }
            path.AddArc(r.X, r.Y, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }

    public class AccentProgressBar : Control
    {
        public Color AccentColor = Color.FromArgb(14, 185, 245);
        public Color EdgeColor = Color.FromArgb(150, 245, 255);
        private bool _active = false;
        private int _phase = 0;
        private double _percent = 0.0;
        private System.Windows.Forms.Timer _timer;

        public AccentProgressBar()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Height = 12;
            _timer = new System.Windows.Forms.Timer { Interval = 25 };
            _timer.Tick += (s, e) => { _phase = (_phase + 18) % Math.Max(1, Width + 220); Invalidate(); };
        }

        public void SetRunning(bool running) { _active = running; if (running) { _percent = 0.0; _timer.Start(); } else _timer.Stop(); Invalidate(); }
        public void SetProgress(double pct) { _percent = Math.Max(0.0, Math.Min(100.0, pct)); Invalidate(); }
        protected override void Dispose(bool disposing) { if (disposing && _timer != null) { _timer.Stop(); _timer.Dispose(); } base.Dispose(disposing); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Color.FromArgb(22, 24, 28));
            if (_active)
            {
                int barW = Math.Max(140, Width / 3);
                var rect = new Rectangle(_phase - barW, 0, barW, 3);
                using (var br = new LinearGradientBrush(rect, Color.FromArgb(22, 24, 28), EdgeColor, 0f))
                {
                    var cb = new ColorBlend(3) { Colors = new[] { Color.FromArgb(22, 24, 28), AccentColor, EdgeColor }, Positions = new[] { 0f, 0.6f, 1f } };
                    br.InterpolationColors = cb;
                    g.FillRectangle(br, rect);
                }
            }
            var trackRect = new Rectangle(14, 5, Math.Max(40, Width - 28), 5);
            using (var trPath = AccentButton.CreateRoundRect(trackRect, 2))
            using (var trBr = new SolidBrush(Color.FromArgb(34, 37, 44))) g.FillPath(trBr, trPath);
            if (_percent > 0.05)
            {
                int fillW = Math.Max(6, (int)(trackRect.Width * (_percent / 100.0)));
                var fillRect = new Rectangle(trackRect.X, trackRect.Y, fillW, trackRect.Height);
                using (var fPath = AccentButton.CreateRoundRect(fillRect, 2))
                using (var fBr = new LinearGradientBrush(fillRect, AccentColor, EdgeColor, 0f)) g.FillPath(fBr, fPath);
            }
        }
    }
    public class CategorySummaryBar : Control
    {
        public Color AccentColor = Color.FromArgb(14, 185, 245);
        public Color EdgeColor = Color.FromArgb(150, 245, 255);
        private long _total, _cache, _media, _archive;
        private Font _fontLeg;

        public CategorySummaryBar()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Height = 36;
            _fontLeg = new Font("Yu Gothic UI", 8.2f, FontStyle.Bold);
        }

        public void SetData(long total, long cache, long media, long archive) { _total = Math.Max(0, total); _cache = Math.Max(0, cache); _media = Math.Max(0, media); _archive = Math.Max(0, archive); Invalidate(); }
        protected override void Dispose(bool disposing) { if (disposing && _fontLeg != null) _fontLeg.Dispose(); base.Dispose(disposing); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Color.FromArgb(24, 26, 31));
            var barRect = new Rectangle(14, 5, Math.Max(60, Width - 28), 10);
            using (var bgPath = AccentButton.CreateRoundRect(barRect, 4))
            using (var bgBr = new SolidBrush(Color.FromArgb(38, 41, 48))) g.FillPath(bgBr, bgPath);

            if (_total > 0)
            {
                long other = Math.Max(0, _total - Math.Min(_total, _cache + _media + _archive));
                var segs = new[]
                {
                    new { Val = _cache, Col = AccentColor },
                    new { Val = _media, Col = Color.FromArgb(245, 145, 45) },
                    new { Val = _archive, Col = Color.FromArgb(155, 115, 245) },
                    new { Val = other, Col = Color.FromArgb(78, 84, 98) }
                };
                using (var clipPath = AccentButton.CreateRoundRect(barRect, 4))
                {
                    g.SetClip(clipPath);
                    int curX = barRect.X;
                    for (int i = 0; i < segs.Length; i++)
                    {
                        if (segs[i].Val <= 0) continue;
                        int w = (i == segs.Length - 1) ? (barRect.Right - curX) : Math.Max(3, (int)((double)segs[i].Val / _total * barRect.Width));
                        using (var br = new SolidBrush(segs[i].Col)) g.FillRectangle(br, curX, barRect.Y, w, barRect.Height);
                        curX += w;
                    }
                    g.ResetClip();
                }
            }
            string leg = _total > 0
                ? string.Format("■ キャッシュ/開発: {0}    ■ 動画/音声: {1}    ■ アーカイブ: {2}    ■ その他: {3}", Program.FormatSize(_cache), Program.FormatSize(_media), Program.FormatSize(_archive), Program.FormatSize(Math.Max(0, _total - Math.Min(_total, _cache + _media + _archive))))
                : "ストレージ構成内訳: スキャン実行後に容量比率を表示します";
            TextRenderer.DrawText(g, leg, _fontLeg, new Rectangle(14, 17, Width - 28, 17), Color.FromArgb(175, 182, 195), TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        }
    }

    public class AccentTabBar : Control
    {
        public string[] Tabs = new[] { "用途別・キャッシュ診断", "巨大ファイル一覧", "フォルダ階層ドリルダウン", "重複ファイル検出" };
        public int SelectedIndex = 0;
        public Color AccentColor = Color.FromArgb(14, 185, 245);
        public Color EdgeColor = Color.FromArgb(150, 245, 255);
        public event EventHandler SelectedIndexChanged;

        public AccentTabBar()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Height = 40;
            Cursor = Cursors.Hand;
            Font = new Font("Yu Gothic UI", 9.8f, FontStyle.Bold);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left && Tabs.Length > 0)
            {
                int tabW = Math.Min(220, Width / Tabs.Length);
                int idx = e.X / Math.Max(1, tabW);
                if (idx >= 0 && idx < Tabs.Length && idx != SelectedIndex) { SelectedIndex = idx; Invalidate(); if (SelectedIndexChanged != null) SelectedIndexChanged(this, EventArgs.Empty); }
            }
            base.OnMouseDown(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Color.FromArgb(24, 26, 31));
            using (var penLine = new Pen(Color.FromArgb(52, 55, 62), 1f)) g.DrawLine(penLine, 0, Height - 1, Width, Height - 1);
            int tabW = Math.Min(220, Width / Math.Max(1, Tabs.Length));
            for (int i = 0; i < Tabs.Length; i++)
            {
                var r = new Rectangle(i * tabW, 0, tabW, Height);
                bool sel = (i == SelectedIndex);
                if (sel)
                {
                    using (var br = new SolidBrush(Color.FromArgb(34, 37, 44))) g.FillRectangle(br, r);
                    using (var brBar = new SolidBrush(AccentColor)) g.FillRectangle(brBar, r.X + 10, Height - 3, r.Width - 20, 3);
                }
                TextRenderer.DrawText(g, Tabs[i], Font, r, sel ? EdgeColor : Color.FromArgb(155, 162, 175), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            }
        }
    }

    public class BreadcrumbBar : Control
    {
        public Color AccentColor = Color.FromArgb(14, 185, 245);
        public Color EdgeColor = Color.FromArgb(150, 245, 255);
        public event Action<DirNode> NodeClicked;
        private List<DirNode> _chain = new List<DirNode>();
        private List<Rectangle> _rects = new List<Rectangle>();
        private int _hoverIdx = -1;
        private Font _font;

        public BreadcrumbBar()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Cursor = Cursors.Hand;
            _font = new Font("Yu Gothic UI", 9.0f, FontStyle.Bold);
        }

        public void SetNode(DirNode node) { _chain.Clear(); var cur = node; while (cur != null) { _chain.Insert(0, cur); cur = cur.Parent; } _hoverIdx = -1; Invalidate(); }
        protected override void Dispose(bool disposing) { if (disposing && _font != null) _font.Dispose(); base.Dispose(disposing); }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            int idx = -1;
            for (int i = 0; i < _rects.Count; i++) if (_rects[i].Contains(e.Location)) { idx = i; break; }
            if (idx != _hoverIdx) { _hoverIdx = idx; Invalidate(); }
            base.OnMouseMove(e);
        }

        protected override void OnMouseDown(MouseEventArgs e) { if (e.Button == MouseButtons.Left && _hoverIdx >= 0 && _hoverIdx < _chain.Count && NodeClicked != null) NodeClicked(_chain[_hoverIdx]); base.OnMouseDown(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Color.FromArgb(24, 26, 31));
            _rects.Clear();
            int x = 4;
            for (int i = 0; i < _chain.Count; i++)
            {
                string label = _chain[i].Name.TrimEnd('\\');
                if (label.Length == 2 && label[1] == ':') label += "\\";
                int w = TextRenderer.MeasureText(label, _font).Width + 10;
                var r = new Rectangle(x, 3, w, Height - 6);
                _rects.Add(r);
                bool last = (i == _chain.Count - 1);
                if (i == _hoverIdx) { using (var p = AccentButton.CreateRoundRect(r, 4)) using (var br = new SolidBrush(Color.FromArgb(44, 48, 58))) g.FillPath(br, p); }
                TextRenderer.DrawText(g, label, _font, r, last ? EdgeColor : (i == _hoverIdx ? Color.White : Color.FromArgb(180, 188, 200)), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                x += w;
                if (!last) { TextRenderer.DrawText(g, ">", _font, new Rectangle(x, 3, 14, Height - 6), Color.FromArgb(110, 118, 130), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter); x += 14; }
            }
        }
    }
    public class DirSegmentBar : Control
    {
        public Color AccentColor = Color.FromArgb(14, 185, 245);
        public Color EdgeColor = Color.FromArgb(150, 245, 255);
        public event Action<DirNode> SegmentClicked;
        private DirNode _node;
        private List<Tuple<Rectangle, DirNode, string>> _segs = new List<Tuple<Rectangle, DirNode, string>>();
        private int _hoverIdx = -1;
        private Font _font;

        public DirSegmentBar()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Height = 28; Cursor = Cursors.Hand;
            _font = new Font("Yu Gothic UI", 8.0f, FontStyle.Bold);
        }

        public void SetNode(DirNode node) { _node = node; _hoverIdx = -1; Invalidate(); }
        protected override void Dispose(bool disposing) { if (disposing && _font != null) _font.Dispose(); base.Dispose(disposing); }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            int idx = -1;
            for (int i = 0; i < _segs.Count; i++) if (_segs[i].Item1.Contains(e.Location)) { idx = i; break; }
            if (idx != _hoverIdx) { _hoverIdx = idx; Invalidate(); }
            base.OnMouseMove(e);
        }

        protected override void OnMouseLeave(EventArgs e) { if (_hoverIdx != -1) { _hoverIdx = -1; Invalidate(); } base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { if (e.Button == MouseButtons.Left && _hoverIdx >= 0 && _hoverIdx < _segs.Count && _segs[_hoverIdx].Item2 != null && SegmentClicked != null) SegmentClicked(_segs[_hoverIdx].Item2); base.OnMouseDown(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias; g.Clear(Color.FromArgb(24, 26, 31));
            _segs.Clear();
            var barRect = new Rectangle(14, 3, Math.Max(60, Width - 28), 20);
            using (var bgP = AccentButton.CreateRoundRect(barRect, 5))
            using (var bgB = new SolidBrush(Color.FromArgb(36, 39, 46))) g.FillPath(bgB, bgP);
            if (_node == null || _node.TotalSize <= 0) return;

            var palette = new[] { AccentColor, Color.FromArgb(245, 145, 45), Color.FromArgb(155, 115, 245), Color.FromArgb(35, 195, 130), Color.FromArgb(235, 85, 130), Color.FromArgb(95, 110, 135) };
            var children = _node.Children.Values.Where(c => c.TotalSize > 0).OrderByDescending(c => c.TotalSize).Take(8).ToList();
            using (var clipP = AccentButton.CreateRoundRect(barRect, 5))
            {
                g.SetClip(clipP);
                int x = barRect.X;
                for (int i = 0; i < children.Count; i++)
                {
                    var c = children[i];
                    int w = Math.Max(4, (int)((double)c.TotalSize / _node.TotalSize * barRect.Width));
                    if (x + w > barRect.Right) w = barRect.Right - x;
                    if (w <= 0) break;
                    var r = new Rectangle(x, barRect.Y, w, barRect.Height);
                    string tip = string.Format("{0} ({1} / {2:F1}%)", c.Name, Program.FormatSize(c.TotalSize), (double)c.TotalSize / _node.TotalSize * 100.0);
                    _segs.Add(Tuple.Create(r, c, tip));
                    Color col = palette[i % palette.Length];
                    if (_segs.Count - 1 == _hoverIdx) col = ControlPaint.Light(col, 0.2f);
                    using (var br = new SolidBrush(col)) g.FillRectangle(br, r);
                    if (w > 54) TextRenderer.DrawText(g, c.Name, _font, r, Color.FromArgb(16, 18, 22), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
                    x += w + 1;
                }
                g.ResetClip();
            }
            if (_hoverIdx >= 0 && _hoverIdx < _segs.Count)
                TextRenderer.DrawText(g, _segs[_hoverIdx].Item3, _font, barRect, Color.White, TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
        }
    }

    public class ModernRow
    {
        public int GroupId;
        public bool ShowCheck;
        public bool Checked;
        public bool IsDir;
        public bool IsSkipped;
        public string Badge;
        public string Title;
        public string SubPath;
        public long SizeBytes;
        public DateTime LastWrite;
        public string MetaRight;
        public double Ratio;
        public object Tag;
    }

    public class ModernItemList : Control
    {
        public List<ModernRow> Rows = new List<ModernRow>();
        public int SelectedIndex = -1;
        public int HoverIndex = -1;
        public int RowHeight = 52;
        public Color AccentColor = Color.FromArgb(14, 185, 245);
        public Color EdgeColor = Color.FromArgb(150, 245, 255);
        public event EventHandler CheckedChanged;
        public event EventHandler RowDoubleClicked;
        public event EventHandler DeleteKeyPressed;

        private const int ScrollBarWidth = 12;
        private int _scrollY = 0;
        private int _lastCheckAnchor = -1;
        private bool _draggingThumb = false;
        private int _dragStartY = 0, _dragStartScroll = 0;
        private Font _fontTitle, _fontSub, _fontSize, _fontBadge;

        public ModernItemList()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Color.FromArgb(28, 30, 35);
            _fontTitle = new Font("Yu Gothic UI", 9.8f, FontStyle.Bold);
            _fontSub = new Font("Yu Gothic UI", 8.3f);
            _fontSize = new Font("Yu Gothic UI", 10.2f, FontStyle.Bold);
            _fontBadge = new Font("Yu Gothic UI", 8.0f, FontStyle.Bold);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_fontTitle != null) _fontTitle.Dispose();
                if (_fontSub != null) _fontSub.Dispose();
                if (_fontSize != null) _fontSize.Dispose();
                if (_fontBadge != null) _fontBadge.Dispose();
            }
            base.Dispose(disposing);
        }

        public void SetRows(List<ModernRow> rows) { Rows = rows ?? new List<ModernRow>(); SelectedIndex = -1; HoverIndex = -1; _scrollY = 0; Invalidate(); }
        private int MaxScroll { get { return Math.Max(0, Rows.Count * RowHeight - Height + 8); } }
        private void ClampScroll() { if (_scrollY < 0) _scrollY = 0; if (_scrollY > MaxScroll) _scrollY = MaxScroll; }

        private Rectangle GetThumbRect()
        {
            int totalH = Rows.Count * RowHeight;
            if (totalH <= Height || Height <= 20) return Rectangle.Empty;
            int trackH = Height - 8;
            int thumbH = Math.Max(34, (int)((double)Height / totalH * trackH));
            int top = 4 + (MaxScroll > 0 ? (int)((double)_scrollY / MaxScroll * (trackH - thumbH)) : 0);
            return new Rectangle(Width - ScrollBarWidth + 2, top, ScrollBarWidth - 5, thumbH);
        }

        protected override void OnMouseWheel(MouseEventArgs e) { _scrollY -= (e.Delta / 120) * RowHeight * 2; ClampScroll(); Invalidate(); base.OnMouseWheel(e); }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            if (_draggingThumb)
            {
                int trackH = Height - 8;
                var tr = GetThumbRect();
                _scrollY = _dragStartScroll + (int)((double)(e.Y - _dragStartY) / Math.Max(1, trackH - tr.Height) * MaxScroll);
                ClampScroll(); Invalidate(); return;
            }
            int idx = (e.Y + _scrollY - 4) / RowHeight;
            if (e.X >= Width - ScrollBarWidth || idx < 0 || idx >= Rows.Count) idx = -1;
            if (idx != HoverIndex) { HoverIndex = idx; Invalidate(); }
            base.OnMouseMove(e);
        }

        protected override void OnMouseLeave(EventArgs e) { if (HoverIndex != -1) { HoverIndex = -1; Invalidate(); } base.OnMouseLeave(e); }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            Focus();
            if (e.Button == MouseButtons.Left && e.X >= Width - ScrollBarWidth)
            {
                var tr = GetThumbRect();
                if (!tr.IsEmpty)
                {
                    if (tr.Contains(e.Location)) { _draggingThumb = true; _dragStartY = e.Y; _dragStartScroll = _scrollY; }
                    else { _scrollY = (int)((double)(e.Y - 4) / Math.Max(1, Height - 8) * MaxScroll); ClampScroll(); Invalidate(); }
                }
                return;
            }
            int idx = (e.Y + _scrollY - 4) / RowHeight;
            if (idx >= 0 && idx < Rows.Count)
            {
                int prevIdx = SelectedIndex;
                SelectedIndex = idx;
                if (e.Button == MouseButtons.Left && Rows[idx].ShowCheck)
                {
                    bool isShift = (ModifierKeys & Keys.Shift) == Keys.Shift;
                    bool onCheckBox = (e.X >= 14 && e.X <= 42);
                    if (isShift)
                    {
                        int anchor = (_lastCheckAnchor >= 0 && _lastCheckAnchor < Rows.Count) ? _lastCheckAnchor : (prevIdx >= 0 ? prevIdx : idx);
                        bool targetState = !Rows[idx].Checked;
                        int a = Math.Min(anchor, idx), b = Math.Max(anchor, idx);
                        for (int k = a; k <= b; k++) Rows[k].Checked = targetState;
                        if (CheckedChanged != null) CheckedChanged(this, EventArgs.Empty);
                    }
                    else if (onCheckBox) { Rows[idx].Checked = !Rows[idx].Checked; _lastCheckAnchor = idx; if (CheckedChanged != null) CheckedChanged(this, EventArgs.Empty); }
                    else { _lastCheckAnchor = idx; }
                }
                Invalidate();
            }
            base.OnMouseDown(e);
        }
        protected override void OnMouseUp(MouseEventArgs e) { _draggingThumb = false; base.OnMouseUp(e); }
        protected override void OnDoubleClick(EventArgs e) { if (SelectedIndex >= 0 && SelectedIndex < Rows.Count && RowDoubleClicked != null) RowDoubleClicked(this, EventArgs.Empty); base.OnDoubleClick(e); }

        protected override bool IsInputKey(Keys keyData) { return keyData == Keys.Up || keyData == Keys.Down || keyData == Keys.PageUp || keyData == Keys.PageDown || keyData == Keys.Home || keyData == Keys.End || base.IsInputKey(keyData); }

        public void EnsureVisible(int idx)
        {
            if (idx < 0 || idx >= Rows.Count) return;
            int top = idx * RowHeight, bottom = top + RowHeight + 8;
            if (top < _scrollY) _scrollY = top;
            else if (bottom > _scrollY + Height) _scrollY = bottom - Height;
            ClampScroll();
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (Rows.Count > 0)
            {
                int pageStep = Math.Max(1, Height / RowHeight);
                if (e.KeyCode == Keys.Down) { SelectedIndex = Math.Min(Rows.Count - 1, Math.Max(0, SelectedIndex + 1)); EnsureVisible(SelectedIndex); Invalidate(); e.Handled = true; }
                else if (e.KeyCode == Keys.Up) { SelectedIndex = Math.Max(0, SelectedIndex - 1); EnsureVisible(SelectedIndex); Invalidate(); e.Handled = true; }
                else if (e.KeyCode == Keys.PageDown) { SelectedIndex = Math.Min(Rows.Count - 1, Math.Max(0, SelectedIndex + pageStep)); EnsureVisible(SelectedIndex); Invalidate(); e.Handled = true; }
                else if (e.KeyCode == Keys.PageUp) { SelectedIndex = Math.Max(0, SelectedIndex - pageStep); EnsureVisible(SelectedIndex); Invalidate(); e.Handled = true; }
                else if (e.KeyCode == Keys.Home) { SelectedIndex = 0; EnsureVisible(0); Invalidate(); e.Handled = true; }
                else if (e.KeyCode == Keys.End) { SelectedIndex = Rows.Count - 1; EnsureVisible(SelectedIndex); Invalidate(); e.Handled = true; }
                else if (e.KeyCode == Keys.Space && SelectedIndex >= 0 && SelectedIndex < Rows.Count && Rows[SelectedIndex].ShowCheck) { Rows[SelectedIndex].Checked = !Rows[SelectedIndex].Checked; _lastCheckAnchor = SelectedIndex; if (CheckedChanged != null) CheckedChanged(this, EventArgs.Empty); Invalidate(); e.Handled = true; }
                else if (e.KeyCode == Keys.Enter && SelectedIndex >= 0 && SelectedIndex < Rows.Count && RowDoubleClicked != null) { RowDoubleClicked(this, EventArgs.Empty); e.Handled = true; }
                else if (e.KeyCode == Keys.Delete && SelectedIndex >= 0 && SelectedIndex < Rows.Count && DeleteKeyPressed != null) { DeleteKeyPressed(this, EventArgs.Empty); e.Handled = true; }
            }
            base.OnKeyDown(e);
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Color.FromArgb(26, 28, 33));

            if (Rows.Count == 0)
            {
                TextRenderer.DrawText(g, "表示する項目はありません", _fontTitle, ClientRectangle, Color.FromArgb(120, 128, 140), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                return;
            }

            int startIdx = Math.Max(0, _scrollY / RowHeight);
            int endIdx = Math.Min(Rows.Count - 1, (_scrollY + Height) / RowHeight + 1);
            int contentW = Width - ScrollBarWidth - 16;

            for (int i = startIdx; i <= endIdx; i++)
            {
                var row = Rows[i];
                int y = 4 + i * RowHeight - _scrollY;
                var cardRect = new Rectangle(10, y + 2, contentW, RowHeight - 5);
                bool sel = (i == SelectedIndex), hov = (i == HoverIndex);

                using (var cardPath = AccentButton.CreateRoundRect(cardRect, 7))
                {
                    Color cardBg = sel ? Color.FromArgb(44, 48, 58) : (hov ? Color.FromArgb(37, 40, 48) : Color.FromArgb(32, 34, 40));
                    using (var br = new SolidBrush(cardBg)) g.FillPath(br, cardPath);
                    if (row.Ratio > 0.005)
                    {
                        int barW = Math.Max(4, (int)((cardRect.Width - 2) * Math.Min(1.0, row.Ratio)));
                        g.SetClip(cardPath);
                        using (var brBar = new SolidBrush(Color.FromArgb(sel ? 52 : 32, AccentColor))) g.FillRectangle(brBar, cardRect.X, cardRect.Y, barW, cardRect.Height);
                        g.ResetClip();
                    }
                    using (var pen = new Pen(sel ? EdgeColor : (hov ? AccentColor : Color.FromArgb(48, 51, 58)), sel ? 1.3f : 1f)) g.DrawPath(pen, cardPath);
                }

                int curX = cardRect.X + 10;
                if (row.ShowCheck)
                {
                    var chkRect = new Rectangle(curX, cardRect.Y + (cardRect.Height - 18) / 2, 18, 18);
                    using (var chkPath = AccentButton.CreateRoundRect(chkRect, 4))
                    {
                        using (var brChk = new SolidBrush(row.Checked ? AccentColor : Color.FromArgb(24, 26, 31))) g.FillPath(brChk, chkPath);
                        using (var penChk = new Pen(row.Checked ? EdgeColor : Color.FromArgb(90, 96, 108), 1.3f)) g.DrawPath(penChk, chkPath);
                    }
                    if (row.Checked)
                    {
                        using (var penMark = new Pen(Color.FromArgb(18, 20, 24), 2.2f))
                        {
                            penMark.StartCap = LineCap.Round; penMark.EndCap = LineCap.Round;
                            g.DrawLines(penMark, new[] { new Point(chkRect.X + 4, chkRect.Y + 9), new Point(chkRect.X + 8, chkRect.Y + 13), new Point(chkRect.X + 14, chkRect.Y + 5) });
                        }
                    }
                    curX += 26;
                }

                var icoRect = new Rectangle(curX, cardRect.Y + (cardRect.Height - 24) / 2, 24, 24);
                using (var icoPath = AccentButton.CreateRoundRect(icoRect, 5))
                using (var brIco = new SolidBrush(row.IsDir ? Color.FromArgb(45, AccentColor) : Color.FromArgb(46, 50, 60))) g.FillPath(brIco, icoPath);
                TextRenderer.DrawText(g, row.IsDir ? "DIR" : "FILE", _fontBadge, icoRect, row.IsDir ? EdgeColor : Color.FromArgb(175, 182, 195), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                curX += 32;

                int rightW = 145;
                var sizeRect = new Rectangle(cardRect.Right - rightW - 8, cardRect.Y + 4, rightW, 20);
                var metaRect = new Rectangle(cardRect.Right - rightW - 8, cardRect.Y + 24, rightW, 18);
                TextRenderer.DrawText(g, Program.FormatSize(row.SizeBytes), _fontSize, sizeRect, EdgeColor, TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
                TextRenderer.DrawText(g, row.MetaRight ?? "", _fontSub, metaRect, Color.FromArgb(155, 162, 175), TextFormatFlags.Right | TextFormatFlags.VerticalCenter);

                int midW = Math.Max(80, sizeRect.Left - curX - 8);
                int titleX = curX;
                if (!string.IsNullOrEmpty(row.Badge))
                {
                    int bw = Math.Min(165, TextRenderer.MeasureText(row.Badge, _fontBadge).Width + 12);
                    var bRect = new Rectangle(curX, cardRect.Y + 6, bw, 18);
                    using (var bPath = AccentButton.CreateRoundRect(bRect, 4))
                    using (var bBr = new SolidBrush(row.IsSkipped ? Color.FromArgb(150, 210, 60, 60) : Color.FromArgb(38, AccentColor))) g.FillPath(bBr, bPath);
                    TextRenderer.DrawText(g, row.Badge, _fontBadge, bRect, EdgeColor, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
                    titleX += bw + 8; midW -= (bw + 8);
                }

                if (midW > 20)
                    TextRenderer.DrawText(g, row.Title, _fontTitle, new Rectangle(titleX, cardRect.Y + 4, midW, 21), Color.FromArgb(238, 241, 248), TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
                TextRenderer.DrawText(g, row.SubPath, _fontSub, new Rectangle(curX, cardRect.Y + 25, Math.Max(40, sizeRect.Left - curX - 8), 18), Color.FromArgb(145, 152, 165), TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.PathEllipsis);
            }

            using (var trackBr = new SolidBrush(Color.FromArgb(22, 24, 28))) g.FillRectangle(trackBr, Width - ScrollBarWidth, 0, ScrollBarWidth, Height);
            var thumb = GetThumbRect();
            if (!thumb.IsEmpty)
            {
                using (var thPath = AccentButton.CreateRoundRect(thumb, 3))
                using (var thBr = new SolidBrush(_draggingThumb ? EdgeColor : Color.FromArgb(72, 76, 88))) g.FillPath(thBr, thPath);
            }
        }
    }
    public class MainForm : Form
    {
        private AppConfig _cfg;
        private ThemePalette _pal;
        private DirNode _currentDirNode;
        private ScanResult _lastScanResult;
        private int _scanGeneration = 0;
        private CancellationTokenSource _cts;
        private System.Windows.Forms.Timer _scanUiTimer;
        private volatile string _liveScanDir = "";
        private long _liveScanBytes = 0;
        private long _liveScanFiles = 0;
        private long _liveEstBytes = 0;
        private Stopwatch _liveSw = new Stopwatch();
        private int _pulseStep = 0;

        private DarkComboBox _cmbTarget, _cmbExtFilter, _cmbSort, _cmbMinSize;
        private DarkTextBox _txtFilter;
        private AccentButton _btnBrowse, _btnScan, _btnCancel, _btnClean, _btnUpDir, _btnTheme, _btnClearFilter, _btnExportCsv;
        private AccentButton _btnSelAll, _btnSelNone, _btnSelSafe;
        private AccentProgressBar _progBar;
        private CategorySummaryBar _catBar;
        private AccentTabBar _tabBar;
        private BreadcrumbBar _breadBar;
        private DirSegmentBar _dirSegBar;
        private Label _lblSummary, _lblSelectedBytes;
        private ModernItemList _listClean, _listLarge, _listDirs, _listDup;
        private Panel _pnlTop, _pnlFilter, _pnlCleanBottom, _pnlDirTop, _pnlStatus;
        private ContextMenuStrip _ctxMenu;
        private List<ModernRow> _allCleanRows = new List<ModernRow>();
        private List<ModernRow> _allLargeRows = new List<ModernRow>();
        private List<ModernRow> _allDirRows = new List<ModernRow>();
        private List<ModernRow> _allDupRows = new List<ModernRow>();

        public MainForm()
        {
            _cfg = Program.LoadConfig();
            _pal = ThemePalette.Get(_cfg.Theme);
            Text = "StorageInspector - ストレージ解析・整理ユーティリティ";
            Size = new Size(1240, 780); MinimumSize = new Size(1000, 640);
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = Color.FromArgb(28, 30, 35); ForeColor = Color.FromArgb(235, 238, 245);
            Font = new Font("Yu Gothic UI", 9.5f);
            BuildUI(); ApplyDpiScale(); PopulateDrives(); ApplyThemeColors();
            _scanUiTimer = new System.Windows.Forms.Timer { Interval = 150 };
            _scanUiTimer.Tick += (s, e) => UpdateLiveScanUi();
        }

        protected override void OnHandleCreated(EventArgs e) { base.OnHandleCreated(e); try { Native.ApplyDarkWindow(Handle, _pal.Edge); } catch { } }
        protected override void OnDpiChanged(DpiChangedEventArgs e) { base.OnDpiChanged(e); ApplyDpiScale(); }

        private void ApplyDpiScale()
        {
            int rh = Math.Max(46, (int)(52 * (DeviceDpi / 96.0f)));
            foreach (var lst in new[] { _listClean, _listLarge, _listDirs, _listDup })
                if (lst != null) { lst.RowHeight = rh; lst.Invalidate(); }
        }
        private void BuildUI()
        {
            _pnlTop = new Panel { Dock = DockStyle.Top, Height = 54, BackColor = Color.FromArgb(28, 30, 35) };
            _cmbTarget = new DarkComboBox { Left = 14, Top = 12, Width = 340, Height = 30 };
            _btnBrowse = new AccentButton { Text = "フォルダ選択...", Left = 362, Top = 12, Width = 112, Height = 30 };
            _btnScan = new AccentButton { Text = "スキャン開始", Left = 482, Top = 12, Width = 118, Height = 30, IsPrimary = true };
            _btnCancel = new AccentButton { Text = "中断", Left = 608, Top = 12, Width = 72, Height = 30, Enabled = false };
            _btnExportCsv = new AccentButton { Text = "CSV出力", Width = 92, Height = 30, Top = 12, Anchor = AnchorStyles.Top | AnchorStyles.Right, Left = ClientSize.Width - 216 };
            _btnTheme = new AccentButton { Text = "テーマ切替", Width = 102, Height = 30, Top = 12, Anchor = AnchorStyles.Top | AnchorStyles.Right, Left = ClientSize.Width - 116 };
            _pnlTop.Controls.AddRange(new Control[] { _cmbTarget, _btnBrowse, _btnScan, _btnCancel, _btnExportCsv, _btnTheme });

            _progBar = new AccentProgressBar { Dock = DockStyle.Top };
            _catBar = new CategorySummaryBar { Dock = DockStyle.Top };
            _tabBar = new AccentTabBar { Dock = DockStyle.Top };

            _pnlFilter = new Panel { Dock = DockStyle.Top, Height = 40, BackColor = Color.FromArgb(24, 26, 31) };
            _txtFilter = new DarkTextBox { Left = 14, Top = 6, Width = 250, Height = 28 };
            _cmbExtFilter = new DarkComboBox { Left = 272, Top = 6, Width = 210, Height = 28 };
            _cmbExtFilter.Items.AddRange(new[] { "すべて表示", "フォルダのみ", "ファイルのみ", "動画 (.mp4/.mkv/.avi/.mov)", "アーカイブ (.zip/.7z/.rar/.iso)", "一時・ログ (.log/.tmp/.dmp/.bak)", "インストーラー (.exe/.msi)" });
            _cmbExtFilter.SelectedIndex = 0;
            _cmbSort = new DarkComboBox { Left = 490, Top = 6, Width = 180, Height = 28 };
            _cmbSort.Items.AddRange(new[] { "サイズ順 (大きい順)", "名前順 (自然順)", "更新日時順 (新しい順)" });
            _cmbSort.SelectedIndex = 0;
            _cmbMinSize = new DarkComboBox { Left = 678, Top = 6, Width = 148, Height = 28 };
            _cmbMinSize.Items.AddRange(new[] { "巨大基準: 10MB", "巨大基準: 50MB", "巨大基準: 100MB", "巨大基準: 500MB", "巨大基準: 1GB" });
            int[] szOpts = { 10, 50, 100, 500, 1024 };
            int sIdx = Array.IndexOf(szOpts, _cfg.MinLargeFileMB);
            _cmbMinSize.SelectedIndex = sIdx >= 0 ? sIdx : 2;
            _btnClearFilter = new AccentButton { Text = "クリア", Left = 834, Top = 6, Width = 72, Height = 28 };
            _pnlFilter.Controls.AddRange(new Control[] { _txtFilter, _cmbExtFilter, _cmbSort, _cmbMinSize, _btnClearFilter });

            _listClean = new ModernItemList { Dock = DockStyle.Fill };
            _listClean.CheckedChanged += (s, e) => UpdateSelectedCleanBytes();
            _pnlCleanBottom = new Panel { Dock = DockStyle.Bottom, Height = 50, BackColor = Color.FromArgb(24, 26, 31) };
            _btnSelAll = new AccentButton { Text = "すべて選択", Left = 14, Top = 10, Width = 92, Height = 28 };
            _btnSelNone = new AccentButton { Text = "すべて解除", Left = 112, Top = 10, Width = 92, Height = 28 };
            _btnSelSafe = new AccentButton { Text = "推奨のみ選択", Left = 210, Top = 10, Width = 105, Height = 28 };
            _lblSelectedBytes = new Label { Left = 326, Top = 15, Width = 540, Height = 22, ForeColor = Color.FromArgb(235, 238, 245), Text = "選択中の削減可能容量: 0 B (0 件)" };
            _btnClean = new AccentButton { Text = "選択項目をごみ箱へ移動", Width = 200, Height = 32, Top = 9, IsPrimary = true, Enabled = false, Anchor = AnchorStyles.Top | AnchorStyles.Right, Left = ClientSize.Width - 214 };
            _pnlCleanBottom.Controls.AddRange(new Control[] { _btnSelAll, _btnSelNone, _btnSelSafe, _lblSelectedBytes, _btnClean });

            _listLarge = new ModernItemList { Dock = DockStyle.Fill, Visible = false };
            _pnlDirTop = new Panel { Dock = DockStyle.Top, Height = 68, BackColor = Color.FromArgb(24, 26, 31), Visible = false };
            _btnUpDir = new AccentButton { Text = "↑ 上の階層へ", Left = 14, Top = 6, Width = 112, Height = 28 };
            _breadBar = new BreadcrumbBar { Left = 134, Top = 5, Width = ClientSize.Width - 150, Height = 30, Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right };
            _dirSegBar = new DirSegmentBar { Left = 0, Top = 38, Width = ClientSize.Width, Height = 28, Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right };
            _pnlDirTop.Controls.AddRange(new Control[] { _btnUpDir, _breadBar, _dirSegBar });
            _listDirs = new ModernItemList { Dock = DockStyle.Fill, Visible = false };
            _listDirs.RowDoubleClicked += (s, e) => DrillDownSelectedDir();
            _listDup = new ModernItemList { Dock = DockStyle.Fill, Visible = false };
            _listDup.CheckedChanged += (s, e) => UpdateSelectedCleanBytes();

            _pnlStatus = new Panel { Dock = DockStyle.Bottom, Height = 30, BackColor = Color.FromArgb(20, 22, 26) };
            _lblSummary = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Padding = new Padding(12, 0, 12, 0), ForeColor = Color.FromArgb(180, 188, 200), Text = "準備完了。対象ドライブまたはフォルダを選択して「スキャン開始」を実行してください。" };
            _pnlStatus.Controls.Add(_lblSummary);

            Controls.AddRange(new Control[] { _listClean, _listLarge, _listDirs, _listDup, _pnlDirTop, _pnlCleanBottom, _pnlFilter, _tabBar, _catBar, _progBar, _pnlTop, _pnlStatus });
            BuildContextMenu(); WireEvents();
            Action layoutRight = () =>
            {
                int w = ClientSize.Width;
                if (_btnTheme != null) _btnTheme.Left = w - _btnTheme.Width - 14;
                if (_btnExportCsv != null) _btnExportCsv.Left = _btnTheme.Left - _btnExportCsv.Width - 8;
                if (_btnClean != null) _btnClean.Left = w - _btnClean.Width - 14;
                if (_breadBar != null) _breadBar.Width = Math.Max(100, w - _breadBar.Left - 14);
            };
            Shown += (s, e) => layoutRight();
            Resize += (s, e) => layoutRight();
            layoutRight();
        }
        private void BuildContextMenu()
        {
            _ctxMenu = new ContextMenuStrip { Renderer = new ToolStripProfessionalRenderer(new DarkColorTable()), ForeColor = Color.FromArgb(235, 238, 245) };
            var miOpen = new ToolStripMenuItem("エクスプローラーで場所を開く");
            var miRecycle = new ToolStripMenuItem("この項目をごみ箱へ移動");
            miOpen.Click += (s, e) => OpenSelectedInExplorer();
            miRecycle.Click += (s, e) => RecycleSingleSelected();
            _ctxMenu.Items.AddRange(new ToolStripItem[] { miOpen, miRecycle });
            foreach (var lst in new[] { _listClean, _listLarge, _listDirs, _listDup }) lst.ContextMenuStrip = _ctxMenu;
        }

        private void WireEvents()
        {
            _tabBar.SelectedIndexChanged += (s, e) => { SwitchTab(_tabBar.SelectedIndex); ApplyFilter(); };
            _txtFilter.InputChanged += (s, e) => ApplyFilter();
            _cmbExtFilter.SelectedIndexChanged += (s, e) => ApplyFilter();
            _cmbSort.SelectedIndexChanged += (s, e) => ApplyFilter();
            _cmbMinSize.SelectedIndexChanged += (s, e) => { int[] szOpts = { 10, 50, 100, 500, 1024 }; if (_cmbMinSize.SelectedIndex >= 0 && _cmbMinSize.SelectedIndex < szOpts.Length) { _cfg.MinLargeFileMB = szOpts[_cmbMinSize.SelectedIndex]; Program.SaveConfig(_cfg); ApplyFilter(); } };
            _btnClearFilter.Click += (s, e) => { _txtFilter.QueryText = ""; _cmbExtFilter.SelectedIndex = 0; _cmbExtFilter.Invalidate(); _cmbSort.SelectedIndex = 0; _cmbSort.Invalidate(); ApplyFilter(); };
            _btnSelAll.Click += (s, e) => SetVisibleCleanCheckState(true, false);
            _btnSelNone.Click += (s, e) => SetVisibleCleanCheckState(false, false);
            _btnSelSafe.Click += (s, e) => SetVisibleCleanCheckState(true, true);
            _btnExportCsv.Click += (s, e) => ExportCurrentTabCsv();
            _breadBar.NodeClicked += node => RenderDirNode(node);
            _dirSegBar.SegmentClicked += node => RenderDirNode(node);
            foreach (var lst in new[] { _listClean, _listLarge, _listDirs, _listDup }) lst.DeleteKeyPressed += (s, e) => RecycleSingleSelected();
            _btnBrowse.Click += (s, e) => { string p = ModernFolderPicker.ShowDialog(Handle, "解析対象のフォルダを選択"); if (!string.IsNullOrEmpty(p)) { if (!_cmbTarget.Items.Contains(p)) _cmbTarget.Items.Insert(0, p); _cmbTarget.SelectedItem = p; _cfg.RecentPaths.RemoveAll(x => x.Equals(p, StringComparison.OrdinalIgnoreCase)); _cfg.RecentPaths.Insert(0, p); Program.SaveConfig(_cfg); } };
            _btnScan.Click += (s, e) => StartScan();
            _btnCancel.Click += (s, e) => { if (_cts != null) _cts.Cancel(); };
            _btnClean.Click += (s, e) => CleanCheckedItems();
            _btnUpDir.Click += (s, e) => { if (_currentDirNode != null && _currentDirNode.Parent != null) RenderDirNode(_currentDirNode.Parent); };
            _btnTheme.Click += (s, e) => { _cfg.Theme = (ThemeColor)(((int)_cfg.Theme + 1) % 4); _pal = ThemePalette.Get(_cfg.Theme); Program.SaveConfig(_cfg); ApplyThemeColors(); };
        }

        private void SetVisibleCleanCheckState(bool check, bool safeOnly)
        {
            bool isDupTab = (_tabBar.SelectedIndex == 3);
            var targetList = isDupTab ? _listDup : _listClean;
            foreach (var r in targetList.Rows)
            {
                if (!safeOnly) r.Checked = check;
                else if (isDupTab) { var d = r.Tag as DuplicateItem; r.Checked = (d != null && !d.IsOriginal); }
                else { string b = r.Badge ?? ""; r.Checked = !b.StartsWith("インストーラー") && !b.StartsWith("ビルド出力") && !b.Contains("(稼働中)"); }
            }
            targetList.Invalidate(); UpdateSelectedCleanBytes();
        }

        private void PopulateDrives()
        {
            foreach (var d in DriveInfo.GetDrives()) if (d.IsReady && (d.DriveType == DriveType.Fixed || d.DriveType == DriveType.Removable)) _cmbTarget.Items.Add(d.Name);
            string userDir = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            if (Directory.Exists(userDir)) _cmbTarget.Items.Add(userDir); foreach (string hp in _cfg.RecentPaths) if (Directory.Exists(hp) && !_cmbTarget.Items.Contains(hp)) _cmbTarget.Items.Add(hp);
            if (!string.IsNullOrEmpty(_cfg.LastRoot) && _cmbTarget.Items.Contains(_cfg.LastRoot)) _cmbTarget.SelectedItem = _cfg.LastRoot;
            else if (_cmbTarget.Items.Count > 0) _cmbTarget.SelectedIndex = 0;
        }

        private void ApplyThemeColors()
        {
            foreach (var cmb in new[] { _cmbTarget, _cmbExtFilter, _cmbSort, _cmbMinSize }) { cmb.AccentColor = _pal.Base; cmb.EdgeColor = _pal.Edge; cmb.Invalidate(); }
            _txtFilter.AccentColor = _pal.Base; _txtFilter.Invalidate();
            foreach (var btn in new[] { _btnBrowse, _btnScan, _btnCancel, _btnClean, _btnUpDir, _btnTheme, _btnClearFilter, _btnExportCsv, _btnSelAll, _btnSelNone, _btnSelSafe }) { btn.AccentColor = _pal.Base; btn.EdgeColor = _pal.Edge; btn.Invalidate(); }
            foreach (var lst in new[] { _listClean, _listLarge, _listDirs, _listDup }) { lst.AccentColor = _pal.Base; lst.EdgeColor = _pal.Edge; lst.Invalidate(); }
            _progBar.AccentColor = _pal.Base; _progBar.EdgeColor = _pal.Edge; _progBar.Invalidate();
            _catBar.AccentColor = _pal.Base; _catBar.EdgeColor = _pal.Edge; _catBar.Invalidate();
            _breadBar.AccentColor = _pal.Base; _breadBar.EdgeColor = _pal.Edge; _breadBar.Invalidate();
            _dirSegBar.AccentColor = _pal.Base; _dirSegBar.EdgeColor = _pal.Edge; _dirSegBar.Invalidate();
            _tabBar.AccentColor = _pal.Base; _tabBar.EdgeColor = _pal.Edge; _tabBar.Invalidate();
            var oldIcon = Icon; Icon = AppIconBuilder.CreateModernIcon(_pal); if (oldIcon != null) oldIcon.Dispose();
            try { Native.ApplyDarkWindow(Handle, _pal.Edge); } catch { }
        }

        private void SwitchTab(int idx)
        {
            _listClean.Visible = (idx == 0); _listLarge.Visible = (idx == 1); _listDirs.Visible = (idx == 2); _pnlDirTop.Visible = (idx == 2); _listDup.Visible = (idx == 3);
            _pnlCleanBottom.Visible = (idx == 0 || idx == 3); _btnSelSafe.Text = (idx == 3) ? "複製のみ選択" : "推奨のみ選択"; UpdateSelectedCleanBytes();
        }
        private void UpdateLiveScanUi()
        {
            long bytes = Interlocked.Read(ref _liveScanBytes);
            long files = Interlocked.Read(ref _liveScanFiles);
            long est = Interlocked.Read(ref _liveEstBytes);
            string curDir = _liveScanDir ?? "";
            double sec = Math.Max(0.1, _liveSw.Elapsed.TotalSeconds);
            long fps = (long)(files / sec);
            string[] spin = { "●", "◉", "○", "◉" };
            string dot = spin[(_pulseStep++) & 3];

            double pct = est > 0
                ? Math.Min(99.5, (double)bytes / est * 100.0)
                : Math.Min(95.0, (1.0 - 1.0 / (1.0 + files / 25000.0)) * 95.0);

            _progBar.SetProgress(pct);
            string pctText = est > 0 ? string.Format("{0:F1}%", pct) : "解析中";
            string shortDir = curDir.Length > 58 ? (curDir.Substring(0, 18) + "..." + curDir.Substring(curDir.Length - 36)) : curDir;
            _lblSummary.Text = string.Format("{0} [{1}] {2:F1}秒 | {3} ({4:N0} 件 / {5:N0} 件/秒) | {6}",
                dot, pctText, sec, Program.FormatSize(bytes), files, fps, shortDir);
        }
        private void StartScan()
        {
            string target = _cmbTarget.SelectedItem;
            if (string.IsNullOrEmpty(target) || !Directory.Exists(target)) return;
            _cfg.LastRoot = target; Program.SaveConfig(_cfg);
            if (_cts != null) { _cts.Cancel(); _cts.Dispose(); }
            _cts = new CancellationTokenSource(); var ct = _cts.Token; int gen = Interlocked.Increment(ref _scanGeneration);

            Interlocked.Exchange(ref _liveScanBytes, 0);
            Interlocked.Exchange(ref _liveScanFiles, 0);
            Interlocked.Exchange(ref _liveEstBytes, EstimateTargetUsedBytes(target));
            _liveScanDir = target; _liveSw.Restart();

            _btnScan.Enabled = false; _btnCancel.Enabled = true; _btnClean.Enabled = false;
            _progBar.SetRunning(true); _scanUiTimer.Start();
            _lblSummary.Text = "● スキャン開始: " + target;

            long minExtractBytes = 10L * 1024 * 1024;
            Task.Run(() =>
            {
                var res = StorageScanner.Scan(target, minExtractBytes, ct, (curDir, bytes, files) =>
                {
                    if (Volatile.Read(ref _scanGeneration) != gen) return;
                    _liveScanDir = curDir;
                    Interlocked.Exchange(ref _liveScanBytes, bytes);
                    Interlocked.Exchange(ref _liveScanFiles, files);
                });
                if (Volatile.Read(ref _scanGeneration) != gen) return;
                try { BeginInvoke((Action)(() => OnScanCompleted(res, ct.IsCancellationRequested))); } catch { }
            });
        }
        private void OnScanCompleted(ScanResult res, bool canceled)
        {
            _scanUiTimer.Stop();
            _lastScanResult = res;
            _btnScan.Enabled = true; _btnCancel.Enabled = false;
            _progBar.SetProgress(canceled ? 0.0 : 100.0); _progBar.SetRunning(false);

            long maxClean = res.CleanItems.Count > 0 ? res.CleanItems[0].SizeBytes : 1;
            _allCleanRows = res.CleanItems.Select(item => new ModernRow { ShowCheck = true, Checked = item.Checked, IsDir = item.IsDirectory, Badge = item.Category, Title = item.Name, SubPath = item.FullPath, SizeBytes = item.SizeBytes, MetaRight = item.FileCount.ToString("N0") + " ファイル", Ratio = maxClean > 0 ? (double)item.SizeBytes / maxClean : 0.0, Tag = item }).ToList();

            long maxLarge = res.LargeFiles.Count > 0 ? res.LargeFiles[0].SizeBytes : 1;
            _allLargeRows = res.LargeFiles.Select((f, i) => { double age = f.LastWrite > DateTime.MinValue ? (DateTime.Now - f.LastWrite).TotalDays : 0; string b = age >= 180 ? string.Format("#{0} 長期未更新({1:F0}日)", i + 1, age) : ("RANK #" + (i + 1)); return new ModernRow { ShowCheck = false, IsDir = false, Badge = b, Title = f.Name, SubPath = f.FullPath, SizeBytes = f.SizeBytes, LastWrite = f.LastWrite, MetaRight = f.LastWrite == DateTime.MinValue ? "-" : f.LastWrite.ToString("yyyy/MM/dd HH:mm"), Ratio = maxLarge > 0 ? (double)f.SizeBytes / maxLarge : 0.0, Tag = f.FullPath }; }).ToList();

            long maxDup = res.Duplicates.Count > 0 ? res.Duplicates[0].SizeBytes : 1;
            _allDupRows = res.Duplicates.Select(d => new ModernRow { ShowCheck = true, Checked = d.Checked, IsDir = false, Badge = string.Format("GRP #{0} ({1})", d.GroupId, d.IsOriginal ? "原本" : "複製"), Title = d.Name, SubPath = d.FullPath, SizeBytes = d.SizeBytes, LastWrite = d.LastWrite, MetaRight = d.LastWrite == DateTime.MinValue ? "-" : d.LastWrite.ToString("yyyy/MM/dd HH:mm"), Ratio = maxDup > 0 ? (double)d.SizeBytes / maxDup : 0.0, Tag = d }).ToList();

            _catBar.SetData(res.TotalBytes, res.CacheBytes, res.MediaBytes, res.ArchiveBytes);
            RenderDirNode(res.RootNode);
            _lblSummary.Text = string.Format("{0} [{1}] | 合計実容量: {2} ({3:N0} ファイル / {4:N0} フォルダ) | 所要時間: {5:F2}秒", canceled ? "スキャン中断" : "スキャン完了", res.RootPath, Program.FormatSize(res.TotalBytes), res.TotalFiles, res.TotalDirs, res.ElapsedSec);
            Program.TrimMemory();
        }
        private void UpdateSelectedCleanBytes()
        {
            long sum = 0; int cnt = 0; var activeList = (_tabBar.SelectedIndex == 3) ? _listDup : _listClean;
            foreach (var r in activeList.Rows) { if (r.Checked) { sum += r.SizeBytes; cnt++; } var c = r.Tag as CleanTargetItem; if (c != null) c.Checked = r.Checked; var d = r.Tag as DuplicateItem; if (d != null) d.Checked = r.Checked; }
            _lblSelectedBytes.Text = string.Format("選択中の削減可能容量: {0} ({1} 件)", Program.FormatSize(sum), cnt); _btnClean.Enabled = (cnt > 0);
        }

        private void RenderDirNode(DirNode node)
        {
            _currentDirNode = node; _breadBar.SetNode(node); _dirSegBar.SetNode(node);
            var dirRows = new List<ModernRow>();
            var children = node.Children.Values.ToList();
            children.Sort((a, b) => { int c = b.TotalSize.CompareTo(a.TotalSize); return c != 0 ? c : Native.StrCmpLogicalW(a.Name, b.Name); });
            foreach (var c in children) { double ratio = node.TotalSize > 0 ? (double)c.TotalSize / node.TotalSize : 0.0; dirRows.Add(new ModernRow { ShowCheck = false, IsDir = true, Badge = string.Format("{0:F1}%", ratio * 100.0), Title = c.Name, SubPath = c.FullPath, SizeBytes = c.TotalSize, MetaRight = c.FileCount.ToString("N0") + " ファイル", Ratio = ratio, Tag = c }); }
            if (node.SelfSize > 0) { double ratio = node.TotalSize > 0 ? (double)node.SelfSize / node.TotalSize : 0.0; dirRows.Add(new ModernRow { ShowCheck = false, IsDir = false, Badge = string.Format("{0:F1}%", ratio * 100.0), Title = "[この階層直下のファイル群]", SubPath = node.FullPath, SizeBytes = node.SelfSize, MetaRight = node.SelfFileCount.ToString("N0") + " ファイル", Ratio = ratio, Tag = node.FullPath }); }
            _allDirRows = dirRows; ApplyFilter();
        }

        private void DrillDownSelectedDir() { if (_listDirs.SelectedIndex >= 0 && _listDirs.SelectedIndex < _listDirs.Rows.Count) { var dn = _listDirs.Rows[_listDirs.SelectedIndex].Tag as DirNode; if (dn != null) RenderDirNode(dn); } }
        private static long EstimateTargetUsedBytes(string target) { try { string r = Path.GetPathRoot(target); if (!string.IsNullOrEmpty(r)) { var di = new DriveInfo(r); if (di.IsReady && target.TrimEnd('\\').Equals(r.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase)) return di.TotalSize - di.TotalFreeSpace; } } catch { } return 0; }

        private void ApplyFilter()
        {
            string q = (_txtFilter.QueryText ?? "").Trim(); int mode = _cmbExtFilter.SelectedIndex;
            Func<ModernRow, bool> match = r =>
            {
                if (mode == 1 && !r.IsDir) return false;
                if (mode == 2 && r.IsDir) return false;
                if (mode >= 3) { if (r.IsDir) return false; string ext = Path.GetExtension(r.SubPath ?? "").ToLowerInvariant(); if (mode == 3 && ext != ".mp4" && ext != ".mkv" && ext != ".avi" && ext != ".mov" && ext != ".wmv" && ext != ".webm") return false; if (mode == 4 && ext != ".zip" && ext != ".7z" && ext != ".rar" && ext != ".iso" && ext != ".tar" && ext != ".gz") return false; if (mode == 5 && ext != ".log" && ext != ".tmp" && ext != ".temp" && ext != ".dmp" && ext != ".bak" && ext != ".old") return false; if (mode == 6 && ext != ".exe" && ext != ".msi" && ext != ".msix" && ext != ".cab") return false; }
                if (!string.IsNullOrEmpty(q) && (r.Title ?? "").IndexOf(q, StringComparison.OrdinalIgnoreCase) < 0 && (r.SubPath ?? "").IndexOf(q, StringComparison.OrdinalIgnoreCase) < 0 && (r.Badge ?? "").IndexOf(q, StringComparison.OrdinalIgnoreCase) < 0) return false;
                return true;
            };
            int sortMode = _cmbSort.SelectedIndex;
            Comparison<ModernRow> sorter = (a, b) => { if (sortMode == 1) return Native.StrCmpLogicalW(a.Title ?? "", b.Title ?? ""); if (sortMode == 2) { int dt = b.LastWrite.CompareTo(a.LastWrite); if (dt != 0) return dt; } int sz = b.SizeBytes.CompareTo(a.SizeBytes); return sz != 0 ? sz : Native.StrCmpLogicalW(a.Title ?? "", b.Title ?? ""); };
            Comparison<ModernRow> dupSorter = (a, b) => { int g = a.GroupId.CompareTo(b.GroupId); if (g != 0) return g; var da = a.Tag as DuplicateItem; var db = b.Tag as DuplicateItem; if (da != null && db != null && da.IsOriginal != db.IsOriginal) return da.IsOriginal ? -1 : 1; return sorter(a, b); };

            long minLargeLimit = (long)_cfg.MinLargeFileMB * 1024 * 1024;
            var cList = _allCleanRows.Where(match).ToList(); cList.Sort(sorter);
            var lList = _allLargeRows.Where(r => r.SizeBytes >= minLargeLimit && match(r)).ToList(); lList.Sort(sorter);
            var dList = _allDirRows.Where(match).ToList(); dList.Sort(sorter);
            var dupList = _allDupRows.Where(match).ToList(); dupList.Sort(dupSorter);
            _listClean.SetRows(cList); _listLarge.SetRows(lList); _listDirs.SetRows(dList); _listDup.SetRows(dupList);
            UpdateSelectedCleanBytes();
        }

        private void ExportCurrentTabCsv()
        {
            ModernItemList active = _tabBar.SelectedIndex == 0 ? _listClean : (_tabBar.SelectedIndex == 1 ? _listLarge : (_tabBar.SelectedIndex == 2 ? _listDirs : _listDup));
            if (active.Rows.Count == 0) return;
            using (var sfd = new SaveFileDialog { Filter = "CSV ファイル (*.csv)|*.csv", FileName = "StorageInspector_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".csv" })
            {
                if (sfd.ShowDialog(this) != DialogResult.OK) return;
                var lines = new List<string> { "\"種別/比率\",\"名前\",\"サイズ(Bytes)\",\"サイズ表示\",\"メタ情報\",\"フルパス\"" };
                foreach (var r in active.Rows) lines.Add(string.Format("\"{0}\",\"{1}\",{2},\"{3}\",\"{4}\",\"{5}\"", (r.Badge ?? "").Replace("\"", "\"\""), (r.Title ?? "").Replace("\"", "\"\""), r.SizeBytes, Program.FormatSize(r.SizeBytes), (r.MetaRight ?? "").Replace("\"", "\"\""), (r.SubPath ?? "").Replace("\"", "\"\"")));
                File.WriteAllLines(sfd.FileName, lines, new UTF8Encoding(true)); _lblSummary.Text = "CSVレポートを出力しました: " + sfd.FileName;
            }
        }

        private string GetFocusedItemPath() { ModernItemList active = _tabBar.SelectedIndex == 0 ? _listClean : (_tabBar.SelectedIndex == 1 ? _listLarge : (_tabBar.SelectedIndex == 2 ? _listDirs : _listDup)); if (active.SelectedIndex < 0 || active.SelectedIndex >= active.Rows.Count) return null; object tag = active.Rows[active.SelectedIndex].Tag; if (tag is CleanTargetItem) return ((CleanTargetItem)tag).FullPath; if (tag is DuplicateItem) return ((DuplicateItem)tag).FullPath; if (tag is DirNode) return ((DirNode)tag).FullPath; return tag as string; }
        private void OpenSelectedInExplorer() { string p = GetFocusedItemPath(); if (!string.IsNullOrEmpty(p)) { try { if (File.Exists(p) || Directory.Exists(p)) Process.Start("explorer.exe", "/select,\"" + p + "\""); } catch { } } }

        private void RecycleSingleSelected()
        {
            string p = GetFocusedItemPath(); if (string.IsNullOrEmpty(p)) return;
            if (MessageBox.Show("以下の項目をごみ箱へ移動しますか？\n\n" + p, "確認", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            List<string> failed, leftoverDirs;
            if (MovePathsToRecycleBinFast(new[] { p }, null, out failed, out leftoverDirs) > 0)
            {
                RemovePathFromMemoryTree(p); ApplyFilter();
                if (_currentDirNode != null) RenderDirNode(_currentDirNode);
                _lblSummary.Text = "ごみ箱へ高速移動しました: " + p;
                Program.TrimMemory();
            }
            NotifyLeftoverStagingIfAny(leftoverDirs);
        }

        private void RemovePathFromMemoryTree(string path)
        {
            _allCleanRows.RemoveAll(r => (r.SubPath ?? "").Equals(path, StringComparison.OrdinalIgnoreCase) || (r.SubPath ?? "").StartsWith(path.TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase));
            _allLargeRows.RemoveAll(r => (r.SubPath ?? "").Equals(path, StringComparison.OrdinalIgnoreCase) || (r.SubPath ?? "").StartsWith(path.TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase));
            _allDupRows.RemoveAll(r => (r.SubPath ?? "").Equals(path, StringComparison.OrdinalIgnoreCase) || (r.SubPath ?? "").StartsWith(path.TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase));
            if (_lastScanResult != null && _lastScanResult.RootNode != null) RemoveNodeRecursive(_lastScanResult.RootNode, path);
        }

        private static long RemoveNodeRecursive(DirNode node, string targetPath)
        {
            string keyToRemove = null;
            foreach (var kv in node.Children)
            {
                if (kv.Value.FullPath.Equals(targetPath, StringComparison.OrdinalIgnoreCase)) { keyToRemove = kv.Key; break; }
                if (targetPath.StartsWith(kv.Value.FullPath.TrimEnd('\\') + "\\", StringComparison.OrdinalIgnoreCase)) { long delta = RemoveNodeRecursive(kv.Value, targetPath); node.TotalSize = Math.Max(0, node.TotalSize - delta); return delta; }
            }
            if (keyToRemove != null) { long removedSize = node.Children[keyToRemove].TotalSize; node.Children.Remove(keyToRemove); node.TotalSize = Math.Max(0, node.TotalSize - removedSize); return removedSize; }
            return 0;
        }

        private void CleanCheckedItems()
        {
            bool isDup = (_tabBar.SelectedIndex == 3); var activeList = isDup ? _listDup : _listClean;
            var targets = activeList.Rows.Where(r => r.Checked).ToList(); if (targets.Count == 0) return;
            if (MessageBox.Show(string.Format("チェックされた {0} 件の項目を「ごみ箱」へ一括集約して移動します。\n（大容量フォルダも瞬時に移動し、ごみ箱から復元可能です）\n\n実行しますか？", targets.Count), "一括整理の確認", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;

            _btnClean.Enabled = false; _btnScan.Enabled = false; _progBar.SetRunning(true);
            var pathMap = new Dictionary<string, ModernRow>(StringComparer.OrdinalIgnoreCase);
            var paths = new List<string>();
            foreach (var r in targets)
            {
                string p = (r.Tag is CleanTargetItem) ? ((CleanTargetItem)r.Tag).FullPath : ((r.Tag is DuplicateItem) ? ((DuplicateItem)r.Tag).FullPath : null);
                if (!string.IsNullOrEmpty(p) && !pathMap.ContainsKey(p)) { pathMap[p] = r; paths.Add(p); }
            }
            Task.Run(() =>
            {
                List<string> failedPaths, leftoverDirs;
                int ok = MovePathsToRecycleBinFast(paths, (pct, msg) =>
                {
                    try { BeginInvoke((Action)(() => { _progBar.SetProgress(pct); _lblSummary.Text = msg; })); } catch { }
                }, out failedPaths, out leftoverDirs);

                var failSet = new HashSet<string>(failedPaths, StringComparer.OrdinalIgnoreCase);
                try
                {
                    BeginInvoke((Action)(() =>
                    {
                        foreach (var kv in pathMap)
                        {
                            if (!failSet.Contains(kv.Key)) RemovePathFromMemoryTree(kv.Key);
                            else { kv.Value.Checked = false; kv.Value.IsSkipped = true; kv.Value.Badge = "使用中スキップ"; }
                        }
                        _progBar.SetProgress(100.0); _progBar.SetRunning(false); _btnScan.Enabled = true; ApplyFilter();
                        if (_currentDirNode != null) RenderDirNode(_currentDirNode);
                        _lblSummary.Text = leftoverDirs.Count > 0
                            ? string.Format("整理完了: {0} 件を集約しましたが、ごみ箱へ送信できない項目が残っています。", ok)
                            : string.Format("高速整理完了: {0} 件をごみ箱へ移動しました（使用中スキップ: {1} 件）。", ok, failSet.Count);
                        Program.TrimMemory();
                        NotifyLeftoverStagingIfAny(leftoverDirs);
                    }));
                }
                catch { }
            });
        }

        private void NotifyLeftoverStagingIfAny(List<string> leftoverDirs)
        {
            if (leftoverDirs == null || leftoverDirs.Count == 0) return;
            string joined = string.Join("\n", leftoverDirs);
            MessageBox.Show("一部の集約フォルダをごみ箱へ送信できませんでした（ごみ箱の容量上限または非対応ドライブの可能性があります）。\n該当フォルダをエクスプローラーで開きますので、直接削除または確認を行ってください。\n\n" + joined,
                "ごみ箱送信の未完了通知", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            foreach (string dir in leftoverDirs)
            {
                try { if (Directory.Exists(dir)) Process.Start("explorer.exe", "\"" + dir + "\""); } catch { }
            }
        }

        private static string CreateStagingDirForDrive(string root, string samplePath, string stamp)
        {
            string userRoot = Path.GetPathRoot(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile)) ?? "";
            if (!string.IsNullOrEmpty(userRoot) && root.Equals(userRoot, StringComparison.OrdinalIgnoreCase))
            {
                string tempCand = Path.Combine(Path.GetTempPath(), stamp);
                try { Directory.CreateDirectory(tempCand); return tempCand; } catch { }
            }

            string rootCand = Path.Combine(root, stamp);
            try { Directory.CreateDirectory(rootCand); return rootCand; } catch { }

            string parent = Path.GetDirectoryName(samplePath.TrimEnd('\\')) ?? root;
            string parentCand = Path.Combine(parent, stamp);
            Directory.CreateDirectory(parentCand);
            return parentCand;
        }
        private static int MovePathsToRecycleBinFast(IEnumerable<string> paths, Action<double, string> onProgress, out List<string> failedPaths, out List<string> leftoverDirs)
        {
            failedPaths = new List<string>();
            leftoverDirs = new List<string>();
            var list = paths.ToList();
            if (list.Count == 0) return 0;

            string stamp = "StorageInspector_Delete_" + DateTime.Now.ToString("yyyyMMdd_HHmmss");
            var stagingDirs = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var manifests = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
            int movedCount = 0;

            for (int i = 0; i < list.Count; i++)
            {
                string src = list[i];
                if (onProgress != null) onProgress((double)(i + 1) / (list.Count + 1) * 85.0, string.Format("ステージング集約中 ({0}/{1})... {2}", i + 1, list.Count, Path.GetFileName(src)));
                try
                {
                    bool isDir = Directory.Exists(src);
                    bool isFile = !isDir && File.Exists(src);
                    if (!isDir && !isFile) { failedPaths.Add(src); continue; }

                    string root = Path.GetPathRoot(src) ?? "";
                    string stageRoot;
                    if (!stagingDirs.TryGetValue(root, out stageRoot))
                    {
                        stageRoot = CreateStagingDirForDrive(root, src, stamp);
                        stagingDirs[root] = stageRoot;
                        manifests[stageRoot] = new List<string>();
                    }

                    string shortId = string.Format("{0:D3}", i + 1);
                    string dest = Path.Combine(stageRoot, shortId);
                    if (isDir) Directory.Move(src, dest);
                    else File.Move(src, dest);
                    manifests[stageRoot].Add(shortId + " <- " + src);
                    movedCount++;
                }
                catch { failedPaths.Add(src); }
            }

            if (onProgress != null) onProgress(92.0, "集約フォルダをごみ箱へ一括送信中...");
            foreach (string stageDir in stagingDirs.Values)
            {
                try
                {
                    if (!Directory.Exists(stageDir)) continue;
                    List<string> lines;
                    if (manifests.TryGetValue(stageDir, out lines) && lines.Count > 0)
                    {
                        try { File.WriteAllLines(Path.Combine(stageDir, "_restore_map.txt"), lines, new UTF8Encoding(true)); } catch { }
                        FileSystem.DeleteDirectory(stageDir, UIOption.OnlyErrorDialogs, RecycleOption.SendToRecycleBin);
                    }
                    else
                    {
                        Directory.Delete(stageDir, false);
                    }
                }
                catch
                {
                    if (Directory.Exists(stageDir)) leftoverDirs.Add(stageDir);
                }
            }
            return movedCount;
        }
    }
}
