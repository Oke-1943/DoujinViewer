// DoujinViewer - 自炊PDF/CBZ用の軽量ビューア
// 依存: .NET Framework 4.8 (Windows 11 標準) と Windows.Data.Pdf (Windows 標準の PDF エンジン)
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using WinPdf = global::Windows.Data.Pdf;
using WinStorage = global::Windows.Storage;
using WinStreams = global::Windows.Storage.Streams;
using WinFoundation = global::Windows.Foundation;

[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.8", FrameworkDisplayName = ".NET Framework 4.8")]
[assembly: System.Reflection.AssemblyTitle("DoujinViewer")]
[assembly: System.Reflection.AssemblyProduct("DoujinViewer")]
[assembly: System.Reflection.AssemblyVersion("1.0.0.0")]

namespace DoujinViewer
{
    // ------------------------------------------------------------------ 起動
    static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            var config = Config.Load();
            L.Set(config.Lang);
            var app = new Application();
            app.ShutdownMode = ShutdownMode.OnMainWindowClose;
            app.DispatcherUnhandledException += (s, e) =>
            {
                Paths.Log(e.Exception);
                MessageBox.Show(L.T("error") + "\n" + e.Exception.Message, "DoujinViewer", MessageBoxButton.OK, MessageBoxImage.Warning);
                e.Handled = true;
            };
            AppDomain.CurrentDomain.UnhandledException += (s, e) => Paths.Log(e.ExceptionObject as Exception);
            TaskScheduler.UnobservedTaskException += (s, e) => { Paths.Log(e.Exception); e.SetObserved(); };
            StartMenu.Register();
            var w = new MainWindow(config, args.Length > 0 ? args[0] : null);
            app.Run(w);
        }
    }

    // ------------------------------------------------------------------ スタートメニュー登録
    static class StartMenu
    {
        // 起動のたびに、ユーザー用スタートメニューへ現在の exe を指すショートカットを作成・更新する
        public static void Register()
        {
            try
            {
                string exe = Process.GetCurrentProcess().MainModule.FileName;
                string dir = Environment.GetFolderPath(Environment.SpecialFolder.Programs);
                string lnk = Path.Combine(dir, "DoujinViewer.lnk");
                Type t = Type.GetTypeFromProgID("WScript.Shell");
                if (t == null) return;
                object shell = Activator.CreateInstance(t);
                try
                {
                    if (File.Exists(lnk))
                    {
                        object old = t.InvokeMember("CreateShortcut", System.Reflection.BindingFlags.InvokeMethod, null, shell, new object[] { lnk });
                        string target = (string)old.GetType().InvokeMember("TargetPath", System.Reflection.BindingFlags.GetProperty, null, old, null);
                        Marshal.ReleaseComObject(old);
                        if (string.Equals(target, exe, StringComparison.OrdinalIgnoreCase)) return;
                    }
                    object sc = t.InvokeMember("CreateShortcut", System.Reflection.BindingFlags.InvokeMethod, null, shell, new object[] { lnk });
                    Type st = sc.GetType();
                    st.InvokeMember("TargetPath", System.Reflection.BindingFlags.SetProperty, null, sc, new object[] { exe });
                    st.InvokeMember("WorkingDirectory", System.Reflection.BindingFlags.SetProperty, null, sc, new object[] { Path.GetDirectoryName(exe) });
                    st.InvokeMember("Description", System.Reflection.BindingFlags.SetProperty, null, sc, new object[] { "PDF / CBZ book viewer" });
                    st.InvokeMember("IconLocation", System.Reflection.BindingFlags.SetProperty, null, sc, new object[] { exe + ",0" });
                    st.InvokeMember("Save", System.Reflection.BindingFlags.InvokeMethod, null, sc, null);
                    Marshal.ReleaseComObject(sc);
                }
                finally { Marshal.ReleaseComObject(shell); }
            }
            catch (Exception ex) { Paths.Log(ex); }
        }
    }

    // ------------------------------------------------------------------ パスとログ
    static class Paths
    {
        static string dataDir;
        public static string DataDir
        {
            get
            {
                if (dataDir != null) return dataDir;
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                string cand = Path.Combine(exeDir, "DoujinViewer_data");
                if (TryDir(cand)) { dataDir = cand; return dataDir; }
                cand = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "DoujinViewer");
                TryDir(cand);
                dataDir = cand;
                return dataDir;
            }
        }
        static bool TryDir(string d)
        {
            try
            {
                Directory.CreateDirectory(d);
                string t = Path.Combine(d, ".write_test");
                File.WriteAllText(t, "x");
                File.Delete(t);
                return true;
            }
            catch { return false; }
        }
        public static string ThumbDir
        {
            get { string d = Path.Combine(DataDir, "thumbs"); Directory.CreateDirectory(d); return d; }
        }
        static readonly object logGate = new object();
        public static void Log(Exception ex)
        {
            if (ex == null) return;
            Log(ex.ToString());
        }
        public static void Log(string msg)
        {
            try
            {
                lock (logGate)
                {
                    string f = Path.Combine(DataDir, "error.log");
                    if (File.Exists(f) && new FileInfo(f).Length > 1024 * 1024) File.Delete(f);
                    File.AppendAllText(f, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " " + msg + Environment.NewLine, Encoding.UTF8);
                }
            }
            catch { }
        }
        public static void WriteAtomic(string path, string text)
        {
            string tmp = path + ".tmp";
            File.WriteAllText(tmp, text, new UTF8Encoding(false));
            if (File.Exists(path)) File.Replace(tmp, path, null);
            else File.Move(tmp, path);
        }
    }

    // ------------------------------------------------------------------ 共通ユーティリティ
    static class Natural
    {
        [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
        static extern int StrCmpLogicalW(string a, string b);
        public static int Compare(string a, string b) { return StrCmpLogicalW(a ?? "", b ?? ""); }
    }

    static class TextNorm
    {
        // 全角/半角・大文字/小文字・ひらがな/カタカナの違いを無視する
        public static string Norm(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = s.Normalize(NormalizationForm.FormKC).ToLowerInvariant();
            var sb = new StringBuilder(s.Length);
            foreach (char c in s)
            {
                if (c >= '\u3041' && c <= '\u3096') sb.Append((char)(c + 0x60));
                else sb.Append(c);
            }
            return sb.ToString();
        }
    }

    // 表示文字列 (日本語 / 英語)
    static class L
    {
        public static bool En;
        public static void Set(string lang)
        {
            if (lang == "ja") En = false;
            else if (lang == "en") En = true;
            else En = System.Globalization.CultureInfo.CurrentUICulture.TwoLetterISOLanguageName != "ja";
        }
        public static string T(string key)
        {
            string[] v;
            if (!Table.TryGetValue(key, out v)) return key;
            return En ? v[1] : v[0];
        }
        public static string F(string key, params object[] args) { return string.Format(T(key), args); }

        static readonly Dictionary<string, string[]> Table = new Dictionary<string, string[]>
        {
            { "error", new[] { "エラーが発生しました。", "An error occurred." } },
            { "pick_title", new[] { "ライブラリにするフォルダを選択", "Choose the library folder" } },
            { "search_hint", new[] { "ファイル名で検索 (Ctrl+F)", "Search file names (Ctrl+F)" } },
            { "refresh", new[] { "再読込 (F5)", "Reload (F5)" } },
            { "folder", new[] { "ライブラリフォルダ…", "Library folder…" } },
            { "view_list", new[] { "一覧", "All files" } },
            { "view_circle", new[] { "サークル別", "By circle" } },
            { "view_tip", new[] { "ファイル一覧で表示するか、サークル名ごとにまとめて表示するか", "Show a plain file list, or group books by circle name" } },
            { "size_s", new[] { "小", "S" } },
            { "size_m", new[] { "中", "M" } },
            { "size_l", new[] { "大", "L" } },
            { "size_tip", new[] { "サムネイルの大きさ (Ctrl+ホイールでも変更)", "Thumbnail size (or Ctrl+mouse wheel)" } },
            { "settings_tip", new[] { "設定", "Settings" } },
            { "lang_label", new[] { "表示言語", "Language" } },
            { "lang_auto", new[] { "自動", "Auto" } },
            { "sep_label", new[] { "サークル名とタイトルの区切り文字", "Separator between circle name and title" } },
            { "sep_hint", new[] { "空欄にするとサークル名を判別しない。", "Leave empty to treat every file as having no circle." } },
            { "order_label", new[] { "ファイル名の並び", "File name order" } },
            { "order_circle", new[] { "サークル名{0}タイトル", "Circle{0}Title" } },
            { "order_title", new[] { "タイトル{0}サークル名", "Title{0}Circle" } },
            { "all", new[] { "すべて", "All" } },
            { "no_circle", new[] { "（サークル名なし）", "(No circle)" } },
            { "count", new[] { "{0}冊", "{0} books" } },
            { "count_filtered", new[] { "{0} / {1}冊", "{0} / {1} books" } },
            { "group_count", new[] { "   {0}冊", "   {0}" } },
            { "msg_pick", new[] { "右上の「ライブラリフォルダ…」から、PDF / CBZ を置いているフォルダを指定してください。", "Choose the folder that holds your PDF / CBZ files with \"Library folder…\" at the top right." } },
            { "msg_notfound", new[] { "ライブラリフォルダが見つかりません：\n{0}", "Library folder not found:\n{0}" } },
            { "loading", new[] { "読み込み中…", "Loading…" } },
            { "no_match", new[] { "該当する書籍がありません", "No matching books" } },
            { "cannot_read", new[] { "読み込めません", "Cannot read" } },
            { "cannot_open", new[] { "このファイルを開けません。", "Cannot open this file." } },
            { "no_pages", new[] { "ページがありません。", "This file has no pages." } },
            { "page_error", new[] { "{0}ページ目を表示できません。", "Cannot display page {0}." } },
            { "back", new[] { "◀ ライブラリ", "◀ Library" } },
            { "back_tip", new[] { "ライブラリに戻る (Esc)", "Back to the library (Esc)" } },
            { "back_menu", new[] { "ライブラリに戻る", "Back to the library" } },
            { "rtl", new[] { "右開き", "Right to left" } },
            { "ltr", new[] { "左開き", "Left to right" } },
            { "dir_tip", new[] { "綴じ方向 (D で切替)", "Reading direction (D to switch)" } },
            { "single", new[] { "単ページ", "Single page" } },
            { "single_tip", new[] { "1ページずつ表示 (1)", "One page at a time (1)" } },
            { "odd", new[] { "見開き：奇数始まり", "Spread 1-2, 3-4…" } },
            { "odd_tip", new[] { "1-2, 3-4, 5-6 … の組み合わせ (2)", "Pairs pages 1-2, 3-4, 5-6 … (2)" } },
            { "odd_menu", new[] { "見開き：奇数始まり (1-2, 3-4 …)", "Spread 1-2, 3-4 …" } },
            { "even", new[] { "見開き：偶数始まり", "Spread 1, 2-3…" } },
            { "even_tip", new[] { "1, 2-3, 4-5 … の組み合わせ (3)", "Shows page 1 alone, then pairs 2-3, 4-5 … (3)" } },
            { "even_menu", new[] { "見開き：偶数始まり (1, 2-3 …)", "Spread 1, 2-3 …" } },
            { "rotate", new[] { "回転 ↻", "Rotate ↻" } },
            { "rotate_tip", new[] { "表示中の見開き全体を右に90°回転 (R / Shift+R で左回転)。片方のページだけ回すときは Ctrl+R か右クリック", "Rotate the whole spread 90° clockwise (R, or Shift+R for counter-clockwise). Ctrl+R or right-click rotates one page only" } },
            { "rotate_cw", new[] { "見開き全体を右に90°回転 (R)", "Rotate spread clockwise (R)" } },
            { "rotate_ccw", new[] { "見開き全体を左に90°回転 (Shift+R)", "Rotate spread counter-clockwise (Shift+R)" } },
            { "rotate_page_cw", new[] { "このページだけ右に90°回転 (Ctrl+R)", "Rotate this page only clockwise (Ctrl+R)" } },
            { "rotate_page_ccw", new[] { "このページだけ左に90°回転 (Ctrl+Shift+R)", "Rotate this page only counter-clockwise (Ctrl+Shift+R)" } },
            { "reset_btn", new[] { "リセット ▾", "Reset ▾" } },
            { "reset_btn_tip", new[] { "表示設定やページのずらしを初期状態に戻す", "Reset view settings or page shifts" } },
            { "reset_all", new[] { "すべての表示設定をリセット", "Reset all view settings" } },
            { "reset_all_tip", new[] { "この本の綴じ方向・表示方式・回転・ページのずらしを初期状態 (右開き・見開き 1, 2-3…・回転なし・ずらしなし) に戻す。Ctrl+Z で取り消せる", "Reset this book's direction, layout, rotation and page shifts to the defaults (right to left, spread 1, 2-3…, no rotation, no shift). Ctrl+Z undoes it" } },
            { "reset_shift", new[] { "ページのずらしだけリセット", "Reset page shifts only" } },
            { "reset_shift_tip", new[] { "この本のページのずらしをすべて解除する。綴じ方向・表示方式・回転はそのまま。Ctrl+Z で取り消せる", "Clear all page shifts in this book. Direction, layout and rotation stay as they are. Ctrl+Z undoes it" } },
            { "offset_reset", new[] { "このページだけのずらしを解除", "Clear this page's own shift" } },
            { "shift_btn", new[] { "位置合わせ ▾", "Alignment ▾" } },
            { "shift_btn_tip", new[] { "見開きの左右のページのずれを直す", "Line up the two pages of a spread" } },
            { "shift_how", new[] { "ページをドラッグするか、Ctrl+クリックで選んで矢印キー (Shift で10倍) でずらす。", "Drag a page, or Ctrl+click it and use the arrow keys (Shift for 10×)." } },
            { "shift_scope", new[] { "ずらす範囲", "Apply shifts to" } },
            { "shift_this", new[] { "この見開きだけ", "This spread only" } },
            { "shift_all", new[] { "すべての見開き", "All spreads" } },
            { "shift_scope_tip", new[] { "「すべての見開き」では、左側か右側のページをずらすと、すべての見開きの同じ側のページが同じだけずれる", "With \"All spreads\", shifting the left or right page moves the page on that side in every spread by the same amount" } },
            { "undo", new[] { "↶ 元に戻す (Ctrl+Z)", "↶ Undo (Ctrl+Z)" } },
            { "redo", new[] { "↷ やり直す (Ctrl+Y)", "↷ Redo (Ctrl+Y)" } },
            { "progress", new[] { "進捗バー", "Progress bar" } },
            { "progress_tip", new[] { "画面の右端に読み進めた割合を常に表示 (P)", "Always show reading progress at the right edge (P)" } },
            { "full", new[] { "全画面", "Full screen" } },
            { "full_tip", new[] { "全画面 (F11 / F)", "Full screen (F11 / F)" } },
        };
    }

    static class WinRT
    {
        public static Task<T> AsTask<T>(WinFoundation.IAsyncOperation<T> op)
        {
            var t = new TaskCompletionSource<T>();
            op.Completed = (o, s) =>
            {
                if (s == WinFoundation.AsyncStatus.Completed) t.TrySetResult(o.GetResults());
                else if (s == WinFoundation.AsyncStatus.Error) t.TrySetException(o.ErrorCode);
                else t.TrySetCanceled();
            };
            return t.Task;
        }
        public static Task AsTask(WinFoundation.IAsyncAction op)
        {
            var t = new TaskCompletionSource<bool>();
            op.Completed = (o, s) =>
            {
                if (s == WinFoundation.AsyncStatus.Completed) t.TrySetResult(true);
                else if (s == WinFoundation.AsyncStatus.Error) t.TrySetException(o.ErrorCode);
                else t.TrySetCanceled();
            };
            return t.Task;
        }
        // UI スレッド以外から呼ぶこと
        public static T Wait<T>(WinFoundation.IAsyncOperation<T> op)
        {
            try { return AsTask(op).Result; }
            catch (AggregateException ae) { throw ae.InnerException; }
        }
        public static void Wait(WinFoundation.IAsyncAction op)
        {
            try { AsTask(op).Wait(); }
            catch (AggregateException ae) { throw ae.InnerException; }
        }
        public static byte[] ReadAll(WinStreams.InMemoryRandomAccessStream ms)
        {
            using (var r = new WinStreams.DataReader(ms.GetInputStreamAt(0)))
            {
                uint n = Wait(r.LoadAsync((uint)ms.Size));
                var buf = new byte[n];
                r.ReadBytes(buf);
                return buf;
            }
        }
    }

    static class Img
    {
        public static BitmapSource Decode(byte[] bytes, int decodeHeight, int decodeWidth)
        {
            var bi = new BitmapImage();
            bi.BeginInit();
            bi.CacheOption = BitmapCacheOption.OnLoad;
            bi.CreateOptions = BitmapCreateOptions.IgnoreColorProfile;
            bi.StreamSource = new MemoryStream(bytes);
            if (decodeHeight > 0) bi.DecodePixelHeight = decodeHeight;
            else if (decodeWidth > 0) bi.DecodePixelWidth = decodeWidth;
            bi.EndInit();
            bi.Freeze();
            return bi;
        }
        public static byte[] EncodeJpeg(BitmapSource src, int quality)
        {
            var enc = new JpegBitmapEncoder();
            enc.QualityLevel = quality;
            enc.Frames.Add(BitmapFrame.Create(src));
            using (var ms = new MemoryStream()) { enc.Save(ms); return ms.ToArray(); }
        }
        public static BitmapSource LoadFile(string path)
        {
            return Decode(File.ReadAllBytes(path), 0, 0);
        }
        // JPEG/PNG のヘッダーだけを読んで画素サイズを得る
        public static bool TryReadSize(Stream s, out int w, out int h)
        {
            w = 0; h = 0;
            var buf = new byte[256 * 1024];
            int n = 0, r;
            while (n < buf.Length && (r = s.Read(buf, n, buf.Length - n)) > 0) n += r;
            if (n > 24 && buf[0] == 0x89 && buf[1] == 0x50 && buf[2] == 0x4E && buf[3] == 0x47)
            {
                w = (buf[16] << 24) | (buf[17] << 16) | (buf[18] << 8) | buf[19];
                h = (buf[20] << 24) | (buf[21] << 16) | (buf[22] << 8) | buf[23];
                return w > 0 && h > 0;
            }
            if (n > 4 && buf[0] == 0xFF && buf[1] == 0xD8)
            {
                int i = 2;
                while (i + 9 < n)
                {
                    if (buf[i] != 0xFF) { i++; continue; }
                    int m = buf[i + 1];
                    if (m == 0xFF) { i++; continue; }
                    if (m == 0xD8 || m == 0x01 || (m >= 0xD0 && m <= 0xD7)) { i += 2; continue; }
                    int len = (buf[i + 2] << 8) | buf[i + 3];
                    if (m >= 0xC0 && m <= 0xCF && m != 0xC4 && m != 0xC8 && m != 0xCC)
                    {
                        h = (buf[i + 5] << 8) | buf[i + 6];
                        w = (buf[i + 7] << 8) | buf[i + 8];
                        return w > 0 && h > 0;
                    }
                    i += 2 + len;
                }
            }
            return false;
        }
    }

    // ------------------------------------------------------------------ ページソース (PDF / CBZ)
    interface IPageSource : IDisposable
    {
        int Count { get; }
        double Aspect(int i); // 幅 / 高さ
        BitmapSource Render(int i, int pixelHeight);
    }

    static class PageSources
    {
        public static bool IsSupported(string path)
        {
            string e = Path.GetExtension(path).ToLowerInvariant();
            return e == ".pdf" || e == ".cbz";
        }
        public static IPageSource Open(string path)
        {
            if (Path.GetExtension(path).ToLowerInvariant() == ".pdf") return new PdfSource(path);
            return new CbzSource(path);
        }
        public static BitmapSource Thumbnail(string path, int width)
        {
            if (Path.GetExtension(path).ToLowerInvariant() == ".pdf") return PdfSource.RenderFirstPage(path, width);
            return CbzSource.RenderFirstPage(path, width);
        }
    }

    sealed class PdfSource : IPageSource
    {
        static readonly Guid BmpEncoderId = new Guid("69be8bb4-d66d-47c8-865a-ed1589433782");
        WinPdf.PdfDocument doc;
        readonly object gate = new object();
        double[] aspects;

        static WinPdf.PdfDocument Load(string path)
        {
            var f = WinRT.Wait(WinStorage.StorageFile.GetFileFromPathAsync(Path.GetFullPath(path)));
            return WinRT.Wait(WinPdf.PdfDocument.LoadFromFileAsync(f));
        }

        public PdfSource(string path)
        {
            doc = Load(path);
            int n = (int)doc.PageCount;
            aspects = new double[n];
            for (int i = 0; i < n; i++)
            {
                using (var p = doc.GetPage((uint)i))
                {
                    var s = p.Size;
                    aspects[i] = (s.Height > 0 && s.Width > 0) ? s.Width / s.Height : 0.707;
                }
            }
        }
        public int Count { get { return aspects.Length; } }
        public double Aspect(int i) { return aspects[i]; }

        public BitmapSource Render(int i, int pixelHeight)
        {
            lock (gate)
            {
                if (doc == null) throw new ObjectDisposedException("PdfSource");
                using (var p = doc.GetPage((uint)i))
                {
                    var opt = new WinPdf.PdfPageRenderOptions();
                    opt.DestinationHeight = (uint)pixelHeight;
                    opt.DestinationWidth = (uint)Math.Max(1, Math.Round(pixelHeight * aspects[i]));
                    opt.BitmapEncoderId = BmpEncoderId;
                    using (var ms = new WinStreams.InMemoryRandomAccessStream())
                    {
                        WinRT.Wait(p.RenderToStreamAsync(ms, opt));
                        return Img.Decode(WinRT.ReadAll(ms), 0, 0);
                    }
                }
            }
        }

        public static BitmapSource RenderFirstPage(string path, int width)
        {
            var d = Load(path);
            if (d.PageCount == 0) throw new InvalidDataException("ページがありません");
            using (var p = d.GetPage(0))
            {
                var opt = new WinPdf.PdfPageRenderOptions();
                opt.DestinationWidth = (uint)width;
                opt.BitmapEncoderId = BmpEncoderId;
                using (var ms = new WinStreams.InMemoryRandomAccessStream())
                {
                    WinRT.Wait(p.RenderToStreamAsync(ms, opt));
                    return Img.Decode(WinRT.ReadAll(ms), 0, 0);
                }
            }
        }

        public void Dispose()
        {
            lock (gate) { doc = null; }
        }
    }

    sealed class CbzSource : IPageSource
    {
        static readonly string[] Exts = { ".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".tif", ".tiff" };
        FileStream fs;
        ZipArchive zip;
        List<ZipArchiveEntry> entries;
        double[] aspects;
        int[] heights;
        readonly object gate = new object();

        static List<ZipArchiveEntry> ImageEntries(ZipArchive z)
        {
            var list = z.Entries.Where(e => e.Length > 0
                && !e.FullName.StartsWith("__MACOSX", StringComparison.OrdinalIgnoreCase)
                && !Path.GetFileName(e.FullName).StartsWith(".")
                && Exts.Contains(Path.GetExtension(e.FullName).ToLowerInvariant())).ToList();
            list.Sort((a, b) => Natural.Compare(a.FullName, b.FullName));
            return list;
        }
        static ZipArchive OpenZip(FileStream f)
        {
            return new ZipArchive(f, ZipArchiveMode.Read, false, Encoding.GetEncoding(932));
        }
        static byte[] ReadEntry(ZipArchiveEntry e)
        {
            using (var s = e.Open())
            using (var ms = new MemoryStream((int)Math.Min(e.Length, int.MaxValue)))
            {
                s.CopyTo(ms);
                return ms.ToArray();
            }
        }

        public CbzSource(string path)
        {
            fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            zip = OpenZip(fs);
            entries = ImageEntries(zip);
            aspects = new double[entries.Count];
            heights = new int[entries.Count];
            for (int i = 0; i < entries.Count; i++)
            {
                int w, h;
                bool ok;
                using (var s = entries[i].Open()) ok = Img.TryReadSize(s, out w, out h);
                if (!ok)
                {
                    try
                    {
                        var dec = BitmapDecoder.Create(new MemoryStream(ReadEntry(entries[i])), BitmapCreateOptions.DelayCreation, BitmapCacheOption.None);
                        w = dec.Frames[0].PixelWidth; h = dec.Frames[0].PixelHeight;
                    }
                    catch { w = 0; h = 0; }
                }
                aspects[i] = (w > 0 && h > 0) ? (double)w / h : 0.707;
                heights[i] = h;
            }
        }
        public int Count { get { return entries.Count; } }
        public double Aspect(int i) { return aspects[i]; }

        public BitmapSource Render(int i, int pixelHeight)
        {
            byte[] bytes;
            lock (gate)
            {
                if (zip == null) throw new ObjectDisposedException("CbzSource");
                bytes = ReadEntry(entries[i]);
            }
            int dh = (heights[i] > 0 && pixelHeight < heights[i]) ? pixelHeight : 0;
            return Img.Decode(bytes, dh, 0);
        }

        public static BitmapSource RenderFirstPage(string path, int width)
        {
            using (var f = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var z = OpenZip(f))
            {
                var list = ImageEntries(z);
                if (list.Count == 0) throw new InvalidDataException("画像がありません");
                return Img.Decode(ReadEntry(list[0]), 0, width);
            }
        }

        public void Dispose()
        {
            lock (gate)
            {
                if (zip != null) { zip.Dispose(); zip = null; }
                if (fs != null) { fs.Dispose(); fs = null; }
            }
        }
    }

    // ------------------------------------------------------------------ 設定
    sealed class Config
    {
        public string LibraryPath = "";
        public int DefaultDir = 0;   // 0 = 右開き, 1 = 左開き
        public int DefaultMode = 2;  // 0 = 単ページ, 1 = 見開き(奇数始まり), 2 = 見開き(偶数始まり)
        public double WinLeft = double.NaN, WinTop = double.NaN, WinWidth = 1280, WinHeight = 860;
        public bool WinMax = false;
        public string Lang = "auto";     // auto / ja / en
        public string Separator = "_";   // サークル名とタイトルの区切り
        public bool TitleFirst = false;  // true なら「タイトル_サークル名」
        public bool GroupByCircle = false;
        public int ThumbSize = 1;        // 0 = 小, 1 = 中, 2 = 大
        public bool ShowProgress = false;
        public bool ShiftAll = false;    // ページのずらしをすべての見開きに適用する

        static string FilePath { get { return Path.Combine(Paths.DataDir, "config.txt"); } }

        public static Config Load()
        {
            var c = new Config();
            try
            {
                if (!File.Exists(FilePath)) return c;
                foreach (var line in File.ReadAllLines(FilePath, Encoding.UTF8))
                {
                    int i = line.IndexOf('=');
                    if (i <= 0) continue;
                    string k = line.Substring(0, i), v = line.Substring(i + 1);
                    double d;
                    switch (k)
                    {
                        case "library": c.LibraryPath = v; break;
                        case "dir": c.DefaultDir = v == "1" ? 1 : 0; break;
                        case "mode": int m; if (int.TryParse(v, out m) && m >= 0 && m <= 2) c.DefaultMode = m; break;
                        case "left": if (double.TryParse(v, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out d)) c.WinLeft = d; break;
                        case "top": if (double.TryParse(v, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out d)) c.WinTop = d; break;
                        case "width": if (double.TryParse(v, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out d) && d > 200) c.WinWidth = d; break;
                        case "height": if (double.TryParse(v, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out d) && d > 200) c.WinHeight = d; break;
                        case "max": c.WinMax = v == "1"; break;
                        case "lang": c.Lang = (v == "ja" || v == "en") ? v : "auto"; break;
                        case "sep": c.Separator = v; break;
                        case "order": c.TitleFirst = v == "title"; break;
                        case "group": c.GroupByCircle = v == "1"; break;
                        case "thumb": int t; if (int.TryParse(v, out t) && t >= 0 && t <= 2) c.ThumbSize = t; break;
                        case "progress": c.ShowProgress = v == "1"; break;
                        case "shiftall": c.ShiftAll = v == "1"; break;
                    }
                }
            }
            catch (Exception ex) { Paths.Log(ex); }
            return c;
        }

        public void Save()
        {
            try
            {
                var ci = System.Globalization.CultureInfo.InvariantCulture;
                var sb = new StringBuilder();
                sb.Append("library=").Append(LibraryPath).Append('\n');
                sb.Append("dir=").Append(DefaultDir).Append('\n');
                sb.Append("mode=").Append(DefaultMode).Append('\n');
                if (!double.IsNaN(WinLeft)) sb.Append("left=").Append(WinLeft.ToString(ci)).Append('\n');
                if (!double.IsNaN(WinTop)) sb.Append("top=").Append(WinTop.ToString(ci)).Append('\n');
                sb.Append("width=").Append(WinWidth.ToString(ci)).Append('\n');
                sb.Append("height=").Append(WinHeight.ToString(ci)).Append('\n');
                sb.Append("max=").Append(WinMax ? "1" : "0").Append('\n');
                sb.Append("lang=").Append(Lang).Append('\n');
                sb.Append("sep=").Append(Separator.Replace("\r", "").Replace("\n", "")).Append('\n');
                sb.Append("order=").Append(TitleFirst ? "title" : "circle").Append('\n');
                sb.Append("group=").Append(GroupByCircle ? "1" : "0").Append('\n');
                sb.Append("thumb=").Append(ThumbSize).Append('\n');
                sb.Append("progress=").Append(ShowProgress ? "1" : "0").Append('\n');
                sb.Append("shiftall=").Append(ShiftAll ? "1" : "0").Append('\n');
                Paths.WriteAtomic(FilePath, sb.ToString());
            }
            catch (Exception ex) { Paths.Log(ex); }
        }
    }

    sealed class BookSettings
    {
        public int Dir;   // 0 = 右開き, 1 = 左開き
        public int Mode;  // 0 = 単ページ, 1 = 見開き(奇数始まり), 2 = 見開き(偶数始まり)
        public int Page;
        public Dictionary<int, int> Rot = new Dictionary<int, int>(); // ページ番号 -> 90°単位の回転 (1〜3)
        public Dictionary<int, int> SRot = new Dictionary<int, int>(); // 見開きの若いページ番号 -> 見開き全体の回転 (1〜3)

        // ページ番号 -> 表示位置のずれ (ページの高さを 1 とした割合)。裁断のずれを見開きで揃えるため
        public Dictionary<int, Vector> Off = new Dictionary<int, Vector>();
        public Vector GetOff(int page) { Vector v; return Off.TryGetValue(page, out v) ? v : new Vector(); }
        // すべての見開きに共通のずれ。[0] = 画面の左側のページ, [1] = 右側のページ
        public Vector[] Side = new Vector[2];
        public bool HasShift { get { return Off.Count > 0 || Side[0] != new Vector() || Side[1] != new Vector(); } }
        public string SideText()
        {
            if (Side[0] == new Vector() && Side[1] == new Vector()) return "";
            var ci = CultureInfo.InvariantCulture;
            return string.Join(":", new[] { Side[0].X, Side[0].Y, Side[1].X, Side[1].Y }.Select(d => d.ToString("0.#####", ci)));
        }
        public void ParseSide(string t)
        {
            Side = new Vector[2];
            var a = t.Split(':');
            if (a.Length != 4) return;
            var ci = CultureInfo.InvariantCulture;
            var d = new double[4];
            for (int i = 0; i < 4; i++)
                if (!double.TryParse(a[i], NumberStyles.Float, ci, out d[i]) || Math.Abs(d[i]) >= 1) return;
            Side[0] = new Vector(d[0], d[1]); Side[1] = new Vector(d[2], d[3]);
        }
        public string OffText()
        {
            var ci = CultureInfo.InvariantCulture;
            return string.Join(",", Off.Where(kv => kv.Value.X != 0 || kv.Value.Y != 0).OrderBy(kv => kv.Key)
                .Select(kv => kv.Key + ":" + kv.Value.X.ToString("0.#####", ci) + ":" + kv.Value.Y.ToString("0.#####", ci)));
        }
        public void ParseOff(string t)
        {
            Off.Clear();
            var ci = CultureInfo.InvariantCulture;
            foreach (var part in t.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var a = part.Split(':');
                int k; double x, y;
                if (a.Length == 3 && int.TryParse(a[0], out k)
                    && double.TryParse(a[1], NumberStyles.Float, ci, out x) && double.TryParse(a[2], NumberStyles.Float, ci, out y)
                    && Math.Abs(x) < 1 && Math.Abs(y) < 1)
                    Off[k] = new Vector(x, y);
            }
        }
        public int GetRot(int page) { int r; return Rot.TryGetValue(page, out r) ? r : 0; }
        public int GetSpreadRot(int[] sp) { int r; return sp.Length == 2 && SRot.TryGetValue(sp[0], out r) ? r : 0; }
        public string RotText() { return RotText(Rot); }
        public static string RotText(Dictionary<int, int> d)
        {
            return string.Join(",", d.Where(kv => kv.Value != 0).OrderBy(kv => kv.Key).Select(kv => kv.Key + ":" + kv.Value));
        }
        public void ParseRot(string t) { ParseRot(t, Rot); }
        public static void ParseRot(string t, Dictionary<int, int> Rot)
        {
            Rot.Clear();
            foreach (var part in t.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var kv = part.Split(':');
                int k, v;
                if (kv.Length == 2 && int.TryParse(kv[0], out k) && int.TryParse(kv[1], out v) && v % 4 != 0) Rot[k] = ((v % 4) + 4) % 4;
            }
        }
        public BookSettings Clone()
        {
            var b = new BookSettings { Dir = Dir, Mode = Mode, Page = Page };
            foreach (var kv in Rot) b.Rot[kv.Key] = kv.Value;
            foreach (var kv in SRot) b.SRot[kv.Key] = kv.Value;
            foreach (var kv in Off) b.Off[kv.Key] = kv.Value;
            b.Side = new[] { Side[0], Side[1] };
            return b;
        }
    }

    // ファイルごとの設定。キーはライブラリからの相対パス (ライブラリ外なら絶対パス)
    sealed class BookStore
    {
        readonly Dictionary<string, BookSettings> map = new Dictionary<string, BookSettings>();
        static string FilePath { get { return Path.Combine(Paths.DataDir, "books.tsv"); } }

        public static BookStore Load()
        {
            var s = new BookStore();
            try
            {
                if (!File.Exists(FilePath)) return s;
                foreach (var line in File.ReadAllLines(FilePath, Encoding.UTF8))
                {
                    var p = line.Split('\t');
                    if (p.Length < 4) continue;
                    var b = new BookSettings();
                    int.TryParse(p[1], out b.Dir);
                    int.TryParse(p[2], out b.Mode);
                    int.TryParse(p[3], out b.Page);
                    if (p.Length >= 5) b.ParseRot(p[4]);
                    if (p.Length >= 6) BookSettings.ParseRot(p[5], b.SRot);
                    if (p.Length >= 7) b.ParseOff(p[6]);
                    if (p.Length >= 8) b.ParseSide(p[7]);
                    s.map[p[0]] = b;
                }
            }
            catch (Exception ex) { Paths.Log(ex); }
            return s;
        }
        public BookSettings Get(string key)
        {
            BookSettings b;
            return map.TryGetValue(key, out b) ? b : null;
        }
        public void Put(string key, BookSettings b) { map[key] = b; }
        public void Save()
        {
            try
            {
                var sb = new StringBuilder();
                foreach (var kv in map)
                    sb.Append(kv.Key).Append('\t').Append(kv.Value.Dir).Append('\t').Append(kv.Value.Mode).Append('\t').Append(kv.Value.Page).Append('\t').Append(kv.Value.RotText()).Append('\t').Append(BookSettings.RotText(kv.Value.SRot)).Append('\t').Append(kv.Value.OffText()).Append('\t').Append(kv.Value.SideText()).Append('\n');
                Paths.WriteAtomic(FilePath, sb.ToString());
            }
            catch (Exception ex) { Paths.Log(ex); }
        }
    }

    // ------------------------------------------------------------------ ライブラリ
    sealed class Book : INotifyPropertyChanged
    {
        public string Path { get; set; }
        public string FileName { get; set; }
        public string Name;          // 拡張子を除いたファイル名
        public bool HasCircle;
        public string Circle = "";   // HasCircle のときだけ意味を持つ
        public string Title = "";
        public string SearchKey;
        public long Size;
        public DateTime MTime;

        internal ImageSource thumb;
        internal bool requested;
        internal bool broken;
        string label = "";

        public ImageSource Thumb
        {
            get
            {
                if (thumb == null && !requested)
                {
                    requested = true;
                    if (ThumbService.Instance != null) ThumbService.Instance.Request(this);
                }
                return thumb;
            }
        }
        public string Overlay { get { return broken ? L.T("cannot_read") : ""; } }
        public string Label { get { return label; } }
        internal void SetThumb(ImageSource s) { thumb = s; Raise("Thumb"); }
        internal void SetBroken() { broken = true; Raise("Overlay"); }
        internal void RefreshOverlay() { if (broken) Raise("Overlay"); }
        internal void SetLabel(string s) { if (label != s) { label = s; Raise("Label"); } }

        public event PropertyChangedEventHandler PropertyChanged;
        void Raise(string n) { var h = PropertyChanged; if (h != null) h(this, new PropertyChangedEventArgs(n)); }

        // 区切り文字で「サークル名」と「タイトル」に分ける。区切りが空なら分けない。
        // サークル名が先なら最初の区切りで、タイトルが先なら最後の区切りで分ける (タイトル中の区切り文字を許すため)
        public void Parse(string sep, bool titleFirst)
        {
            int i = string.IsNullOrEmpty(sep) ? -1
                : titleFirst ? Name.LastIndexOf(sep, StringComparison.Ordinal) : Name.IndexOf(sep, StringComparison.Ordinal);
            string left = i > 0 ? Name.Substring(0, i).Trim() : "";
            string right = i > 0 ? Name.Substring(i + sep.Length).Trim() : "";
            if (left.Length > 0 && right.Length > 0)
            {
                HasCircle = true;
                Circle = titleFirst ? right : left;
                Title = titleFirst ? left : right;
            }
            else
            {
                HasCircle = false;
                Circle = "";
                Title = Name;
            }
        }

        public static Book FromFile(FileInfo fi, string sep, bool titleFirst)
        {
            var b = new Book();
            b.Path = fi.FullName;
            b.FileName = fi.Name;
            b.Size = fi.Length;
            b.MTime = fi.LastWriteTimeUtc;
            b.Name = System.IO.Path.GetFileNameWithoutExtension(fi.Name);
            b.Parse(sep, titleFirst);
            b.SearchKey = TextNorm.Norm(b.Name);
            return b;
        }
    }

    static class Library
    {
        public static List<Book> Scan(string root, string sep, bool titleFirst)
        {
            var list = new List<Book>();
            var stack = new Stack<string>();
            stack.Push(root);
            while (stack.Count > 0)
            {
                string d = stack.Pop();
                try
                {
                    var di = new DirectoryInfo(d);
                    foreach (var fi in di.EnumerateFiles())
                        if (PageSources.IsSupported(fi.Name)) list.Add(Book.FromFile(fi, sep, titleFirst));
                    foreach (var sub in di.EnumerateDirectories())
                        if ((sub.Attributes & (FileAttributes.Hidden | FileAttributes.System)) == 0 && sub.Name != "DoujinViewer_data")
                            stack.Push(sub.FullName);
                }
                catch (Exception ex) { Paths.Log("scan: " + d + ": " + ex.Message); }
            }
            return list;
        }

        public static List<Book> SortByName(IEnumerable<Book> books)
        {
            var list = books.ToList();
            list.Sort((a, b) => Natural.Compare(a.Name, b.Name));
            return list;
        }

        // サークル名順 (サークル名なしは最後)、同じサークル内はタイトル順
        public static List<Book> SortByCircle(IEnumerable<Book> books)
        {
            var list = books.ToList();
            list.Sort((a, b) =>
            {
                if (a.HasCircle != b.HasCircle) return a.HasCircle ? -1 : 1;
                int c = Natural.Compare(a.Circle, b.Circle);
                if (c != 0) return c;
                return Natural.Compare(a.Title, b.Title);
            });
            return list;
        }
    }

    sealed class ThumbService
    {
        public static ThumbService Instance;
        public const int ThumbWidth = 320;
        const int MaxInMemory = 400;
        readonly Stack<Book> stack = new Stack<Book>();
        readonly object gate = new object();
        readonly LinkedList<Book> lru = new LinkedList<Book>();
        readonly Dispatcher disp;

        public ThumbService(Dispatcher d)
        {
            disp = d;
            for (int i = 0; i < 2; i++)
            {
                var t = new Thread(Loop);
                t.IsBackground = true;
                t.Priority = ThreadPriority.BelowNormal;
                t.Name = "thumb" + i;
                t.Start();
            }
        }
        public void Request(Book b)
        {
            lock (gate) { stack.Push(b); Monitor.Pulse(gate); }
        }
        public void Clear()
        {
            lock (gate) { stack.Clear(); }
            lru.Clear();
        }
        void Loop()
        {
            while (true)
            {
                Book b;
                lock (gate)
                {
                    while (stack.Count == 0) Monitor.Wait(gate);
                    b = stack.Pop();
                }
                ImageSource img = null;
                try { img = Load(b); }
                catch (Exception ex) { Paths.Log("thumb: " + b.Path + ": " + ex.Message); }
                var bb = b; var ii = img;
                disp.BeginInvoke(DispatcherPriority.Background, (Action)(() => Done(bb, ii)));
            }
        }
        void Done(Book b, ImageSource img)
        {
            if (img == null) { b.SetBroken(); return; }
            b.SetThumb(img);
            lru.AddLast(b);
            while (lru.Count > MaxInMemory)
            {
                var o = lru.First.Value;
                lru.RemoveFirst();
                o.thumb = null;
                o.requested = false;
            }
        }
        static string Hash(string s)
        {
            using (var md5 = MD5.Create())
            {
                var h = md5.ComputeHash(Encoding.UTF8.GetBytes(s));
                var sb = new StringBuilder();
                foreach (var x in h) sb.Append(x.ToString("x2"));
                return sb.ToString();
            }
        }
        static ImageSource Load(Book b)
        {
            string f = System.IO.Path.Combine(Paths.ThumbDir, Hash(b.Path.ToLowerInvariant() + "|" + b.Size + "|" + b.MTime.Ticks) + ".jpg");
            if (!File.Exists(f))
            {
                var src = PageSources.Thumbnail(b.Path, ThumbWidth);
                File.WriteAllBytes(f, Img.EncodeJpeg(src, 85));
            }
            return Img.LoadFile(f);
        }
    }

    sealed class HeaderRow
    {
        public string Text { get; set; }
        public string CountText { get; set; }
    }
    sealed class BookRow
    {
        public List<Book> Books { get; set; }
    }
    sealed class CircleItem
    {
        public string Name;
        public string Display { get; set; }
        public override string ToString() { return Display; }
    }
    sealed class RowSelector : DataTemplateSelector
    {
        public DataTemplate Header, Row;
        public override DataTemplate SelectTemplate(object item, DependencyObject container)
        {
            return item is HeaderRow ? Header : Row;
        }
    }

    // ------------------------------------------------------------------ 見開き描画
    // 左右のページを隙間なく並べ、継ぎ目をデバイスピクセルに揃えて描く
    sealed class SpreadView : FrameworkElement
    {
        int count;
        int rot; // 見開き全体の回転 (90°単位)
        readonly BitmapSource[] imgs = new BitmapSource[2];
        readonly Vector[] offs = new Vector[2]; // 左右それぞれのずれ (ページの高さに対する割合)
        int selected = -1;                      // 位置を調整中の側 (0 = 左, 1 = 右)
        static readonly Pen SelPen = FrozenPen();
        static Pen FrozenPen() { var p = new Pen(new SolidColorBrush(Color.FromArgb(0xC0, 0x3D, 0x8B, 0xFF)), 2); p.Freeze(); return p; }
        readonly double[] aspects = new double[2];
        static readonly Brush Placeholder = Frozen(Color.FromRgb(0x18, 0x18, 0x18));
        static Brush Frozen(Color c) { var b = new SolidColorBrush(c); b.Freeze(); return b; }

        public SpreadView()
        {
            RenderOptions.SetBitmapScalingMode(this, BitmapScalingMode.HighQuality);
        }
        public void Set(int n, BitmapSource left, double leftAspect, BitmapSource right, double rightAspect, int rotation)
        {
            count = n;
            rot = ((rotation % 4) + 4) % 4;
            imgs[0] = left; aspects[0] = leftAspect;
            imgs[1] = right; aspects[1] = rightAspect;
            InvalidateVisual();
        }
        public void SetOffsets(Vector left, Vector right, int sel)
        {
            offs[0] = left; offs[1] = right; selected = sel;
            InvalidateVisual();
        }

        // ページ1枚の高さ (DIP)。ずれの割合と画面上の距離の換算に使う
        public double PageHeight
        {
            get
            {
                if (count == 0) return 0;
                double W, H; Matrix m;
                Frame(out W, out H, out m);
                double sum = count == 2 ? aspects[0] + aspects[1] : aspects[0];
                return Math.Min(H, W / sum);
            }
        }

        // 画面上の移動量を、見開きを回転する前の座標系での移動量に直す
        public Vector ToLocal(Vector v)
        {
            double W, H; Matrix m;
            Frame(out W, out H, out m);
            if (rot == 0) return v;
            m.Invert();
            return m.Transform(v);
        }

        public event Action DpiChangedEvent;
        protected override void OnDpiChanged(DpiScale oldDpi, DpiScale newDpi)
        {
            base.OnDpiChanged(oldDpi, newDpi);
            var h = DpiChangedEvent; if (h != null) h();
        }
        static double Snap(double v, double k) { return Math.Round(v * k) / k; }

        // 見開きを回転したときは、回転前の座標系 (幅 W, 高さ H) で並べてから回す
        void Frame(out double W, out double H, out Matrix m)
        {
            W = ActualWidth; H = ActualHeight;
            m = Matrix.Identity;
            if (rot == 0) return;
            double w = W, h = H;
            if (rot % 2 == 1) { W = h; H = w; }
            m.Translate(-W / 2, -H / 2);
            m.Rotate(rot * 90);
            m.Translate(w / 2, h / 2);
        }

        // 画面上の点が左右どちらのページ上か (0 = 左, 1 = 右, -1 = ページ外)
        public int SideAt(Point pt)
        {
            if (count == 0) return -1;
            double W, H; Matrix m;
            Frame(out W, out H, out m);
            if (rot != 0) { m.Invert(); pt = m.Transform(pt); }
            double x = pt.X;
            double sum = count == 2 ? aspects[0] + aspects[1] : aspects[0];
            double s = Math.Min(H, W / sum);
            double x0 = (W - sum * s) / 2;
            if (x < x0 || x > x0 + sum * s) return -1;
            if (count == 1) return 0;
            return x < x0 + aspects[0] * s ? 0 : 1;
        }

        protected override void OnRender(DrawingContext dc)
        {
            dc.DrawRectangle(Brushes.Black, null, new Rect(0, 0, ActualWidth, ActualHeight));
            double W, H; Matrix m;
            Frame(out W, out H, out m);
            if (count == 0 || W <= 0 || H <= 0) return;
            var dpi = VisualTreeHelper.GetDpi(this);
            double kx = dpi.DpiScaleX, ky = dpi.DpiScaleY;
            if (rot % 2 == 1) { double t = kx; kx = ky; ky = t; }
            if (rot != 0) dc.PushTransform(new MatrixTransform(m));
            double sum = count == 2 ? aspects[0] + aspects[1] : aspects[0];
            double s = Math.Min(H, W / sum);
            double total = sum * s;
            double x0raw = (W - total) / 2, y0raw = (H - s) / 2;
            double x0 = Snap(x0raw, kx), x1 = Snap(x0raw + total, kx);
            double y0 = Snap(y0raw, ky), y1 = Snap(y0raw + s, ky);
            if (count == 1)
            {
                Draw(dc, imgs[0], new Rect(x0, y0, x1 - x0, y1 - y0), offs[0], s, kx, ky, selected == 0);
            }
            else
            {
                double seam = Snap(x0raw + aspects[0] * s, kx);
                Draw(dc, imgs[0], new Rect(x0, y0, seam - x0, y1 - y0), offs[0], s, kx, ky, selected == 0);
                Draw(dc, imgs[1], new Rect(seam, y0, x1 - seam, y1 - y0), offs[1], s, kx, ky, selected == 1);
            }
            if (rot != 0) dc.Pop();
        }
        // ずれは自分の枠の中だけで反映し、隣のページには重ねない
        static void Draw(DrawingContext dc, BitmapSource img, Rect r, Vector off, double s, double kx, double ky, bool sel)
        {
            if (r.Width <= 0 || r.Height <= 0) return;
            bool shifted = off.X != 0 || off.Y != 0;
            var ir = r;
            if (shifted)
            {
                ir.Offset(Snap(off.X * s, kx), Snap(off.Y * s, ky));
                dc.PushClip(new RectangleGeometry(r));
            }
            if (img != null) dc.DrawImage(img, ir);
            else dc.DrawRectangle(Placeholder, null, ir);
            if (shifted) dc.Pop();
            if (sel) dc.DrawRectangle(null, SelPen, new Rect(r.X + 1, r.Y + 1, Math.Max(0, r.Width - 2), Math.Max(0, r.Height - 2)));
        }
    }

    sealed class RenderJob
    {
        public IPageSource Src;
        public int Page;
        public int Height;
        public int Rot;
    }

    // ビューア用の描画スレッド。新しい要求が来たら古い要求は捨てる
    sealed class RenderWorker
    {
        readonly object gate = new object();
        List<RenderJob> jobs = new List<RenderJob>();
        readonly Dispatcher disp;
        readonly Action<RenderJob, BitmapSource, Exception> done;

        public RenderWorker(Dispatcher d, Action<RenderJob, BitmapSource, Exception> onDone)
        {
            disp = d; done = onDone;
            var t = new Thread(Loop);
            t.IsBackground = true;
            t.Name = "render";
            t.Start();
        }
        public void Set(List<RenderJob> list)
        {
            lock (gate) { jobs = list; Monitor.Pulse(gate); }
        }
        void Loop()
        {
            while (true)
            {
                RenderJob j;
                lock (gate)
                {
                    while (jobs.Count == 0) Monitor.Wait(gate);
                    j = jobs[0];
                    jobs.RemoveAt(0);
                }
                BitmapSource bmp = null; Exception err = null;
                try
                {
                    bmp = j.Src.Render(j.Page, j.Height);
                    if (j.Rot != 0)
                    {
                        var tb = new TransformedBitmap(bmp, new RotateTransform(90 * j.Rot));
                        tb.Freeze();
                        bmp = tb;
                    }
                }
                catch (Exception ex) { err = ex; }
                var jj = j; var bb = bmp; var ee = err;
                disp.BeginInvoke(DispatcherPriority.Normal, (Action)(() => done(jj, bb, ee)));
            }
        }
    }

    // ------------------------------------------------------------------ フォルダ選択ダイアログ (Windows 標準)
    static class FolderPicker
    {
        [ComImport, Guid("DC1C5A9C-E88A-4dde-A5A1-60F82A20AEF7")]
        class FileOpenDialogCo { }

        [ComImport, Guid("42f85136-db7e-439c-85f1-e4075d135fc8"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IFileDialog
        {
            [PreserveSig] int Show(IntPtr parent);
            void SetFileTypes(uint c, IntPtr specs);
            void SetFileTypeIndex(uint i);
            void GetFileTypeIndex(out uint i);
            void Advise(IntPtr sink, out uint cookie);
            void Unadvise(uint cookie);
            void SetOptions(uint fos);
            void GetOptions(out uint fos);
            void SetDefaultFolder(IShellItem si);
            void SetFolder(IShellItem si);
            void GetFolder(out IShellItem si);
            void GetCurrentSelection(out IShellItem si);
            void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string name);
            void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string name);
            void SetTitle([MarshalAs(UnmanagedType.LPWStr)] string title);
            void SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string text);
            void SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string label);
            void GetResult(out IShellItem si);
        }

        [ComImport, Guid("43826d1e-e718-42ee-bc55-a1e261c37bfe"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IShellItem
        {
            void BindToHandler(IntPtr pbc, [MarshalAs(UnmanagedType.LPStruct)] Guid bhid, [MarshalAs(UnmanagedType.LPStruct)] Guid riid, out IntPtr ppv);
            void GetParent(out IShellItem parent);
            void GetDisplayName(uint sigdn, [MarshalAs(UnmanagedType.LPWStr)] out string name);
            void GetAttributes(uint mask, out uint attrs);
            void Compare(IShellItem si, uint hint, out int order);
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
        static extern void SHCreateItemFromParsingName(string path, IntPtr pbc, [MarshalAs(UnmanagedType.LPStruct)] Guid riid, out IShellItem item);

        public static string Pick(Window owner, string initial)
        {
            var dlg = (IFileDialog)new FileOpenDialogCo();
            try
            {
                uint opt;
                dlg.GetOptions(out opt);
                dlg.SetOptions(opt | 0x20 | 0x40); // FOS_PICKFOLDERS | FOS_FORCEFILESYSTEM
                dlg.SetTitle(L.T("pick_title"));
                if (!string.IsNullOrEmpty(initial) && Directory.Exists(initial))
                {
                    try
                    {
                        IShellItem it;
                        SHCreateItemFromParsingName(initial, IntPtr.Zero, typeof(IShellItem).GUID, out it);
                        dlg.SetFolder(it);
                    }
                    catch { }
                }
                if (dlg.Show(new WindowInteropHelper(owner).Handle) != 0) return null;
                IShellItem res;
                dlg.GetResult(out res);
                string p;
                res.GetDisplayName(0x80058000, out p); // SIGDN_FILESYSPATH
                return p;
            }
            finally { Marshal.ReleaseComObject(dlg); }
        }
    }

    // ------------------------------------------------------------------ メインウィンドウ
    sealed class MainWindow : Window
    {
        const string Xaml = @"
<Grid xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation'
      xmlns:x='http://schemas.microsoft.com/winfx/2006/xaml'>
  <Grid.Resources>
    <Style TargetType='Button'>
      <Setter Property='Foreground' Value='#EEEEEE'/>
      <Setter Property='Background' Value='#333333'/>
      <Setter Property='Padding' Value='12,6'/>
      <Setter Property='Margin' Value='2,0'/>
      <Setter Property='Focusable' Value='False'/>
      <Setter Property='Cursor' Value='Hand'/>
      <Setter Property='Template'>
        <Setter.Value>
          <ControlTemplate TargetType='Button'>
            <Border x:Name='b' Background='{TemplateBinding Background}' CornerRadius='3' Padding='{TemplateBinding Padding}'>
              <ContentPresenter HorizontalAlignment='Center' VerticalAlignment='Center'/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property='IsMouseOver' Value='True'><Setter TargetName='b' Property='Background' Value='#4A4A4A'/></Trigger>
              <Trigger Property='Tag' Value='on'><Setter TargetName='b' Property='Background' Value='#2D6CDF'/></Trigger>
              <Trigger Property='IsEnabled' Value='False'><Setter TargetName='b' Property='Opacity' Value='0.4'/></Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
    <DataTemplate x:Key='HeaderTpl'>
      <Border Padding='14,16,12,4'>
        <TextBlock Foreground='#F0F0F0' FontSize='16' FontWeight='Bold' TextTrimming='CharacterEllipsis'>
          <Run Text='{Binding Text, Mode=OneWay}'/><Run Text='{Binding CountText, Mode=OneWay}' Foreground='#888888' FontSize='12' FontWeight='Normal'/>
        </TextBlock>
      </Border>
    </DataTemplate>
  </Grid.Resources>

  <Grid x:Name='LibraryView' Background='#1E1E1E'>
    <Grid.RowDefinitions><RowDefinition Height='Auto'/><RowDefinition/></Grid.RowDefinitions>
    <DockPanel Background='#2A2A2A' LastChildFill='True'>
      <Button x:Name='BtnFolder' DockPanel.Dock='Right' Margin='2,8,10,8'/>
      <Button x:Name='BtnRefresh' DockPanel.Dock='Right' Margin='2,8'/>
      <Button x:Name='BtnSettings' DockPanel.Dock='Right' Content='⚙' Margin='2,8' Padding='10,4' FontSize='15'/>
      <Border DockPanel.Dock='Right' Width='12'/>
      <Button x:Name='BtnSizeL' DockPanel.Dock='Right' Margin='0,8' MinWidth='36'/>
      <Button x:Name='BtnSizeM' DockPanel.Dock='Right' Margin='0,8' MinWidth='36'/>
      <Button x:Name='BtnSizeS' DockPanel.Dock='Right' Margin='0,8' MinWidth='36'/>
      <Border DockPanel.Dock='Right' Width='12'/>
      <Button x:Name='BtnViewCircle' DockPanel.Dock='Right' Margin='0,8'/>
      <Button x:Name='BtnViewList' DockPanel.Dock='Right' Margin='0,8'/>
      <TextBlock x:Name='LblCount' DockPanel.Dock='Right' Foreground='#999999' VerticalAlignment='Center' Margin='12,0'/>
      <Grid Margin='10,8'>
        <Grid.ColumnDefinitions><ColumnDefinition Width='*' MaxWidth='440'/><ColumnDefinition Width='0.001*'/></Grid.ColumnDefinitions>
        <TextBox x:Name='SearchBox' MinWidth='140' Background='#333333' Foreground='#EEEEEE' CaretBrush='#EEEEEE' BorderBrush='#555555' Padding='6,4' VerticalContentAlignment='Center'/>
        <TextBlock x:Name='SearchHint' Foreground='#888888' Margin='10,0,0,0' VerticalAlignment='Center' IsHitTestVisible='False' TextTrimming='CharacterEllipsis'/>
      </Grid>
    </DockPanel>
    <Popup x:Name='SettingsPopup' StaysOpen='False' Placement='Bottom' AllowsTransparency='True' PopupAnimation='None'>
      <Border Background='#2E2E2E' BorderBrush='#555555' BorderThickness='1' CornerRadius='4' Padding='16,14' Width='360'>
        <StackPanel>
          <TextBlock x:Name='LblLang' Foreground='#DDDDDD' Margin='0,0,0,6'/>
          <StackPanel Orientation='Horizontal'>
            <Button x:Name='BtnLangAuto' Margin='0,0,4,0'/>
            <Button x:Name='BtnLangJa' Content='日本語' Margin='0,0,4,0'/>
            <Button x:Name='BtnLangEn' Content='English'/>
          </StackPanel>
          <TextBlock x:Name='LblSep' Foreground='#DDDDDD' Margin='0,16,0,6' TextWrapping='Wrap'/>
          <TextBox x:Name='SepBox' Width='90' HorizontalAlignment='Left' Background='#333333' Foreground='#EEEEEE' CaretBrush='#EEEEEE' BorderBrush='#555555' Padding='6,3' FontSize='14'/>
          <TextBlock x:Name='LblSepHint' Foreground='#999999' FontSize='11' Margin='0,6,0,0' TextWrapping='Wrap'/>
          <TextBlock x:Name='LblOrder' Foreground='#DDDDDD' Margin='0,16,0,6'/>
          <StackPanel Orientation='Horizontal'>
            <Button x:Name='BtnOrderCircle' Margin='0,0,4,0'/>
            <Button x:Name='BtnOrderTitle'/>
          </StackPanel>
        </StackPanel>
      </Border>
    </Popup>
    <Grid Grid.Row='1'>
      <Grid.ColumnDefinitions><ColumnDefinition x:Name='CircleColumn' Width='0'/><ColumnDefinition/></Grid.ColumnDefinitions>
      <ListBox x:Name='CircleList' Background='#252525' Foreground='#DDDDDD' BorderThickness='0' Padding='0,6' Visibility='Collapsed'
               ScrollViewer.HorizontalScrollBarVisibility='Disabled' VirtualizingPanel.IsVirtualizing='True'/>
      <ItemsControl x:Name='BookGrid' Grid.Column='1' Focusable='False'
                    VirtualizingPanel.IsVirtualizing='True' VirtualizingPanel.VirtualizationMode='Recycling'
                    VirtualizingPanel.ScrollUnit='Pixel' VirtualizingPanel.CacheLength='1' VirtualizingPanel.CacheLengthUnit='Page'>
        <ItemsControl.Template>
          <ControlTemplate TargetType='ItemsControl'>
            <ScrollViewer CanContentScroll='True' HorizontalScrollBarVisibility='Disabled' VerticalScrollBarVisibility='Auto' Focusable='False'>
              <ItemsPresenter/>
            </ScrollViewer>
          </ControlTemplate>
        </ItemsControl.Template>
        <ItemsControl.ItemsPanel><ItemsPanelTemplate><VirtualizingStackPanel/></ItemsPanelTemplate></ItemsControl.ItemsPanel>
      </ItemsControl>
      <TextBlock x:Name='EmptyMsg' Grid.Column='1' Foreground='#AAAAAA' FontSize='15' TextAlignment='Center'
                 HorizontalAlignment='Center' VerticalAlignment='Center' TextWrapping='Wrap' Margin='20'/>
    </Grid>
  </Grid>

  <Grid x:Name='ViewerView' Background='Black' Visibility='Collapsed' Focusable='True' FocusVisualStyle='{x:Null}'>
    <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width='Auto'/></Grid.ColumnDefinitions>
    <Border x:Name='SpreadHost'/>
    <Grid x:Name='ProgressStrip' Grid.Column='1' Width='6' Background='#2A2A2A' Visibility='Collapsed'>
      <Grid.RowDefinitions><RowDefinition x:Name='ProgDone' Height='0*'/><RowDefinition x:Name='ProgRest' Height='1*'/></Grid.RowDefinitions>
      <Border Background='#2D6CDF'/>
    </Grid>
    <TextBlock x:Name='ViewerMsg' Grid.ColumnSpan='2' Foreground='#CCCCCC' FontSize='15' HorizontalAlignment='Center' VerticalAlignment='Center' TextWrapping='Wrap' Margin='40' IsHitTestVisible='False'/>
    <Popup x:Name='ShiftPopup' StaysOpen='False' Placement='Top' AllowsTransparency='True' PopupAnimation='None'>
      <Border Background='#2E2E2E' BorderBrush='#555555' BorderThickness='1' CornerRadius='4' Padding='14,12' Width='340' Margin='0,0,0,6'>
        <StackPanel>
          <TextBlock x:Name='LblShiftHow' Foreground='#BBBBBB' FontSize='12' TextWrapping='Wrap' Margin='0,0,0,12'/>
          <TextBlock x:Name='LblShiftScope' Foreground='#DDDDDD' Margin='0,0,0,6'/>
          <StackPanel Orientation='Horizontal'>
            <Button x:Name='BtnShiftThis' Margin='0,0,4,0'/>
            <Button x:Name='BtnShiftAll'/>
          </StackPanel>
          <StackPanel Orientation='Horizontal' Margin='0,14,0,0'>
            <Button x:Name='BtnUndo' Margin='0,0,4,0'/>
            <Button x:Name='BtnRedo'/>
          </StackPanel>
        </StackPanel>
      </Border>
    </Popup>
    <Popup x:Name='ResetPopup' StaysOpen='False' Placement='Top' AllowsTransparency='True' PopupAnimation='None'>
      <Border Background='#2E2E2E' BorderBrush='#555555' BorderThickness='1' CornerRadius='4' Padding='10' Margin='0,0,0,6'>
        <StackPanel>
          <Button x:Name='BtnResetShift' HorizontalContentAlignment='Left' Margin='0,0,0,4'/>
          <Button x:Name='BtnResetAll' HorizontalContentAlignment='Left'/>
        </StackPanel>
      </Border>
    </Popup>
    <Border x:Name='Bar' Grid.ColumnSpan='2' VerticalAlignment='Bottom' Background='#E6202020' Padding='8' Visibility='Collapsed'>
      <DockPanel LastChildFill='True'>
        <Button x:Name='BtnBack' DockPanel.Dock='Left'/>
        <Border DockPanel.Dock='Left' Width='12'/>
        <Button x:Name='BtnRtl' DockPanel.Dock='Left'/>
        <Button x:Name='BtnLtr' DockPanel.Dock='Left'/>
        <Border DockPanel.Dock='Left' Width='12'/>
        <Button x:Name='BtnSingle' DockPanel.Dock='Left'/>
        <Button x:Name='BtnOdd' DockPanel.Dock='Left'/>
        <Button x:Name='BtnEven' DockPanel.Dock='Left'/>
        <Border DockPanel.Dock='Left' Width='12'/>
        <Button x:Name='BtnRot' DockPanel.Dock='Left'/>
        <Button x:Name='BtnShift' DockPanel.Dock='Left'/>
        <Button x:Name='BtnReset' DockPanel.Dock='Left'/>
        <Button x:Name='BtnProgress' DockPanel.Dock='Left'/>
        <Button x:Name='BtnFull' DockPanel.Dock='Left'/>
        <TextBlock x:Name='PageLabel' DockPanel.Dock='Right' Foreground='#EEEEEE' VerticalAlignment='Center' Margin='12,0,6,0' MinWidth='80' TextAlignment='Right'/>
        <Slider x:Name='PageSlider' VerticalAlignment='Center' Margin='12,0,0,0' Focusable='False' IsSnapToTickEnabled='True' TickFrequency='1' Minimum='0'/>
      </DockPanel>
    </Border>
  </Grid>
</Grid>";

        // 本の1マス。@W@ = 画像の幅, @H@ = 画像の高さ, @C@ = マスの幅, @F@ = 文字の大きさ, @T@ = 題名欄の高さ
        const string RowXaml = @"
<DataTemplate xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation'>
  <ItemsControl ItemsSource='{Binding Books}' Margin='8,0,0,0' Focusable='False'>
    <ItemsControl.ItemsPanel><ItemsPanelTemplate><StackPanel Orientation='Horizontal'/></ItemsPanelTemplate></ItemsControl.ItemsPanel>
    <ItemsControl.ItemTemplate>
      <DataTemplate>
        <Border Width='@C@' Margin='0,4' Padding='6' CornerRadius='4' Cursor='Hand' ToolTip='{Binding FileName}'>
          <Border.Style>
            <Style TargetType='Border'>
              <Setter Property='Background' Value='Transparent'/>
              <Style.Triggers><Trigger Property='IsMouseOver' Value='True'><Setter Property='Background' Value='#3A3A3A'/></Trigger></Style.Triggers>
            </Style>
          </Border.Style>
          <StackPanel>
            <Grid Width='@W@' Height='@H@' Background='#2A2A2A'>
              <Image Source='{Binding Thumb}' Stretch='Uniform' RenderOptions.BitmapScalingMode='HighQuality'/>
              <TextBlock Text='{Binding Overlay}' Foreground='#AAAAAA' HorizontalAlignment='Center' VerticalAlignment='Center'/>
            </Grid>
            <TextBlock Text='{Binding Label}' Foreground='#DDDDDD' FontSize='@F@' Margin='0,5,0,0' TextWrapping='Wrap' TextTrimming='CharacterEllipsis' Height='@T@'/>
          </StackPanel>
        </Border>
      </DataTemplate>
    </ItemsControl.ItemTemplate>
  </ItemsControl>
</DataTemplate>";

        static readonly int[] ThumbWidths = { 120, 160, 220 };

        readonly Config config;
        readonly BookStore store;
        readonly string startupFile;

        Grid root, libraryView, viewerView, progressStrip;
        RowDefinition progDone, progRest;
        ColumnDefinition circleColumn;
        TextBox searchBox, sepBox;
        TextBlock searchHint, lblCount, emptyMsg, viewerMsg, pageLabel, lblLang, lblSep, lblSepHint, lblOrder;
        ListBox circleList;
        ItemsControl bookGrid;
        Border bar;
        Slider pageSlider;
        Popup settingsPopup, shiftPopup, resetPopup;
        TextBlock lblShiftHow, lblShiftScope;
        Button btnShift, btnShiftThis, btnShiftAll, btnUndo, btnRedo, btnResetShift, btnResetAll;
        Button btnFolder, btnRefresh, btnSettings, btnSizeS, btnSizeM, btnSizeL, btnViewList, btnViewCircle;
        Button btnLangAuto, btnLangJa, btnLangEn, btnOrderCircle, btnOrderTitle;
        Button btnBack, btnRtl, btnLtr, btnSingle, btnOdd, btnEven, btnRot, btnReset, btnProgress, btnFull;
        SpreadView spreadView;
        RowSelector rowSelector;
        DataTemplate headerTpl;
        int cellWidth;

        List<Book> books = new List<Book>();
        List<Book> byName = new List<Book>(), byCircle = new List<Book>();
        int lastCols = -1;
        bool suppressCircleEvent, settingsWasOpen;
        readonly DispatcherTimer searchTimer, sepTimer, resizeTimer, viewerResizeTimer, barTimer, cursorTimer;
        int scanToken;
        int libState; // 0 = 未設定, 1 = 見つからない, 2 = 読み込み中, 3 = 読み込み済み

        // ビューアの状態
        IPageSource src;
        string srcPath, srcKey;
        BookSettings bs;
        List<int[]> spreads = new List<int[]>();
        int spreadIdx;
        readonly Dictionary<int, BitmapSource> pageCache = new Dictionary<int, BitmapSource>();
        readonly Dictionary<int, int> pageCacheH = new Dictionary<int, int>();
        readonly Dictionary<int, int> pageCacheR = new Dictionary<int, int>();
        RenderWorker worker;
        int openToken;
        bool fullScreen;
        WindowState preFullState;
        bool updatingSlider;
        Point lastMouse;
        int hoverPage = -1;
        int adjustPage = -1;      // 位置を調整中のページ (-1 = なし)
        int dragPage = -1;        // 左ボタンを押したページ
        Point dragStart;
        Vector dragStartOff;
        bool dragging;

        // ずらしの取り消し・やり直し。開いている本の中だけで有効
        sealed class ShiftState
        {
            public Dictionary<int, Vector> Off;
            public Vector[] Side;
            public int Page;
            public BookSettings Full; // 「すべての表示設定をリセット」の取り消し用。ずらし以外も戻す
        }
        readonly List<ShiftState> undoStack = new List<ShiftState>(), redoStack = new List<ShiftState>();
        string lastNudgeTarget;
        DateTime lastNudgeTime;

        T Find<T>(string name) where T : class { return (T)root.FindName(name); }

        public MainWindow(Config cfg, string file)
        {
            startupFile = file;
            config = cfg;
            store = BookStore.Load();
            Title = "DoujinViewer";
            Background = Brushes.Black;
            Width = config.WinWidth; Height = config.WinHeight;
            if (!double.IsNaN(config.WinLeft) && !double.IsNaN(config.WinTop)
                && config.WinLeft > SystemParameters.VirtualScreenLeft - 100 && config.WinTop > SystemParameters.VirtualScreenTop - 100
                && config.WinLeft < SystemParameters.VirtualScreenLeft + SystemParameters.VirtualScreenWidth - 100
                && config.WinTop < SystemParameters.VirtualScreenTop + SystemParameters.VirtualScreenHeight - 100)
            {
                WindowStartupLocation = WindowStartupLocation.Manual;
                Left = config.WinLeft; Top = config.WinTop;
            }
            else WindowStartupLocation = WindowStartupLocation.CenterScreen;
            if (config.WinMax) WindowState = WindowState.Maximized;
            AllowDrop = true;

            root = (Grid)XamlReader.Parse(Xaml);
            Content = root;
            libraryView = Find<Grid>("LibraryView");
            viewerView = Find<Grid>("ViewerView");
            progressStrip = Find<Grid>("ProgressStrip");
            progDone = Find<RowDefinition>("ProgDone");
            progRest = Find<RowDefinition>("ProgRest");
            circleColumn = Find<ColumnDefinition>("CircleColumn");
            searchBox = Find<TextBox>("SearchBox");
            sepBox = Find<TextBox>("SepBox");
            searchHint = Find<TextBlock>("SearchHint");
            lblCount = Find<TextBlock>("LblCount");
            emptyMsg = Find<TextBlock>("EmptyMsg");
            viewerMsg = Find<TextBlock>("ViewerMsg");
            pageLabel = Find<TextBlock>("PageLabel");
            lblLang = Find<TextBlock>("LblLang");
            lblSep = Find<TextBlock>("LblSep");
            lblSepHint = Find<TextBlock>("LblSepHint");
            lblOrder = Find<TextBlock>("LblOrder");
            btnOrderCircle = Find<Button>("BtnOrderCircle");
            btnOrderTitle = Find<Button>("BtnOrderTitle");
            circleList = Find<ListBox>("CircleList");
            bookGrid = Find<ItemsControl>("BookGrid");
            bar = Find<Border>("Bar");
            pageSlider = Find<Slider>("PageSlider");
            settingsPopup = Find<Popup>("SettingsPopup");
            btnFolder = Find<Button>("BtnFolder");
            btnRefresh = Find<Button>("BtnRefresh");
            btnSettings = Find<Button>("BtnSettings");
            btnSizeS = Find<Button>("BtnSizeS");
            btnSizeM = Find<Button>("BtnSizeM");
            btnSizeL = Find<Button>("BtnSizeL");
            btnViewList = Find<Button>("BtnViewList");
            btnViewCircle = Find<Button>("BtnViewCircle");
            btnLangAuto = Find<Button>("BtnLangAuto");
            btnLangJa = Find<Button>("BtnLangJa");
            btnLangEn = Find<Button>("BtnLangEn");
            btnBack = Find<Button>("BtnBack");
            btnRtl = Find<Button>("BtnRtl");
            btnLtr = Find<Button>("BtnLtr");
            btnSingle = Find<Button>("BtnSingle");
            btnOdd = Find<Button>("BtnOdd");
            btnEven = Find<Button>("BtnEven");
            btnRot = Find<Button>("BtnRot");
            btnReset = Find<Button>("BtnReset");
            btnProgress = Find<Button>("BtnProgress");
            btnFull = Find<Button>("BtnFull");
            shiftPopup = Find<Popup>("ShiftPopup");
            resetPopup = Find<Popup>("ResetPopup");
            lblShiftHow = Find<TextBlock>("LblShiftHow");
            lblShiftScope = Find<TextBlock>("LblShiftScope");
            btnShift = Find<Button>("BtnShift");
            btnShiftThis = Find<Button>("BtnShiftThis");
            btnShiftAll = Find<Button>("BtnShiftAll");
            btnUndo = Find<Button>("BtnUndo");
            btnRedo = Find<Button>("BtnRedo");
            btnResetShift = Find<Button>("BtnResetShift");
            btnResetAll = Find<Button>("BtnResetAll");
            shiftPopup.PlacementTarget = btnShift;
            resetPopup.PlacementTarget = btnReset;

            headerTpl = (DataTemplate)root.FindResource("HeaderTpl");
            ApplyThumbSize(false);

            spreadView = new SpreadView();
            Find<Border>("SpreadHost").Child = spreadView;
            settingsPopup.PlacementTarget = btnSettings;
            sepBox.Text = config.Separator;

            ThumbService.Instance = new ThumbService(Dispatcher);
            worker = new RenderWorker(Dispatcher, OnRendered);

            searchTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(180) };
            searchTimer.Tick += (s, e) => { searchTimer.Stop(); Rebuild(true); };
            sepTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(400) };
            sepTimer.Tick += (s, e) => { sepTimer.Stop(); ApplySeparator(); };
            resizeTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(100) };
            resizeTimer.Tick += (s, e) => { resizeTimer.Stop(); if (Cols() != lastCols) Rebuild(false); };
            viewerResizeTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(150) };
            viewerResizeTimer.Tick += (s, e) => { viewerResizeTimer.Stop(); ShowSpread(); };
            barTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(2500) };
            barTimer.Tick += (s, e) => { barTimer.Stop(); if (!bar.IsMouseOver && !BarPopupOpen) bar.Visibility = Visibility.Collapsed; };
            cursorTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(2000) };
            cursorTimer.Tick += (s, e) =>
            {
                cursorTimer.Stop();
                if (fullScreen && viewerView.Visibility == Visibility.Visible && bar.Visibility != Visibility.Visible)
                    Mouse.OverrideCursor = Cursors.None;
            };

            // ライブラリ画面のイベント
            btnFolder.Click += (s, e) => PickLibrary();
            btnRefresh.Click += (s, e) => LoadLibrary();
            btnViewList.Click += (s, e) => SetGrouping(false);
            btnViewCircle.Click += (s, e) => SetGrouping(true);
            btnSizeS.Click += (s, e) => SetThumbSize(0);
            btnSizeM.Click += (s, e) => SetThumbSize(1);
            btnSizeL.Click += (s, e) => SetThumbSize(2);
            btnSettings.PreviewMouseLeftButtonDown += (s, e) => { settingsWasOpen = settingsPopup.IsOpen; };
            btnSettings.Click += (s, e) => { settingsPopup.IsOpen = !settingsWasOpen; settingsWasOpen = false; };
            btnLangAuto.Click += (s, e) => SetLanguage("auto");
            btnLangJa.Click += (s, e) => SetLanguage("ja");
            btnLangEn.Click += (s, e) => SetLanguage("en");
            sepBox.TextChanged += (s, e) => { UpdateOrderLabels(); sepTimer.Stop(); sepTimer.Start(); };
            btnOrderCircle.Click += (s, e) => SetTitleFirst(false);
            btnOrderTitle.Click += (s, e) => SetTitleFirst(true);
            settingsPopup.Closed += (s, e) => { if (sepTimer.IsEnabled) { sepTimer.Stop(); ApplySeparator(); } };
            searchBox.TextChanged += (s, e) =>
            {
                searchHint.Visibility = searchBox.Text.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
                searchTimer.Stop(); searchTimer.Start();
            };
            circleList.SelectionChanged += (s, e) => { if (!suppressCircleEvent) Rebuild(true); };
            bookGrid.SizeChanged += (s, e) => { resizeTimer.Stop(); resizeTimer.Start(); };
            bookGrid.PreviewMouseWheel += (s, e) =>
            {
                if ((Keyboard.Modifiers & ModifierKeys.Control) == 0) return;
                SetThumbSize(config.ThumbSize + (e.Delta > 0 ? 1 : -1));
                e.Handled = true;
            };
            Book downBook = null;
            bookGrid.PreviewMouseLeftButtonDown += (s, e) => { downBook = BookAt(e.OriginalSource); };
            bookGrid.MouseLeftButtonUp += (s, e) =>
            {
                var b = BookAt(e.OriginalSource);
                if (b != null && b == downBook) OpenBook(b.Path);
                downBook = null;
            };

            // ビューア画面のイベント
            btnBack.Click += (s, e) => BackToLibrary();
            btnRtl.Click += (s, e) => SetDir(0);
            btnLtr.Click += (s, e) => SetDir(1);
            btnSingle.Click += (s, e) => SetMode(0);
            btnOdd.Click += (s, e) => SetMode(1);
            btnEven.Click += (s, e) => SetMode(2);
            btnFull.Click += (s, e) => ToggleFullScreen();
            btnRot.Click += (s, e) => RotateView(1);
            WirePopup(btnShift, shiftPopup);
            WirePopup(btnReset, resetPopup);
            btnShiftThis.Click += (s, e) => SetShiftAll(false);
            btnShiftAll.Click += (s, e) => SetShiftAll(true);
            btnUndo.Click += (s, e) => UndoShift(true);
            btnRedo.Click += (s, e) => UndoShift(false);
            btnResetShift.Click += (s, e) => { resetPopup.IsOpen = false; ResetShifts(); };
            btnResetAll.Click += (s, e) => { resetPopup.IsOpen = false; ResetView(); };
            shiftPopup.Closed += (s, e) => ShowBarBriefly();
            resetPopup.Closed += (s, e) => ShowBarBriefly();
            btnProgress.Click += (s, e) => ToggleProgress();
            pageSlider.ValueChanged += (s, e) =>
            {
                if (updatingSlider || src == null) return;
                GoToPage((int)Math.Round(pageSlider.Value));
            };
            spreadView.SizeChanged += (s, e) => { viewerResizeTimer.Stop(); viewerResizeTimer.Start(); spreadView.InvalidateVisual(); };
            spreadView.DpiChangedEvent += () => ShowSpread();
            // ドラッグでページの位置をずらす。動かさずに離したらページ送り
            spreadView.MouseLeftButtonDown += (s, e) =>
            {
                if (src == null) return;
                dragStart = e.GetPosition(spreadView);
                dragPage = PageAt(dragStart);
                dragStartOff = dragPage >= 0 ? ShiftValue(dragPage) : new Vector();
                dragging = false;
                spreadView.CaptureMouse();
            };
            spreadView.MouseMove += (s, e) =>
            {
                if (src == null || dragPage < 0 || e.LeftButton != MouseButtonState.Pressed || !spreadView.IsMouseCaptured) return;
                var d = e.GetPosition(spreadView) - dragStart;
                if (!dragging && d.Length < 6) return;
                if (!dragging) { PushUndo(); lastNudgeTarget = null; }
                dragging = true;
                adjustPage = dragPage;
                double h = spreadView.PageHeight;
                if (h <= 0) return;
                var v = spreadView.ToLocal(d);
                SetShift(dragPage, dragStartOff + new Vector(v.X / h, v.Y / h), false);
            };
            spreadView.MouseLeftButtonUp += (s, e) =>
            {
                spreadView.ReleaseMouseCapture();
                if (src == null) return;
                if (dragging) { dragging = false; dragPage = -1; SaveBookSettings(); return; }
                dragPage = -1;
                if ((Keyboard.Modifiers & ModifierKeys.Control) != 0)
                {
                    // Ctrl+クリックで調整するページを選ぶ (もう一度で解除)
                    int pg = PageAt(e.GetPosition(spreadView));
                    adjustPage = pg == adjustPage ? -1 : pg;
                    UpdateView();
                    return;
                }
                if (adjustPage >= 0) { adjustPage = -1; UpdateView(); return; }
                bool leftHalf = e.GetPosition(spreadView).X < spreadView.ActualWidth / 2;
                if (leftHalf == (bs.Dir == 0)) Next(); else Prev();
            };
            spreadView.MouseMove += (s, e) => { int pg = PageAt(e.GetPosition(spreadView)); if (pg >= 0) hoverPage = pg; };
            spreadView.MouseRightButtonDown += (s, e) => { int pg = PageAt(e.GetPosition(spreadView)); if (pg >= 0) hoverPage = pg; };
            // マウスの「戻る」ボタンでライブラリへ
            viewerView.PreviewMouseUp += (s, e) => { if (e.ChangedButton == MouseButton.XButton1) { e.Handled = true; BackToLibrary(); } };
            spreadView.MouseWheel += (s, e) => { if (e.Delta < 0) Next(); else Prev(); };
            viewerView.MouseMove += OnViewerMouseMove;
            viewerView.MouseLeave += (s, e) => { if (!bar.IsMouseOver && !BarPopupOpen) bar.Visibility = Visibility.Collapsed; };
            viewerView.ContextMenuOpening += (s, e) => { viewerView.ContextMenu = BuildContextMenu(); };
            viewerView.ContextMenu = BuildContextMenu();

            PreviewKeyDown += OnKey;
            Drop += (s, e) =>
            {
                var files = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files != null && files.Length > 0 && PageSources.IsSupported(files[0])) OpenBook(files[0]);
            };
            Loaded += (s, e) =>
            {
                ApplyTexts();
                UpdateLibraryButtons();
                LoadLibrary();
                if (!string.IsNullOrEmpty(startupFile) && File.Exists(startupFile)) OpenBook(Path.GetFullPath(startupFile));
            };
            Closing += (s, e) =>
            {
                CloseBook();
                if (fullScreen) ToggleFullScreen();
                config.WinMax = WindowState == WindowState.Maximized;
                var rb = RestoreBounds;
                if (!rb.IsEmpty) { config.WinLeft = rb.Left; config.WinTop = rb.Top; config.WinWidth = rb.Width; config.WinHeight = rb.Height; }
                config.Save();
            };
        }

        // ---------------- 表示言語
        static void Tip(FrameworkElement fe, string key) { fe.ToolTip = L.T(key); }

        void ApplyTexts()
        {
            searchHint.Text = L.T("search_hint");
            btnRefresh.Content = L.T("refresh");
            btnFolder.Content = L.T("folder");
            btnViewList.Content = L.T("view_list");
            btnViewCircle.Content = L.T("view_circle");
            Tip(btnViewList, "view_tip"); Tip(btnViewCircle, "view_tip");
            btnSizeS.Content = L.T("size_s"); btnSizeM.Content = L.T("size_m"); btnSizeL.Content = L.T("size_l");
            Tip(btnSizeS, "size_tip"); Tip(btnSizeM, "size_tip"); Tip(btnSizeL, "size_tip");
            Tip(btnSettings, "settings_tip");
            lblLang.Text = L.T("lang_label");
            btnLangAuto.Content = L.T("lang_auto");
            lblSep.Text = L.T("sep_label");
            lblSepHint.Text = L.T("sep_hint");
            lblOrder.Text = L.T("order_label");
            UpdateOrderLabels();

            btnBack.Content = L.T("back"); Tip(btnBack, "back_tip");
            btnRtl.Content = L.T("rtl"); Tip(btnRtl, "dir_tip");
            btnLtr.Content = L.T("ltr"); Tip(btnLtr, "dir_tip");
            btnSingle.Content = L.T("single"); Tip(btnSingle, "single_tip");
            btnOdd.Content = L.T("odd"); Tip(btnOdd, "odd_tip");
            btnEven.Content = L.T("even"); Tip(btnEven, "even_tip");
            btnRot.Content = L.T("rotate"); Tip(btnRot, "rotate_tip");
            btnReset.Content = L.T("reset_btn"); Tip(btnReset, "reset_btn_tip");
            btnResetAll.Content = L.T("reset_all"); Tip(btnResetAll, "reset_all_tip");
            btnResetShift.Content = L.T("reset_shift"); Tip(btnResetShift, "reset_shift_tip");
            btnShift.Content = L.T("shift_btn"); Tip(btnShift, "shift_btn_tip");
            lblShiftHow.Text = L.T("shift_how");
            lblShiftScope.Text = L.T("shift_scope");
            btnShiftThis.Content = L.T("shift_this"); Tip(btnShiftThis, "shift_scope_tip");
            btnShiftAll.Content = L.T("shift_all"); Tip(btnShiftAll, "shift_scope_tip");
            btnUndo.Content = L.T("undo");
            btnRedo.Content = L.T("redo");
            btnProgress.Content = L.T("progress"); Tip(btnProgress, "progress_tip");
            btnFull.Content = L.T("full"); Tip(btnFull, "full_tip");
        }

        void SetLanguage(string lang)
        {
            config.Lang = lang;
            config.Save();
            L.Set(lang);
            ApplyTexts();
            UpdateLibraryButtons();
            foreach (var b in books) b.RefreshOverlay();
            RebuildCircles();
            Rebuild(false);
        }

        // ---------------- ライブラリ
        void UpdateLibraryButtons()
        {
            btnViewList.Tag = config.GroupByCircle ? null : "on";
            btnViewCircle.Tag = config.GroupByCircle ? "on" : null;
            btnSizeS.Tag = config.ThumbSize == 0 ? "on" : null;
            btnSizeM.Tag = config.ThumbSize == 1 ? "on" : null;
            btnSizeL.Tag = config.ThumbSize == 2 ? "on" : null;
            btnLangAuto.Tag = config.Lang == "auto" ? "on" : null;
            btnLangJa.Tag = config.Lang == "ja" ? "on" : null;
            btnLangEn.Tag = config.Lang == "en" ? "on" : null;
            btnOrderCircle.Tag = config.TitleFirst ? null : "on";
            btnOrderTitle.Tag = config.TitleFirst ? "on" : null;
            bool g = config.GroupByCircle;
            circleColumn.Width = new GridLength(g ? 230 : 0);
            circleList.Visibility = g ? Visibility.Visible : Visibility.Collapsed;
        }

        void SetGrouping(bool group)
        {
            if (config.GroupByCircle == group) return;
            config.GroupByCircle = group;
            config.Save();
            UpdateLibraryButtons();
            Rebuild(true);
        }

        void ApplyThumbSize(bool rebuild)
        {
            int w = ThumbWidths[config.ThumbSize];
            int h = (int)Math.Round(w * 1.4125);
            int font = w < 140 ? 11 : 12;
            cellWidth = w + 12;
            string x = RowXaml.Replace("@W@", w.ToString()).Replace("@H@", h.ToString()).Replace("@C@", cellWidth.ToString())
                .Replace("@F@", font.ToString()).Replace("@T@", (font == 11 ? 30 : 34).ToString());
            rowSelector = new RowSelector();
            rowSelector.Header = headerTpl;
            rowSelector.Row = (DataTemplate)XamlReader.Parse(x);
            bookGrid.ItemTemplateSelector = rowSelector;
            if (rebuild) Rebuild(false);
        }

        void SetThumbSize(int size)
        {
            size = Math.Max(0, Math.Min(2, size));
            if (size == config.ThumbSize) return;
            config.ThumbSize = size;
            config.Save();
            UpdateLibraryButtons();
            ApplyThumbSize(true);
        }

        // 並び順ボタンに、いま入力されている区切り文字を使った例を表示する
        void UpdateOrderLabels()
        {
            string sep = sepBox.Text;
            btnOrderCircle.Content = L.F("order_circle", sep);
            btnOrderTitle.Content = L.F("order_title", sep);
        }

        void SetTitleFirst(bool titleFirst)
        {
            if (config.TitleFirst == titleFirst) return;
            config.TitleFirst = titleFirst;
            UpdateLibraryButtons();
            ReparseBooks();
        }

        void ApplySeparator()
        {
            if (sepBox.Text == config.Separator) return;
            config.Separator = sepBox.Text;
            ReparseBooks();
        }

        void ReparseBooks()
        {
            config.Save();
            foreach (var b in books) b.Parse(config.Separator, config.TitleFirst);
            byCircle = Library.SortByCircle(books);
            RebuildCircles();
            Rebuild(false);
        }

        void PickLibrary()
        {
            string p = FolderPicker.Pick(this, config.LibraryPath);
            if (p == null) return;
            config.LibraryPath = p;
            config.Save();
            LoadLibrary();
        }

        void LoadLibrary()
        {
            string dir = config.LibraryPath;
            if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
            {
                SetBooks(new List<Book>());
                libState = string.IsNullOrEmpty(dir) ? 0 : 1;
                Rebuild(true);
                return;
            }
            int token = ++scanToken;
            libState = 2;
            UpdateEmptyMsg(0);
            string sep = config.Separator;
            bool titleFirst = config.TitleFirst;
            Task.Run(() => Library.Scan(dir, sep, titleFirst)).ContinueWith(t =>
            {
                if (token != scanToken) return;
                List<Book> list;
                if (t.IsFaulted) { Paths.Log(t.Exception); list = new List<Book>(); }
                else list = t.Result;
                if (sep != config.Separator || titleFirst != config.TitleFirst) foreach (var b in list) b.Parse(config.Separator, config.TitleFirst);
                ThumbService.Instance.Clear();
                libState = 3;
                SetBooks(list);
                Rebuild(true);
            }, TaskScheduler.FromCurrentSynchronizationContext());
        }

        void SetBooks(List<Book> list)
        {
            books = list;
            byName = Library.SortByName(books);
            byCircle = Library.SortByCircle(books);
            RebuildCircles();
        }

        void UpdateEmptyMsg(int shown)
        {
            string msg = "";
            if (libState == 0) msg = L.T("msg_pick");
            else if (libState == 1) msg = L.F("msg_notfound", config.LibraryPath);
            else if (libState == 2) msg = L.T("loading");
            else if (shown == 0) msg = L.T("no_match");
            emptyMsg.Text = msg;
            emptyMsg.Visibility = msg.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
        }

        // サークルの一覧項目。Key: null = すべて, "" = サークル名なし, それ以外 = サークル名
        static string CircleKey(Book b) { return b.HasCircle ? b.Circle : ""; }

        void RebuildCircles()
        {
            string prev = null;
            var cur = circleList.SelectedItem as CircleItem;
            if (cur != null) prev = cur.Name;
            var items = new List<CircleItem>();
            items.Add(new CircleItem { Name = null, Display = L.T("all") + "  (" + books.Count + ")" });
            foreach (var g in byCircle.GroupBy(CircleKey))
                items.Add(new CircleItem { Name = g.Key, Display = (g.Key.Length > 0 ? g.Key : L.T("no_circle")) + "  (" + g.Count() + ")" });
            suppressCircleEvent = true;
            circleList.ItemsSource = items;
            var keep = items.FirstOrDefault(i => i.Name == prev);
            circleList.SelectedItem = keep ?? items[0];
            suppressCircleEvent = false;
        }

        int Cols()
        {
            double w = bookGrid.ActualWidth - SystemParameters.VerticalScrollBarWidth - 12;
            return Math.Max(1, (int)(w / cellWidth));
        }

        void Rebuild(bool scrollTop)
        {
            string q = TextNorm.Norm(searchBox.Text);
            var terms = q.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            bool group = config.GroupByCircle;
            string circle = null;
            if (group)
            {
                var ci = circleList.SelectedItem as CircleItem;
                if (terms.Length > 0 && ci != null && ci.Name != null && scrollTop)
                {
                    // 検索時はすべてのサークルを対象にする
                    suppressCircleEvent = true;
                    circleList.SelectedIndex = 0;
                    suppressCircleEvent = false;
                    ci = null;
                }
                circle = ci != null ? ci.Name : null;
            }
            int cols = Cols();
            lastCols = cols;

            var rows = new List<object>();
            int shown = 0;
            string curKey = null;
            List<Book> chunk = new List<Book>();
            Action flush = () =>
            {
                if (chunk.Count == 0) return;
                if (group) rows.Add(new HeaderRow { Text = curKey.Length > 0 ? curKey : L.T("no_circle"), CountText = L.F("group_count", chunk.Count) });
                for (int i = 0; i < chunk.Count; i += cols)
                    rows.Add(new BookRow { Books = chunk.GetRange(i, Math.Min(cols, chunk.Count - i)) });
                chunk = new List<Book>();
            };
            foreach (var b in group ? byCircle : byName)
            {
                b.SetLabel(group ? b.Title : b.Name);
                string key = CircleKey(b);
                if (circle != null && key != circle) continue;
                bool ok = true;
                foreach (var t in terms) if (b.SearchKey.IndexOf(t, StringComparison.Ordinal) < 0) { ok = false; break; }
                if (!ok) continue;
                if (group && key != curKey) { flush(); curKey = key; }
                chunk.Add(b);
                shown++;
            }
            flush();
            bookGrid.ItemsSource = rows;
            lblCount.Text = shown == books.Count ? L.F("count", books.Count) : L.F("count_filtered", shown, books.Count);
            UpdateEmptyMsg(shown);
            if (scrollTop)
            {
                Dispatcher.BeginInvoke(DispatcherPriority.Loaded, (Action)(() =>
                {
                    var sv = FindChild<ScrollViewer>(bookGrid);
                    if (sv != null) sv.ScrollToTop();
                }));
            }
        }

        static T FindChild<T>(DependencyObject d) where T : DependencyObject
        {
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(d); i++)
            {
                var c = VisualTreeHelper.GetChild(d, i);
                var t = c as T;
                if (t != null) return t;
                var r = FindChild<T>(c);
                if (r != null) return r;
            }
            return null;
        }

        static Book BookAt(object o)
        {
            var d = o as DependencyObject;
            while (d != null)
            {
                var fe = d as FrameworkElement;
                if (fe != null && fe.DataContext is Book) return (Book)fe.DataContext;
                if (fe != null && fe.DataContext is BookRow) return null;
                d = (d is Visual) ? VisualTreeHelper.GetParent(d) : LogicalTreeHelper.GetParent(d);
            }
            return null;
        }

        // ---------------- ビューア
        string KeyFor(string path)
        {
            string lib = config.LibraryPath;
            if (!string.IsNullOrEmpty(lib))
            {
                string r = lib.TrimEnd('\\') + "\\";
                if (path.StartsWith(r, StringComparison.OrdinalIgnoreCase)) return path.Substring(r.Length).ToLowerInvariant();
            }
            return path.ToLowerInvariant();
        }

        void OpenBook(string path)
        {
            CloseBook();
            srcPath = path;
            srcKey = KeyFor(path);
            var saved = store.Get(srcKey);
            bs = saved != null
                ? saved.Clone()
                : new BookSettings { Dir = config.DefaultDir, Mode = config.DefaultMode, Page = 0 };
            undoStack.Clear(); redoStack.Clear(); lastNudgeTarget = null;
            Title = Path.GetFileNameWithoutExtension(path) + " - DoujinViewer";
            libraryView.Visibility = Visibility.Collapsed;
            viewerView.Visibility = Visibility.Visible;
            viewerMsg.Text = L.T("loading");
            spreadView.Set(0, null, 1, null, 1, 0);
            UpdateButtons();
            UpdateProgress();
            Keyboard.Focus(viewerView);
            ShowBarBriefly();
            int token = openToken;
            Task.Run(() => PageSources.Open(path)).ContinueWith(t =>
            {
                if (token != openToken)
                {
                    if (!t.IsFaulted && t.Result != null) t.Result.Dispose();
                    return;
                }
                if (t.IsFaulted)
                {
                    var ex = t.Exception.InnerException ?? t.Exception;
                    Paths.Log("open: " + path + ": " + ex);
                    viewerMsg.Text = L.T("cannot_open") + "\n" + Path.GetFileName(path) + "\n" + ex.Message;
                    return;
                }
                src = t.Result;
                if (src.Count == 0) { viewerMsg.Text = L.T("no_pages"); return; }
                viewerMsg.Text = "";
                BuildSpreads();
                spreadIdx = FindSpread(Math.Max(0, Math.Min(bs.Page, src.Count - 1)));
                ShowSpread();
            }, TaskScheduler.FromCurrentSynchronizationContext());
        }

        void CloseBook()
        {
            openToken++;
            if (bs != null && srcKey != null)
            {
                store.Put(srcKey, bs);
                store.Save();
            }
            var old = src;
            src = null;
            worker.Set(new List<RenderJob>());
            if (old != null) Task.Run(() => old.Dispose());
            pageCache.Clear();
            pageCacheH.Clear();
            pageCacheR.Clear();
            spreads.Clear();
            spreadView.Set(0, null, 1, null, 1, 0);
            srcKey = null; srcPath = null; bs = null;
        }

        void BackToLibrary()
        {
            CloseBook();
            if (fullScreen) ToggleFullScreen();
            Mouse.OverrideCursor = null;
            Title = "DoujinViewer";
            viewerView.Visibility = Visibility.Collapsed;
            libraryView.Visibility = Visibility.Visible;
            bar.Visibility = Visibility.Collapsed;
        }

        // 回転を反映した縦横比
        double Aspect(int page)
        {
            double a = src.Aspect(page);
            return (bs.GetRot(page) % 2 == 1) ? 1.0 / a : a;
        }

        static bool Wide(double aspect) { return aspect > 1.0; }

        void BuildSpreads()
        {
            spreads = new List<int[]>();
            int n = src.Count;
            if (bs.Mode == 0)
            {
                for (int k = 0; k < n; k++) spreads.Add(new[] { k });
                return;
            }
            int i = 0;
            if (bs.Mode == 2 && n > 0) { spreads.Add(new[] { 0 }); i = 1; }
            while (i < n)
            {
                // 横長のページ (見開きでスキャンしたもの) は単独で表示する
                if (Wide(Aspect(i))) { spreads.Add(new[] { i }); i++; continue; }
                if (i + 1 < n && !Wide(Aspect(i + 1))) { spreads.Add(new[] { i, i + 1 }); i += 2; }
                else { spreads.Add(new[] { i }); i++; }
            }
        }

        int FindSpread(int page)
        {
            for (int k = 0; k < spreads.Count; k++)
                if (Array.IndexOf(spreads[k], page) >= 0) return k;
            return 0;
        }

        int[] TargetHeights(int[] sp)
        {
            double W = spreadView.ActualWidth, H = spreadView.ActualHeight;
            if (W <= 0 || H <= 0) { W = ActualWidth; H = ActualHeight; }
            if (bs.GetSpreadRot(sp) % 2 == 1) { double t = W; W = H; H = t; }
            var dpi = VisualTreeHelper.GetDpi(spreadView);
            double sum = 0;
            foreach (int p in sp) sum += Aspect(p);
            double s = Math.Min(H, W / sum);
            int px = (int)Math.Round(s * dpi.DpiScaleY);
            px = Math.Max(16, Math.Min(10000, px));
            var r = new int[sp.Length];
            for (int i = 0; i < sp.Length; i++) r[i] = px;
            return r;
        }

        bool Cached(int page, int h, int rot)
        {
            int ch, cr;
            return pageCache.ContainsKey(page) && pageCacheH.TryGetValue(page, out ch) && Math.Abs(ch - h) <= 2
                && pageCacheR.TryGetValue(page, out cr) && cr == rot;
        }

        // 表示上の高さ (px) から、回転前のページを描画する高さを求める
        int SourceHeight(int page, int displayHeight)
        {
            if (bs.GetRot(page) % 2 == 0) return displayHeight;
            return Math.Max(16, Math.Min(10000, (int)Math.Round(displayHeight / src.Aspect(page))));
        }

        void ShowSpread()
        {
            if (src == null || spreads.Count == 0) return;
            spreadIdx = Math.Max(0, Math.Min(spreadIdx, spreads.Count - 1));
            var sp = spreads[spreadIdx];
            bs.Page = sp[0];
            if (Array.IndexOf(sp, adjustPage) < 0) adjustPage = -1;
            UpdateView();

            var jobs = new List<RenderJob>();
            foreach (int d in new[] { 0, 1, -1, 2 })
            {
                int k = spreadIdx + d;
                if (k < 0 || k >= spreads.Count) continue;
                var s2 = spreads[k];
                var hs = TargetHeights(s2);
                for (int i = 0; i < s2.Length; i++)
                {
                    int rot = bs.GetRot(s2[i]);
                    int sh = SourceHeight(s2[i], hs[i]);
                    if (!Cached(s2[i], sh, rot)) jobs.Add(new RenderJob { Src = src, Page = s2[i], Height = sh, Rot = rot });
                }
            }
            worker.Set(jobs);

            // 前後2見開きより遠いページは破棄する
            var keep = new HashSet<int>();
            for (int k = spreadIdx - 2; k <= spreadIdx + 2; k++)
                if (k >= 0 && k < spreads.Count) foreach (int p in spreads[k]) keep.Add(p);
            foreach (int p in pageCache.Keys.ToList())
                if (!keep.Contains(p)) { pageCache.Remove(p); pageCacheH.Remove(p); pageCacheR.Remove(p); }

            updatingSlider = true;
            pageSlider.Maximum = Math.Max(0, src.Count - 1);
            pageSlider.IsDirectionReversed = bs.Dir == 0;
            pageSlider.Value = sp[0];
            var track = pageSlider.Template != null ? pageSlider.Template.FindName("PART_Track", pageSlider) as Track : null;
            if (track != null) track.InvalidateArrange();
            updatingSlider = false;
            pageLabel.Text = (sp.Length == 2 ? (sp[0] + 1) + "-" + (sp[1] + 1) : (sp[0] + 1).ToString()) + " / " + src.Count;
            UpdateProgress();
        }

        // 画面右端の進捗バー。表示中の最後のページまでを読んだものとする
        void UpdateProgress()
        {
            bool on = config.ShowProgress;
            progressStrip.Visibility = on ? Visibility.Visible : Visibility.Collapsed;
            btnProgress.Tag = on ? "on" : null;
            if (!on) return;
            double done = 0, total = 1;
            if (src != null && spreads.Count > 0)
            {
                var sp = spreads[spreadIdx];
                done = sp[sp.Length - 1] + 1;
                total = src.Count;
                progressStrip.ToolTip = done + " / " + total;
            }
            progDone.Height = new GridLength(done, GridUnitType.Star);
            progRest.Height = new GridLength(Math.Max(0, total - done), GridUnitType.Star);
        }

        void ToggleProgress()
        {
            config.ShowProgress = !config.ShowProgress;
            config.Save();
            UpdateProgress();
        }

        void UpdateView()
        {
            if (src == null || spreads.Count == 0) return;
            var sp = spreads[spreadIdx];
            BitmapSource a = Get(sp[0]);
            if (sp.Length == 1)
            {
                spreadView.Set(1, a, Aspect(sp[0]), null, 1, 0);
                spreadView.SetOffsets(bs.GetOff(sp[0]), new Vector(), adjustPage == sp[0] ? 0 : -1);
                UpdateShiftButtons();
                return;
            }
            BitmapSource b = Get(sp[1]);
            int sr = bs.GetSpreadRot(sp);
            int lp = bs.Dir == 0 ? sp[1] : sp[0], rp = bs.Dir == 0 ? sp[0] : sp[1];
            if (bs.Dir == 0) spreadView.Set(2, b, Aspect(sp[1]), a, Aspect(sp[0]), sr); // 右開き: 若いページが右
            else spreadView.Set(2, a, Aspect(sp[0]), b, Aspect(sp[1]), sr);
            spreadView.SetOffsets(bs.Side[0] + bs.GetOff(lp), bs.Side[1] + bs.GetOff(rp), adjustPage == lp ? 0 : adjustPage == rp ? 1 : -1);
            UpdateShiftButtons();
        }

        BitmapSource Get(int page)
        {
            BitmapSource b;
            int r;
            if (!pageCache.TryGetValue(page, out b)) return null;
            if (!pageCacheR.TryGetValue(page, out r) || r != bs.GetRot(page)) return null;
            return b;
        }

        // 画面上の x 座標にあるページ番号 (ページ外なら -1)
        int PageAt(Point pt)
        {
            if (src == null || spreads.Count == 0) return -1;
            var sp = spreads[spreadIdx];
            int side = spreadView.SideAt(pt);
            if (side < 0) return -1;
            if (sp.Length == 1) return sp[0];
            bool rtl = bs.Dir == 0;
            return (side == 0) == rtl ? sp[1] : sp[0];
        }

        int RotateTarget()
        {
            if (src == null || spreads.Count == 0) return -1;
            var sp = spreads[spreadIdx];
            if (Array.IndexOf(sp, hoverPage) >= 0) return hoverPage;
            return sp[0];
        }

        // 表示中の2ページの見開きで、そのページが画面の左 (0) か右 (1) か。それ以外は -1
        int ScreenSide(int page)
        {
            if (src == null || spreads.Count == 0) return -1;
            var sp = spreads[spreadIdx];
            if (sp.Length != 2) return -1;
            int i = Array.IndexOf(sp, page);
            if (i < 0) return -1;
            return (i == 0) == (bs.Dir == 0) ? 1 : 0; // 右開きでは若いページが右
        }

        // 「すべての見開き」なら画面の左右どちらかの共通のずれを、そうでなければそのページだけのずれを動かす
        int ShiftSide(int page) { return config.ShiftAll ? ScreenSide(page) : -1; }

        Vector ShiftValue(int page)
        {
            int side = ShiftSide(page);
            return side >= 0 ? bs.Side[side] : bs.GetOff(page);
        }

        void SetShift(int page, Vector v, bool save)
        {
            if (bs == null || page < 0) return;
            v = new Vector(Math.Max(-0.5, Math.Min(0.5, v.X)), Math.Max(-0.5, Math.Min(0.5, v.Y)));
            bool zero = Math.Abs(v.X) < 1e-6 && Math.Abs(v.Y) < 1e-6;
            int side = ShiftSide(page);
            if (side >= 0) bs.Side[side] = zero ? new Vector() : v;
            else if (zero) bs.Off.Remove(page);
            else bs.Off[page] = v;
            UpdateView();
            if (save) SaveBookSettings();
        }

        int CurrentPage() { return (src != null && spreads.Count > 0) ? spreads[spreadIdx][0] : bs.Page; }

        ShiftState Snapshot(bool full)
        {
            return new ShiftState
            {
                Off = new Dictionary<int, Vector>(bs.Off),
                Side = new[] { bs.Side[0], bs.Side[1] },
                Page = CurrentPage(),
                Full = full ? bs.Clone() : null,
            };
        }

        // ずらしを変える直前に呼ぶ
        void PushUndo(bool full = false)
        {
            if (bs == null) return;
            undoStack.Add(Snapshot(full));
            if (undoStack.Count > 200) undoStack.RemoveAt(0);
            redoStack.Clear();
            UpdateShiftButtons();
        }

        void UndoShift(bool undo)
        {
            if (bs == null) return;
            var from = undo ? undoStack : redoStack;
            var to = undo ? redoStack : undoStack;
            if (from.Count == 0) return;
            var st = from[from.Count - 1];
            from.RemoveAt(from.Count - 1);
            var cur = Snapshot(st.Full != null);
            cur.Page = st.Page;
            to.Add(cur);
            lastNudgeTarget = null;
            adjustPage = -1;
            bs.Off = new Dictionary<int, Vector>(st.Off);
            bs.Side = new[] { st.Side[0], st.Side[1] };
            if (st.Full != null)
            {
                bs.Dir = st.Full.Dir; bs.Mode = st.Full.Mode;
                bs.Rot = new Dictionary<int, int>(st.Full.Rot);
                bs.SRot = new Dictionary<int, int>(st.Full.SRot);
            }
            SaveBookSettings();
            UpdateButtons();
            if (src == null) { UpdateShiftButtons(); return; }
            if (st.Full != null) BuildSpreads();
            // 変更したページが見えていなければ、そのページへ移る
            int k = FindSpread(Math.Max(0, Math.Min(st.Page, src.Count - 1)));
            if (st.Full != null || k != spreadIdx) { spreadIdx = k; ShowSpread(); }
            else UpdateView();
        }

        void UpdateShiftButtons()
        {
            btnUndo.IsEnabled = undoStack.Count > 0;
            btnRedo.IsEnabled = redoStack.Count > 0;
            btnResetShift.IsEnabled = bs != null && bs.HasShift;
            btnShiftThis.Tag = config.ShiftAll ? null : "on";
            btnShiftAll.Tag = config.ShiftAll ? "on" : null;
        }

        void SetShiftAll(bool all)
        {
            config.ShiftAll = all;
            config.Save();
            lastNudgeTarget = null;
            UpdateShiftButtons();
        }

        // ページのずらしだけを解除する
        void ResetShifts()
        {
            if (bs == null || !bs.HasShift) return;
            PushUndo();
            bs.Off.Clear();
            bs.Side = new Vector[2];
            adjustPage = -1;
            SaveBookSettings();
            UpdateView();
            UpdateShiftButtons();
        }

        bool BarPopupOpen { get { return shiftPopup.IsOpen || resetPopup.IsOpen; } }

        void WirePopup(Button b, Popup p)
        {
            bool wasOpen = false;
            b.PreviewMouseLeftButtonDown += (s, e) => { wasOpen = p.IsOpen; };
            b.Click += (s, e) => { UpdateShiftButtons(); p.IsOpen = !wasOpen; wasOpen = false; };
        }

        // 調整中のページを矢印キーで 1px (Shift で 10px) ずらす
        bool NudgeSelected(Key key)
        {
            if (adjustPage < 0 || src == null) return false;
            double dx = 0, dy = 0;
            switch (key)
            {
                case Key.Left: dx = -1; break;
                case Key.Right: dx = 1; break;
                case Key.Up: dy = -1; break;
                case Key.Down: dy = 1; break;
                default: return false;
            }
            double step = ((Keyboard.Modifiers & ModifierKeys.Shift) != 0 ? 10 : 1) / VisualTreeHelper.GetDpi(spreadView).DpiScaleX;
            double h = spreadView.PageHeight;
            if (h <= 0) return true;
            var v = spreadView.ToLocal(new Vector(dx * step, dy * step));
            // 同じページを続けて動かした分は、取り消しの1回にまとめる
            int side = ShiftSide(adjustPage);
            string target = side >= 0 ? "side" + side : "page" + adjustPage;
            if (target != lastNudgeTarget || (DateTime.Now - lastNudgeTime).TotalSeconds > 1.5) PushUndo();
            lastNudgeTarget = target;
            lastNudgeTime = DateTime.Now;
            SetShift(adjustPage, ShiftValue(adjustPage) + new Vector(v.X / h, v.Y / h), true);
            return true;
        }

        // 2ページの見開きなら見開き全体を、1ページならそのページを回す
        void RotateView(int delta)
        {
            if (src == null || spreads.Count == 0) return;
            var sp = spreads[spreadIdx];
            if (sp.Length == 1) { RotatePage(sp[0], delta); return; }
            int r = ((bs.GetSpreadRot(sp) + delta) % 4 + 4) % 4;
            if (r == 0) bs.SRot.Remove(sp[0]); else bs.SRot[sp[0]] = r;
            SaveBookSettings();
            ShowSpread();
        }

        // 綴じ方向・表示方式・回転を初期状態に戻す
        void ResetView()
        {
            if (bs == null) return;
            int page = CurrentPage();
            PushUndo(true);
            lastNudgeTarget = null;
            bs.Dir = 0; bs.Mode = 2;
            bs.Rot.Clear(); bs.SRot.Clear(); bs.Off.Clear();
            bs.Side = new Vector[2];
            adjustPage = -1;
            SaveBookSettings();
            UpdateButtons();
            if (src == null) return;
            BuildSpreads();
            spreadIdx = FindSpread(page);
            ShowSpread();
        }

        void RotatePage(int page, int delta)
        {
            if (src == null || page < 0) return;
            int r = ((bs.GetRot(page) + delta) % 4 + 4) % 4;
            if (r == 0) bs.Rot.Remove(page); else bs.Rot[page] = r;
            hoverPage = page;
            SaveBookSettings();
            BuildSpreads();
            spreadIdx = FindSpread(page);
            ShowSpread();
        }

        void OnRendered(RenderJob j, BitmapSource bmp, Exception err)
        {
            if (j.Src != src || j.Rot != bs.GetRot(j.Page)) return;
            if (err != null)
            {
                Paths.Log("render p" + j.Page + ": " + err.Message);
                viewerMsg.Text = L.F("page_error", j.Page + 1);
                return;
            }
            pageCache[j.Page] = bmp;
            pageCacheH[j.Page] = j.Height;
            pageCacheR[j.Page] = j.Rot;
            if (spreads.Count > 0 && Array.IndexOf(spreads[spreadIdx], j.Page) >= 0) UpdateView();
        }

        void Next() { if (src != null && spreadIdx < spreads.Count - 1) { spreadIdx++; ShowSpread(); } }
        void Prev() { if (src != null && spreadIdx > 0) { spreadIdx--; ShowSpread(); } }
        void GoToPage(int p)
        {
            if (src == null) return;
            int k = FindSpread(Math.Max(0, Math.Min(p, src.Count - 1)));
            if (k != spreadIdx) { spreadIdx = k; ShowSpread(); }
        }

        void SetDir(int d)
        {
            if (bs == null) return;
            bs.Dir = d;
            config.DefaultDir = d;
            SaveBookSettings();
            UpdateButtons();
            if (src != null) ShowSpread();
        }

        void SetMode(int m)
        {
            if (bs == null) return;
            int page = (src != null && spreads.Count > 0) ? spreads[spreadIdx][0] : bs.Page;
            bs.Mode = m;
            config.DefaultMode = m;
            SaveBookSettings();
            UpdateButtons();
            if (src == null) return;
            BuildSpreads();
            spreadIdx = FindSpread(page);
            ShowSpread();
        }

        void SaveBookSettings()
        {
            if (srcKey == null) return;
            store.Put(srcKey, bs);
            store.Save();
            config.Save();
        }

        void UpdateButtons()
        {
            if (bs == null) return;
            btnRtl.Tag = bs.Dir == 0 ? "on" : null;
            btnLtr.Tag = bs.Dir == 1 ? "on" : null;
            btnSingle.Tag = bs.Mode == 0 ? "on" : null;
            btnOdd.Tag = bs.Mode == 1 ? "on" : null;
            btnEven.Tag = bs.Mode == 2 ? "on" : null;
            btnFull.Tag = fullScreen ? "on" : null;
            btnProgress.Tag = config.ShowProgress ? "on" : null;
        }

        ContextMenu BuildContextMenu()
        {
            var cm = new ContextMenu();
            Func<string, bool, Action, MenuItem> mk = (text, chk, act) =>
            {
                var mi = new MenuItem { Header = text, IsChecked = chk };
                mi.Click += (s, e) => act();
                cm.Items.Add(mi);
                return mi;
            };
            int dir = bs != null ? bs.Dir : config.DefaultDir;
            int mode = bs != null ? bs.Mode : config.DefaultMode;
            mk(L.T("rtl"), dir == 0, () => SetDir(0));
            mk(L.T("ltr"), dir == 1, () => SetDir(1));
            cm.Items.Add(new Separator());
            mk(L.T("single"), mode == 0, () => SetMode(0));
            mk(L.T("odd_menu"), mode == 1, () => SetMode(1));
            mk(L.T("even_menu"), mode == 2, () => SetMode(2));
            cm.Items.Add(new Separator());
            mk(L.T("rotate_cw"), false, () => RotateView(1));
            mk(L.T("rotate_ccw"), false, () => RotateView(-1));
            mk(L.T("rotate_page_cw"), false, () => RotatePage(RotateTarget(), 1));
            mk(L.T("rotate_page_ccw"), false, () => RotatePage(RotateTarget(), -1));
            int hp = RotateTarget();
            if (hp >= 0 && bs != null && bs.Off.ContainsKey(hp))
                mk(L.T("offset_reset"), false, () => { PushUndo(); adjustPage = -1; bs.Off.Remove(hp); SaveBookSettings(); UpdateView(); });
            mk(L.T("undo"), false, () => UndoShift(true)).IsEnabled = undoStack.Count > 0;
            mk(L.T("redo"), false, () => UndoShift(false)).IsEnabled = redoStack.Count > 0;
            mk(L.T("reset_shift"), false, ResetShifts).IsEnabled = bs != null && bs.HasShift;
            mk(L.T("reset_all"), false, ResetView);
            cm.Items.Add(new Separator());
            mk(L.T("progress"), config.ShowProgress, ToggleProgress);
            mk(L.T("full"), fullScreen, ToggleFullScreen);
            mk(L.T("back_menu"), false, BackToLibrary);
            return cm;
        }

        void ToggleFullScreen()
        {
            if (!fullScreen)
            {
                preFullState = WindowState;
                WindowStyle = WindowStyle.None;
                if (WindowState == WindowState.Maximized) WindowState = WindowState.Normal;
                WindowState = WindowState.Maximized;
                fullScreen = true;
            }
            else
            {
                WindowStyle = WindowStyle.SingleBorderWindow;
                WindowState = preFullState;
                fullScreen = false;
                Mouse.OverrideCursor = null;
            }
            UpdateButtons();
        }

        void ShowBarBriefly()
        {
            bar.Visibility = Visibility.Visible;
            barTimer.Stop(); barTimer.Start();
        }

        void OnViewerMouseMove(object sender, MouseEventArgs e)
        {
            var p = e.GetPosition(viewerView);
            if (Math.Abs(p.X - lastMouse.X) < 1 && Math.Abs(p.Y - lastMouse.Y) < 1) return;
            lastMouse = p;
            Mouse.OverrideCursor = null;
            cursorTimer.Stop(); cursorTimer.Start();
            if (p.Y > viewerView.ActualHeight - 110 || bar.IsMouseOver || BarPopupOpen)
            {
                bar.Visibility = Visibility.Visible;
                barTimer.Stop();
            }
            else if (bar.Visibility == Visibility.Visible && !barTimer.IsEnabled)
            {
                bar.Visibility = Visibility.Collapsed;
            }
        }

        // ---------------- キー操作
        void OnKey(object sender, KeyEventArgs e)
        {
            var key = e.Key == Key.System ? e.SystemKey : e.Key;
            if (viewerView.Visibility == Visibility.Visible)
            {
                bool rtl = bs == null || bs.Dir == 0;
                bool handled = true;
                if (key == Key.Enter && (Keyboard.Modifiers & ModifierKeys.Alt) != 0) { ToggleFullScreen(); e.Handled = true; return; }
                if ((Keyboard.Modifiers & ModifierKeys.Control) != 0 && (key == Key.Z || key == Key.Y))
                {
                    bool shift = (Keyboard.Modifiers & ModifierKeys.Shift) != 0;
                    UndoShift(key == Key.Z && !shift);
                    e.Handled = true; return;
                }
                if (NudgeSelected(key)) { e.Handled = true; return; }
                if (key == Key.Escape && adjustPage >= 0) { adjustPage = -1; UpdateView(); e.Handled = true; return; }
                switch (key)
                {
                    case Key.Left: if (rtl) Next(); else Prev(); break;
                    case Key.Right: if (rtl) Prev(); else Next(); break;
                    case Key.Down: case Key.PageDown: case Key.Space: case Key.Enter: Next(); break;
                    case Key.Up: case Key.PageUp: case Key.Back: Prev(); break;
                    case Key.Home: if (src != null) { spreadIdx = 0; ShowSpread(); } break;
                    case Key.End: if (src != null) { spreadIdx = spreads.Count - 1; ShowSpread(); } break;
                    case Key.Escape: if (fullScreen) ToggleFullScreen(); else BackToLibrary(); break;
                    case Key.F11: case Key.F: ToggleFullScreen(); break;
                    case Key.D: if (bs != null) SetDir(bs.Dir == 0 ? 1 : 0); break;
                    case Key.D1: case Key.NumPad1: SetMode(0); break;
                    case Key.D2: case Key.NumPad2: SetMode(1); break;
                    case Key.D3: case Key.NumPad3: SetMode(2); break;
                    case Key.S: if (bs != null) SetMode((bs.Mode + 1) % 3); break;
                    case Key.R:
                        {
                            int dlt = (Keyboard.Modifiers & ModifierKeys.Shift) != 0 ? -1 : 1;
                            if ((Keyboard.Modifiers & ModifierKeys.Control) != 0) RotatePage(RotateTarget(), dlt); else RotateView(dlt);
                        }
                        break;
                    case Key.P: ToggleProgress(); break;
                    default: handled = false; break;
                }
                e.Handled = handled;
                return;
            }
            if (key == Key.F && (Keyboard.Modifiers & ModifierKeys.Control) != 0)
            {
                searchBox.Focus(); searchBox.SelectAll(); e.Handled = true;
            }
            else if (key == Key.Escape && searchBox.IsKeyboardFocusWithin)
            {
                searchBox.Text = ""; e.Handled = true;
            }
            else if (key == Key.F5)
            {
                LoadLibrary(); e.Handled = true;
            }
        }
    }
}
