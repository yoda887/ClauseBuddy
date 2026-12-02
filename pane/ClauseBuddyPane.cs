// ClauseBuddy Pane - панель ClauseBuddy в правой части окна Word (как у надстроек).
//
// Небольшая COM-надстройка Word без VSTO: создаёт встроенную панель задач (Custom Task Pane)
// и показывает в ней ту же страницу template.html, что и окна поиска/просмотра.
// Вся логика остаётся в VBA (ClauseBuddy_Core.dotm): панель берёт данные и выполняет команды
// через Application.Run, а VBA обновляет панель через COMAddIns("ClauseBuddy.Pane").Object.
//
// Сборка и регистрация - install.cmd (компилятор .NET Framework 4, есть в Windows; права администратора не нужны).
// Совместимо с C# 5 (csc.exe из .NET Framework 4.x).

using System;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

[assembly: AssemblyTitle("ClauseBuddy Pane")]
[assembly: AssemblyDescription("ClauseBuddy task pane for Microsoft Word")]
[assembly: AssemblyVersion("1.4.0.0")]
[assembly: ComVisible(false)]

namespace ClauseBuddyPane
{
    // ---------- COM-интерфейсы Office (объявлены здесь, чтобы не зависеть от сборок взаимодействия) ----------

    // Extensibility.IDTExtensibility2 - обязательный интерфейс COM-надстройки
    [ComVisible(true), Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        // custom - SAFEARRAY(VARIANT)*: без явного MarshalAs .NET ждёт интерфейс _Array и падает при загрузке (v1.0)
        [DispId(1)] void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object Application, [In] int ConnectMode,
                                      [In, MarshalAs(UnmanagedType.IDispatch)] object AddInInst, [In] [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection([In] int RemoveMode, [In] [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In] [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In] [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In] [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    // Office.ICustomTaskPaneConsumer - Word передаёт фабрику панелей задач
    [ComVisible(true), Guid("000C033E-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICustomTaskPaneConsumer
    {
        [DispId(1)] void CTPFactoryAvailable([In, MarshalAs(UnmanagedType.IDispatch)] object CTPFactoryInst);
    }

    // Интерфейс для VBA: Application.COMAddIns("ClauseBuddy.Pane").Object
    [ComVisible(true), Guid("3CC6AD32-B696-44E5-A9F2-D74977186BD2"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IClauseBuddyPane
    {
        [DispId(1)] bool ShowPane(string mode, int width);
        [DispId(2)] void HidePane(string mode);
        [DispId(3)] void RefreshAll(string json);
        [DispId(4)] bool IsReady();
        [DispId(5)] string Version();
        // v1.1: ответ VBA странице панели, из которой пришла команда (как у окон: Exec / PageValue)
        [DispId(6)] void Exec(string js);
        [DispId(7)] string PageValue(string elementId);
        // v1.2: страницы редактора и вставки в панели (вместо отдельных окон)
        [DispId(8)] bool OpenPage(string kind, string url, string title, int width);
        [DispId(9)] void ClosePage(string kind);
        [DispId(10)] object PageDocument(string kind);
        [DispId(11)] bool PageVisible(string kind);
        [DispId(12)] bool ShowTool(string mode, int width, string tool);
        // v1.4: диагностика щелчков (WM_MOUSEACTIVATE) - для отладки
        [DispId(13)] string DebugInfo();
    }

    // ---------- Надстройка ----------
    [ComVisible(true), Guid("D08B3022-3BA9-48BC-9DCE-9D6EA74FC80F"), ProgId("ClauseBuddy.Pane"),
     ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IClauseBuddyPane))]
    public class Connect : IDTExtensibility2, ICustomTaskPaneConsumer, IClauseBuddyPane
    {
        internal static object WordApp;
        private object ctpFactory;
        private readonly List<PaneEntry> panes = new List<PaneEntry>();

        private class PaneEntry
        {
            public string Key;      // окно Word + режим
            public string Mode;
            public object Ctp;      // Office.CustomTaskPane
            public PaneControl Control;
            public string Window;                       // ключ окна Word
            public List<PaneEntry> Restore;             // что показать после закрытия страницы
        }

        // ----- IDTExtensibility2 -----
        public void OnConnection(object Application, int ConnectMode, object AddInInst, [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom)
        {
            WordApp = Application;
            try { Com.Set(AddInInst, "Object", this); } catch { }      // для VBA: COMAddIns(...).Object
        }
        public void OnDisconnection(int RemoveMode, [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom)
        {
            foreach (PaneEntry e in panes) { try { Com.Call(e.Ctp, "Delete"); } catch { } }
            panes.Clear();
            ctpFactory = null;
            WordApp = null;
        }
        public void OnAddInsUpdate([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom) { }
        public void OnStartupComplete([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom) { }
        public void OnBeginShutdown([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom) { }

        // ----- ICustomTaskPaneConsumer -----
        public void CTPFactoryAvailable([In, MarshalAs(UnmanagedType.IDispatch)] object CTPFactoryInst) { ctpFactory = CTPFactoryInst; }

        // ----- Для VBA -----
        public bool IsReady() { return ctpFactory != null && WordApp != null; }
        public string Version() { return "1.4"; }

        // Панель, из которой пришла последняя команда страницы
        internal static PaneControl LastActive;

        // v1.4: панель, из которой пришла команда, - если она видна; иначе видимая панель активного окна
        // (раньше ответ мог уйти в скрытую панель поиска, и полоса обновления "зависала")
        private PaneControl Target()
        {
            PaneEntry last = null;
            foreach (PaneEntry e in panes) if (e.Control == LastActive) { last = e; break; }
            if (last != null && !last.Control.IsDisposed && IsVisible(last)) return last.Control;
            string wkey = "";
            try { wkey = WindowKey(Com.Get(WordApp, "ActiveWindow")); } catch { }
            foreach (PaneEntry e in panes)
                if (e.Window == wkey && e.Control != null && !e.Control.IsDisposed && IsVisible(e)) return e.Control;
            foreach (PaneEntry e in panes)
                if (e.Control != null && !e.Control.IsDisposed && IsVisible(e)) return e.Control;
            if (LastActive != null && !LastActive.IsDisposed) return LastActive;
            foreach (PaneEntry e in panes) if (e.Control != null && !e.Control.IsDisposed) return e.Control;
            return null;
        }

        public void Exec(string js)
        {
            PaneControl c = Target();
            if (c != null) c.Exec(js);
        }

        public string PageValue(string elementId)
        {
            PaneControl c = Target();
            return c != null ? c.PageValue(elementId) : "";
        }

        // Показать панель режима ("search" / "browse") у активного окна документа
        public bool ShowPane(string mode, int width)
        {
            if (!IsReady()) return false;
            mode = (mode == "browse") ? "browse" : "search";
            try
            {
                object window = Com.Get(WordApp, "ActiveWindow");
                string key = WindowKey(window) + "|" + mode;
                PaneEntry entry = Find(key);
                if (entry != null)
                {
                    try
                    {
                        Com.Set(entry.Ctp, "Visible", true);
                        entry.Control.FocusPage();
                        return true;
                    }
                    catch { panes.Remove(entry); }     // окно закрыто - панель недействительна, создаём заново
                }
                string title = mode == "browse" ? "ClauseBuddy — Папки" : "ClauseBuddy — Поиск";
                object ctp = Com.Call(ctpFactory, "CreateCTP", "ClauseBuddy.PaneControl", title, window);
                Com.Set(ctp, "DockPosition", 2);        // msoCTPDockPositionRight
                if (width > 150) Com.Set(ctp, "Width", width);
                object content = Com.Get(ctp, "ContentControl");
                PaneControl ctl = content as PaneControl;
                if (ctl == null) return false;
                ctl.Init(mode);
                Com.Set(ctp, "Visible", true);
                entry = new PaneEntry { Key = key, Mode = mode, Ctp = ctp, Control = ctl, Window = WindowKey(window) };
                panes.Add(entry);
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("ClauseBuddy: не удалось открыть панель.\n" + ex.Message, "ClauseBuddy");
                return false;
            }
        }

        // Библиотека + инструмент (поля, проверка, похожие, подключение): запускается, когда страница загружена
        public string DebugInfo()
        {
            var sb = new System.Text.StringBuilder();
            foreach (PaneEntry e in panes)
            {
                sb.Append(e.Key).Append(": ");
                try { sb.Append(e.Control != null ? e.Control.ClickDebug() : "-"); } catch (Exception x) { sb.Append(x.Message); }
                sb.Append("; ");
            }
            return sb.ToString();
        }

        public bool ShowTool(string mode, int width, string tool)
        {
            if (!ShowPane(mode, width)) return false;
            try
            {
                mode = (mode == "browse") ? "browse" : "search";
                PaneEntry entry = Find(WindowKey(Com.Get(WordApp, "ActiveWindow")) + "|" + mode);
                if (entry == null || entry.Control == null) return false;
                entry.Control.QueueTool(tool);
                return true;
            }
            catch { return false; }
        }

        private static bool IsVisible(PaneEntry e)
        {
            try { return Convert.ToBoolean(Com.Get(e.Ctp, "Visible")); } catch { return false; }
        }

        // Страница "edit" / "insert" в своей панели у активного окна; остальные панели ClauseBuddy
        // этого окна прячутся и возвращаются после ClosePage
        public bool OpenPage(string kind, string url, string title, int width)
        {
            if (!IsReady()) return false;
            try
            {
                object window = Com.Get(WordApp, "ActiveWindow");
                string wkey = WindowKey(window);
                string key = wkey + "|" + kind;
                PaneEntry entry = Find(key);
                if (entry != null)
                {
                    try { Com.Get(entry.Ctp, "Visible"); }
                    catch { panes.Remove(entry); entry = null; }
                }
                List<PaneEntry> others = new List<PaneEntry>();
                foreach (PaneEntry e in panes)
                {
                    if (e != entry && e.Window == wkey && IsVisible(e)) { others.Add(e); try { Com.Set(e.Ctp, "Visible", false); } catch { } }
                }
                if (entry == null)
                {
                    object ctp = Com.Call(ctpFactory, "CreateCTP", "ClauseBuddy.PaneControl", title, window);
                    Com.Set(ctp, "DockPosition", 2);
                    if (width > 150) Com.Set(ctp, "Width", width);
                    PaneControl ctl = Com.Get(ctp, "ContentControl") as PaneControl;
                    if (ctl == null) return false;
                    entry = new PaneEntry { Key = key, Mode = kind, Ctp = ctp, Control = ctl, Window = wkey, Restore = new List<PaneEntry>() };
                    panes.Add(entry);
                }
                if (others.Count > 0) entry.Restore = others;
                else if (entry.Restore == null) entry.Restore = new List<PaneEntry>();
                entry.Control.InitPage(kind, url);
                Com.Set(entry.Ctp, "Visible", true);
                entry.Control.FocusPage();
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("ClauseBuddy: не удалось открыть панель.\n" + ex.Message, "ClauseBuddy");
                return false;
            }
        }

        public void ClosePage(string kind)
        {
            foreach (PaneEntry e in panes.ToArray())
            {
                if (e.Mode != kind) continue;
                bool wasVisible = IsVisible(e);
                try { Com.Set(e.Ctp, "Visible", false); } catch { }
                if (wasVisible && e.Restore != null)
                {
                    foreach (PaneEntry r in e.Restore) { try { Com.Set(r.Ctp, "Visible", true); } catch { } }
                    e.Restore = new List<PaneEntry>();
                }
            }
        }

        public object PageDocument(string kind)
        {
            PaneEntry best = null;
            // v1.4: при нескольких окнах Word - страница активного окна (раньше могла вернуться чужая)
            try
            {
                PaneEntry own = Find(WindowKey(Com.Get(WordApp, "ActiveWindow")) + "|" + kind);
                if (own != null && own.Control != null && !own.Control.IsDisposed && IsVisible(own))
                    return own.Control.DomDocument();
            }
            catch { }
            foreach (PaneEntry e in panes)
            {
                if (e.Mode != kind || e.Control == null || e.Control.IsDisposed) continue;
                if (best == null || IsVisible(e)) best = e;
            }
            return best == null ? null : best.Control.DomDocument();
        }

        public bool PageVisible(string kind)
        {
            foreach (PaneEntry e in panes) if (e.Mode == kind && IsVisible(e)) return true;
            return false;
        }

        public void HidePane(string mode)
        {
            foreach (PaneEntry e in panes)
            {
                if (e.Mode == mode || string.IsNullOrEmpty(mode)) { try { Com.Set(e.Ctp, "Visible", false); } catch { } }
            }
        }

        // После изменений в базе (VBA Utils.NotifyDataChanged)
        public void RefreshAll(string json)
        {
            List<PaneEntry> dead = new List<PaneEntry>();
            foreach (PaneEntry e in panes)
            {
                try { e.Control.UpdateLibrary(json); } catch { dead.Add(e); }
            }
            foreach (PaneEntry d in dead) panes.Remove(d);
        }

        private PaneEntry Find(string key)
        {
            foreach (PaneEntry e in panes) if (e.Key == key) return e;
            return null;
        }

        private static string WindowKey(object window)
        {
            try { return Convert.ToString(Com.Get(window, "Hwnd")); }               // Word 2013+
            catch { }
            try { return Convert.ToString(Com.Get(window, "Caption")); }
            catch { return "w"; }
        }
    }

    // ---------- Содержимое панели: веб-страница ClauseBuddy ----------
    [ComVisible(true), Guid("AAD10F05-4D2A-4331-A36D-14F61B89E10A"), ProgId("ClauseBuddy.PaneControl"),
     ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class PaneControl : UserControl
    {
        private WebBrowser browser;
        private string mode = "search";
        private string pageUrl = "";
        private bool IsPage { get { return mode == "edit" || mode == "insert"; } }
        private bool loaded;
        private string pendingJson;

        public PaneControl()
        {
            browser = new WebBrowser();
            browser.Dock = DockStyle.Fill;
            browser.ScriptErrorsSuppressed = true;
            browser.IsWebBrowserContextMenuEnabled = false;
            browser.AllowWebBrowserDrop = false;
            browser.WebBrowserShortcutsEnabled = true;
            browser.Navigating += OnNavigating;
            // v1.3: команды страницы через window.external.CbCommand - работает и для страниц
            // с пометкой зоны "Интернет" (saved from url), где переход на vba: не доходит до Navigating
            browser.ObjectForScripting = this;
            browser.DocumentCompleted += OnDocumentCompleted;
            Controls.Add(browser);
        }

        // Init вызывается из ShowPane, а ShowPane - из макроса VBA. Пока тот макрос не завершился,
        // Word не выполняет Application.Run ("Не удалось запустить указанный макрос"), поэтому страница
        // загружается чуть позже, по таймеру, когда Word свободен (до 10 попыток).
        private Timer loadTimer;
        private int loadTries;

        public void Init(string paneMode)
        {
            mode = paneMode;
            browser.DocumentText = "<html><body style='font:13px Segoe UI;color:#888;padding:20px'>ClauseBuddy…</body></html>";
            loadTries = 0;
            if (loadTimer == null)
            {
                loadTimer = new Timer();
                loadTimer.Interval = 300;
                loadTimer.Tick += delegate { LoadPage(); };
            }
            loadTimer.Start();
        }

        private void LoadPage()
        {
            loadTries++;
            object res = null;
            // имя макроса: с проектом, с модулем или просто имя - запоминаем рабочий вариант
            foreach (string pre in new string[] { "ClauseBuddyCore.ClauseBuddy.", "ClauseBuddy.", "" })
            {
                res = RunMacroQuiet(pre + "PanePageUrl");
                if (res != null && Convert.ToString(res) != "") { MacroPrefix = pre; break; }
            }
            string url = res == null ? "" : Convert.ToString(res);
            if (string.IsNullOrEmpty(url))
            {
                if (loadTries < 10) return;                    // Word ещё занят - следующая попытка
                loadTimer.Stop();
                browser.DocumentText = "<html><body style='font:13px Segoe UI;color:#666;padding:20px'>" +
                    "ClauseBuddy: шаблон ClauseBuddy_Core.dotm не загружен или макросы отключены.</body></html>";
                return;
            }
            loadTimer.Stop();
            browser.Navigate(url);
        }

        // Страница редактора/вставки: адрес даёт VBA; та же страница уже загружена - не перезагружаем вставку
        private string pendingTool;
        public void QueueTool(string tool)
        {
            Connect.LastActive = this;
            if (!loaded) { pendingTool = tool; return; }
            BeginInvoke(new MethodInvoker(delegate { RunLater("PaneCommand", "tool", tool); }));
        }

        public void InitPage(string kind, string url)
        {
            mode = kind;
            if (loadTimer != null) loadTimer.Stop();
            if (kind == "insert" && url == pageUrl && browser.Document != null) return;
            pageUrl = url;
            browser.Navigate(url);
        }

        public object DomDocument()
        {
            try { return browser.Document != null ? browser.Document.DomDocument : null; } catch { return null; }
        }

        // v1.4: первый щелчок по панели, пока фокус в документе, Word "съедал" (WM_MOUSEACTIVATE ->
        // MA_ACTIVATEANDEAT): кнопки не срабатывали, а поле ввода не получало клавиатуру.
        // Окно страницы (Internet Explorer_Server) перехватывает это сообщение и не даёт съесть щелчок.
        private readonly List<ClickFix> clickFixes = new List<ClickFix>();
        private string attachError = "";
        private void AttachClickFix()
        {
            try
            {
                foreach (IntPtr h in Native.FindChildren(Handle, "Internet Explorer_Server"))
                {
                    bool have = false;
                    foreach (ClickFix f in clickFixes) if (f.Handle == h) { have = true; break; }
                    if (have) continue;
                    ClickFix cf = new ClickFix(this);
                    cf.AssignHandle(h);
                    clickFixes.Add(cf);
                }
            }
            catch (Exception x) { attachError = x.GetType().Name + ": " + x.Message; }
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing) { foreach (ClickFix f in clickFixes) { try { f.ReleaseHandle(); } catch { } } clickFixes.Clear(); }
            base.Dispose(disposing);
        }

        internal void ReplayClick(IntPtr h, int x, int y)
        {
            IntPtr lp = (IntPtr)((y << 16) | (x & 0xFFFF));
            try
            {
                BeginInvoke(new MethodInvoker(delegate
                {
                    Native.PostMessage(h, 0x201, (IntPtr)1, lp);   // WM_LBUTTONDOWN, MK_LBUTTON
                    Native.PostMessage(h, 0x202, IntPtr.Zero, lp); // WM_LBUTTONUP
                }));
            }
            catch { }
        }
        public string ClickDebug()
        {
            AttachClickFix();
            var sb = new System.Text.StringBuilder();
            sb.Append("n=").Append(clickFixes.Count).Append(" err=").Append(attachError).Append(" tid=").Append(Native.GetCurrentThreadId());
            foreach (ClickFix f in clickFixes) { uint pid; sb.Append(" wtid=").Append(Native.GetWindowThreadProcessId(f.Handle, out pid)); }
            foreach (ClickFix f in clickFixes)
                sb.Append(" [").Append(f.Handle.ToString("X")).Append(Native.IsWindowVisible(f.Handle) ? " vis" : " hid")
                  .Append(" seen=").Append(f.Seen).Append(" eaten=").Append(f.Eaten).Append(" downs=").Append(f.Downs).Append(" last=").Append(f.Last).Append("]");
            return sb.ToString();
        }

        public void FocusPage()
        {
            try { if (browser.Document != null) browser.Document.Focus(); } catch { }
        }

        public void UpdateLibrary(string json)
        {
            if (!loaded) { pendingJson = json; return; }
            InvokeScript("updateLibrary", json);
        }

        private void OnDocumentCompleted(object sender, WebBrowserDocumentCompletedEventArgs e)
        {
            if (browser.Document == null || e.Url == null || e.Url.ToString() == "about:blank" ||
                e.Url.Scheme == "about") return;
            AttachClickFix();
            if (IsPage)
            {
                string k = mode;
                BeginInvoke(new MethodInvoker(delegate { RunLater("PanePageCommand", k, "pageready", ""); }));
                return;
            }
            if (loaded) return;
            loaded = true;
            string json = Convert.ToString(RunMacro(MacroPrefix + "PaneLibraryJson"));
            if (string.IsNullOrEmpty(json)) json = "{\"folders\":[],\"clauses\":[],\"defs\":[]}";
            InvokeScript("initLibrary", json, mode);
            if (pendingJson != null) { InvokeScript("updateLibrary", pendingJson); pendingJson = null; }
            if (pendingTool != null)
            {
                string t = pendingTool; pendingTool = null;
                Connect.LastActive = this;
                BeginInvoke(new MethodInvoker(delegate { RunLater("PaneCommand", "tool", t); }));
            }
        }

        // Команды страницы: vba:команда:аргумент -> макрос ClauseBuddy.PaneCommand
        private void OnNavigating(object sender, WebBrowserNavigatingEventArgs e)
        {
            string url = e.Url != null ? e.Url.OriginalString : "";
            if (!url.StartsWith("vba:", StringComparison.OrdinalIgnoreCase)) return;
            e.Cancel = true;
            string rest = Uri.UnescapeDataString(url.Substring(4));
            int p = rest.IndexOf(':');
            if (p < 0) return;
            HandleCommand(rest.Substring(0, p), rest.Substring(p + 1));
        }

        // Вызов со страницы: window.external.CbCommand(команда, аргумент)
        public void CbCommand(string cmd, string arg)
        {
            if (string.IsNullOrEmpty(cmd)) return;
            HandleCommand(cmd, arg ?? "");
        }

        private void HandleCommand(string cmdRaw, string argRaw)
        {
            string cmd = cmdRaw.ToLowerInvariant();
            string arg = (argRaw ?? "").Trim();
            // после завершения события страницы - чтобы окна VBA не открывались внутри него
            Connect.LastActive = this;
            if (IsPage)
            {
                string k = mode;
                BeginInvoke(new MethodInvoker(delegate { RunLater("PanePageCommand", k, cmd, arg); }));
                return;
            }
            BeginInvoke(new MethodInvoker(delegate { RunMacro(MacroPrefix + "PaneCommand", cmd, arg); }));
        }

        // Выполнить JavaScript на странице (как execScript у окон VBA)
        public void Exec(string js)
        {
            try
            {
                if (browser.Document == null) return;
                // v1.4: через document.parentWindow - Window.DomWindow не работает для страниц
                // с пометкой зоны "Интернет" (saved from url)
                object doc = browser.Document.DomDocument;
                object win = Com.Get(doc, "parentWindow");
                Com.Call(win, "execScript", js, "JavaScript");
            }
            catch { }
        }

        public string PageValue(string elementId)
        {
            try
            {
                if (browser.Document == null) return "";
                HtmlElement el = browser.Document.GetElementById(elementId);
                if (el == null) return "";
                object dom = el.DomElement;
                return Convert.ToString(dom.GetType().InvokeMember("value", BindingFlags.GetProperty, null, dom, null));
            }
            catch { return ""; }
        }

        private void InvokeScript(string name, params object[] args)
        {
            try { if (browser.Document != null) browser.Document.InvokeScript(name, args); }
            catch { }
        }

        internal static string MacroPrefix = "ClauseBuddyCore.ClauseBuddy.";

        // Макрос-процедура (Sub): пробуем варианты имени. Word, занятый другим макросом, отвечает так же,
        // как на неизвестное имя ("не удалось запустить макрос") - тогда повтор по таймеру (до ~3 с).
        // Ошибка внутри макроса не повторяется (он уже выполнялся).
        private void RunLater(string name, params object[] args) { RunLaterTry(name, args, 0); }

        private void RunLaterTry(string name, object[] args, int attempt)
        {
            if (Connect.WordApp == null || IsDisposed) return;
            Exception last = null;
            bool notFound = true;
            foreach (string pre in new string[] { MacroPrefix, "ClauseBuddyCore.ClauseBuddy.", "ClauseBuddy.", "" })
            {
                try
                {
                    object[] all = new object[args.Length + 1];
                    all[0] = pre + name;
                    Array.Copy(args, 0, all, 1, args.Length);
                    Com.CallArgs(Connect.WordApp, "Run", all);
                    MacroPrefix = pre;
                    return;
                }
                catch (Exception ex)
                {
                    last = ex.InnerException ?? ex;
                    string m = (last.Message ?? "").ToLowerInvariant();
                    if (m.IndexOf("macro") < 0 && m.IndexOf("макрос") < 0) { notFound = false; break; }
                }
            }
            if (notFound && attempt < 10)
            {
                Timer t = new Timer();
                t.Interval = 300;
                t.Tick += delegate { t.Stop(); t.Dispose(); RunLaterTry(name, args, attempt + 1); };
                t.Start();
                return;
            }
            if (last != null) MessageBox.Show("ClauseBuddy: ошибка макроса " + name + "\n" + last.Message, "ClauseBuddy");
        }

        private static object RunMacroQuiet(string macro)
        {
            if (Connect.WordApp == null) return null;
            try { return Com.CallArgs(Connect.WordApp, "Run", new object[] { macro }); }
            catch { return null; }
        }

        private static object RunMacro(string macro, params object[] args)
        {
            if (Connect.WordApp == null) return null;
            try
            {
                object[] all = new object[args.Length + 1];
                all[0] = macro;
                Array.Copy(args, 0, all, 1, args.Length);
                return Com.CallArgs(Connect.WordApp, "Run", all);
            }
            catch (Exception ex)
            {
                Exception inner = ex.InnerException ?? ex;
                MessageBox.Show("ClauseBuddy: ошибка макроса " + macro + "\n" + inner.Message, "ClauseBuddy");
                return null;
            }
        }
    }

    internal class ClickFix : NativeWindow
    {
        private const int WM_MOUSEACTIVATE = 0x21, WM_LBUTTONDOWN = 0x201, WM_LBUTTONUP = 0x202;
        private const int MA_ACTIVATEANDEAT = 2, MA_NOACTIVATEANDEAT = 4;
        private readonly PaneControl owner;
        internal int Seen, Eaten, Downs;
        internal string Last = "";
        public ClickFix(PaneControl o) { owner = o; }
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_LBUTTONDOWN) Downs++;
            base.WndProc(ref m);
            if (m.Msg != WM_MOUSEACTIVATE) return;
            Seen++;
            int r = (int)(long)m.Result;
            Last = r.ToString() + "/" + ((int)(long)m.LParam & 0xFFFF).ToString("X") + "-" + (((int)(long)m.LParam >> 16) & 0xFFFF).ToString("X");
            // Word "съедает" щелчок, которым панель забирает фокус у документа. Активацию оставляем как есть
            // (иначе клавиатура не переходит в панель), а сам щелчок повторяем, когда панель уже активна.
            int msgHi = ((int)(long)m.LParam >> 16) & 0xFFFF;
            if ((r == MA_ACTIVATEANDEAT || r == MA_NOACTIVATEANDEAT) && msgHi == WM_LBUTTONDOWN)
            {
                Eaten++;
                Native.POINT pt;
                if (Native.GetCursorPos(out pt) && Native.ScreenToClient(Handle, ref pt))
                    owner.ReplayClick(Handle, pt.X, pt.Y);
            }
        }
    }

    internal static class Native
    {
        private delegate bool EnumProc(IntPtr h, IntPtr l);
        [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr l);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr h, System.Text.StringBuilder sb, int n);
        [DllImport("user32.dll")] public static extern IntPtr SetFocus(IntPtr h);
        [DllImport("user32.dll")] public static extern IntPtr GetFocus();
        [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X; public int Y; }
        [DllImport("user32.dll")] public static extern bool GetCursorPos(out POINT p);
        [DllImport("user32.dll")] public static extern bool ScreenToClient(IntPtr h, ref POINT p);
        [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
        [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
        [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
        public static string ClassOf(IntPtr h) { var sb = new System.Text.StringBuilder(64); GetClassName(h, sb, sb.Capacity); return sb.ToString(); }
        public static List<IntPtr> FindChildren(IntPtr parent, string cls)
        {
            List<IntPtr> found = new List<IntPtr>();
            EnumChildWindows(parent, delegate (IntPtr h, IntPtr l)
            {
                var sb = new System.Text.StringBuilder(64);
                GetClassName(h, sb, sb.Capacity);
                if (sb.ToString() == cls) found.Add(h);
                return true;
            }, IntPtr.Zero);
            return found;
        }
        public static IntPtr FindChild(IntPtr parent, string cls)
        {
            IntPtr found = IntPtr.Zero;
            EnumChildWindows(parent, delegate (IntPtr h, IntPtr l)
            {
                var sb = new System.Text.StringBuilder(64);
                GetClassName(h, sb, sb.Capacity);
                if (sb.ToString() == cls) { found = h; return false; }
                return true;
            }, IntPtr.Zero);
            return found;
        }
    }

    // ---------- Позднее связывание с COM-объектами Office ----------
    internal static class Com
    {
        public static object Get(object o, string name)
        {
            return o.GetType().InvokeMember(name, BindingFlags.GetProperty, null, o, null);
        }
        public static void Set(object o, string name, object value)
        {
            o.GetType().InvokeMember(name, BindingFlags.SetProperty, null, o, new object[] { value });
        }
        public static object Call(object o, string name, params object[] args)
        {
            return o.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, o, args);
        }
        public static object CallArgs(object o, string name, object[] args)
        {
            return o.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, o, args);
        }
    }
}
