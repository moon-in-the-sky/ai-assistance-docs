using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Windows.Interop;
using OfficeAI.Core;
using OfficeAI.UI;

namespace OfficeAI.WordAddIn
{
    /// <summary>Word가 시작할 때 만드는 개체. 리본 단추를 누르면 Word가 이 클래스의 공개 메서드를 이름으로 호출한다.</summary>
    [ComVisible(true), Guid(ComIds.AddInGuid), ProgId(ComIds.AddIn), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer
    {
        static readonly string Folder = Path.GetDirectoryName(new Uri(typeof(Connect).Assembly.CodeBase).LocalPath);

        readonly WindowsKeyStore keys = new WindowsKeyStore();
        readonly List<WordPane> panes = new List<WordPane>();
        dynamic application, factory;
        Settings settings;
        ChatClient ownedChat;

        // 자동 시험에서 바꿔 끼운다.
        internal string SettingsPath = Path.Combine(Folder, "settings.json");
        internal IChatClient Chat;
        internal Action<string> Tell = message => MessageBox.Show(message, "AI 문서 도우미", MessageBoxButtons.OK, MessageBoxIcon.Information);
        internal IEnumerable<WordPane> Panes { get { return panes; } }

        static Connect()
        {
            // WPF가 화면을 읽을 때 같은 폴더의 OfficeAI.UI.dll을 찾지 못하는 경우를 막는다.
            AppDomain.CurrentDomain.AssemblyResolve += (sender, e) =>
            {
                var name = new AssemblyName(e.Name).Name;
                if (!name.StartsWith("OfficeAI.", StringComparison.Ordinal)) return null;
                var loaded = AppDomain.CurrentDomain.GetAssemblies().FirstOrDefault(a => a.GetName().Name == name);
                var path = Path.Combine(Folder, name + ".dll");
                return loaded ?? (File.Exists(path) ? Assembly.LoadFrom(path) : null);
            };
        }

        public void OnConnection(object application, int connectMode, object addIn, ref Array custom)
        {
            this.application = application;
            // Word 안에서는 .NET이 예전 TLS 버전을 기본으로 고를 수 있다.
            if (ServicePointManager.SecurityProtocol != SecurityProtocolType.SystemDefault)
                ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
        }

        public void OnDisconnection(int removeMode, ref Array custom) { Close(); }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { Close(); }
        public void CTPFactoryAvailable(object factory) { this.factory = factory; }

        public string GetCustomUI(string ribbonId)
        {
            using (var reader = new StreamReader(typeof(Connect).Assembly.GetManifestResourceStream("OfficeAI.WordAddIn.Ribbon.xml")))
                return reader.ReadToEnd();
        }

        public void OnPane(object control) { Guard(() => WithPane(p => p.Toggle())); }
        public void OnFormal(object control) { Run(EditAction.Formal); }
        public void OnProofread(object control) { Run(EditAction.Proofread); }
        public void OnSummarize(object control) { Run(EditAction.Summarize); }
        public void OnTranslate(object control) { Run(EditAction.Translate); }

        public void OnKey(object control)
        {
            Guard(() =>
            {
                if (!LoadSettings()) return;
                var dialog = new KeyDialog(settings.Profiles, keys);
                int owner;
                if (ActiveWindow(out owner) != null) new WindowInteropHelper(dialog).Owner = (IntPtr)owner;
                dialog.ShowDialog();
            });
        }

        void Run(EditAction action) { Guard(() => WithPane(p => p.Run(action))); }

        void WithPane(Action<WordPane> use)
        {
            if (!LoadSettings()) return;
            int hwnd;
            object window = ActiveWindow(out hwnd);
            if (window == null)
            {
                Tell("편집할 수 있는 문서를 먼저 여세요. ‘제한된 보기’라면 ‘편집 사용’을 누른 뒤 다시 시도하세요.");
                return;
            }
            panes.RemoveAll(p => p.IsClosed);
            var pane = panes.FirstOrDefault(p => p.Hwnd == hwnd);
            if (pane == null)
            {
                pane = new WordPane(factory, window, hwnd, Chat, settings.Profiles);
                panes.Add(pane);
            }
            use(pane);
        }

        object ActiveWindow(out int hwnd)
        {
            hwnd = 0;
            try
            {
                var window = application.ActiveWindow;
                hwnd = window.Hwnd;
                return window;
            }
            catch (Exception) { return null; } // 열린 문서가 없거나 제한된 보기
        }

        bool LoadSettings()
        {
            if (settings != null) return true;
            try
            {
                settings = Settings.Load(SettingsPath);
                if (Chat == null) Chat = ownedChat = new ChatClient(keys, settings.Timeout);
                return true;
            }
            catch (SettingsException e) { Tell("설정 파일을 확인하세요. " + e.Message + "\n\n" + SettingsPath); }
            catch (FileNotFoundException) { Tell("설정 파일이 없습니다. 관리자에게 받은 파일을 아래 위치에 넣으세요.\n\n" + SettingsPath); }
            catch (IOException) { Tell("설정 파일을 읽을 수 없습니다.\n\n" + SettingsPath); }
            catch (UnauthorizedAccessException) { Tell("설정 파일을 읽을 권한이 없습니다.\n\n" + SettingsPath); }
            return false;
        }

        // 리본에서 난 예외는 Word가 조용히 삼키므로 직접 알린다. 문서 내용이 섞일 수 있어 예외 메시지는 보여 주지 않는다.
        void Guard(Action action)
        {
            try { action(); }
            catch (Exception e) { Tell("작업을 시작하지 못했습니다. 계속되면 관리자에게 이 이름을 알려 주세요: " + e.GetType().Name); }
        }

        void Close()
        {
            if (application == null) return;
            foreach (var pane in panes) pane.Close();
            panes.Clear();
            if (ownedChat != null) ownedChat.Dispose();
            application = factory = null;
            // Word 개체를 놓아 주지 않으면 Word가 끝나지 않을 수 있다.
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
    }
}
