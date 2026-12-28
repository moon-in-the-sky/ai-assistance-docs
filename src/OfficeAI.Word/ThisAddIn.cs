using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Windows.Interop;
using System.Windows.Threading;
using OfficeAI.Core;
using OfficeAI.UI;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace OfficeAI.WordAddIn
{
    public partial class ThisAddIn
    {
        const string Title = "AI 문서 도우미";
        static readonly string SettingsPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "OfficeAI", "settings.json");

        readonly WindowsKeyStore keys = new WindowsKeyStore();
        readonly List<WordPane> panes = new List<WordPane>();
        Settings settings;
        ChatClient chat;

        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject() => new Ribbon();

        void ThisAddIn_Startup(object sender, EventArgs e)
        {
            // Word 안에서는 .NET이 예전 TLS 버전을 기본으로 고를 수 있다. 이 설정은 이 추가 기능에만 적용된다.
            if (ServicePointManager.SecurityProtocol != SecurityProtocolType.SystemDefault)
                ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;
            Application.WindowSelectionChange += OnSelectionChange;
            Application.DocumentChange += RemoveClosedPanes;
            Application.DocumentBeforeClose += OnDocumentBeforeClose;
        }

        void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            foreach (var pane in panes.ToList()) pane.Close();
            panes.Clear();
            chat?.Dispose();
        }

        internal void TogglePane() => Guard(() => ActivePane()?.Toggle());
        internal void Run(EditAction action) => Guard(() => ActivePane()?.Run(action));

        internal void EditKey() => Guard(() =>
        {
            if (!LoadSettings()) return;
            var dialog = new KeyDialog(settings.Profiles, keys);
            int owner;
            if (TryActiveWindow(out owner) != null) new WindowInteropHelper(dialog).Owner = (IntPtr)owner;
            dialog.ShowDialog();
        });

        WordPane ActivePane()
        {
            if (!LoadSettings()) return null;
            int hwnd;
            var window = TryActiveWindow(out hwnd);
            if (window == null)
            {
                Tell("편집할 수 있는 문서를 먼저 여세요. ‘제한된 보기’라면 ‘편집 사용’을 누른 뒤 다시 시도하세요.");
                return null;
            }
            RemoveClosedPanes();
            var pane = panes.FirstOrDefault(p => p.Hwnd == hwnd);
            if (pane == null) panes.Add(pane = new WordPane(CustomTaskPanes, window, chat, settings.Profiles));
            return pane;
        }

        Word.Window TryActiveWindow(out int hwnd)
        {
            hwnd = 0;
            try
            {
                var window = Application.ActiveWindow;
                hwnd = window.Hwnd;
                return window;
            }
            catch (COMException) { return null; } // 열린 문서가 없거나 제한된 보기
        }

        bool LoadSettings()
        {
            if (settings != null) return true;
            try
            {
                settings = Settings.Load(SettingsPath);
                chat = new ChatClient(keys, settings.Timeout);
                return true;
            }
            catch (Exception e) when (e is FileNotFoundException || e is DirectoryNotFoundException)
            {
                Tell("설정 파일이 없습니다. 관리자에게 받은 파일을 아래 위치에 넣으세요.\n\n" + SettingsPath);
            }
            catch (SettingsException e) { Tell("설정 파일을 확인하세요. " + e.Message + "\n\n" + SettingsPath); }
            catch (Exception e) when (e is IOException || e is UnauthorizedAccessException)
            {
                Tell("설정 파일을 읽을 수 없습니다. 접근 권한을 확인하세요.\n\n" + SettingsPath);
            }
            return false;
        }

        void OnSelectionChange(Word.Selection selection)
        {
            // 작업창을 쓰지 않는 창에서는 문서를 읽지 않는다.
            if (panes.Count == 0) return;
            int hwnd;
            if (TryActiveWindow(out hwnd) != null) panes.FirstOrDefault(p => p.Hwnd == hwnd)?.OnSelectionChanged();
        }

        // 닫기 전 이벤트라 사용자가 취소할 수 있다. 실제로 닫힌 뒤에 창 목록을 다시 확인한다.
        void OnDocumentBeforeClose(Word.Document document, ref bool cancel)
        {
            if (panes.Count > 0) Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(RemoveClosedPanes));
        }

        void RemoveClosedPanes()
        {
            if (panes.Count == 0) return;
            var open = new HashSet<int>();
            try { foreach (Word.Window window in Application.Windows) open.Add(window.Hwnd); }
            catch (COMException) { return; } // 저장 대화 상자가 떠 있는 동안에는 답하지 않는다. 다음에 다시 확인한다.
            foreach (var pane in panes.Where(p => !open.Contains(p.Hwnd)).ToList())
            {
                panes.Remove(pane);
                pane.Close();
            }
        }

        // 리본에서 난 예외는 Word가 조용히 삼키므로 직접 알린다. 문서 내용이 섞일 수 있어 예외 메시지는 보여 주지 않는다.
        static void Guard(Action action)
        {
            try { action(); }
            catch (Exception e) { Tell("작업을 시작하지 못했습니다. 계속되면 관리자에게 이 이름을 알려 주세요: " + e.GetType().Name); }
        }

        static void Tell(string message) => MessageBox.Show(message, Title, MessageBoxButtons.OK, MessageBoxIcon.Information);

        #region VSTO에서 생성한 코드
        void InternalStartup()
        {
            Startup += ThisAddIn_Startup;
            Shutdown += ThisAddIn_Shutdown;
        }
        #endregion
    }
}
