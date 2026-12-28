using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Threading;
using OfficeAI.Core;
using OfficeAI.UI;

namespace OfficeAI.WordAddIn
{
    /// <summary>Word 창 하나에 붙은 작업창</summary>
    sealed class WordPane
    {
        [DllImport("user32.dll")]
        static extern bool IsWindow(IntPtr window);

        readonly dynamic pane;
        readonly WordDocumentHost host;
        readonly PaneViewModel model;
        readonly AssistantPane view;
        // Word 이벤트에 연결하지 않고 짧은 간격으로 확인한다. 연결이 남아 Word가 끝나지 않는 문제를 피한다.
        readonly DispatcherTimer timer;
        bool visible;

        internal WordPane(dynamic factory, dynamic window, int hwnd, IChatClient chat, IReadOnlyList<ModelProfile> profiles)
        {
            Hwnd = hwnd;
            host = new WordDocumentHost(window, hwnd);
            model = new PaneViewModel(host, chat, profiles, Clipboard.SetText);
            view = new AssistantPane(model);
            pane = factory.CreateCTP(ComIds.Pane, "AI 문서 도우미", window);
            var control = (PaneControl)(object)pane.ContentControl;
            control.Show(view);
            pane.Width = 400 * control.DeviceDpi / 96;
            timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(300) };
            timer.Tick += (s, e) => Check();
            timer.Start();
        }

        internal int Hwnd { get; private set; }
        internal PaneViewModel Model { get { return model; } }
        internal AssistantPane View { get { return view; } }
        internal bool IsClosed { get; private set; }

        internal void Toggle() { SetVisible(!(bool)pane.Visible); }

        internal void Run(EditAction action)
        {
            SetVisible(true);
            view.Run(action);
        }

        void SetVisible(bool value)
        {
            pane.Visible = value;
            Check();
        }

        void Check()
        {
            if (IsClosed) return;
            if (!IsWindow((IntPtr)Hwnd)) { Close(); return; }
            bool now;
            try { now = pane.Visible; }
            catch (Exception) { return; }
            // X로 닫으면 대기 중인 요청과 제안을 버린다. 다시 열면 처음부터 쓸 수 있다.
            if (visible && !now) model.ResetCommand.Execute(null);
            visible = now;
            if (now) host.Poll();
        }

        internal void Close()
        {
            if (IsClosed) return;
            IsClosed = true;
            timer.Stop();
            model.Close();
            // Word 창이 먼저 닫혔으면 작업창도 이미 없다.
            try { pane.Delete(); }
            catch (Exception) { }
        }
    }
}
