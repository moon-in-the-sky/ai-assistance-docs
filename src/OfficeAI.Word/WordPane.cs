using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Forms.Integration;
using Microsoft.Office.Tools;
using OfficeAI.Core;
using OfficeAI.UI;
using Word = Microsoft.Office.Interop.Word;

namespace OfficeAI.WordAddIn
{
    /// <summary>Word 창 하나에 붙은 작업창</summary>
    sealed class WordPane
    {
        readonly CustomTaskPaneCollection panes;
        readonly CustomTaskPane pane;
        readonly WordDocumentHost host;
        readonly PaneViewModel model;
        readonly AssistantPane view;

        internal WordPane(CustomTaskPaneCollection panes, Word.Window window, IChatClient chat, IReadOnlyList<ModelProfile> profiles)
        {
            this.panes = panes;
            Hwnd = window.Hwnd;
            host = new WordDocumentHost(window);
            model = new PaneViewModel(host, chat, profiles, Clipboard.SetText);
            view = new AssistantPane(model);
            var control = new System.Windows.Forms.UserControl();
            control.Controls.Add(new ElementHost { Dock = System.Windows.Forms.DockStyle.Fill, Child = view });
            pane = panes.Add(control, "AI 문서 도우미", window);
            pane.Width = 400 * control.DeviceDpi / 96;
            pane.VisibleChanged += (s, e) =>
            {
                // X로 닫으면 대기 중인 요청과 제안을 버린다. 다시 열면 처음부터 쓸 수 있다.
                if (!pane.Visible) model.ResetCommand.Execute(null);
                OnSelectionChanged();
            };
        }

        internal int Hwnd { get; }

        internal void Toggle() => pane.Visible = !pane.Visible;

        internal void Run(EditAction action)
        {
            pane.Visible = true;
            view.Run(action);
        }

        internal void OnSelectionChanged()
        {
            if (pane.Visible) host.NotifySelectionChanged();
        }

        internal void Close()
        {
            model.Close();
            // Word 창이 먼저 닫혔으면 작업창도 이미 없다.
            try { panes.Remove(pane); }
            catch (Exception e) when (e is COMException || e is ObjectDisposedException || e is InvalidOperationException) { }
        }
    }
}
