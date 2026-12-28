using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Threading;

namespace OfficeAI.UI
{
    /// <summary>Word·Excel·PowerPoint 작업창과 한글 도우미 창이 함께 쓰는 화면</summary>
    public partial class AssistantPane : UserControl
    {
        static readonly Brush MarkBrush = new SolidColorBrush(Color.FromRgb(0xFF, 0xD3, 0xA3));
        readonly PaneViewModel model;

        public AssistantPane(PaneViewModel model)
        {
            this.model = model;
            InitializeComponent();
            DataContext = model;
            model.PropertyChanged += (s, e) => ShowTexts();
            model.NoticeShown += (s, e) => Scroll.ScrollToTop();
            model.StepChanging += OnStepChanging;
            ShowTexts();
        }

        /// <summary>
        /// 리본 단추에서 호출한다. 리본은 응답을 UI 스레드로 돌려보낼 정보 없이 호출되므로 WPF를 거쳐 시작한다.
        /// </summary>
        public void Run(OfficeAI.Core.EditAction action) { Dispatcher.BeginInvoke(new Action(() => model.Run(action))); }

        void ShowTexts()
        {
            if (!model.IsReview) return;
            Fill(OriginalText, model.OriginalParts);
            Fill(ProposalText, model.ProposalParts);
        }

        static void Fill(TextBlock block, IEnumerable<TextPart> parts)
        {
            block.Inlines.Clear();
            foreach (var part in parts)
                block.Inlines.Add(part.Marked ? new Run(part.Text) { Background = MarkBrush, FontWeight = FontWeights.Bold } : new Run(part.Text));
        }

        // 누른 버튼이 사라져도 키보드 위치를 잃지 않게 한다. 문서에서 작업 중이면 포커스를 뺏지 않는다.
        void OnStepChanging(object sender, EventArgs e)
        {
            Scroll.ScrollToTop();
            if (!IsKeyboardFocusWithin) return;
            Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
            {
                var next = model.IsWaiting ? CancelWaitButton : model.IsReview ? CopyButton : model.IsDone ? NextButton : FormalButton;
                next.Focus();
            }));
        }
    }
}
