using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using OfficeAI.Core;

namespace OfficeAI.UI
{
    public enum PaneStep { Ready, Waiting, Review, Done }

    /// <summary>화면에 표시할 글 조각. 원문과 달라진 값이면 Marked가 true다.</summary>
    public sealed class TextPart
    {
        internal TextPart(string text, bool marked) { Text = text; Marked = marked; }
        public string Text { get; private set; }
        public bool Marked { get; private set; }
    }

    /// <summary>작업창의 상태와 동작. UI 스레드에서만 사용한다.</summary>
    public sealed class PaneViewModel : INotifyPropertyChanged
    {
        sealed class Command : ICommand
        {
            readonly Action<object> run;
            readonly Func<bool> can;
            internal Command(Action<object> run, Func<bool> can) { this.run = run; this.can = can; }
            public event EventHandler CanExecuteChanged;
            public bool CanExecute(object parameter) { return can(); }
            public void Execute(object parameter) { if (can()) run(parameter); }
            internal void Refresh()
            {
                var changed = CanExecuteChanged;
                if (changed != null) changed(this, EventArgs.Empty);
            }
        }

        const string ReadError = "선택한 내용을 읽지 못했습니다. 문서를 확인하고 다시 선택하세요.";

        readonly IDocumentHost host;
        readonly IChatClient chat;
        readonly Action<string> copy;
        readonly EditSession<string> session = new EditSession<string>();
        readonly Command[] commands;

        ModelProfile profile;
        DocumentSelection selection;
        EditAction action;
        EditRequest request;
        ValueCheck check;
        string customRequest = "";
        bool confirmed, used, closed;

        public PaneViewModel(IDocumentHost host, IChatClient chat, IReadOnlyList<ModelProfile> profiles, Action<string> copy)
        {
            this.host = host;
            this.chat = chat;
            this.copy = copy;
            CopyLabel = "복사";
            Profiles = profiles;
            profile = profiles[0];
            commands = new[]
            {
                new Command(a => Run((EditAction)a), () => HasTarget),
                new Command(_ => Run(EditAction.Custom(customRequest)), () => HasTarget && !string.IsNullOrWhiteSpace(customRequest)),
                new Command(_ => Replace(), () => CanReplace),
                new Command(_ => Copy(), () => Step == PaneStep.Review),
                new Command(_ => Start(), () => Step == PaneStep.Review && !used),
                new Command(_ => Reset(), () => Step != PaneStep.Ready)
            };
            host.SelectionChanged += OnSelectionChanged;
            ReadSelection();
        }

        public event PropertyChangedEventHandler PropertyChanged;
        /// <summary>단계가 바뀌기 직전에 알린다. 화면이 키보드 포커스를 옮길 때 쓴다.</summary>
        public event EventHandler StepChanging;

        /// <summary>제안을 보는 중에 새 안내가 생겼다. 안내는 맨 위에 나온다.</summary>
        public event EventHandler NoticeShown;

        public ICommand RunCommand { get { return commands[0]; } }
        public ICommand RunCustomCommand { get { return commands[1]; } }
        public ICommand ReplaceCommand { get { return commands[2]; } }
        public ICommand CopyCommand { get { return commands[3]; } }
        public ICommand AgainCommand { get { return commands[4]; } }
        public ICommand ResetCommand { get { return commands[5]; } }

        public IReadOnlyList<ModelProfile> Profiles { get; private set; }

        public ModelProfile SelectedProfile
        {
            get { return profile; }
            set
            {
                if (value == null || value == profile) return;
                profile = value;
                if (Step == PaneStep.Waiting || Step == PaneStep.Review) Reset("모델을 바꿔 이전 요청을 닫았습니다. 다시 요청해 주세요.");
                else Changed();
            }
        }

        public PaneStep Step { get; private set; }
        public bool IsReady { get { return Step == PaneStep.Ready; } }
        public bool IsWaiting { get { return Step == PaneStep.Waiting; } }
        public bool IsReview { get { return Step == PaneStep.Review; } }
        public bool IsDone { get { return Step == PaneStep.Done; } }

        public string Scope { get { return selection == null ? "선택한 내용이 없습니다" : selection.Description; } }
        public string ScopeNote
        {
            get
            {
                return selection == null ? "문서에서 고칠 문단을 선택하세요."
            : !HasTarget ? selection.BlockedReason
            : !IsReady ? "이 내용만 사내 AI로 보냈습니다."
            : selection.BlockedReason != null ? "이 내용만 사내 AI로 보냅니다. 결과는 복사만 할 수 있습니다."
            : "이 내용만 사내 AI로 보냅니다.";
            }
        }
        bool HasTarget { get { return selection != null && selection.Target != null; } }

        /// <summary>실패나 중단 안내. 없으면 null</summary>
        public string Notice { get; private set; }
        public bool HasNotice { get { return Notice != null; } }

        public string CustomRequest
        {
            get { return customRequest; }
            set { customRequest = value ?? ""; Changed(); }
        }

        public string WaitingTitle { get { return action == null ? "" : action.Name + " 작업 중입니다"; } }
        public string ProposalTitle { get { return action == null ? "" : "제안: " + action.Name; } }
        public string Proposal { get; private set; }
        public IReadOnlyList<TextPart> OriginalParts { get { return Mark(HasTarget ? selection.Target.Content : null, check != null && action.Check == ValueCheckMode.All ? check.MissingSpans : null); } }
        public IReadOnlyList<TextPart> ProposalParts { get { return Mark(Proposal, check == null ? null : check.AddedSpans); } }

        public bool HasWarning { get; private set; }
        /// <summary>경고를 확인해야 교체할 수 있는 상태. 교체를 시도한 뒤에는 더 확인할 것이 없다.</summary>
        public bool NeedsConfirm { get { return IsReview && HasWarning && !used; } }
        public string WarningDetail { get; private set; }
        public bool HasCheckNote { get { return IsReview && !HasWarning; } }
        public string CheckNote { get; private set; }

        public bool Confirmed
        {
            get { return confirmed; }
            set { confirmed = value; Changed(); }
        }

        public bool HasBlockedReason { get { return IsReview && BlockedReason != null; } }
        public string BlockedReason { get { return selection == null ? null : selection.BlockedReason; } }
        public bool CanReplace { get { return IsReview && !used && BlockedReason == null && (!HasWarning || confirmed); } }
        public string CopyLabel { get; private set; }

        /// <summary>리본에서도 호출한다. 진행 중인 요청이 있으면 취소하고 지금 선택한 내용으로 새로 시작한다.</summary>
        public void Run(EditAction next)
        {
            if (closed) return;
            if (!ReadSelection() || !HasTarget)
            {
                Reset(BlockedReason ?? "문서에서 고칠 문단을 먼저 선택하세요.");
                return;
            }
            action = next;
            Start();
        }

        async void Start()
        {
            var current = session.Begin(selection.Target);
            request = current;
            ClearProposal();
            Notice = null;
            MoveTo(PaneStep.Waiting);

            ChatResult result = null;
            try { result = await chat.SendAsync(profile, action.Messages(selection.Target.Content), current.Cancel); }
            catch (Exception) { /* 키 저장소 오류 등. 내용이 새지 않도록 종류만 구분해 아래에서 안내한다. */ }

            // 취소했거나 새 요청이 시작됐으면 성공이든 실패든 늦은 결과는 버린다.
            if (current.Cancel.IsCancellationRequested || current != request) return;
            if (result == null || result.Status != ChatStatus.Success)
            {
                Reset(Explain(result));
                return;
            }
            Review(current, result.Text);
        }

        void Review(EditRequest current, string text)
        {
            check = action.Check == ValueCheckMode.Manual ? null : ValueCheck.Compare(selection.Target.Content, text);
            var missing = check == null || action.Check == ValueCheckMode.AddedOnly ? new string[0] : check.Missing;
            var added = check == null ? new string[0] : check.Added;
            HasWarning = missing.Count + added.Count > 0;
            var lines = new List<string>();
            if (missing.Count > 0) lines.Add("원문에만 있음: " + string.Join(", ", missing));
            if (added.Count > 0) lines.Add("제안에만 있음: " + string.Join(", ", added));
            WarningDetail = string.Join("\n", lines);
            CheckNote = action.Check == ValueCheckMode.Manual
                ? "번역은 날짜와 단위 표기가 달라 자동으로 비교하지 않습니다. 숫자와 날짜를 직접 확인하세요."
                : action.Check == ValueCheckMode.AddedOnly
                    ? "원문에 없던 숫자나 날짜는 찾지 못했습니다. 요약에서 빠진 내용은 직접 확인하세요."
                    : "달라진 숫자, 날짜, 단위를 찾지 못했습니다. 바꾸기 전에 내용을 한 번 읽어 보세요.";
            if (!session.Offer(current, text, HasWarning)) return;
            Proposal = text;
            MoveTo(PaneStep.Review);
        }

        void Replace()
        {
            var target = request.Target;
            used = true;
            ApplyResult result;
            try { result = session.Apply(request, confirmed, () => host.ReadCurrent(target), text => host.Replace(target, text)); }
            catch (Exception)
            {
                Notice = "문서를 바꾸는 중 오류가 났습니다. 일부만 바뀌었을 수 있으니 문서를 확인하세요. 자동으로 다시 시도하지 않습니다.";
                Changed();
                Raise(NoticeShown);
                return;
            }
            if (result == ApplyResult.Applied)
            {
                MoveTo(PaneStep.Done);
                return;
            }
            Notice = "요청한 뒤 문서가 달라져 바꾸지 않았습니다. 제안을 복사하거나, 취소한 뒤 다시 선택해 요청하세요.";
            Changed();
            Raise(NoticeShown);
        }

        void Copy()
        {
            try { copy(Proposal); CopyLabel = "복사됨"; }
            catch (Exception) { CopyLabel = "복사 실패"; }
            Changed();
        }

        void Reset() { Reset(null); }

        void Reset(string notice)
        {
            session.Cancel();
            request = null;
            ClearProposal();
            Notice = notice;
            MoveTo(PaneStep.Ready);
            ReadSelection();
        }

        /// <summary>작업창이나 문서 창을 닫을 때 호출한다. 대기 중인 요청을 취소하고 이후 응답을 버린다.</summary>
        public void Close()
        {
            if (closed) return;
            closed = true;
            host.SelectionChanged -= OnSelectionChanged;
            Reset();
        }

        void ClearProposal()
        {
            Proposal = null;
            check = null;
            HasWarning = confirmed = used = false;
            WarningDetail = CheckNote = null;
            CopyLabel = "복사";
        }

        void OnSelectionChanged(object sender, EventArgs e)
        {
            // 요청한 뒤에는 보낸 범위를 그대로 보여 준다.
            if (Step == PaneStep.Ready) ReadSelection();
        }

        bool ReadSelection()
        {
            if (closed) return false;
            bool ok = true;
            try
            {
                selection = host.ReadSelection();
                if (Notice == ReadError) Notice = null;
            }
            catch (Exception)
            {
                ok = false;
                selection = null;
                Notice = ReadError;
            }
            Changed();
            return ok;
        }

        void MoveTo(PaneStep step)
        {
            Raise(StepChanging);
            Step = step;
            Changed();
        }

        void Raise(EventHandler handler)
        {
            if (handler != null) handler(this, EventArgs.Empty);
        }

        // 속성이 서로 얽혀 있어 하나씩 알리지 않고 전체를 새로 읽게 한다.
        void Changed()
        {
            var changed = PropertyChanged;
            if (changed != null) changed(this, new PropertyChangedEventArgs(null));
            foreach (var command in commands) command.Refresh();
        }

        static string Explain(ChatResult result)
        {
            switch (result == null ? ChatStatus.Cancelled : result.Status)
            {
                case ChatStatus.TimedOut: return "사내 AI가 제시간에 답하지 않았습니다. 잠시 뒤 다시 요청하세요.";
                case ChatStatus.KeyMissing: return "API 키가 없거나 형식이 잘못됐습니다. ‘API 키’에서 등록하세요.";
                case ChatStatus.Unauthorized: return "사내 AI가 API 키를 받아들이지 않았습니다. 키가 만료됐는지 확인하세요.";
                case ChatStatus.HttpError: return "사내 AI에서 오류가 났습니다(HTTP " + result.HttpCode + "). 계속되면 관리자에게 이 번호를 알려 주세요.";
                case ChatStatus.ConnectionFailed: return "사내 AI에 연결하지 못했습니다. 사내망 연결을 확인하세요.";
                case ChatStatus.InvalidResponse: return "사내 AI의 답을 읽지 못했습니다. 계속되면 관리자에게 알려 주세요.";
                case ChatStatus.EmptyResponse: return "사내 AI가 빈 답을 보냈습니다. 다시 요청하세요.";
                case ChatStatus.Truncated: return "답이 길어 중간에 잘렸습니다. 더 짧게 선택해 다시 요청하세요.";
                default: return "요청을 처리하지 못했습니다. 다시 요청하세요.";
            }
        }

        static IReadOnlyList<TextPart> Mark(string text, IReadOnlyList<TextSpan> spans)
        {
            var parts = new List<TextPart>();
            if (string.IsNullOrEmpty(text)) return parts;
            int at = 0;
            foreach (var span in spans ?? new TextSpan[0])
            {
                if (span.Start > at) parts.Add(new TextPart(text.Substring(at, span.Start - at), false));
                parts.Add(new TextPart(text.Substring(span.Start, span.Length), true));
                at = span.Start + span.Length;
            }
            if (at < text.Length) parts.Add(new TextPart(text.Substring(at), false));
            return parts;
        }
    }
}
