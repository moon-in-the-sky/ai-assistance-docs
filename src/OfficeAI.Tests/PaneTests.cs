using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using OfficeAI.Core;
using OfficeAI.UI;

// 작업창 동작을 화면 없이 확인한다.
static partial class Program
{
    sealed class Doc : IDocumentHost
    {
        internal string Text = Original, Written;
        internal int Writes;
        internal bool Empty, ReadFails, WriteFails;
        internal string Blocked, Unsupported;
        public event EventHandler SelectionChanged;
        internal void Select() { if (SelectionChanged != null) SelectionChanged(this, EventArgs.Empty); }
        internal bool Watched { get { return SelectionChanged != null; } }
        public DocumentSelection ReadSelection()
        {
            if (ReadFails) throw new InvalidOperationException();
            if (Unsupported != null) return DocumentSelection.Unsupported(Unsupported);
            return Empty ? null : new DocumentSelection(Target(content: Text), "선택한 문단 1개", Blocked);
        }
        public EditTarget ReadCurrent(EditTarget target) { return Target(content: Text); }
        public void Replace(EditTarget target, string text)
        {
            Writes++;
            if (WriteFails) throw new InvalidOperationException();
            Written = text;
        }
    }

    // 요청마다 답을 직접 보내 도착 순서를 바꿔 볼 수 있다.
    sealed class Chat : IChatClient
    {
        internal readonly List<TaskCompletionSource<ChatResult>> Waiting = new List<TaskCompletionSource<ChatResult>>();
        internal readonly List<string> Sent = new List<string>(), Models = new List<string>();
        internal Exception Error;
        public Task<ChatResult> SendAsync(ModelProfile profile, IEnumerable<ChatMessage> messages, CancellationToken cancel)
        {
            if (Error != null) throw Error;
            Sent.Add(messages.Last().Content);
            Models.Add(profile.Name);
            Waiting.Add(new TaskCompletionSource<ChatResult>());
            return Waiting.Last().Task;
        }
        internal void Reply(int index, string text) { Waiting[index].SetResult(new ChatResult(ChatStatus.Success, 200, text)); }
        internal void Fail(int index, ChatStatus status, int code = 0) { Waiting[index].SetResult(new ChatResult(status, code)); }
    }

    static PaneViewModel Pane(Doc doc, Chat chat, Action<string> copy = null)
    {
        return new PaneViewModel(doc, chat, Settings.Load(RepoFile("examples/settings.example.json")).Profiles, copy ?? (_ => { }));
    }

    static void PaneReplace()
    {
        var doc = new Doc();
        var chat = new Chat();
        string copied = null;
        var pane = Pane(doc, chat, t => copied = t);
        Check(pane.IsReady && pane.Scope == "선택한 문단 1개" && !pane.CanReplace);
        Check(!pane.RunCustomCommand.CanExecute(null), "빈 직접 요청");
        pane.RunCommand.Execute(EditAction.Formal);
        Check(pane.IsWaiting && !pane.CanReplace && !pane.ReplaceCommand.CanExecute(null));
        pane.ReplaceCommand.Execute(null);
        Equal(0, doc.Writes, "대기 중 교체");
        Check(chat.Sent[0].Contains(Original) && chat.Sent[0].Contains("보고서체"));
        chat.Reply(0, Proposal);
        Check(pane.IsReview && !pane.HasWarning && pane.HasCheckNote && pane.CanReplace);
        pane.CopyCommand.Execute(null);
        Check(copied == Proposal && pane.CopyLabel == "복사됨" && doc.Writes == 0);
        pane.ReplaceCommand.Execute(null);
        pane.ReplaceCommand.Execute(null);
        Check(pane.IsDone && doc.Writes == 1 && doc.Written == Proposal);
        pane.ResetCommand.Execute(null);
        Check(pane.IsReady);
        pane.CustomRequest = "더 짧게";
        pane.RunCustomCommand.Execute(null);
        Check(chat.Sent[1].StartsWith("[요청]\n더 짧게\n"));
    }

    static void PaneWarning()
    {
        var doc = new Doc();
        var chat = new Chat();
        var pane = Pane(doc, chat);
        pane.Run(EditAction.Formal);
        chat.Reply(0, Proposal.Replace("5대", "3대"));
        Check(pane.HasWarning && !pane.CanReplace && !pane.HasCheckNote);
        Equal("원문에만 있음: 5대\n제안에만 있음: 3대", pane.WarningDetail);
        Equal("5대", pane.OriginalParts.Single(p => p.Marked).Text);
        Equal("3대", pane.ProposalParts.Single(p => p.Marked).Text);
        Equal(pane.Proposal, string.Concat(pane.ProposalParts.Select(p => p.Text)));
        pane.ReplaceCommand.Execute(null);
        Equal(0, doc.Writes);
        pane.Confirmed = true;
        pane.ReplaceCommand.Execute(null);
        Check(pane.IsDone && doc.Writes == 1);

        // 다시 만들면 이전 확인은 무효다.
        pane.Run(EditAction.Formal);
        chat.Reply(1, Proposal.Replace("5대", "3대"));
        pane.Confirmed = true;
        pane.AgainCommand.Execute(null);
        chat.Reply(2, Proposal.Replace("5대", "13대"));
        Check(!pane.Confirmed && !pane.CanReplace);

        // 전각 숫자나 ㎏처럼 표기가 다른 값도 원래 글자에 표시한다.
        var wide = new Doc { Text = "장비 ３７대, 무게 3㎏, 13대" };
        var other = Pane(wide, chat);
        other.Run(EditAction.Formal);
        chat.Reply(3, "장비 ３８대, 무게 4㎏, 13대");
        Equal("３７대|3㎏", string.Join("|", other.OriginalParts.Where(p => p.Marked).Select(p => p.Text)));
        Equal("３８대|4㎏", string.Join("|", other.ProposalParts.Where(p => p.Marked).Select(p => p.Text)));
        Equal(wide.Text, string.Concat(other.OriginalParts.Select(p => p.Text)));

        // 요약은 빠진 값을 허용하되 새 값은 경고한다. 번역은 직접 확인을 안내한다.
        pane.Run(EditAction.Summarize);
        chat.Reply(4, "장비 37대 점검.");
        Check(!pane.HasWarning && pane.CanReplace && !pane.OriginalParts.Any(p => p.Marked));
        pane.Run(EditAction.Summarize);
        chat.Reply(5, "장비 38대 점검.");
        Equal("제안에만 있음: 38대", pane.WarningDetail);
        pane.Run(EditAction.Translate);
        chat.Reply(6, "5 of 37 units had problems. Repairs are due April 22.");
        Check(!pane.HasWarning && pane.CanReplace && pane.CheckNote.Contains("직접 확인"));
    }

    static void PaneOrder()
    {
        var doc = new Doc();
        var chat = new Chat();
        var pane = Pane(doc, chat);
        pane.Run(EditAction.Formal);
        pane.Run(EditAction.Proofread);
        chat.Reply(1, "둘째");
        chat.Reply(0, "첫째");
        Equal("둘째", pane.Proposal);
        pane.Run(EditAction.Formal);
        pane.Run(EditAction.Formal);
        chat.Fail(2, ChatStatus.ConnectionFailed);
        Check(pane.IsWaiting && !pane.HasNotice, "이전 요청의 오류");
        pane.ResetCommand.Execute(null);
        chat.Reply(3, "취소 뒤 도착");
        Check(pane.IsReady && pane.Proposal == null && !pane.HasNotice);
    }

    static void PaneErrors()
    {
        var doc = new Doc();
        var chat = new Chat();
        var pane = Pane(doc, chat);
        var seen = new HashSet<string>();
        foreach (ChatStatus status in Enum.GetValues(typeof(ChatStatus)))
        {
            if (status == ChatStatus.Success || status == ChatStatus.Cancelled) continue;
            pane.Run(EditAction.Formal);
            Check(pane.IsWaiting && !pane.HasNotice, "오류 뒤 새 요청");
            chat.Fail(chat.Waiting.Count - 1, status, 503);
            Check(pane.IsReady && pane.HasNotice && seen.Add(pane.Notice), status.ToString());
        }
        chat.Error = new InvalidOperationException("비밀");
        pane.Run(EditAction.Formal);
        Check(pane.IsReady && pane.HasNotice && !pane.Notice.Contains("비밀"));
        Equal(0, doc.Writes);
    }

    static void PaneDocument()
    {
        var doc = new Doc();
        var chat = new Chat();
        var pane = Pane(doc, chat);
        pane.Run(EditAction.Formal);
        chat.Reply(0, Proposal);
        doc.Text = "그사이 고친 글";
        pane.ReplaceCommand.Execute(null);
        Check(pane.IsReview && pane.HasNotice && !pane.CanReplace && !pane.AgainCommand.CanExecute(null) && pane.CopyCommand.CanExecute(null));
        Equal(0, doc.Writes);

        doc.WriteFails = true;
        pane.Run(EditAction.Formal);
        chat.Reply(1, doc.Text);
        pane.ReplaceCommand.Execute(null);
        pane.ReplaceCommand.Execute(null);
        Check(doc.Writes == 1 && pane.HasNotice && !pane.CanReplace, "쓰기 오류 뒤 재시도 금지");

        doc.Blocked = "읽기 전용 문서라 복사만 할 수 있습니다.";
        pane.Run(EditAction.Formal);
        chat.Reply(2, doc.Text);
        Check(pane.HasBlockedReason && !pane.CanReplace && pane.CopyCommand.CanExecute(null));

        pane.ResetCommand.Execute(null);
        doc.Empty = true;
        doc.Select();
        Check(!pane.RunCommand.CanExecute(EditAction.Formal) && pane.Scope.Contains("없습니다"));
        pane.Run(EditAction.Formal);
        Check(pane.IsReady && pane.HasNotice && chat.Sent.Count == 3, "선택 없이 요청");
        doc.Unsupported = "한 문단만 선택하세요.";
        doc.Select();
        Check(!pane.RunCommand.CanExecute(EditAction.Formal) && pane.ScopeNote == doc.Unsupported);
        pane.Run(EditAction.Formal);
        Check(pane.IsReady && pane.Notice == doc.Unsupported && chat.Sent.Count == 3, "다룰 수 없는 선택");
        doc.ReadFails = true;
        doc.Select();
        Check(pane.HasNotice && !pane.RunCommand.CanExecute(EditAction.Formal));
    }

    static void PaneModelAndClose()
    {
        var doc = new Doc();
        var chat = new Chat();
        var pane = Pane(doc, chat);
        pane.Run(EditAction.Formal);
        pane.SelectedProfile = pane.Profiles[1];
        chat.Reply(0, Proposal);
        Check(pane.IsReady && pane.HasNotice && pane.Proposal == null, "모델 전환 뒤 이전 응답");
        pane.Run(EditAction.Formal);
        chat.Reply(1, Proposal);
        Equal(pane.Profiles[1].Name, chat.Models[1]);
        pane.SelectedProfile = pane.Profiles[0];
        Check(pane.IsReady && !pane.CanReplace, "모델 전환 뒤 이전 제안");
        pane.Run(EditAction.Formal);
        pane.Close();
        chat.Reply(2, Proposal);
        Check(!doc.Watched && pane.Proposal == null && !pane.CanReplace, "닫은 뒤");
        pane.Run(EditAction.Formal);
        Equal(3, chat.Sent.Count, "닫은 뒤 요청");
        Equal(0, doc.Writes);
    }
}
