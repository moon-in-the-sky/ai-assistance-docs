using System;
using System.Collections.Generic;
using System.Dynamic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Threading;
using OfficeAI.Core;
using OfficeAI.UI;
using OfficeAI.WordAddIn;

// Word 없이 가짜 개체로 추가 기능의 규칙을 확인한다. 실제 Word의 동작은 docs/word-test.md로 확인한다.
static class Program
{
    /// <summary>정해 둔 멤버에만 답하는 가짜 COM 개체. 빠뜨린 멤버를 부르면 시험이 실패한다.</summary>
    sealed class Fake : DynamicObject
    {
        internal readonly Dictionary<string, Func<object[], object>> On = new Dictionary<string, Func<object[], object>>();

        internal static object Of(Action<Fake> setup)
        {
            var fake = new Fake();
            setup(fake);
            return fake;
        }

        internal object this[string name] { set { On["get_" + name] = _ => value; } }
        internal void Get(string name, Func<object> value) { On["get_" + name] = _ => value(); }

        object Call(string name, params object[] args)
        {
            Func<object[], object> run;
            if (!On.TryGetValue(name, out run)) throw new NotSupportedException("가짜 Word에 없는 멤버: " + name);
            return run(args);
        }

        public override bool TryGetMember(GetMemberBinder binder, out object result) { result = Call("get_" + binder.Name); return true; }
        public override bool TrySetMember(SetMemberBinder binder, object value) { Call("set_" + binder.Name, value); return true; }
        public override bool TryInvokeMember(InvokeMemberBinder binder, object[] args, out object result) { result = Call(binder.Name, args); return true; }
    }

    sealed class FakeWord
    {
        internal string Text = "앞 문단\r이번 달 점검은 37대이다. \r뒤 문단\r";
        internal int Start, End, Hwnd = 7;
        internal bool Closed, ReadOnly, Track, Fields, InsideField;
        internal int Type = 2;
        internal int Protection = -1;
        internal int Story = 1;
        internal int Bold;
        internal bool WriteFails;
        internal readonly List<string> Log = new List<string>();
        internal readonly object Window;
        int liveStart, liveEnd;

        internal FakeWord()
        {
            Window = Fake.Of(w =>
            {
                w.Get("Hwnd", () => Hwnd);
                w.Get("Selection", () => Fake.Of(s => { s["Type"] = Type; s["StoryType"] = Story; s["Start"] = Start; s["End"] = End; s.Get("Range", () => Range(Start, End)); }));
            });
        }

        internal void Select(string text) { Start = Text.IndexOf(text, StringComparison.Ordinal); End = Start + text.Length; }

        // 다른 곳을 고치면 Word처럼 이미 읽은 범위의 위치도 옮긴다.
        internal void InsertBefore(string text) { Text = text + Text; liveStart += text.Length; liveEnd += text.Length; }

        static object Counted(int count) { return Fake.Of(c => c["Count"] = count); }

        object Range(int from, int to)
        {
            return Fake.Of(r =>
            {
                liveStart = from;
                liveEnd = to;
                Func<bool, int, object> trim = (front, _) =>
                {
                    while (liveEnd > liveStart && " \t\u00A0\u3000".IndexOf(Text[front ? liveStart : liveEnd - 1]) >= 0) { if (front) liveStart++; else liveEnd--; }
                    return 0;
                };
                r.Get("Duplicate", () => Range(liveStart, liveEnd));
                r.Get("Start", () => liveStart);
                r.Get("End", () => liveEnd);
                r.Get("Text", () => { if (Closed) throw new COMException(); return liveEnd == liveStart ? null : Text.Substring(liveStart, liveEnd - liveStart); });
                r.On["set_Text"] = a =>
                {
                    if (WriteFails) throw new COMException();
                    Log.Add("write");
                    Text = Text.Remove(liveStart, liveEnd - liveStart).Insert(liveStart, (string)a[0]);
                    liveEnd = liveStart + ((string)a[0]).Length;
                    return null;
                };
                r.On["MoveEnd"] = a => { liveEnd += (int)a[1]; return -1; };
                r.On["MoveStartWhile"] = a => trim(true, 0);
                r.On["MoveEndWhile"] = a => trim(false, 0);
                r.Get("StoryType", () => Story);
                r.Get("Document", () => Fake.Of(d =>
                {
                    d["ReadOnly"] = ReadOnly; d["Final"] = false; d["ProtectionType"] = Protection; d["TrackRevisions"] = Track;
                    d["Fields"] = Counted(InsideField ? 1 : 0);
                    d.On["Range"] = a => Fake.Of(b =>
                    {
                        bool codes = false;
                        b["TextRetrievalMode"] = Fake.Of(m => m.On["set_IncludeFieldCodes"] = v => { codes = (bool)v[0]; return null; });
                        b.Get("Text", () => codes ? "\u0013 PAGE \u00141\u0015 \u0013 DATE \u00142026" : "1 2026");
                    });
                }));
                r.Get("Application", () => Fake.Of(app => app["UndoRecord"] = Fake.Of(u =>
                {
                    u.On["StartCustomRecord"] = a => { Log.Add("start"); return null; };
                    u.On["EndCustomRecord"] = a => { Log.Add("end"); return null; };
                })));
                r.Get("Fields", () => Counted(Fields ? 1 : 0));
                r["Revisions"] = Counted(0);
                r["Footnotes"] = Counted(0);
                r["Endnotes"] = Counted(0);
                r["Comments"] = Counted(0);
                r["InlineShapes"] = Counted(0);
                r["Bookmarks"] = Counted(0);
                r["ContentControls"] = Counted(0);
                r["ParentContentControl"] = null;
                r["HighlightColorIndex"] = 0;
                r.Get("Font", () => Fake.Of(f =>
                {
                    foreach (var name in new[] { "NameFarEast", "NameAscii", "NameOther" }) f[name] = "맑은 고딕";
                    foreach (var name in new[] { "Size", "Spacing" }) f[name] = 11f;
                    foreach (var name in new[] { "Italic", "StrikeThrough", "DoubleStrikeThrough", "Subscript", "Superscript", "SmallCaps", "AllCaps", "Hidden", "Position", "Scaling" }) f[name] = 0;
                    f["Bold"] = Bold;
                    f["Color"] = -16777216;
                    f["Underline"] = 0;
                }));
            });
        }
    }

    const string Body = "이번 달 점검은 37대이다.";
    static int failed;

    static void ReadTest()
    {
        var word = new FakeWord();
        var host = new WordDocumentHost(word.Window, 7);
        // 문단 전체를 선택하면 문단 끝 표시와 뒤 공백을 뺀다.
        word.Select(Body + " \r");
        var found = host.ReadSelection();
        Check(found.Target.Content == Body && found.BlockedReason == null && found.Description.Contains(Body.Length + "자"), found.Target == null ? null : found.Target.Content);
        word.Text = "표의 칸\r\a";
        word.Select("표의 칸\r\a");
        Check(host.ReadSelection().Target.Content == "표의 칸", "칸 끝 표시");
        word.Text = "첫 줄\v둘째 줄\r";
        word.Select("첫 줄\v둘째 줄");
        Check(host.ReadSelection().Target.Content == "첫 줄\n둘째 줄", "줄바꿈");
        word.Text = "   \r";
        word.Select("   \r");
        Check(host.ReadSelection() == null, "공백만 선택");
        word.Type = 1;
        Check(host.ReadSelection() == null, "커서만 있음");
    }

    static void UnsupportedTest()
    {
        var word = new FakeWord();
        var host = new WordDocumentHost(word.Window, 7);
        word.Select("앞 문단\r" + Body);
        Unsupported(host, "한 문단");
        word.Select(Body);
        word.Story = 2;
        Unsupported(host, "본문");
        word.Type = 8;
        Unsupported(host, "글자만");
        word = new FakeWord { Text = new string('가', WordDocumentHost.MaxLength + 1) };
        word.Select(word.Text);
        Unsupported(new WordDocumentHost(word.Window, 7), "짧게");
    }

    static void Unsupported(WordDocumentHost host, string reason)
    {
        var found = host.ReadSelection();
        Check(found.Target == null && found.BlockedReason.Contains(reason), found.BlockedReason);
    }

    static void BlockedTest()
    {
        foreach (var set in new Action<FakeWord>[]
        {
            w => w.ReadOnly = true, w => w.Track = true, w => w.Fields = true, w => w.InsideField = true,
            w => w.Protection = 3, w => w.Bold = 9999999
        })
        {
            var word = new FakeWord();
            var host = new WordDocumentHost(word.Window, 7);
            word.Select(Body);
            var target = host.ReadSelection().Target;
            set(word);
            Check(host.ReadCurrent(target) == null, "요청한 뒤 상태가 바뀜");
            var found = host.ReadSelection();
            Check(found.Target != null && found.BlockedReason != null, "복사만 허용");
        }
    }

    static void ReplaceTest()
    {
        var word = new FakeWord();
        var host = new WordDocumentHost(word.Window, 7);
        word.Select(Body + " \r");
        var target = host.ReadSelection().Target;
        // 기다리는 동안 다른 곳을 고치고 다른 글을 선택해도 요청한 글만 바꾼다.
        word.InsertBefore("새 문단\r");
        word.Start = word.End = 0;
        var session = new EditSession<string>();
        var request = session.Begin(target);
        Check(session.Offer(request, "점검 37대 완료.\r\n이상 없음.\u0007", false));
        Check(session.Apply(request, false, () => host.ReadCurrent(target), t => host.Replace(target, t)) == ApplyResult.Applied);
        Check(word.Text == "새 문단\r앞 문단\r점검 37대 완료.\v이상 없음. \r뒤 문단\r", word.Text.Replace("\r", "|"));
        Check(string.Join(",", word.Log) == "start,write,end", "실행 취소 묶음");
    }

    static void ChangedTest()
    {
        var word = new FakeWord();
        var host = new WordDocumentHost(word.Window, 7);
        word.Select(Body);
        var target = host.ReadSelection().Target;
        word.Text = word.Text.Replace("37대", "38대");
        Check(host.ReadCurrent(target).Content != target.Content, "원문 수정");
        word.Closed = true;
        Check(host.ReadCurrent(target) == null, "문서를 닫음");
        word = new FakeWord { WriteFails = true };
        host = new WordDocumentHost(word.Window, 7);
        word.Select(Body);
        target = host.ReadSelection().Target;
        try { host.Replace(target, "글"); throw new Exception("쓰기 오류가 전달되지 않음"); }
        catch (COMException) { }
        Check(word.Log.Last() == "end", "오류가 나도 실행 취소 기록을 닫음");
        host.ReadSelection();
        Check(host.ReadCurrent(target) == null, "이전 요청의 위치");
    }

    sealed class Chat : IChatClient
    {
        public Task<ChatResult> SendAsync(ModelProfile profile, IEnumerable<ChatMessage> messages, CancellationToken cancel)
        {
            return Task.FromResult(new ChatResult(ChatStatus.Success, 200, "금월 점검은 37대임."));
        }
    }

    /// <summary>리본 단추부터 작업창, 교체, 닫기까지 Word가 부르는 순서대로 확인한다.</summary>
    static void PaneTest()
    {
        Array none = new object[0];
        var word = new FakeWord();
        var messages = new List<string>();
        object active = word.Window;
        bool visible = false, deleted = false;
        var settings = Path.GetTempFileName();
        using (var window = new Form())
        using (var control = new PaneControl())
        {
            word.Hwnd = (int)window.Handle;
            var connect = new Connect { Chat = new Chat(), Tell = messages.Add, SettingsPath = settings + ".none" };
            connect.OnConnection(Fake.Of(a => a.Get("ActiveWindow", () => { if (active == null) throw new COMException(); return active; })), 0, null, ref none);
            connect.CTPFactoryAvailable(Fake.Of(f => f.On["CreateCTP"] = args =>
            {
                Check((string)args[0] == ComIds.Pane && args[2] == word.Window, "작업창 만들기 인자");
                return Fake.Of(p =>
                {
                    p["ContentControl"] = control;
                    p.Get("Visible", () => visible);
                    p.On["set_Visible"] = v => { visible = (bool)v[0]; return null; };
                    p.On["set_Width"] = v => null;
                    p.On["Delete"] = v => { deleted = true; return null; };
                });
            }));
            word.Select(Body);
            connect.OnFormal(null);
            Check(messages.Count == 1 && messages[0].Contains("설정 파일이 없습니다"), "설정 파일 없음 안내");

            File.WriteAllText(settings, "{\"approved_hosts\":[\"ai.example.invalid\"],\"profiles\":[{\"name\":\"기본\",\"base_url\":\"https://ai.example.invalid/v1\",\"model\":\"sample\"}]}");
            connect.SettingsPath = settings;
            active = null;
            connect.OnFormal(null);
            Check(messages.Count == 2 && messages[1].Contains("문서를 먼저"), "문서 없음 안내: " + messages.Last());

            active = word.Window;
            connect.OnFormal(null);
            Check(visible && messages.Count == 2, "작업창 열기: " + messages.Last());
            var pane = connect.Panes.Single();
            Wait(() => pane.Model.IsReview, "제안");
            // X로 닫으면 제안을 버린다.
            visible = false;
            Wait(() => pane.Model.IsReady, "닫으면 처음 화면");
            connect.OnFormal(null);
            Wait(() => pane.Model.IsReview, "다시 연 뒤 제안");
            pane.Model.ReplaceCommand.Execute(null);
            Check(word.Text.Contains("금월 점검은 37대임."), "교체");
            Check(connect.Panes.Count() == 1, "창마다 작업창 하나");
            // 선택이 바뀌면 작업창의 안내가 따라 바뀐다.
            pane.Model.ResetCommand.Execute(null);
            word.Select("뒤 문단");
            Wait(() => pane.Model.Scope.Contains("4자"), "선택 변경");
            connect.OnBeginShutdown(ref none);
            Check(deleted && !connect.Panes.Any(), "끝낼 때 정리");
            connect.OnDisconnection(0, ref none);
        }
        File.Delete(settings);
    }

    /// <summary>리본의 단추마다 Word가 부를 공개 메서드가 있어야 한다.</summary>
    static void RibbonTest()
    {
        var names = System.Xml.Linq.XDocument.Parse(new Connect().GetCustomUI("Microsoft.Word.Document")).Descendants()
            .Select(e => (string)e.Attribute("onAction")).Where(n => n != null).ToList();
        Check(names.Count == 6 && names.All(n => typeof(Connect).GetMethod(n, new[] { typeof(object) }) != null), string.Join(",", names));
    }

    static void Wait(Func<bool> done, string what)
    {
        var limit = DateTime.UtcNow.AddSeconds(10);
        while (!done())
        {
            Check(DateTime.UtcNow < limit, "시간 초과: " + what);
            Dispatcher.CurrentDispatcher.Invoke(DispatcherPriority.ApplicationIdle, new Action(() => { }));
            Thread.Sleep(10);
        }
    }

    static void Check(bool ok, string note = null) { if (!ok) throw new Exception("기대와 다름: " + note); }

    static void Run(string name, Action test)
    {
        try { test(); Console.WriteLine("통과 " + name); }
        catch (Exception e) { failed++; Console.WriteLine("실패 " + name + "\n" + e); }
    }

    [STAThread]
    static int Main()
    {
        Run("Word: 선택한 글 읽기", ReadTest);
        Run("Word: 다룰 수 없는 선택", UnsupportedTest);
        Run("Word: 복사만 허용", BlockedTest);
        Run("Word: 교체와 실행 취소 묶음", ReplaceTest);
        Run("Word: 달라진 문서", ChangedTest);
        Run("Word: 리본 단추 연결", RibbonTest);
        Run("Word: 단추부터 교체와 닫기까지", PaneTest);
        Console.WriteLine("실패 " + failed);
        return failed == 0 ? 0 : 1;
    }
}
