using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.Remoting.Messaging;
using System.Runtime.Remoting.Proxies;
using OfficeAI.Core;
using OfficeAI.UI;
using OfficeAI.WordAddIn;
using Word = Microsoft.Office.Interop.Word;

// Word 없이 가짜 개체로 WordDocumentHost의 읽기와 쓰기 규칙을 확인한다. 실제 Word의 동작은 docs/word-test.md로 확인한다.
static class Program
{
    /// <summary>정해 둔 멤버에만 답하는 가짜 COM 개체. 빠뜨린 멤버를 부르면 시험이 실패한다.</summary>
    sealed class Fake : RealProxy
    {
        internal readonly Dictionary<string, Func<object[], object>> On = new Dictionary<string, Func<object[], object>>();
        Fake(Type type) : base(type) { }

        internal static T Of<T>(Action<Fake> setup)
        {
            var fake = new Fake(typeof(T));
            setup(fake);
            return (T)fake.GetTransparentProxy();
        }

        internal object this[string name] { set { On["get_" + name] = _ => value; } }
        internal void Get(string name, Func<object> value) { On["get_" + name] = _ => value(); }

        public override IMessage Invoke(IMessage message)
        {
            var call = (IMethodCallMessage)message;
            try
            {
                Func<object[], object> run;
                if (!On.TryGetValue(call.MethodName, out run)) throw new NotSupportedException("가짜 Word에 없는 멤버: " + call.MethodName);
                return new ReturnMessage(run(call.Args), null, 0, call.LogicalCallContext, call);
            }
            catch (Exception e) { return new ReturnMessage(e, call); }
        }
    }

    sealed class FakeWord
    {
        internal string Text = "앞 문단\r이번 달 점검은 37대이다. \r뒤 문단\r";
        internal int Start, End;
        internal bool Closed, ReadOnly, Track, Fields, InsideField;
        internal Word.WdSelectionType Type = Word.WdSelectionType.wdSelectionNormal;
        internal Word.WdProtectionType Protection = Word.WdProtectionType.wdNoProtection;
        internal Word.WdStoryType Story = Word.WdStoryType.wdMainTextStory;
        internal int Bold;
        internal bool WriteFails;
        internal readonly List<string> Log = new List<string>();
        internal readonly Word.Window Window;
        int liveStart, liveEnd;

        internal FakeWord()
        {
            Window = Fake.Of<Word.Window>(w =>
            {
                w["Hwnd"] = 7;
                w.Get("Selection", () => Fake.Of<Word.Selection>(s => { s["Type"] = Type; s.Get("Range", () => Range(Start, End)); }));
            });
        }

        internal void Select(string text) { Start = Text.IndexOf(text, StringComparison.Ordinal); End = Start + text.Length; }

        // 다른 곳을 고치면 Word처럼 이미 읽은 범위의 위치도 옮긴다.
        internal void InsertBefore(string text) { Text = text + Text; liveStart += text.Length; liveEnd += text.Length; }

        T Counted<T>(int count) => Fake.Of<T>(c => c["Count"] = count);

        Word.Range Range(int from, int to) => Fake.Of<Word.Range>(r =>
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
            r.Get("Document", () => Fake.Of<Word.Document>(d =>
            {
                d["ReadOnly"] = ReadOnly; d["Final"] = false; d["ProtectionType"] = Protection; d["TrackRevisions"] = Track;
                d["Fields"] = Counted<Word.Fields>(InsideField ? 1 : 0);
                d.On["Range"] = a => Fake.Of<Word.Range>(b =>
                {
                    bool codes = false;
                    b["TextRetrievalMode"] = Fake.Of<Word.TextRetrievalMode>(m => m.On["set_IncludeFieldCodes"] = v => { codes = (bool)v[0]; return null; });
                    b.Get("Text", () => codes ? "\u0013 PAGE \u00141\u0015 \u0013 DATE \u00142026" : "1 2026");
                });
            }));
            r.Get("Application", () => Fake.Of<Word.Application>(app => app["UndoRecord"] = Fake.Of<Word.UndoRecord>(u =>
            {
                u.On["StartCustomRecord"] = a => { Log.Add("start"); return null; };
                u.On["EndCustomRecord"] = a => { Log.Add("end"); return null; };
            })));
            r.Get("Fields", () => Counted<Word.Fields>(Fields ? 1 : 0));
            r["Revisions"] = Counted<Word.Revisions>(0);
            r["Footnotes"] = Counted<Word.Footnotes>(0);
            r["Endnotes"] = Counted<Word.Endnotes>(0);
            r["Comments"] = Counted<Word.Comments>(0);
            r["InlineShapes"] = Counted<Word.InlineShapes>(0);
            r["Bookmarks"] = Counted<Word.Bookmarks>(0);
            r["ContentControls"] = Counted<Word.ContentControls>(0);
            r["ParentContentControl"] = null;
            r["HighlightColorIndex"] = Word.WdColorIndex.wdNoHighlight;
            r.Get("Font", () => Fake.Of<Word.Font>(f =>
            {
                foreach (var name in new[] { "NameFarEast", "NameAscii", "NameOther" }) f[name] = "맑은 고딕";
                foreach (var name in new[] { "Size", "Spacing" }) f[name] = 11f;
                foreach (var name in new[] { "Italic", "StrikeThrough", "DoubleStrikeThrough", "Subscript", "Superscript", "SmallCaps", "AllCaps", "Hidden", "Position", "Scaling" }) f[name] = 0;
                f["Bold"] = Bold;
                f["Color"] = Word.WdColor.wdColorAutomatic;
                f["Underline"] = Word.WdUnderline.wdUnderlineNone;
            }));
        });
    }

    const string Body = "이번 달 점검은 37대이다.";
    static int failed;

    static void ReadTest()
    {
        var word = new FakeWord();
        var host = new WordDocumentHost(word.Window);
        // 문단 전체를 선택하면 문단 끝 표시와 뒤 공백을 뺀다.
        word.Select(Body + " \r");
        var found = host.ReadSelection();
        Check(found.Target.Content == Body && found.BlockedReason == null && found.Description.Contains(Body.Length + "자"), found.Target?.Content);
        word.Text = "표의 칸\r\a";
        word.Select("표의 칸\r\a");
        Check(host.ReadSelection().Target.Content == "표의 칸", "칸 끝 표시");
        word.Text = "첫 줄\v둘째 줄\r";
        word.Select("첫 줄\v둘째 줄");
        Check(host.ReadSelection().Target.Content == "첫 줄\n둘째 줄", "줄바꿈");
        word.Text = "   \r";
        word.Select("   \r");
        Check(host.ReadSelection() == null, "공백만 선택");
        word.Type = Word.WdSelectionType.wdSelectionIP;
        Check(host.ReadSelection() == null, "커서만 있음");
    }

    static void UnsupportedTest()
    {
        var word = new FakeWord();
        var host = new WordDocumentHost(word.Window);
        word.Select("앞 문단\r" + Body);
        Unsupported(host, "한 문단");
        word.Select(Body);
        word.Story = Word.WdStoryType.wdFootnotesStory;
        Unsupported(host, "본문");
        word.Type = Word.WdSelectionType.wdSelectionShape;
        Unsupported(host, "글자만");
        word = new FakeWord { Text = new string('가', WordDocumentHost.MaxLength + 1) };
        word.Select(word.Text);
        Unsupported(new WordDocumentHost(word.Window), "짧게");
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
            w => w.Protection = Word.WdProtectionType.wdAllowOnlyReading, w => w.Bold = (int)Word.WdConstants.wdUndefined
        })
        {
            var word = new FakeWord();
            var host = new WordDocumentHost(word.Window);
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
        var host = new WordDocumentHost(word.Window);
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
        var host = new WordDocumentHost(word.Window);
        word.Select(Body);
        var target = host.ReadSelection().Target;
        word.Text = word.Text.Replace("37대", "38대");
        Check(host.ReadCurrent(target).Content != target.Content, "원문 수정");
        word.Closed = true;
        Check(host.ReadCurrent(target) == null, "문서를 닫음");
        word = new FakeWord { WriteFails = true };
        host = new WordDocumentHost(word.Window);
        word.Select(Body);
        target = host.ReadSelection().Target;
        try { host.Replace(target, "글"); throw new Exception("쓰기 오류가 전달되지 않음"); }
        catch (COMException) { }
        Check(word.Log.Last() == "end", "오류가 나도 실행 취소 기록을 닫음");
        host.ReadSelection();
        Check(host.ReadCurrent(target) == null, "이전 요청의 위치");
    }

    static void Check(bool ok, string note = null) { if (!ok) throw new Exception("기대와 다름: " + note); }

    static void Run(string name, Action test)
    {
        try { test(); Console.WriteLine("통과 " + name); }
        catch (Exception e) { failed++; Console.WriteLine("실패 " + name + "\n" + e); }
    }

    static int Main()
    {
        Run("Word: 선택한 글 읽기", ReadTest);
        Run("Word: 다룰 수 없는 선택", UnsupportedTest);
        Run("Word: 복사만 허용", BlockedTest);
        Run("Word: 교체와 실행 취소 묶음", ReplaceTest);
        Run("Word: 달라진 문서", ChangedTest);
        Console.WriteLine("실패 " + failed);
        return failed == 0 ? 0 : 1;
    }
}
