using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using OfficeAI.Core;

// 외부 테스트 패키지 없이 오프라인에서 실행한다. 하나라도 실패하면 종료 코드 1이다.
static partial class Program
{
    const string Key = "sample-key-123456";
    const string Original = "이번 달 장비 37대 중 5대에서 문제가 나왔다. 4월 22일까지 고친다.";
    const string Proposal = "금월 장비 37대 중 5대에서 이상이 확인됨. 4월 22일까지 수리 예정임.";
    static int failed, passed;

    // 첫 인자는 화면을 저장할 폴더다. 없으면 저장하지 않는다.
    static int Main(string[] args)
    {
        string shotFolder = args.Length > 0 ? Path.GetFullPath(args[0]) : null;
        Console.OutputEncoding = new UTF8Encoding(false);
        Run("설정: 정상 주소와 시간 제한", SettingsValid);
        Run("설정: 승인되지 않은 주소와 잘못된 값 거부", SettingsInvalid);
        Run("통신: 요청 형식과 성공 응답", Success);
        Run("통신: 오류 응답 구분", Errors);
        Run("통신: 키가 없거나 잘못되면 보내지 않음", BadKey);
        Run("통신: 취소와 시간 초과 구분", CancelAndTimeout);
        Run("통신: 리디렉션과 쿠키 차단", Redirect);
        Run("통신: 결과 기록에 키와 본문 없음", SafeLog);
        Run("승인: 한 번만 쓰기", ApplyOnce);
        Run("승인: 취소와 늦은 응답", LateReply);
        Run("승인: 역순으로 도착한 응답", ReversedReplies);
        Run("승인: 대상이 달라지면 중단", TargetChanged);
        Run("승인: 오류 뒤 재사용 금지", WriteFailure);
        Run("승인: 값 경고 확인", Confirmation);
        Run("값 검사: 같은 값", SameValues);
        Run("값 검사: 달라진 값", ChangedValues);
        Run("Excel: 정상 명령", FormatValid);
        Run("Excel: 거부 명령", FormatInvalid);
        Run("작업창: 요청, 비교, 복사, 교체", PaneReplace);
        Run("작업창: 값 변경 경고", PaneWarning);
        Run("작업창: 응답이 역순으로 도착", PaneOrder);
        Run("작업창: 오류 안내", PaneErrors);
        Run("작업창: 문서 상태", PaneDocument);
        Run("작업창: 모델 전환과 닫기", PaneModelAndClose);
        if (Environment.OSVersion.Platform == PlatformID.Win32NT)
        {
            Run("키 보관: 자격 증명 관리자", Credentials);
            Run("통신: 1MB를 넘는 응답 거부", TooLarge);
#if !MONO
            shots = shotFolder;
            Run("화면: 시험용 프로그램에서 버튼 누르기", Screens);
#endif
        }
        else Console.WriteLine("미시험 키 보관, 응답 크기 제한, 화면: Windows에서만 실행");
        Console.WriteLine("통과 " + passed + ", 실패 " + failed);
        return failed == 0 ? 0 : 1;
    }

    static void Run(string name, Action test)
    {
        try { test(); passed++; Console.WriteLine("통과 " + name); }
        catch (Exception e) { failed++; Console.WriteLine("실패 " + name + "\n" + e); }
    }

    static void Check(bool ok, string detail = "") { if (!ok) throw new Exception("조건 불일치 " + detail); }
    static void Equal<T>(T expected, T actual, string detail = "")
    {
        Check(EqualityComparer<T>.Default.Equals(expected, actual), detail + ": 기대 " + expected + ", 실제 " + actual);
    }

    // ---- 도구 ----

    sealed class Keys : IKeyStore
    {
        readonly string key;
        internal Keys(string key) { this.key = key; }
        public string Read(string name) { return name == "OfficeAI:ai.example.invalid" ? key : null; }
    }

    sealed class Server : HttpMessageHandler
    {
        readonly Func<CancellationToken, Task<HttpResponseMessage>> reply;
        internal int Calls;
        internal HttpRequestMessage Last;
        internal string Body;
        internal Server(Func<CancellationToken, Task<HttpResponseMessage>> reply) { this.reply = reply; }

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancel)
        {
            Calls++;
            Last = request;
            Body = await request.Content.ReadAsStringAsync();
            return await reply(cancel);
        }
    }

    static Server Returns(int code, string body)
    {
        return new Server(_ => Task.FromResult(
        new HttpResponseMessage((HttpStatusCode)code) { Content = new StringContent(body, Encoding.UTF8, "application/json") }));
    }

    static string Json(string text)
    {
        return "{\"choices\":[{\"message\":{\"role\":\"assistant\",\"content\":\"" + text + "\"},\"finish_reason\":\"stop\"}]}";
    }

    static string Config(string url = "https://ai.example.invalid/v1", string extra = "")
    {
        return "{\"approved_hosts\":[\"ai.example.invalid\"]," + extra + "\"profiles\":[{\"name\":\"기본\",\"base_url\":\"" + url + "\",\"model\":\"sample\"}]}";
    }

    static ModelProfile Profile { get { return Settings.Parse(Config()).Profiles[0]; } }

    static ChatResult Send(Server server, string key = Key, CancellationToken cancel = default(CancellationToken), int timeoutMs = 10000)
    {
        using (var client = new ChatClient(new Keys(key), TimeSpan.FromMilliseconds(timeoutMs), server))
            return client.SendAsync(Profile, ChatMessage.ForEdit("규칙", "보고서체로", Original), cancel).GetAwaiter().GetResult();
    }

    static EditTarget Target(string document = "d1", string window = "w1", string location = "10-60", string content = Original)
    {
        return new EditTarget(document, window, location, content);
    }

    // ---- 설정 ----

    static void SettingsValid()
    {
        Equal("https://ai.example.invalid/v1/chat/completions", Profile.Endpoint.AbsoluteUri);
        Equal("https://ai.example.invalid/v1/chat/completions", Settings.Parse(Config("https://AI.example.invalid:443/v1/")).Profiles[0].Endpoint.AbsoluteUri);
        Equal(60.0, Settings.Parse(Config()).Timeout.TotalSeconds);
        Equal(30.0, Settings.Parse(Config(extra: "\"timeout_seconds\":30,")).Timeout.TotalSeconds);
        Equal(2, Settings.Load(RepoFile("examples/settings.example.json")).Profiles.Count);
    }

    static void SettingsInvalid()
    {
        foreach (var bad in new[]
        {
            Config("http://ai.example.invalid/v1"), Config("https://other.example.invalid/v1"),
            Config("https://ai.example.invalid.other.invalid/v1"), Config("https://ai.example.invalid:8443/v1"),
            Config("https://user@ai.example.invalid/v1"), Config("https://ai.example.invalid/v1?key=x"),
            Config("https://ai.example.invalid/v1#x"), Config("/v1"), Config(extra: "\"timeout_seconds\":0,"),
            Config().Replace("\"sample\"", "\"\""), Config().Replace("ai.example.invalid\"]", "\"]"),
            "{\"approved_hosts\":[],\"profiles\":[]}", "{}", "[]", "", "설정"
        })
        {
            try { Settings.Parse(bad); }
            catch (SettingsException) { continue; }
            throw new Exception("거부하지 않음: " + bad);
        }
    }

    // ---- 통신 ----

    static void Success()
    {
        var server = Returns(200, Json("  " + Proposal + "\\n"));
        var result = Send(server);
        Equal(ChatStatus.Success, result.Status);
        Equal(Proposal, result.Text);
        Equal(1, server.Calls);
        Equal("https://ai.example.invalid/v1/chat/completions", server.Last.RequestUri.AbsoluteUri);
        Equal("Bearer " + Key, server.Last.Headers.Authorization.ToString());
        Check(server.Body.StartsWith("{\"model\":\"sample\",\"messages\":[{\"role\":\"system\",\"content\":\"규칙\"},{\"role\":\"user\""), server.Body);
        Check(server.Body.EndsWith("\"stream\":false}") && server.Body.Contains(Original), server.Body);
    }

    static void Errors()
    {
        Equal(ChatStatus.Unauthorized, Send(Returns(401, "{}")).Status);
        Equal(ChatStatus.Unauthorized, Send(Returns(403, "{}")).Status);
        var busy = Send(Returns(503, "<html>"));
        Equal(ChatStatus.HttpError, busy.Status);
        Equal(503, busy.HttpCode);
        foreach (var body in new[] { "<html>", "{", "[]", "{}", "{\"choices\":3}", "{\"error\":{\"message\":\"x\"}}" })
            Equal(ChatStatus.InvalidResponse, Send(Returns(200, body)).Status, body);
        foreach (var body in new[] { "", "{\"choices\":[]}", "{\"choices\":[null]}", "{\"choices\":[{}]}", Json(""), Json(" \\n "), "{\"choices\":[{\"message\":{\"content\":null}}]}" })
            Equal(ChatStatus.EmptyResponse, Send(Returns(200, body)).Status, body);
        Equal(ChatStatus.Truncated, Send(Returns(200, Json("앞부분만").Replace("stop", "length"))).Status);
        Equal(ChatStatus.ConnectionFailed, Send(new Server(_ => { throw new HttpRequestException("x"); })).Status);
    }

    static void TooLarge() { Equal(ChatStatus.ConnectionFailed, Send(Returns(200, Json(new string('a', 1100000)))).Status); }

    static void BadKey()
    {
        foreach (var key in new[] { null, "", "  ", "a b", "a\r\nX-Header: 1", "한글키" })
        {
            var server = Returns(200, Json("x"));
            Equal(ChatStatus.KeyMissing, Send(server, key).Status, key);
            Equal(0, server.Calls);
        }
    }

    static Server Hangs() { return new Server(async cancel => { await Task.Delay(Timeout.Infinite, cancel); return null; }); }

    static void CancelAndTimeout()
    {
        Equal(ChatStatus.TimedOut, Send(Hangs(), timeoutMs: 50).Status);
        using (var source = new CancellationTokenSource(50)) Equal(ChatStatus.Cancelled, Send(Hangs(), cancel: source.Token).Status);
        using (var source = new CancellationTokenSource())
        {
            source.Cancel();
            var server = Returns(200, Json("x"));
            Equal(ChatStatus.Cancelled, Send(server, cancel: source.Token).Status);
            Equal(0, server.Calls);
        }
        // 응답이 온 순간 취소했다면 취소가 우선이다.
        using (var source = new CancellationTokenSource())
        {
            var server = new Server(_ => { source.Cancel(); return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(Json("x")) }); });
            Equal(ChatStatus.Cancelled, Send(server, cancel: source.Token).Status);
        }
    }

    static void Redirect()
    {
        using (var handler = ChatClient.CreateHandler()) Check(!handler.AllowAutoRedirect && !handler.UseCookies);
        var server = new Server(_ =>
        {
            var response = new HttpResponseMessage(HttpStatusCode.Found);
            response.Headers.Location = new Uri("https://other.example.invalid/");
            return Task.FromResult(response);
        });
        Equal(ChatStatus.HttpError, Send(server).Status);
        Equal(1, server.Calls);
    }

    static void SafeLog()
    {
        Equal("Unauthorized HTTP 401", Send(Returns(401, "{\"error\":\"" + Key + " " + Original + "\"}")).ToString());
        Equal("Success HTTP 200", Send(Returns(200, Json(Proposal))).ToString());
    }

    // ---- 승인 ----

    static void ApplyOnce()
    {
        var session = new EditSession<string>();
        int writes = 0;
        string written = null;
        var request = session.Begin(Target());
        Equal(ApplyResult.NotAvailable, session.Apply(request, true, () => Target(), _ => writes++), "응답 전");
        Check(session.Offer(request, Proposal, false));
        Check(!session.Offer(request, "다른 제안", false), "제안 덮어쓰기");
        Equal(ApplyResult.Applied, session.Apply(request, false, () => Target(), v =>
        {
            writes++;
            written = v;
            Equal(ApplyResult.NotAvailable, session.Apply(request, true, () => Target(), _ => writes++), "쓰는 중 재진입");
        }));
        Equal(ApplyResult.NotAvailable, session.Apply(request, false, () => Target(), _ => writes++), "두 번째 클릭");
        Equal(1, writes);
        Equal(Proposal, written);
    }

    static void LateReply()
    {
        var session = new EditSession<string>();
        var request = session.Begin(Target());
        session.Cancel();
        Check(request.Cancel.IsCancellationRequested);
        Check(!session.Offer(request, Proposal, false));
        var second = session.Begin(Target());
        Check(session.Offer(second, Proposal, false));
        session.Cancel();
        Equal(ApplyResult.NotAvailable, session.Apply(second, true, () => Target(), _ => { throw new Exception("쓰면 안 됨"); }));
    }

    static void ReversedReplies()
    {
        var session = new EditSession<string>();
        var first = session.Begin(Target());
        var second = session.Begin(Target());
        Check(first.Cancel.IsCancellationRequested && !second.Cancel.IsCancellationRequested);
        Check(session.Offer(second, "둘째", false));
        Check(!session.Offer(first, "첫째", false));
        string written = null;
        Equal(ApplyResult.NotAvailable, session.Apply(first, true, () => Target(), v => written = v));
        Equal(ApplyResult.Applied, session.Apply(second, true, () => Target(), v => written = v));
        Equal("둘째", written);
    }

    static void TargetChanged()
    {
        foreach (var now in new[] { Target(document: "d2"), Target(window: "w2"), Target(location: "11-61"), Target(content: Original + " "), null })
        {
            var session = new EditSession<string>();
            var request = session.Begin(Target());
            session.Offer(request, Proposal, false);
            Equal(ApplyResult.TargetChanged, session.Apply(request, true, () => now, _ => { throw new Exception("쓰면 안 됨"); }));
            Equal(ApplyResult.NotAvailable, session.Apply(request, true, () => Target(), _ => { throw new Exception("쓰면 안 됨"); }));
        }
    }

    static void WriteFailure()
    {
        var session = new EditSession<string>();
        var request = session.Begin(Target());
        session.Offer(request, Proposal, false);
        bool thrown = false;
        try { session.Apply(request, true, () => Target(), _ => { throw new InvalidOperationException(); }); }
        catch (InvalidOperationException) { thrown = true; }
        Check(thrown);
        Equal(ApplyResult.NotAvailable, session.Apply(request, true, () => Target(), _ => { throw new Exception("쓰면 안 됨"); }));
        var next = session.Begin(Target());
        Check(session.Offer(next, Proposal, false), "오류 뒤 새 요청");
    }

    static void Confirmation()
    {
        var changed = Proposal.Replace("5대", "3대");
        var session = new EditSession<string>();
        var request = session.Begin(Target());
        session.Offer(request, changed, ValueCheck.Compare(Original, changed).HasChanges);
        int writes = 0;
        Equal(ApplyResult.NeedsConfirmation, session.Apply(request, false, () => Target(), _ => writes++));
        Equal(0, writes);
        Equal(ApplyResult.Applied, session.Apply(request, true, () => Target(), _ => writes++));
        Equal(1, writes);
    }

    // ---- 값 검사 ----

    static void SameValues()
    {
        foreach (var pair in new[]
        {
            new[] { Original, Proposal },
            new[] { "2026-04-15에 점검", "2026년 4월 15일 점검" }, new[] { "2026.04.15.", "2026/4/15" },
            new[] { "비용은 1,234,000원", "비용 1234000 원" }, new[] { "３７대", "37대" },
            new[] { "온도 25℃, 무게 3㎏", "무게 3kg, 온도 25°C" }, new[] { "12퍼센트 늘었다", "12% 증가" },
            new[] { "오후 2시에 시작", "14:00 시작" }, new[] { "9시 30분", "09:30" }, new[] { "2시간 걸림", "2시간 소요" },
            new[] { "장비 세 대를 고쳤다", "장비 3대를 수리함" }, new[] { "영하 5도", "-5도" },
            new[] { "A320과 LOT-12", "LOT-12 및 A320" }, new[] { "10 nm 공정", "10nm 공정" }, new[] { "50 km/h, 3 m2", "3㎡, 50km/h" },
            new[] { "값이 없는 문장", "숫자가 없는 문장" }, new[] { "", "" }
        })
        {
            var check = ValueCheck.Compare(pair[0], pair[1]);
            Check(!check.HasChanges, pair[0] + " / " + pair[1] + " → 누락 " + string.Join(",", check.Missing) + " 추가 " + string.Join(",", check.Added));
        }
    }

    static void ChangedValues()
    {
        foreach (var pair in new[]
        {
            new[] { "5대에서", "3대에서", "5대", "3대" }, new[] { "4월 22일까지", "4월 23일까지", "4월 22일", "4월 23일" },
            new[] { "2026년 4월 15일", "4월 15일", "2026년 4월 15일", "4월 15일" }, new[] { "2026년 4월", "2026년 5월", "2026년 4월", "2026년 5월" },
            new[] { "10kg", "10g", "10kg", "10g" }, new[] { "3mW", "3MW", "3mW", "3MW" }, new[] { "10 kPa", "10 MPa", "10 kPa", "10 MPa" },
            new[] { "5건", "5명", "5건", "5명" }, new[] { "5%", "5%p", "5%", "5%p" }, new[] { "3만원", "3억원", "3만원", "3억원" },
            new[] { "-5도", "5도", "-5도", "5도" }, new[] { "1.5배", "15배", "1.5배", "15배" }, new[] { "오전 2시", "오후 2시", "오전 2시", "오후 2시" },
            new[] { "LOT-12", "LOT-13", "LOT-12", "LOT-13" }, new[] { "두 대", "세 대", "두 대", "세 대" },
            new[] { "37대 중 5대", "37대", "5대", "" }, new[] { "장비 점검", "장비 37대 점검", "", "37대" },
            new[] { "5대와 5대", "5대", "5대", "" }, new[] { "3㎡", "3㎥", "3m2", "3m3" }, new[] { "50km/h", "50km", "50km/h", "50km" },
            new[] { "50 km/h", "50 km", "50 km/h", "50 km" }, new[] { "50 km/h", "50 km/s", "50 km/h", "50 km/s" },
            new[] { "3 m2", "3 m3", "3 m2", "3 m3" }, new[] { "1,000원/kg", "1,000원/g", "1,000원/kg", "1,000원/g" },
            new[] { "5건/일", "5건/월", "5건/일", "5건/월" }
        })
        {
            var check = ValueCheck.Compare(pair[0], pair[1]);
            Equal(pair[2], string.Join(",", check.Missing), pair[0] + " → " + pair[1] + " 누락");
            Equal(pair[3], string.Join(",", check.Added), pair[0] + " → " + pair[1] + " 추가");
        }
    }

    // ---- Excel 명령 ----

    const string Command = "{\"actions\":[{\"action\":\"format_cells\",\"target\":\"selection.first_row\",\"background\":\"#17365D\",\"font_color\":\"#FFFFFF\",\"bold\":true}]}";

    static string RepoFile(string name)
    {
        for (var at = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory); at != null; at = at.Parent)
        {
            var path = Path.Combine(at.FullName, name);
            if (File.Exists(path) && File.Exists(Path.Combine(at.FullName, "docs", "decisions.md"))) return path;
        }
        throw new FileNotFoundException(name);
    }

    static void FormatValid()
    {
        var readme = File.ReadAllText(RepoFile("README.md"), Encoding.UTF8);
        var example = readme.Substring(readme.IndexOf("```json") + 7);
        example = example.Substring(0, example.IndexOf("```"));
        foreach (var reply in new[] { example, Command, "```json\n" + Command + "\n```", "답변: " + Command })
        {
            FormatCellsCommand command;
            Check(FormatCellsCommand.TryParse(reply, out command), reply);
            Equal("#17365D", command.Background);
            Equal("#FFFFFF", command.FontColor);
            Equal<bool?>(true, command.Bold);
        }
        FormatCellsCommand off;
        Check(FormatCellsCommand.TryParse("{\"actions\":[{\"action\":\"format_cells\",\"target\":\"selection.first_row\",\"bold\":false}]}", out off));
        Check(off.Bold == false && off.Background == null && off.FontColor == null);
    }

    static void FormatInvalid()
    {
        var item = Command.Substring(12, Command.Length - 14);
        var cases = new List<string>
        {
            "{\"actions\":[]}", "{\"actions\":[" + item + "," + item + "]}", Command.Replace("]}", "],\"approved\":true}"),
            "{\"actions\":[{\"action\":\"format_cells\",\"target\":\"selection.first_row\"}]}",
            Command.Replace("format_cells", "run_macro"), Command.Replace("selection.first_row", "A1:XFD100"),
            Command.Replace("\"bold\"", "\"formula\":\"=1\",\"bold\""), Command.Replace("#17365D", "navy"),
            Command.Replace("#FFFFFF", "#FFFFFF\\n"), Command.Replace("true", "\"true\""),
            // 기존 12건 외에 C# 읽기 방식에서 놓칠 수 있는 경우
            Command.Replace("true", "null"), Command.Replace("true", "1"), Command.Replace("\"bold\":true", "\"bold\":true,\"bold\":false"),
            Command.Replace("{\"actions\"", "{\"__type\":\"x\",\"actions\""), Command.Replace("{\"action\":", "{\"__type\":\"x\",\"action\":"),
            Command.Replace("\"bold\"", "\"Bold\""), Command.Replace("\"bold\"", "\"a b\""), Command.Replace("[", "").Replace("]", ""),
            Command + Command, Command + " 또는 {}", Command.Replace("\"", "'"), "{}", "없음", "", null
        };
        foreach (var bad in cases)
        {
            FormatCellsCommand command;
            Check(!FormatCellsCommand.TryParse(bad, out command) && command == null, bad);
        }
    }

    // ---- Windows 전용 ----

    static void Credentials()
    {
        var store = new WindowsKeyStore();
        var name = "OfficeAI:test-" + Guid.NewGuid().ToString("N");
        Equal(null, store.Read(name));
        try
        {
            store.Write(name, " " + Key + "\n");
            Equal(Key, store.Read(name));
            store.Write(name, "second");
            Equal("second", store.Read(name));
        }
        finally { store.Delete(name); }
        Equal(null, store.Read(name));
        store.Delete(name);
    }
}
