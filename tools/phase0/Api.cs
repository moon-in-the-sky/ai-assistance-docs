using System;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;

public class Message { public string role; public string content; }
public class Request { public string model; public Message[] messages; public bool stream; }
public class Choice { public Message message; }
public class Reply { public Choice[] choices; }
public class Sample { public string date; public int count; }

static class Api
{
    static Uri Endpoint(string url)
    {
        var uri = new Uri(url, UriKind.Absolute);
        if (uri.Scheme != "https" || uri.UserInfo != "" || uri.Query != "" || uri.Fragment != "")
            throw new ArgumentException();
        return new Uri(uri.AbsoluteUri.TrimEnd('/') + "/chat/completions");
    }

    static byte[] Body(string model)
    {
        var data = new Request { model = model, stream = false, messages = new[] {
            new Message { role = "user", content =
                "2026-04-15에 장비 37대를 점검했다. date(YYYY-MM-DD)와 count(정수)만 있는 JSON 객체로 답하세요." }
        }};
        using (var buffer = new MemoryStream())
        {
            new DataContractJsonSerializer(typeof(Request)).WriteObject(buffer, data);
            return buffer.ToArray();
        }
    }

    static T Parse<T>(byte[] data)
    {
        using (var input = new MemoryStream(data))
            return (T)new DataContractJsonSerializer(typeof(T)).ReadObject(input);
    }

    // 코드 블록이나 설명문이 붙은 응답도 내용은 따로 판정한다. jsonOnly는 JSON만 답했는지를 뜻한다.
    static bool Matches(byte[] data, out bool jsonOnly)
    {
        jsonOnly = false;
        var reply = Parse<Reply>(data);
        if (reply == null || reply.choices == null || reply.choices.Length == 0) return false;
        var text = reply.choices[0] == null || reply.choices[0].message == null ? null : reply.choices[0].message.content;
        if (string.IsNullOrWhiteSpace(text)) return false;
        text = text.Trim();
        int start = text.IndexOf('{'), end = text.LastIndexOf('}');
        if (start < 0 || end < start) return false;
        try
        {
            var sample = Parse<Sample>(Encoding.UTF8.GetBytes(text.Substring(start, end - start + 1)));
            jsonOnly = start == 0 && end == text.Length - 1;
            return sample != null && sample.date == "2026-04-15" && sample.count == 37;
        }
        catch (SerializationException) { return false; }
    }

    internal static int Run()
    {
        try
        {
            Console.Write("Approved HTTPS base URL including API prefix: ");
            var uri = Endpoint(Console.ReadLine());
            Console.Write("Model ID: ");
            var model = Console.ReadLine();
            if (string.IsNullOrWhiteSpace(model)) return 2;
            Console.WriteLine("POST " + uri.AbsoluteUri);
            Console.Write("Confirm approved internal endpoint (yes): ");
            if (Console.ReadLine() != "yes") return 2;
            Console.Write("Personal key (hidden): ");
            var key = new StringBuilder();
            while (true)
            {
                var k = Console.ReadKey(true);
                if (k.Key == ConsoleKey.Enter) break;
                if (k.Key == ConsoleKey.Backspace && key.Length > 0) key.Length--;
                else if (!char.IsControl(k.KeyChar)) key.Append(k.KeyChar);
            }
            Console.WriteLine();
            if (key.Length == 0) return 2;
            using (var client = new HttpClient(new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false }))
            using (var body = new ByteArrayContent(Body(model)))
            {
                client.Timeout = TimeSpan.FromSeconds(60);
                client.MaxResponseContentBufferSize = 1048576;
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", key.ToString());
                body.Headers.ContentType = new MediaTypeHeaderValue("application/json");
                using (var response = client.PostAsync(uri, body).GetAwaiter().GetResult())
                {
                    Console.WriteLine("HTTP " + (int)response.StatusCode);
                    if (!response.IsSuccessStatusCode) return 1;
                    bool jsonOnly;
                    bool ok = Matches(response.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult(), out jsonOnly);
                    Console.WriteLine("Sample date/count match=" + ok);
                    Console.WriteLine("JSON only=" + jsonOnly);
                    return ok ? 0 : 1;
                }
            }
        }
        catch (Exception e) { Console.WriteLine("Unverified " + e.GetType().Name); return 1; }
    }

    static bool Check(string content, bool match, bool onlyJson)
    {
        var data = new Reply { choices = new[] { new Choice { message =
            new Message { role = "assistant", content = content } } } };
        using (var buffer = new MemoryStream())
        {
            new DataContractJsonSerializer(typeof(Reply)).WriteObject(buffer, data);
            bool jsonOnly;
            return Matches(buffer.ToArray(), out jsonOnly) == match && jsonOnly == onlyJson;
        }
    }

    internal static int Test()
    {
        if (Endpoint("https://example.invalid/v1/").AbsolutePath != "/v1/chat/completions") return 1;
        foreach (var bad in new[] { "http://example.invalid", "https://a@example.invalid",
                                    "https://example.invalid/?key=x", "https://example.invalid/#x" })
        {
            try { Endpoint(bad); return 1; } catch (ArgumentException) { }
        }
        var request = Parse<Request>(Body("sample"));
        if (request.model != "sample" || request.stream || request.messages.Length != 1 ||
            !request.messages[0].content.Contains("장비")) return 1;
        string json = "{\"date\":\"2026-04-15\",\"count\":37}";
        bool unused;
        if (!Check(json, true, true) ||
            !Check("```json\n" + json + "\n```", true, false) ||
            !Check("답변: " + json, true, false) ||
            !Check(json.Replace("37", "38"), false, true) ||
            !Check(json.Replace("04-15", "04-16"), false, true) ||
            !Check("{날짜와 수량}", false, false) ||
            !Check("처리할 수 없습니다.", false, false) ||
            Matches(Encoding.UTF8.GetBytes("{\"choices\":[]}"), out unused)) return 1;
        Console.WriteLine("PASS: endpoint, request and sample responses");
        return 0;
    }
}
