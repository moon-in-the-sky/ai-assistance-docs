using System;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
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

    static bool Matches(byte[] data)
    {
        var reply = Parse<Reply>(data);
        if (reply == null || reply.choices == null || reply.choices.Length == 0) return false;
        var text = reply.choices[0]?.message?.content;
        if (string.IsNullOrWhiteSpace(text)) return false;
        var sample = Parse<Sample>(Encoding.UTF8.GetBytes(text));
        return sample != null && sample.date == "2026-04-15" && sample.count == 37;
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
                    bool ok = Matches(response.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult());
                    Console.WriteLine("Sample date/count match=" + ok);
                    return ok ? 0 : 1;
                }
            }
        }
        catch (Exception e) { Console.WriteLine("Unverified " + e.GetType().Name); return 1; }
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
        string json = @"{""choices"":[{""message"":{""content"":""{\""date\"":\""2026-04-15\"",\""count\"":37}""}}]}";
        if (!Matches(Encoding.UTF8.GetBytes(json)) ||
            Matches(Encoding.UTF8.GetBytes(json.Replace("37", "38"))) ||
            Matches(Encoding.UTF8.GetBytes(json.Replace("04-15", "04-16"))) ||
            Matches(Encoding.UTF8.GetBytes("{\"choices\":[]}"))) return 1;
        Console.WriteLine("PASS: endpoint, request and sample responses");
        return 0;
    }
}
