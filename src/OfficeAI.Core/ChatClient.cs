using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Runtime.Serialization;
using System.Threading;
using System.Threading.Tasks;

namespace OfficeAI.Core
{
    [DataContract]
    public sealed class ChatMessage
    {
        [DataMember(Name = "role", Order = 0)] string role;
        [DataMember(Name = "content", Order = 1)] string content;

        ChatMessage(string role, string content) { this.role = role; this.content = content; }

        public string Role { get { return role; } }
        public string Content { get { return content; } }

        /// <summary>편집 규칙은 system에, 사용자의 요청과 인용한 문서는 user에 둔다.</summary>
        public static IReadOnlyList<ChatMessage> ForEdit(string rules, string request, string document)
        {
            return new[]
        {
            new ChatMessage("system", rules),
            new ChatMessage("user", "[요청]\n" + request + "\n\n[문서]\n" + document)
        };
        }
    }

    public enum ChatStatus
    {
        Success,
        Cancelled,
        TimedOut,
        KeyMissing,
        Unauthorized,
        HttpError,
        ConnectionFailed,
        InvalidResponse,
        EmptyResponse,
        /// <summary>출력 한도에서 잘린 답. 문단 일부가 사라질 수 있어 성공으로 다루지 않는다.</summary>
        Truncated
    }

    public sealed class ChatResult
    {
        public ChatResult(ChatStatus status, int httpCode = 0, string text = null)
        {
            Status = status;
            HttpCode = httpCode;
            Text = text;
        }

        public ChatStatus Status { get; private set; }
        public int HttpCode { get; private set; }
        /// <summary>성공했을 때만 값이 있다.</summary>
        public string Text { get; private set; }

        /// <summary>로그에 써도 되는 정보만 담는다. 답변 본문과 키는 넣지 않는다.</summary>
        public override string ToString() { return Status + (HttpCode == 0 ? "" : " HTTP " + HttpCode); }
    }

    public interface IChatClient
    {
        Task<ChatResult> SendAsync(ModelProfile profile, IEnumerable<ChatMessage> messages, CancellationToken cancel);
    }

    /// <summary>OpenAI 호환 Chat Completions 호출. 실패는 예외 대신 ChatResult로 알린다.</summary>
    public sealed class ChatClient : IChatClient, IDisposable
    {
        const int MaxResponseBytes = 1048576;

        [DataContract]
        sealed class Request
        {
            [DataMember(Name = "model", Order = 0)] public string Model = null;
            [DataMember(Name = "messages", Order = 1)] public ChatMessage[] Messages = null;
            [DataMember(Name = "stream", Order = 2)] public bool Stream = false;
        }

        [DataContract]
        sealed class Reply { [DataMember(Name = "choices")] public Choice[] Choices = null; }

        [DataContract]
        sealed class Choice
        {
            [DataMember(Name = "message")] public ReplyMessage Message = null;
            [DataMember(Name = "finish_reason")] public string FinishReason = null;
        }

        [DataContract]
        sealed class ReplyMessage { [DataMember(Name = "content")] public string Content = null; }

        readonly IKeyStore keys;
        readonly TimeSpan timeout;
        readonly HttpClient http;

        public ChatClient(IKeyStore keys, TimeSpan timeout) : this(keys, timeout, CreateHandler()) { }

        internal ChatClient(IKeyStore keys, TimeSpan timeout, HttpMessageHandler handler)
        {
            this.keys = keys;
            this.timeout = timeout;
            // 취소와 시간 초과를 구분하려고 시간 제한은 SendAsync에서 직접 건다.
            http = new HttpClient(handler) { Timeout = Timeout.InfiniteTimeSpan, MaxResponseContentBufferSize = MaxResponseBytes };
        }

        internal static HttpClientHandler CreateHandler() { return new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false }; }

        public async Task<ChatResult> SendAsync(ModelProfile profile, IEnumerable<ChatMessage> messages, CancellationToken cancel)
        {
            if (cancel.IsCancellationRequested) return new ChatResult(ChatStatus.Cancelled);
            var key = (keys.Read(profile.KeyName) ?? "").Trim();
            // 헤더에 넣을 수 없는 문자를 먼저 거른다. 헤더 오류 예외에는 키가 포함될 수 있다.
            if (key == "" || key.Any(c => c <= ' ' || c > '~')) return new ChatResult(ChatStatus.KeyMissing);

            using (var limit = CancellationTokenSource.CreateLinkedTokenSource(cancel))
            using (var request = new HttpRequestMessage(HttpMethod.Post, profile.Endpoint))
            {
                limit.CancelAfter(timeout);
                request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", key);
                request.Content = new ByteArrayContent(Json.Write(new Request { Model = profile.Model, Messages = messages.ToArray() }));
                request.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");
                try
                {
                    using (var response = await http.SendAsync(request, limit.Token).ConfigureAwait(false))
                    {
                        int code = (int)response.StatusCode;
                        if (cancel.IsCancellationRequested) return new ChatResult(ChatStatus.Cancelled);
                        if (response.StatusCode == HttpStatusCode.Unauthorized || response.StatusCode == HttpStatusCode.Forbidden)
                            return new ChatResult(ChatStatus.Unauthorized, code);
                        if (!response.IsSuccessStatusCode) return new ChatResult(ChatStatus.HttpError, code);
                        var body = response.Content == null ? new byte[0]
                            : await response.Content.ReadAsByteArrayAsync().ConfigureAwait(false);
                        return cancel.IsCancellationRequested ? new ChatResult(ChatStatus.Cancelled) : Interpret(body, code);
                    }
                }
                catch (Exception e)
                {
                    if (!(e is OperationCanceledException || e is HttpRequestException)) throw;
                    // 취소가 연결 오류로 보고되는 경우도 있어 예외 종류보다 취소 상태를 먼저 본다.
                    return new ChatResult(cancel.IsCancellationRequested ? ChatStatus.Cancelled
                        : limit.IsCancellationRequested ? ChatStatus.TimedOut : ChatStatus.ConnectionFailed);
                }
            }
        }

        static ChatResult Interpret(byte[] body, int code)
        {
            if (body.Length == 0) return new ChatResult(ChatStatus.EmptyResponse, code);
            Reply reply;
            if (!Json.TryRead(body, out reply) || reply.Choices == null) return new ChatResult(ChatStatus.InvalidResponse, code);
            var choice = reply.Choices.FirstOrDefault();
            if (choice != null && choice.FinishReason == "length") return new ChatResult(ChatStatus.Truncated, code);
            var text = choice == null || choice.Message == null ? null : choice.Message.Content;
            return string.IsNullOrWhiteSpace(text)
                ? new ChatResult(ChatStatus.EmptyResponse, code)
                : new ChatResult(ChatStatus.Success, code, text.Trim());
        }

        public void Dispose() { http.Dispose(); }
    }
}
