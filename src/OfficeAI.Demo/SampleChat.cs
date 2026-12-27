using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using OfficeAI.Core;

namespace OfficeAI.Demo
{
    /// <summary>네트워크 없이 정해진 답을 돌려준다.</summary>
    sealed class SampleChat : IChatClient
    {
        internal const string Paragraph = "이번 달 장비 점검은 총 37대를 했고 그중에 5대에서 문제가 나왔다. 문제가 나온 장비는 4월 22일까지 고칠 예정이고 부품은 이미 주문해 놨다.";

        internal static readonly string[] Cases = { "정상 응답", "숫자가 바뀐 응답", "느린 응답(10초)", "키 인증 실패", "시간 초과", "연결 실패" };

        static readonly Dictionary<string, string> Answers = new Dictionary<string, string>
        {
            { EditAction.Formal.Request, "금월 장비 점검은 총 37대를 대상으로 실시하였으며, 이 중 5대에서 이상이 확인됨. 이상 장비는 4월 22일까지 수리할 예정이며, 필요한 부품은 발주를 완료함." },
            { EditAction.Proofread.Request, "이번 달 장비 점검은 총 37대를 했고 그중 5대에서 문제가 나왔다. 문제가 나온 장비는 4월 22일까지 고칠 예정이고 부품은 이미 주문해 놓았다." },
            { EditAction.Summarize.Request, "장비 37대 중 5대 이상, 4월 22일까지 수리 예정." },
            { EditAction.Translate.Request, "This month, 37 units were inspected and problems were found in 5 of them. The faulty units will be repaired by April 22, and the parts have already been ordered." }
        };

        readonly Func<string> selectedCase;
        internal SampleChat(Func<string> selectedCase) { this.selectedCase = selectedCase; }

        public async Task<ChatResult> SendAsync(ModelProfile profile, IEnumerable<ChatMessage> messages, CancellationToken cancel)
        {
            int at = Array.IndexOf(Cases, selectedCase());
            try { await Task.Delay(at == 2 ? 10000 : 1200, cancel); }
            catch (OperationCanceledException) { return new ChatResult(ChatStatus.Cancelled); }
            if (at == 3) return new ChatResult(ChatStatus.Unauthorized, 401);
            if (at == 4) return new ChatResult(ChatStatus.TimedOut);
            if (at == 5) return new ChatResult(ChatStatus.ConnectionFailed);

            var user = messages.Last().Content;
            var document = user.Substring(user.IndexOf("\n\n[문서]\n") + "\n\n[문서]\n".Length);
            var answer = document == Paragraph ? Answers.Where(a => user.StartsWith("[요청]\n" + a.Key + "\n")).Select(a => a.Value).FirstOrDefault() : null;
            answer = answer ?? "(예시 답) " + document;
            if (at == 1) answer = Regex.IsMatch(answer, "5대") ? answer.Replace("5대", "3대") : answer + " 총 3대.";
            return new ChatResult(ChatStatus.Success, 200, answer);
        }
    }
}
