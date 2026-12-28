using System;
using System.Threading;

namespace OfficeAI.Core
{
    /// <summary>요청할 때 기록한 문서 위치와 내용. 이 값은 PC에만 두고 모델에 보내지 않는다.</summary>
    public sealed class EditTarget
    {
        /// <param name="document">문서 인스턴스 식별자</param>
        /// <param name="window">창 식별자</param>
        /// <param name="location">범위. Excel은 시트, PowerPoint는 슬라이드와 도형도 포함한다.</param>
        /// <param name="content">원문. 서식을 바꾸는 작업은 기존 서식도 포함한다.</param>
        public EditTarget(string document, string window, string location, string content)
        {
            Document = document;
            Window = window;
            Location = location;
            Content = content;
        }

        public string Document { get; private set; }
        public string Window { get; private set; }
        public string Location { get; private set; }
        public string Content { get; private set; }

        internal bool Matches(EditTarget other)
        {
            return other != null && Document == other.Document &&
            Window == other.Window && Location == other.Location && Content == other.Content;
        }
    }

    /// <summary>요청 하나의 표식. 새 요청을 시작하거나 취소하면 Cancel이 취소된다.</summary>
    public sealed class EditRequest
    {
        internal readonly CancellationTokenSource Source = new CancellationTokenSource();
        internal EditRequest(EditTarget target) { Target = target; Cancel = Source.Token; }

        public EditTarget Target { get; private set; }
        public CancellationToken Cancel { get; private set; }
    }

    public enum ApplyResult
    {
        Applied,
        /// <summary>취소됐거나, 이미 사용했거나, 새 요청으로 대체된 제안</summary>
        NotAvailable,
        /// <summary>값 변경 경고를 사용자가 아직 확인하지 않음</summary>
        NeedsConfirmation,
        /// <summary>문서, 창, 위치 또는 원문이 요청할 때와 다름</summary>
        TargetChanged
    }

    /// <summary>제안 하나를 승인 한 번으로 한 번만 쓰게 한다.</summary>
    public sealed class EditSession<T>
    {
        readonly object gate = new object();
        EditRequest current;
        T proposal;
        bool ready, warned;

        public EditRequest Begin(EditTarget target)
        {
            if (target == null) throw new ArgumentNullException("target");
            var next = new EditRequest(target);
            Replace(next);
            return next;
        }

        public void Cancel() { Replace(null); }

        void Replace(EditRequest next)
        {
            EditRequest old;
            lock (gate)
            {
                old = current;
                current = next;
                proposal = default(T);
                ready = warned = false;
            }
            if (old != null) old.Source.Cancel();
        }

        /// <summary>응답을 제안으로 등록한다. 이미 취소되거나 대체된 요청의 늦은 응답이면 버리고 false를 돌려준다.</summary>
        public bool Offer(EditRequest request, T value, bool needsConfirmation)
        {
            lock (gate)
            {
                if (request == null || request != current || ready) return false;
                proposal = value;
                warned = needsConfirmation;
                return ready = true;
            }
        }

        /// <summary>
        /// 앱의 UI 스레드에서 호출한다. 승인을 먼저 소진한 뒤 대상을 다시 읽고 쓰므로,
        /// 읽기나 쓰기에서 예외가 나도 같은 제안을 다시 쓸 수 없다. 예외는 호출자에게 그대로 전달한다.
        /// </summary>
        public ApplyResult Apply(EditRequest request, bool confirmed, Func<EditTarget> readCurrent, Action<T> write)
        {
            T value;
            lock (gate)
            {
                if (request == null || request != current || !ready) return ApplyResult.NotAvailable;
                if (warned && !confirmed) return ApplyResult.NeedsConfirmation;
                value = proposal;
                current = null;
                proposal = default(T);
                ready = warned = false;
            }
            if (!request.Target.Matches(readCurrent())) return ApplyResult.TargetChanged;
            write(value);
            return ApplyResult.Applied;
        }
    }
}
