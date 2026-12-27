using System;
using OfficeAI.Core;

namespace OfficeAI.UI
{
    /// <summary>지금 선택한 내용. 앱별 연동 코드가 만든다.</summary>
    public sealed class DocumentSelection
    {
        public DocumentSelection(EditTarget target, string description, string blockedReason = null)
        {
            Target = target;
            Description = description;
            BlockedReason = blockedReason;
        }

        public EditTarget Target { get; }
        /// <summary>예: 선택한 문단 1개, 82자</summary>
        public string Description { get; }
        /// <summary>혼합 서식, 읽기 전용처럼 교체할 수 없는 이유. null이면 교체할 수 있다.</summary>
        public string BlockedReason { get; }
    }

    /// <summary>작업창이 문서에 접근하는 통로. 모든 호출은 앱의 UI 스레드에서 이뤄진다.</summary>
    public interface IDocumentHost
    {
        event EventHandler SelectionChanged;
        /// <summary>보낼 수 있는 선택 내용이 없으면 null</summary>
        DocumentSelection ReadSelection();
        /// <summary>요청할 때 기록한 위치를 지금 다시 읽는다. 찾을 수 없으면 null</summary>
        EditTarget ReadCurrent(EditTarget target);
        void Replace(EditTarget target, string text);
    }
}
