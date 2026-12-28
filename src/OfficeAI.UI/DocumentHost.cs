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

        /// <summary>글을 선택했지만 이 도구가 다룰 수 없는 경우</summary>
        public static DocumentSelection Unsupported(string reason) { return new DocumentSelection(null, "고칠 수 없는 선택입니다", reason); }

        /// <summary>다룰 수 없는 선택이면 null</summary>
        public EditTarget Target { get; private set; }
        /// <summary>예: 선택한 문단 1개, 82자</summary>
        public string Description { get; private set; }
        /// <summary>혼합 서식, 읽기 전용처럼 교체할 수 없는 이유. Target이 있으면 결과를 복사할 수는 있다.</summary>
        public string BlockedReason { get; private set; }
    }

    /// <summary>작업창이 문서에 접근하는 통로. 모든 호출은 앱의 UI 스레드에서 이뤄진다.</summary>
    public interface IDocumentHost
    {
        event EventHandler SelectionChanged;
        /// <summary>선택한 내용이 없으면 null</summary>
        DocumentSelection ReadSelection();
        /// <summary>요청할 때 기록한 위치를 지금 다시 읽는다. 찾을 수 없으면 null</summary>
        EditTarget ReadCurrent(EditTarget target);
        void Replace(EditTarget target, string text);
    }
}
