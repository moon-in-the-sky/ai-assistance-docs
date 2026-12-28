using System;
using System.Linq;
using System.Text;
using OfficeAI.Core;
using OfficeAI.UI;

namespace OfficeAI.WordAddIn
{
    /// <summary>
    /// Word 창 하나의 선택 영역을 읽고 바꾼다. Word의 UI 스레드에서만 사용한다.
    /// 개발 도구 없이 빌드하려고 Office 형식 라이브러리를 참조하지 않고 dynamic으로 호출한다. 숫자는 Word 상수의 값이다.
    /// </summary>
    sealed class WordDocumentHost : IDocumentHost
    {
        internal const int MaxLength = 4000;
        const int NoSelection = 0, Cursor = 1, Normal = 2; // WdSelectionType
        const int MainText = 1, NoProtection = -1, Character = 1; // WdStoryType, WdProtectionType, WdUnits
        const int Forward = 1073741823, Backward = -1073741823, Mixed = 9999999; // WdConstants
        const string Spaces = " \t\u00A0\u3000";

        readonly dynamic window;
        readonly string windowId;
        // 마지막으로 읽은 범위. Word가 위치를 따라가므로 다른 곳을 고쳐도 같은 글을 가리킨다.
        dynamic range;
        int number;
        string lastPosition;

        internal WordDocumentHost(dynamic window, int hwnd)
        {
            this.window = window;
            windowId = hwnd.ToString();
        }

        public event EventHandler SelectionChanged;

        /// <summary>작업창이 보이는 동안 주기적으로 호출한다. 선택 위치가 바뀌었으면 알린다.</summary>
        internal void Poll()
        {
            string position;
            try
            {
                var selection = window.Selection;
                position = selection.Type + ":" + selection.StoryType + ":" + selection.Start + ":" + selection.End;
            }
            catch (Exception) { return; } // 대화 상자가 떠 있으면 답하지 않는다. 다음에 다시 확인한다.
            if (position == lastPosition) return;
            lastPosition = position;
            var changed = SelectionChanged;
            if (changed != null) changed(this, EventArgs.Empty);
        }

        public DocumentSelection ReadSelection()
        {
            range = null;
            var selection = window.Selection;
            int type = selection == null ? NoSelection : (int)selection.Type;
            if (type == NoSelection || type == Cursor) return null;
            if (type != Normal)
                return DocumentSelection.Unsupported("글자만 선택하세요. 표의 칸 전체, 그림, 도형은 아직 고칠 수 없습니다.");

            var found = selection.Range.Duplicate;
            if (found.End - found.Start > MaxLength)
                return DocumentSelection.Unsupported("한 번에 " + MaxLength + "자까지 고칠 수 있습니다. 더 짧게 선택하세요.");
            // 문단 끝 표시, 표의 칸 끝 표시와 앞뒤 공백은 보내지도 바꾸지도 않는다.
            for (int i = 0; i < 2 && EndsWithMark((string)found.Text); i++) found.MoveEnd(Character, -1);
            found.MoveStartWhile(Spaces, Forward);
            found.MoveEndWhile(Spaces, Backward);
            string text = found.End > found.Start ? found.Text : null;
            if (string.IsNullOrWhiteSpace(text)) return null;
            if ((int)found.StoryType != MainText)
                return DocumentSelection.Unsupported("본문에서 선택하세요. 머리글, 각주, 글상자는 아직 고칠 수 없습니다.");
            if (text.IndexOfAny(new[] { '\r', '\a' }) >= 0)
                return DocumentSelection.Unsupported("한 번에 한 문단만 선택하세요.");

            range = found;
            number++;
            return new DocumentSelection(Target(text), "선택한 글 " + text.Length + "자", (string)BlockedReason(found, text));
        }

        public EditTarget ReadCurrent(EditTarget target)
        {
            if (range == null || target.Location != number.ToString()) return null;
            try
            {
                // 요청한 뒤 변경 추적이나 편집 제한이 켜졌으면 바꾸지 않는다.
                string text = range.Text ?? "";
                return (string)BlockedReason(range, text) == null ? Target(text) : null;
            }
            catch (Exception) { return null; } // 문서를 닫았거나 읽을 수 없으면 바꾸지 않는다.
        }

        public void Replace(EditTarget target, string text)
        {
            var undo = range.Application.UndoRecord;
            undo.StartCustomRecord("AI 문장 교체");
            try { range.Text = ToWord(text); }
            finally { undo.EndCustomRecord(); }
        }

        EditTarget Target(string text)
        {
            return new EditTarget("word", windowId, number.ToString(), text.Replace('\v', '\n'));
        }

        static bool EndsWithMark(string text)
        {
            return !string.IsNullOrEmpty(text) && (text[text.Length - 1] == '\r' || text[text.Length - 1] == '\a');
        }

        /// <summary>줄바꿈은 문단을 나누지 않는 줄바꿈으로 바꾸고 Word가 특수 문자로 해석하는 제어 문자는 뺀다.</summary>
        internal static string ToWord(string text)
        {
            var result = new StringBuilder();
            foreach (var c in text.Replace("\r\n", "\n").Replace('\r', '\n'))
                if (c == '\n') result.Append('\v');
                else if (c == '\t' || !char.IsControl(c)) result.Append(c);
            return result.ToString();
        }

        /// <summary>바꾸면 서식이나 연결된 내용을 잃을 수 있는 경우의 안내. 문제가 없으면 null</summary>
        static string BlockedReason(dynamic range, string text)
        {
            var document = range.Document;
            if (document.ReadOnly || document.Final) return "읽기 전용 문서라 복사만 할 수 있습니다.";
            if ((int)document.ProtectionType != NoProtection) return "편집이 제한된 문서라 복사만 할 수 있습니다.";
            if (document.TrackRevisions || range.Revisions.Count > 0) return "변경 내용 추적을 쓰는 글이라 복사만 할 수 있습니다.";
            // 필드 코드나 숨은 글자가 있으면 화면의 글자 수와 범위의 길이가 다르다.
            if (range.End - range.Start != text.Length || text.Any(c => c < ' ' && c != '\t' && c != '\v') ||
                range.Fields.Count > 0 || range.Footnotes.Count > 0 || range.Endnotes.Count > 0 || range.Comments.Count > 0 ||
                range.InlineShapes.Count > 0 || range.Bookmarks.Count > 0 || range.ContentControls.Count > 0 || range.ParentContentControl != null ||
                IsInsideField(document, range))
                return "링크, 각주, 메모, 그림 같은 요소가 들어 있어 복사만 할 수 있습니다.";
            return HasMixedFormat(range) ? "한 문장에 여러 서식이 섞여 있어 복사만 할 수 있습니다." : null;
        }

        /// <summary>
        /// 날짜, 상호 참조처럼 Word가 만든 글의 일부만 선택하면 range.Fields에 나오지 않는다.
        /// 문서 처음부터 선택 위치까지 열린 필드(19)와 닫힌 필드(21)의 수를 비교한다.
        /// </summary>
        static bool IsInsideField(dynamic document, dynamic range)
        {
            if (document.Fields.Count == 0) return false;
            var before = document.Range(0, range.Start);
            before.TextRetrievalMode.IncludeFieldCodes = true;
            string text = before.Text ?? "";
            return text.Count(c => c == '\u0013') > text.Count(c => c == '\u0015');
        }

        static bool HasMixedFormat(dynamic range)
        {
            var font = range.Font;
            // Font.Name은 한글과 숫자의 글꼴이 다르면 비어 있으므로 문자 종류별 글꼴을 본다.
            return string.IsNullOrEmpty((string)font.NameFarEast) || string.IsNullOrEmpty((string)font.NameAscii) || string.IsNullOrEmpty((string)font.NameOther) ||
                (float)font.Size == Mixed || (float)font.Spacing == Mixed ||
                new int[]
                {
                    font.Bold, font.Italic, font.StrikeThrough, font.DoubleStrikeThrough, font.Subscript, font.Superscript,
                    font.SmallCaps, font.AllCaps, font.Hidden, font.Position, font.Scaling,
                    (int)font.Color, (int)font.Underline, (int)range.HighlightColorIndex
                }.Contains(Mixed);
        }
    }
}
