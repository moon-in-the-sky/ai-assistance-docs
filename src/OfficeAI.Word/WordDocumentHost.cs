using System;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using OfficeAI.Core;
using OfficeAI.UI;
using Word = Microsoft.Office.Interop.Word;

namespace OfficeAI.WordAddIn
{
    /// <summary>Word 창 하나의 선택 영역을 읽고 바꾼다. Word의 UI 스레드에서만 사용한다.</summary>
    sealed class WordDocumentHost : IDocumentHost
    {
        internal const int MaxLength = 4000;
        const int Mixed = (int)Word.WdConstants.wdUndefined;
        const string Spaces = " \t\u00A0\u3000";

        readonly Word.Window window;
        readonly string windowId;
        // 마지막으로 읽은 범위. Word가 위치를 따라가므로 다른 곳을 고쳐도 같은 글을 가리킨다.
        Word.Range range;
        int number;

        internal WordDocumentHost(Word.Window window)
        {
            this.window = window;
            windowId = window.Hwnd.ToString();
        }

        public event EventHandler SelectionChanged;
        internal void NotifySelectionChanged() => SelectionChanged?.Invoke(this, EventArgs.Empty);

        public DocumentSelection ReadSelection()
        {
            range = null;
            var selection = window.Selection;
            if (selection == null || selection.Type == Word.WdSelectionType.wdNoSelection || selection.Type == Word.WdSelectionType.wdSelectionIP) return null;
            if (selection.Type != Word.WdSelectionType.wdSelectionNormal)
                return DocumentSelection.Unsupported("글자만 선택하세요. 표의 칸 전체, 그림, 도형은 아직 고칠 수 없습니다.");

            var found = selection.Range.Duplicate;
            if (found.End - found.Start > MaxLength)
                return DocumentSelection.Unsupported("한 번에 " + MaxLength + "자까지 고칠 수 있습니다. 더 짧게 선택하세요.");
            // 문단 끝 표시, 표의 칸 끝 표시와 앞뒤 공백은 보내지도 바꾸지도 않는다.
            for (int i = 0; i < 2 && EndsWithMark(found.Text); i++) found.MoveEnd(Word.WdUnits.wdCharacter, -1);
            found.MoveStartWhile(Spaces, Word.WdConstants.wdForward);
            found.MoveEndWhile(Spaces, Word.WdConstants.wdBackward);
            var text = found.End > found.Start ? found.Text : null;
            if (string.IsNullOrWhiteSpace(text)) return null;
            if (found.StoryType != Word.WdStoryType.wdMainTextStory)
                return DocumentSelection.Unsupported("본문에서 선택하세요. 머리글, 각주, 글상자는 아직 고칠 수 없습니다.");
            if (text.IndexOfAny(new[] { '\r', '\a' }) >= 0)
                return DocumentSelection.Unsupported("한 번에 한 문단만 선택하세요.");

            range = found;
            number++;
            return new DocumentSelection(Target(text), "선택한 글 " + text.Length + "자", BlockedReason(found, text));
        }

        public EditTarget ReadCurrent(EditTarget target)
        {
            if (range == null || target.Location != number.ToString()) return null;
            try
            {
                // 요청한 뒤 변경 추적이나 편집 제한이 켜졌으면 바꾸지 않는다.
                var text = range.Text ?? "";
                return BlockedReason(range, text) == null ? Target(text) : null;
            }
            catch (COMException) { return null; } // 문서를 닫음
        }

        public void Replace(EditTarget target, string text)
        {
            var undo = range.Application.UndoRecord;
            undo.StartCustomRecord("AI 문장 교체");
            try { range.Text = ToWord(text); }
            finally { undo.EndCustomRecord(); }
        }

        EditTarget Target(string text) => new EditTarget("word", windowId, number.ToString(), text.Replace('\v', '\n'));

        static bool EndsWithMark(string text) => !string.IsNullOrEmpty(text) && (text.EndsWith("\r") || text.EndsWith("\a"));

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
        static string BlockedReason(Word.Range range, string text)
        {
            var document = range.Document;
            if (document.ReadOnly || document.Final) return "읽기 전용 문서라 복사만 할 수 있습니다.";
            if (document.ProtectionType != Word.WdProtectionType.wdNoProtection) return "편집이 제한된 문서라 복사만 할 수 있습니다.";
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
        static bool IsInsideField(Word.Document document, Word.Range range)
        {
            if (document.Fields.Count == 0) return false;
            var before = document.Range(0, range.Start);
            before.TextRetrievalMode.IncludeFieldCodes = true;
            var text = before.Text ?? "";
            return text.Count(c => c == '\u0013') > text.Count(c => c == '\u0015');
        }

        static bool HasMixedFormat(Word.Range range)
        {
            var font = range.Font;
            // Font.Name은 한글과 숫자의 글꼴이 다르면 비어 있으므로 문자 종류별 글꼴을 본다.
            return string.IsNullOrEmpty(font.NameFarEast) || string.IsNullOrEmpty(font.NameAscii) || string.IsNullOrEmpty(font.NameOther) ||
                font.Size == Mixed || font.Spacing == Mixed ||
                new[]
                {
                    font.Bold, font.Italic, font.StrikeThrough, font.DoubleStrikeThrough, font.Subscript, font.Superscript,
                    font.SmallCaps, font.AllCaps, font.Hidden, font.Position, font.Scaling,
                    (int)font.Color, (int)font.Underline, (int)range.HighlightColorIndex
                }.Contains(Mixed);
        }
    }
}
