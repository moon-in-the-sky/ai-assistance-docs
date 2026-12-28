using System;
using System.Windows.Controls;
using OfficeAI.Core;
using OfficeAI.UI;

namespace OfficeAI.Demo
{
    /// <summary>Word 대신 글상자를 문서로 쓴다. 위치와 원문을 다시 확인하는 방식은 실제 연동과 같다.</summary>
    sealed class TextBoxHost : IDocumentHost
    {
        readonly TextBox box;

        internal TextBoxHost(TextBox box)
        {
            this.box = box;
            box.SelectionChanged += (s, e) =>
            {
                var changed = SelectionChanged;
                if (changed != null) changed(this, EventArgs.Empty);
            };
        }

        public event EventHandler SelectionChanged;

        public DocumentSelection ReadSelection()
        {
            var text = box.SelectedText;
            if (string.IsNullOrWhiteSpace(text)) return null;
            return new DocumentSelection(Target(box.SelectionStart, box.SelectionLength), "선택한 글 " + text.Length + "자");
        }

        public EditTarget ReadCurrent(EditTarget target)
        {
            int start, length;
            Range(target, out start, out length);
            return start + length <= box.Text.Length ? Target(start, length) : null;
        }

        public void Replace(EditTarget target, string text)
        {
            int start, length;
            Range(target, out start, out length);
            box.Select(start, length);
            box.SelectedText = text;
        }

        EditTarget Target(int start, int length) { return new EditTarget("sample", "main", start + "+" + length, box.Text.Substring(start, length)); }

        static void Range(EditTarget target, out int start, out int length)
        {
            var parts = target.Location.Split('+');
            start = int.Parse(parts[0]);
            length = int.Parse(parts[1]);
        }
    }
}
