using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace OfficeAI.Core
{
    /// <summary>
    /// Excel 선택 영역의 첫 행 서식 명령. examples/excel-format.schema.json과 같은 형식만 받는다.
    /// 허용한 항목 외에 하나라도 더 있으면 명령 전체를 거부한다.
    /// </summary>
    public sealed class FormatCellsCommand
    {
        static readonly Regex Color = new Regex(@"\A#[0-9A-Fa-f]{6}\z", RegexOptions.CultureInvariant);

        FormatCellsCommand() { }

        /// <summary>지정하지 않은 속성은 null이며 바꾸지 않는다.</summary>
        public string Background { get; private set; }
        public string FontColor { get; private set; }
        public bool? Bold { get; private set; }

        /// <summary>모델 답변에서 명령을 읽는다. 코드 블록이나 설명문은 떼어 내고 나머지를 엄격하게 검사한다.</summary>
        public static bool TryParse(string reply, out FormatCellsCommand command)
        {
            command = null;
            if (reply == null) return false;
            int start = reply.IndexOf('{'), end = reply.LastIndexOf('}');
            if (start < 0 || end < start) return false;

            XElement root;
            try
            {
                var bytes = Encoding.UTF8.GetBytes(reply.Substring(start, end - start + 1));
                using (var reader = JsonReaderWriterFactory.CreateJsonReader(bytes, XmlDictionaryReaderQuotas.Max))
                    root = XDocument.Load(reader).Root;
            }
            catch (Exception) { return false; }

            var top = Members(root);
            XElement actions;
            if (top == null || top.Count != 1 || !top.TryGetValue("actions", out actions) || !IsType(actions, "array")) return false;
            var items = actions.Elements().ToList();
            if (items.Count != 1) return false;
            var fields = Members(items[0]);
            if (fields == null || !IsText(fields, "action", "format_cells") || !IsText(fields, "target", "selection.first_row")) return false;
            fields.Remove("action");
            fields.Remove("target");
            if (fields.Count == 0) return false;

            var result = new FormatCellsCommand();
            foreach (var field in fields)
            {
                var value = field.Value;
                if (field.Key == "background" && IsColor(value)) result.Background = value.Value;
                else if (field.Key == "font_color" && IsColor(value)) result.FontColor = value.Value;
                else if (field.Key == "bold" && IsType(value, "boolean") && (value.Value == "true" || value.Value == "false"))
                    result.Bold = value.Value == "true";
                else return false;
            }
            command = result;
            return true;
        }

        // 이름이 겹치거나 형식 정보 외의 속성(__type 등)이 있으면 null이다.
        static Dictionary<string, XElement> Members(XElement element)
        {
            if (!IsType(element, "object")) return null;
            var result = new Dictionary<string, XElement>(StringComparer.Ordinal);
            foreach (var child in element.Elements())
            {
                if (child.Name.NamespaceName != "" || result.ContainsKey(child.Name.LocalName)) return null;
                result.Add(child.Name.LocalName, child);
            }
            return result;
        }

        static bool IsType(XElement element, string type) { return element.Attributes().Count() == 1 && (string)element.Attribute("type") == type; }

        static bool IsText(Dictionary<string, XElement> fields, string name, string expected)
        {
            XElement value;
            return fields.TryGetValue(name, out value) && IsType(value, "string") && value.Value == expected;
        }

        static bool IsColor(XElement value) { return IsType(value, "string") && Color.IsMatch(value.Value); }
    }
}
