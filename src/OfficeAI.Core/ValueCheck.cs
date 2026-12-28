using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAI.Core
{
    public sealed class TextSpan
    {
        public TextSpan(int start, int length) { Start = start; Length = length; }
        public int Start { get; private set; }
        public int Length { get; private set; }
    }

    /// <summary>
    /// 원문과 제안의 숫자, 날짜, 단위를 비교한다. 애매하면 경고하는 쪽을 택한다.
    /// 값의 순서가 서로 바뀐 경우, '삼십칠'처럼 한글로 쓴 큰 수, 목록에 없는 한글 단위의 변경은 찾지 못한다.
    /// </summary>
    public sealed class ValueCheck
    {
        const string Counters = "개소|개사|개월|개|시간|차례|대|건|명|번|곳|장|가지|달|주";
        const string KoreanUnits =
            "퍼센트포인트|퍼센트|페이지|개소|개사|개월|개년|시간|분기|차례|호기|단계|라인|세트|박스|가지|달러|유로|" +
            "년|월|일|주|분|초|대|건|개|명|인|원|엔|회|차|번|배|도|호|층|장|쪽|매|권|부|곳|종|톤|평|점|위|식|항|달";
        // 띄어 쓴 영문은 일반 단어일 수 있어 아는 단위만 인정한다. 붙여 쓴 영문은 모두 단위로 본다.
        const string SpacedUnits =
            "ppm|ppb|sccm|kWh|MWh|kW|MW|mW|W|kV|mV|V|mA|A|kHz|MHz|GHz|Hz|kPa|MPa|Pa|Torr|mTorr|bar|" +
            "kg|mg|g|t|km|cm|mm|nm|um|μm|m|mL|ml|L|ms|s|min|h|KB|MB|GB|TB|rpm|dB|EA|ea|USD|KRW";

        static readonly string[] Native = { "한", "두", "세", "네", "다섯", "여섯", "일곱", "여덟", "아홉", "열" };

        static readonly Regex Pattern = new Regex(
            @"(?<!\d)(?<y>\d{4})\s*(?:[-./]|년)\s*(?<m>0?[1-9]|1[0-2])\s*(?:[-./]|월)\s*(?<d>0?[1-9]|[12]\d|3[01])(?!\d)\s*일?" +
            @"|(?<!\d)(?<y>\d{4})년\s*(?<m>0?[1-9]|1[0-2])월" +
            @"|(?<!\d)(?<m>0?[1-9]|1[0-2])월\s*(?<d>0?[1-9]|[12]\d|3[01])일" +
            @"|(?:(?<ap>오전|오후)\s*)?(?<!\d)(?<h>[01]?\d|2[0-4])(?::(?<min>[0-5]\d)(?!\d)|시(?!간)(?:\s*(?<min>[0-5]?\d)분)?)" +
            // LOT-12, A320처럼 숫자가 든 이름은 통째로 비교한다.
            @"|(?<![A-Za-z0-9])(?<id>[A-Za-z][A-Za-z_-]*\d[A-Za-z0-9_-]*)" +
            @"|(?<sign>영하\s*|(?<![\w)\]])[-−])?(?<n>\d{1,3}(?:,\d{3})+(?:\.\d+)?(?![\d,])|\d+(?:\.\d+)*)(?<scale>[십백천만억조]*)" +
            @"(?:(?<u>%p|%|‰|°[CF]?|[A-Za-zμΩ]+(?:[23](?!\d))?)" +
            @"|\s?(?<u>" + KoreanUnits + @"|%p|%|°[CF]|(?:" + SpacedUnits + @")(?:[23](?!\d))?(?![A-Za-z])))?" +
            // km/h, 원/kg, 건/일처럼 나누는 단위
            @"(?<per>/(?:[A-Za-z]+(?:[23](?!\d))?|" + KoreanUnits + "))?" +
            @"|(?<![가-힣])(?<k>한|두|세|네|다섯|여섯|일곱|여덟|아홉|열)\s?(?<u>" + Counters + ")",
            RegexOptions.CultureInvariant);

        ValueCheck(List<Value> before, List<Value> after)
        {
            var missing = Subtract(before, after);
            var added = Subtract(after, before);
            Missing = Texts(missing);
            Added = Texts(added);
            MissingSpans = Spans(before, missing);
            AddedSpans = Spans(after, added);
        }

        /// <summary>원문에 있으나 제안에서 빠지거나 달라진 값</summary>
        public IReadOnlyList<string> Missing { get; private set; }
        /// <summary>원문에 없으나 제안에 새로 생긴 값</summary>
        public IReadOnlyList<string> Added { get; private set; }
        /// <summary>원문에서 Missing 값이 있는 자리. 같은 값이 여러 번 나오면 모두 담는다.</summary>
        public IReadOnlyList<TextSpan> MissingSpans { get; private set; }
        /// <summary>제안에서 Added 값이 있는 자리. 같은 값이 여러 번 나오면 모두 담는다.</summary>
        public IReadOnlyList<TextSpan> AddedSpans { get; private set; }
        public bool HasChanges { get { return Missing.Count > 0 || Added.Count > 0; } }

        public static ValueCheck Compare(string original, string proposal) { return new ValueCheck(Extract(original), Extract(proposal)); }

        sealed class Value
        {
            internal string Key, Text;
            internal TextSpan Span;
        }

        static List<Value> Extract(string text)
        {
            text = text ?? "";
            // 전각 숫자, ㎏, ℃, ㎡ 같은 문자를 일반 표기로 맞춘다. 글자마다 원래 자리를 기억한다.
            var normal = new StringBuilder();
            var from = new List<int>();
            var to = new List<int>();
            for (int start = 0; start < text.Length;)
            {
                int end = start + 1;
                while (end < text.Length && Joins(text[end])) end++;
                string part = text.Substring(start, end - start);
                // 짝이 없는 서로게이트가 있으면 Normalize가 예외를 던진다.
                try { part = part.Normalize(NormalizationForm.FormKC); }
                catch (ArgumentException) { }
                normal.Append(part);
                for (int i = 0; i < part.Length; i++) { from.Add(start); to.Add(end); }
                start = end;
            }
            var result = new List<Value>();
            foreach (Match m in Pattern.Matches(normal.ToString()))
            {
                var shown = m.Value.Trim();
                int first = m.Index + m.Value.IndexOf(shown, StringComparison.Ordinal);
                int start = from[first];
                result.Add(new Value { Key = Canonical(m), Text = shown, Span = new TextSpan(start, to[first + shown.Length - 1] - start) });
            }
            return result;
        }

        // 앞 글자와 합쳐지는 문자: 결합 문자, 풀어 쓴 한글의 가운뎃소리와 끝소리, 서로게이트의 뒤쪽
        static bool Joins(char c)
        {
            var kind = char.GetUnicodeCategory(c);
            return char.IsLowSurrogate(c) || (c >= '\u1160' && c <= '\u11FF') ||
                kind == UnicodeCategory.NonSpacingMark || kind == UnicodeCategory.SpacingCombiningMark;
        }

        static string Canonical(Match m)
        {
            if (m.Groups["id"].Success) return m.Value;
            if (m.Groups["m"].Success)
                return "date:" + m.Groups["y"].Value + "-" + Number(m, "m") + "-" + (m.Groups["d"].Success ? Number(m, "d").ToString() : "");
            if (m.Groups["h"].Success)
            {
                int hour = Number(m, "h");
                if (m.Groups["ap"].Value == "오후" && hour < 12) hour += 12;
                if (m.Groups["ap"].Value == "오전" && hour == 12) hour = 0;
                return "time:" + hour + ":" + (m.Groups["min"].Success ? Number(m, "min") : 0);
            }
            var unit = m.Groups["u"].Value.Replace("퍼센트포인트", "%p").Replace("퍼센트", "%");
            if (m.Groups["k"].Success) return (Array.IndexOf(Native, m.Groups["k"].Value) + 1) + unit;
            return (m.Groups["sign"].Success ? "-" : "") + m.Groups["n"].Value.Replace(",", "") + m.Groups["scale"].Value + unit + m.Groups["per"].Value;
        }

        static int Number(Match m, string group) { return int.Parse(m.Groups[group].Value, CultureInfo.InvariantCulture); }

        static List<Value> Subtract(List<Value> from, List<Value> other)
        {
            var left = other.GroupBy(v => v.Key, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.Count(), StringComparer.Ordinal);
            var result = new List<Value>();
            foreach (var value in from)
            {
                int count;
                if (left.TryGetValue(value.Key, out count) && count > 0) left[value.Key] = count - 1;
                else result.Add(value);
            }
            return result;
        }

        static IReadOnlyList<string> Texts(List<Value> values) { return values.Select(v => v.Text).ToList().AsReadOnly(); }

        static IReadOnlyList<TextSpan> Spans(List<Value> all, List<Value> changed)
        {
            var keys = new HashSet<string>(changed.Select(v => v.Key), StringComparer.Ordinal);
            return all.Where(v => keys.Contains(v.Key)).Select(v => v.Span).ToList().AsReadOnly();
        }
    }
}
