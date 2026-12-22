using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAI.Core
{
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

        ValueCheck(IReadOnlyList<string> missing, IReadOnlyList<string> added)
        {
            Missing = missing;
            Added = added;
        }

        /// <summary>원문에 있으나 제안에서 빠지거나 달라진 값</summary>
        public IReadOnlyList<string> Missing { get; }
        /// <summary>원문에 없으나 제안에 새로 생긴 값</summary>
        public IReadOnlyList<string> Added { get; }
        public bool HasChanges => Missing.Count > 0 || Added.Count > 0;

        public static ValueCheck Compare(string original, string proposal)
        {
            var before = Extract(original);
            var after = Extract(proposal);
            return new ValueCheck(Subtract(before, after), Subtract(after, before));
        }

        // 비교용 값(Key)과 화면에 보여 줄 표기(Value)
        static List<KeyValuePair<string, string>> Extract(string text)
        {
            var result = new List<KeyValuePair<string, string>>();
            // 전각 숫자, ㎏, ℃, ㎡ 같은 문자를 일반 표기로 맞춘다.
            var normal = (text ?? "").Normalize(NormalizationForm.FormKC);
            foreach (Match m in Pattern.Matches(normal))
                result.Add(new KeyValuePair<string, string>(Canonical(m), m.Value.Trim()));
            return result;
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

        static int Number(Match m, string group) => int.Parse(m.Groups[group].Value, System.Globalization.CultureInfo.InvariantCulture);

        static IReadOnlyList<string> Subtract(List<KeyValuePair<string, string>> from, List<KeyValuePair<string, string>> other)
        {
            var left = other.GroupBy(v => v.Key, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.Count(), StringComparer.Ordinal);
            var result = new List<string>();
            foreach (var value in from)
            {
                int count;
                if (left.TryGetValue(value.Key, out count) && count > 0) left[value.Key] = count - 1;
                else result.Add(value.Value);
            }
            return result.AsReadOnly();
        }
    }
}
