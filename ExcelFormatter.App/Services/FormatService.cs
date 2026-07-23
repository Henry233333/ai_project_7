using System.Globalization;
using System.Text.RegularExpressions;
using ExcelFormatter.App.Models;

namespace ExcelFormatter.App.Services;

public class FormatService : IFormatService
{
    public List<FormatResult> FormatColumn(List<string> columnData, FormatRule rule)
    {
        rule.ErrorRowIndices.Clear();
        var results = new List<FormatResult>();

        for (int i = 0; i < columnData.Count; i++)
        {
            var original = columnData[i];
            var result = new FormatResult
            {
                RowIndex = i,
                OriginalValue = original
            };

            try
            {
                // 优先：根据示例自动推断格式
                if (!string.IsNullOrWhiteSpace(rule.Example))
                {
                    result.FormattedValue = FormatByExample(original, rule);
                }
                else
                {
                    result.FormattedValue = rule.FormatType switch
                    {
                        FormatType.Date => FormatDate(original, rule),
                        FormatType.Number => FormatNumber(original, rule),
                        FormatType.Text => FormatText(original, rule),
                        FormatType.Custom => FormatCustom(original, rule),
                        _ => original
                    };
                }
                result.IsSuccess = true;
            }
            catch (Exception ex)
            {
                result.IsSuccess = false;
                result.FormattedValue = original;
                result.ErrorMessage = ex.Message;
                rule.ErrorRowIndices.Add(i);
            }

            results.Add(result);
        }

        return results;
    }

    /// <summary>
    /// 根据示例值自动推断并应用格式模式
    /// </summary>
    private static string FormatByExample(string value, FormatRule rule)
    {
        if (string.IsNullOrWhiteSpace(value)) return value;

        var example = rule.Example!.Trim();

        // 1. MAC 地址检测（含分隔符的 HEX 字符串）
        var macResult = TryFormatMacAddress(value, example);
        if (macResult != null) return macResult;

        // 2. 通用模式匹配（字符类型 + 分隔符）
        var patternResult = TryApplyPattern(value, example);
        if (patternResult != null) return patternResult;

        // 无法匹配任何示例格式 → 标记失败
        throw new FormatException("无法匹配示例格式");
    }

    /// <summary>
    /// MAC 地址格式化：将无分隔符的 HEX 字符串格式化为示例的分隔符格式
    /// </summary>
    private static string? TryFormatMacAddress(string value, string example)
    {
        // 从示例提取纯 HEX 字符和分隔符模式
        var exampleHex = Regex.Replace(example, @"[^0-9A-Fa-f]", "");
        if (exampleHex.Length != 12) return null; // 不是标准 MAC 地址

        // 提取 value 的纯 HEX 字符
        var valueHex = Regex.Replace(value, @"[^0-9A-Fa-f]", "");
        if (valueHex.Length != 12) return null;

        // 统一大写
        valueHex = valueHex.ToUpperInvariant();

        // 如果 value 已经和 example 格式一致，不再重复转换
        if (string.Equals(value.Trim(), example, StringComparison.OrdinalIgnoreCase))
            return value.Trim();

        // 检测 example 的分隔符模式
        var separator = "";
        var exampleClean = Regex.Replace(example, @"[0-9A-Fa-f]", "");
        if (exampleClean.Length > 0)
        {
            // 提取第一个非 HEX 字符作为分隔符
            separator = exampleClean[0].ToString();

            // 构建格式化结果: XX-XX-XX-XX-XX-XX
            return string.Join(separator, Enumerable.Range(0, 6)
                .Select(i => valueHex.Substring(i * 2, 2)));
        }

        // 无分隔符，直接返回纯 HEX
        return valueHex;
    }

    /// <summary>
    /// 通用文本模式匹配：示例是某种结构化文本，尝试对 value 应用相同结构
    /// </summary>
    private static string? TryApplyPattern(string value, string example)
    {
        // 检测示例中的字符类型模式
        // 例如：如果示例包含分隔符且 value 是纯字母数字，尝试插入相同分隔符
        var exampleParts = Regex.Split(example, @"([^a-zA-Z0-9\u4e00-\u9fff]+)");
        var separators = exampleParts.Where((_, i) => i % 2 == 1).ToList();

        if (separators.Count == 0) return null;

        // 提取 value 的纯字母数字部分
        var valueClean = Regex.Replace(value, @"[^a-zA-Z0-9]", "");

        // 提取 example 的纯字母数字部分
        var exampleClean = Regex.Replace(example, @"[^a-zA-Z0-9]", "");

        // 如果长度不匹配，无法应用模式
        if (valueClean.Length != exampleClean.Length) return null;

        // 按示例的分段长度重新格式化 value
        var segmentLengths = Regex.Split(example, @"[^a-zA-Z0-9]+")
            .Select(s => s.Length)
            .Where(l => l > 0)
            .ToList();

        if (segmentLengths.Count <= 1) return null;

        var result = "";
        var pos = 0;
        for (int i = 0; i < segmentLengths.Count && pos < valueClean.Length; i++)
        {
            if (i > 0 && i - 1 < separators.Count)
                result += separators[i - 1];

            var len = Math.Min(segmentLengths[i], valueClean.Length - pos);
            result += valueClean.Substring(pos, len);
            pos += len;
        }

        // 如果还有剩余字符，追加
        if (pos < valueClean.Length)
            result += valueClean[pos..];

        return result;
    }

    private static string FormatDate(string value, FormatRule rule)
    {
        if (string.IsNullOrWhiteSpace(value)) return value;

        // 如果提供了示例，用示例推断源格式
        DateTime date;
        if (!string.IsNullOrWhiteSpace(rule.Example))
        {
            date = ParseDateWithExample(value, rule.Example);
        }
        else
        {
            date = ParseDateAuto(value);
        }

        return date.ToString(rule.TargetFormat, CultureInfo.InvariantCulture);
    }

    private static DateTime ParseDateAuto(string value)
    {
        // 尝试常见格式
        string[] formats =
        {
            "yyyy-MM-dd", "yyyy/MM/dd", "yyyy.MM.dd",
            "dd/MM/yyyy", "MM/dd/yyyy",
            "yyyyMMdd", "dd-MM-yyyy", "MM-dd-yyyy",
            "yyyy年MM月dd日", "yyyy/M/d", "yyyy-M-d"
        };

        if (DateTime.TryParseExact(value.Trim(), formats,
            CultureInfo.InvariantCulture, DateTimeStyles.None, out var result))
            return result;

        if (DateTime.TryParse(value.Trim(), out result))
            return result;

        throw new FormatException($"无法解析日期值: {value}");
    }

    private static DateTime ParseDateWithExample(string value, string example)
    {
        // 从示例推断源日期格式
        var exampleFormat = InferDateFormat(example);
        if (exampleFormat != null &&
            DateTime.TryParseExact(value.Trim(), exampleFormat,
                CultureInfo.InvariantCulture, DateTimeStyles.None, out var result))
            return result;

        return ParseDateAuto(value);
    }

    private static string? InferDateFormat(string example)
    {
        var patterns = new Dictionary<string, string>
        {
            { @"^\d{4}-\d{2}-\d{2}$", "yyyy-MM-dd" },
            { @"^\d{4}/\d{2}/\d{2}$", "yyyy/MM/dd" },
            { @"^\d{4}\.\d{2}\.\d{2}$", "yyyy.MM.dd" },
            { @"^\d{2}/\d{2}/\d{4}$", "dd/MM/yyyy" },
            { @"^\d{2}-\d{2}-\d{4}$", "dd-MM-yyyy" },
            { @"^\d{8}$", "yyyyMMdd" },
            { @"^\d{4}年\d{1,2}月\d{1,2}日$", "yyyy年MM月dd日" },
            { @"^\d{4}-\d{1,2}-\d{1,2}$", "yyyy-M-d" },
            { @"^\d{4}/\d{1,2}/\d{1,2}$", "yyyy/M/d" },
            { @"^\d{1,2}/\d{1,2}/\d{4}$", "M/d/yyyy" },
        };

        foreach (var kvp in patterns)
        {
            if (Regex.IsMatch(example.Trim(), kvp.Key))
                return kvp.Value;
        }
        return null;
    }

    private static string FormatNumber(string value, FormatRule rule)
    {
        if (string.IsNullOrWhiteSpace(value)) return value;

        // 清理千分位等
        var cleaned = value.Trim().Replace(",", "").Replace("，", "").Replace("%", "");

        if (!decimal.TryParse(cleaned, NumberStyles.Any, CultureInfo.InvariantCulture, out var number))
            throw new FormatException($"无法解析数字值: {value}");

        if (rule.TargetFormat.StartsWith("P") || rule.TargetFormat.StartsWith("p"))
            number /= 100;

        return number.ToString(rule.TargetFormat, CultureInfo.InvariantCulture);
    }

    private static string FormatText(string value, FormatRule rule)
    {
        if (string.IsNullOrWhiteSpace(value)) return value;

        var format = rule.TargetFormat.Trim().ToLowerInvariant();
        return format switch
        {
            "大写" or "uppercase" or "upper" => value.ToUpperInvariant(),
            "小写" or "lowercase" or "lower" => value.ToLowerInvariant(),
            "去空格" or "trim" => value.Trim(),
            "去所有空格" or "remove spaces" => value.Replace(" ", ""),
            _ => ApplyTextFormat(value, rule.TargetFormat)
        };
    }

    private static string ApplyTextFormat(string value, string format)
    {
        // 支持 prefix:suffix 格式: "前缀:CN-" → 添加前缀
        if (format.StartsWith("前缀:") || format.StartsWith("prefix:"))
        {
            var prefix = format[(format.IndexOf(':') + 1)..];
            return prefix + value;
        }
        // 支持 suffix:xxx 格式
        if (format.StartsWith("后缀:") || format.StartsWith("suffix:"))
        {
            var suffix = format[(format.IndexOf(':') + 1)..];
            return value + suffix;
        }
        // 支持 replace:old→new 格式
        if (format.StartsWith("替换:") || format.StartsWith("replace:"))
        {
            var parts = format[(format.IndexOf(':') + 1)..].Split("→");
            if (parts.Length == 2)
                return value.Replace(parts[0], parts[1]);
        }
        return value;
    }

    private static string FormatCustom(string value, FormatRule rule)
    {
        if (string.IsNullOrWhiteSpace(value)) return value;

        // 自定义正则替换
        if (!string.IsNullOrWhiteSpace(rule.RegexPattern) &&
            !string.IsNullOrWhiteSpace(rule.TargetFormat))
        {
            return Regex.Replace(value, rule.RegexPattern, rule.TargetFormat);
        }

        // 尝试作为标准格式字符串
        if (DateTime.TryParse(value, out var date))
            return date.ToString(rule.TargetFormat);

        if (decimal.TryParse(value, NumberStyles.Any, CultureInfo.InvariantCulture, out var number))
            return number.ToString(rule.TargetFormat);

        return value;
    }
}
