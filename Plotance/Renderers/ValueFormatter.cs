// SPDX-FileCopyrightText: 2026 Plotance contributors <https://plotance.github.io/>
//
// SPDX-License-Identifier: MIT

using System.Collections;
using System.Globalization;
using System.Numerics;
using System.Text;
using DuckDB.NET.Native;
using Plotance.Models;

namespace Plotance.Renderers;

/// <summary>
/// Formats values of query results as text, in the same format as DuckDB
/// casts them to VARCHAR, regardless of the current culture.
/// </summary>
/// <remarks>
/// <para>
/// Some information is lost when DuckDB.NET converts values to .NET types, so
/// the result may differ from DuckDB in the following cases:
/// </para>
/// <list type="bullet">
///   <item>
///   Fractional seconds of TIMESTAMP_NS are rounded to 100 nanoseconds.
///   </item>
///   <item>
///   TIMESTAMP WITH TIME ZONE values in lists, structs, or maps are shown in
///   UTC without an offset, because the type of the elements is not known.
///   </item>
///   <item>
///   INTERVAL values in lists, structs, or maps are read as TimeSpan, so 24
///   hours are shown as a day.
///   </item>
/// </list>
/// </remarks>
public static class ValueFormatter
{
    /// <summary>
    /// The name of the DuckDB type of TIMESTAMP WITH TIME ZONE columns.
    /// </summary>
    private const string TimestampTzTypeName = "TimestampTz";

    /// <summary>The name of the DuckDB type of STRUCT columns.</summary>
    private const string StructTypeName = "Struct";

    /// <summary>The name of the DuckDB type of MAP columns.</summary>
    private const string MapTypeName = "Map";

    /// <summary>
    /// Characters that make DuckDB quote a string in a list, struct, or map.
    /// </summary>
    private static readonly char[] CharactersToQuote = [
        ',', '\'', '"', '\\', ':', '=', '[', ']', '{', '}', '(', ')'
    ];

    /// <summary>Characters that DuckDB treats as whitespace.</summary>
    private static readonly char[] Whitespaces = [
        ' ', '\t', '\n', '\v', '\f', '\r'
    ];

    /// <summary>Formats a value in a cell of a query result.</summary>
    /// <param name="value">The value to format.</param>
    /// <param name="column">The column of the value.</param>
    /// <param name="timeZone">
    /// The time zone of the DuckDB session, used for values of type TIMESTAMP
    /// WITH TIME ZONE. If null or unknown, UTC is used.
    /// </param>
    /// <returns>The formatted value. Empty for NULL.</returns>
    public static string Format(
        object? value,
        QueryResultColumn column,
        string? timeZone
    ) => (value, column.TypeName) switch
    {
        (DateTime dateTime, TimestampTzTypeName)
            => FormatTimestampTz(dateTime, timeZone),
        (IDictionary dictionary, StructTypeName)
            => FormatStruct(dictionary),
        (IDictionary dictionary, MapTypeName)
            => FormatMap(dictionary),
        _ => Format(value)
    };

    /// <summary>Formats a value of a query result.</summary>
    /// <param name="value">The value to format.</param>
    /// <returns>The formatted value. Empty for NULL.</returns>
    public static string Format(object? value) => value switch
    {
        null or DBNull => "",
        string text => text,
        _ => FormatNonNull(value)
    };

    /// <summary>Formats a non-null value.</summary>
    /// <param name="value">The value to format.</param>
    /// <returns>The formatted value.</returns>
    private static string FormatNonNull(object value) => value switch
    {
        string text => text,
        bool boolean => boolean ? "true" : "false",
        double @double => FormatDouble(@double),
        float single => FormatSingle(single),
        decimal @decimal => @decimal.ToString(CultureInfo.InvariantCulture),
        sbyte or byte or short or ushort or int or uint or long or ulong
            or Int128 or UInt128 or BigInteger
            => Convert.ToString(value, CultureInfo.InvariantCulture) ?? "",
        DateOnly date => FormatDate(date),
        DateTime dateTime => FormatDateTime(dateTime),
        TimeOnly time => FormatTime(time.ToTimeSpan()),
        DateTimeOffset time
            => FormatTime(time.TimeOfDay) + FormatOffset(time.Offset),
        DuckDBInterval interval => FormatInterval(
            interval.Months,
            interval.Days,
            unchecked((long)interval.Micros)
        ),
        TimeSpan timeSpan => FormatInterval(
            0,
            timeSpan.Days,
            (timeSpan - TimeSpan.FromDays(timeSpan.Days)).Ticks
                / TimeSpan.TicksPerMicrosecond
        ),
        Guid guid => guid.ToString("D"),
        byte[] bytes => FormatBlob(bytes),
        // DuckDB.NET returns STRUCT values as Dictionary<string, object> and
        // MAP values as Dictionary<TKey, TValue> with the types of the keys and
        // values.
        Dictionary<string, object?> dictionary => FormatStruct(dictionary),
        IDictionary dictionary => FormatMap(dictionary),
        IEnumerable list => FormatList(list),
        _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? ""
    };

    /// <summary>Formats an element of a list, struct, or map.</summary>
    /// <param name="value">The value to format.</param>
    /// <returns>The formatted value.</returns>
    private static string FormatElement(object? value) => value switch
    {
        null or DBNull => "NULL",
        IDictionary or (IEnumerable and not string and not byte[])
            => FormatNonNull(value),
        _ => QuoteIfNeeded(FormatNonNull(value))
    };

    /// <summary>
    /// Quotes a string in a list, struct, or map in the same way as DuckDB.
    /// </summary>
    /// <param name="text">The string to quote.</param>
    /// <returns>The quoted string, or the string itself.</returns>
    private static string QuoteIfNeeded(string text)
    {
        var needsQuote = text.Length == 0
            || text.Equals("NULL", StringComparison.OrdinalIgnoreCase)
            || Whitespaces.Contains(text[0])
            || Whitespaces.Contains(text[^1])
            || text.IndexOfAny(CharactersToQuote) >= 0;

        return needsQuote ? Quote(text) : text;
    }

    /// <summary>Quotes a string with single quotes.</summary>
    /// <param name="text">The string to quote.</param>
    /// <returns>The quoted string.</returns>
    private static string Quote(string text)
        => "'" + text.Replace("\\", "\\\\").Replace("'", "\\'") + "'";

    /// <summary>Formats a list, for example <c>[1, 2]</c>.</summary>
    private static string FormatList(IEnumerable list)
        => "["
            + string.Join(", ", list.Cast<object?>().Select(FormatElement))
            + "]";

    /// <summary>Formats a struct, for example <c>{'a': 1}</c>.</summary>
    private static string FormatStruct(IDictionary dictionary)
        => "{"
            + string.Join(
                ", ",
                Entries(dictionary)
                    .Select(
                        entry => Quote(FormatNonNull(entry.Key))
                            + ": "
                            + FormatElement(entry.Value)
                    )
            )
            + "}";

    /// <summary>Formats a map, for example <c>{a=1}</c>.</summary>
    private static string FormatMap(IDictionary dictionary)
        => "{"
            + string.Join(
                ", ",
                Entries(dictionary)
                    .Select(
                        entry => FormatElement(entry.Key)
                            + "="
                            + FormatElement(entry.Value)
                    )
            )
            + "}";

    /// <summary>Returns the entries of a dictionary.</summary>
    private static IEnumerable<DictionaryEntry> Entries(IDictionary dictionary)
    {
        var enumerator = dictionary.GetEnumerator();

        while (enumerator.MoveNext())
        {
            yield return enumerator.Entry;
        }
    }

    /// <summary>
    /// Formats a BLOB. Printable ASCII characters except backslash and quotes
    /// are shown as is, and other bytes are shown as <c>\xFF</c>.
    /// </summary>
    private static string FormatBlob(byte[] bytes)
    {
        var builder = new StringBuilder();

        foreach (var b in bytes)
        {
            if (b >= 0x20 && b <= 0x7E && b != '\\' && b != '\'' && b != '"')
            {
                builder.Append((char)b);
            }
            else
            {
                builder.Append(CultureInfo.InvariantCulture, $"\\x{b:X2}");
            }
        }

        return builder.ToString();
    }

    /// <summary>Formats a date, for example <c>2026-03-01</c>.</summary>
    private static string FormatDate(DateOnly date)
        => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

    /// <summary>
    /// Formats a timestamp, for example <c>2026-03-01 13:05:09.123</c>.
    /// </summary>
    private static string FormatDateTime(DateTime dateTime)
        => dateTime.ToString("yyyy-MM-dd ", CultureInfo.InvariantCulture)
            + FormatTime(dateTime.TimeOfDay);

    /// <summary>
    /// Formats a timestamp with time zone in the time zone, for example
    /// <c>2026-03-01 22:05:09+09</c>.
    /// </summary>
    /// <param name="dateTime">The timestamp in UTC.</param>
    /// <param name="timeZone">The name of the time zone.</param>
    private static string FormatTimestampTz(DateTime dateTime, string? timeZone)
    {
        var utc = DateTime.SpecifyKind(dateTime, DateTimeKind.Utc);
        var offset = FindTimeZone(timeZone)?.GetUtcOffset(utc) ?? TimeSpan.Zero;

        return FormatDateTime(
            DateTime.SpecifyKind(utc + offset, DateTimeKind.Unspecified)
        ) + FormatOffset(offset);
    }

    /// <summary>Finds a time zone by its name.</summary>
    /// <param name="timeZone">The name of the time zone.</param>
    /// <returns>The time zone, or null if not found.</returns>
    private static TimeZoneInfo? FindTimeZone(string? timeZone)
    {
        if (timeZone == null)
        {
            return null;
        }

        try
        {
            return TimeZoneInfo.FindSystemTimeZoneById(timeZone);
        }
        catch (Exception e)
            when (e is TimeZoneNotFoundException or InvalidTimeZoneException)
        {
            return null;
        }
    }

    /// <summary>
    /// Formats a time of day, for example <c>13:05:09.5</c>. Fractional
    /// seconds are shown without trailing zeros.
    /// </summary>
    private static string FormatTime(TimeSpan time)
        => time.ToString("hh\\:mm\\:ss", CultureInfo.InvariantCulture)
            + FormatFraction(time.Ticks % TimeSpan.TicksPerSecond);

    /// <summary>
    /// Formats fractional seconds, for example <c>.5</c>. Empty if zero.
    /// </summary>
    /// <param name="ticks">The fractional seconds in ticks.</param>
    private static string FormatFraction(long ticks)
        => ticks == 0
            ? ""
            : "."
                + ticks
                    .ToString("D7", CultureInfo.InvariantCulture)
                    .TrimEnd('0');

    /// <summary>
    /// Formats an offset from UTC, for example <c>+09</c> or <c>-03:30</c>.
    /// </summary>
    private static string FormatOffset(TimeSpan offset)
    {
        var sign = offset < TimeSpan.Zero ? "-" : "+";
        var absolute = offset.Duration();
        var hours = ((int)absolute.TotalHours)
            .ToString("D2", CultureInfo.InvariantCulture);
        var minutes = absolute.Minutes
            .ToString("D2", CultureInfo.InvariantCulture);

        return absolute.Minutes == 0
            ? $"{sign}{hours}"
            : $"{sign}{hours}:{minutes}";
    }

    /// <summary>
    /// Formats an interval, for example
    /// <c>1 year 2 months 3 days 04:05:06.7</c>.
    /// </summary>
    /// <param name="months">The months part of the interval.</param>
    /// <param name="days">The days part of the interval.</param>
    /// <param name="micros">The microseconds part of the interval.</param>
    private static string FormatInterval(int months, int days, long micros)
    {
        var parts = new List<string>();

        void AddPart(long count, string unit)
        {
            if (count != 0)
            {
                parts.Add(
                    count.ToString(CultureInfo.InvariantCulture)
                        + " "
                        + unit
                        + (Math.Abs(count) == 1 ? "" : "s")
                );
            }
        }

        AddPart(months / 12, "year");
        AddPart(months % 12, "month");
        AddPart(days, "day");

        if (micros != 0 || parts.Count == 0)
        {
            var sign = micros < 0 ? "-" : "";
            var absolute = (ulong)Math.Abs((decimal)micros);
            var totalSeconds = absolute / 1_000_000;
            var hours = totalSeconds / 3600;
            var minutes = totalSeconds / 60 % 60;
            var seconds = totalSeconds % 60;
            var fraction = absolute % 1_000_000;

            parts.Add(
                string.Create(
                    CultureInfo.InvariantCulture,
                    $"{sign}{hours:D2}:{minutes:D2}:{seconds:D2}"
                )
                    + FormatFraction(
                        (long)fraction * TimeSpan.TicksPerMicrosecond
                    )
            );
        }

        return string.Join(" ", parts);
    }

    /// <summary>
    /// Formats a double, for example <c>1.5</c>, <c>3.0</c>, or
    /// <c>1e+20</c>.
    /// </summary>
    private static string FormatDouble(double value)
        => FormatFloatingPoint(
            value.ToString("R", CultureInfo.InvariantCulture),
            double.IsNaN(value),
            double.IsInfinity(value),
            double.IsNegative(value)
        );

    /// <summary>Formats a float in the same way as a double.</summary>
    private static string FormatSingle(float value)
        => FormatFloatingPoint(
            value.ToString("R", CultureInfo.InvariantCulture),
            float.IsNaN(value),
            float.IsInfinity(value),
            float.IsNegative(value)
        );

    /// <summary>
    /// Formats a floating-point number in the same way as DuckDB. The shortest
    /// digits that round-trip are shown in fixed-point notation if the decimal
    /// exponent is between -4 and 15, with <c>.0</c> for integral values, and
    /// in scientific notation otherwise.
    /// </summary>
    /// <param name="roundTrip">
    /// The shortest round-trip representation of the number in the invariant
    /// culture, such as <c>-1.2345E-05</c>.
    /// </param>
    /// <param name="isNaN">Whether the number is NaN.</param>
    /// <param name="isInfinity">Whether the number is infinite.</param>
    /// <param name="isNegative">
    /// Whether the number is negative, including negative zero.
    /// </param>
    private static string FormatFloatingPoint(
        string roundTrip,
        bool isNaN,
        bool isInfinity,
        bool isNegative
    )
    {
        if (isNaN)
        {
            return "nan";
        }

        if (isInfinity)
        {
            return isNegative ? "-inf" : "inf";
        }

        var sign = isNegative ? "-" : "";
        var exponentIndex = roundTrip.IndexOfAny(['E', 'e']);
        var mantissa = (
            exponentIndex < 0 ? roundTrip : roundTrip[..exponentIndex]
        ).TrimStart('-');
        var exponent = exponentIndex < 0
            ? 0
            : int.Parse(
                roundTrip[(exponentIndex + 1)..],
                NumberStyles.AllowLeadingSign,
                CultureInfo.InvariantCulture
            );
        var pointIndex = mantissa.IndexOf('.');
        var integerDigitCount = pointIndex < 0 ? mantissa.Length : pointIndex;
        var allDigits = mantissa.Replace(".", "");
        var digits = allDigits.TrimStart('0');

        if (digits.Length == 0)
        {
            return sign + "0.0";
        }

        // The value is 0.<digits> * 10^pointPosition.
        var pointPosition = integerDigitCount
            - (allDigits.Length - digits.Length)
            + exponent;

        digits = digits.TrimEnd('0');

        var decimalExponent = pointPosition - 1;

        if (decimalExponent >= -4 && decimalExponent <= 15)
        {
            if (pointPosition <= 0)
            {
                return sign + "0." + new string('0', -pointPosition) + digits;
            }

            if (pointPosition >= digits.Length)
            {
                return sign
                    + digits
                    + new string('0', pointPosition - digits.Length)
                    + ".0";
            }

            return sign
                + digits[..pointPosition]
                + "."
                + digits[pointPosition..];
        }

        return sign
            + digits[0]
            + (digits.Length > 1 ? "." + digits[1..] : "")
            + "e"
            + (decimalExponent < 0 ? "-" : "+")
            + Math.Abs(decimalExponent)
                .ToString("D2", CultureInfo.InvariantCulture);
    }
}
