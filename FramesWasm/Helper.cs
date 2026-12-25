using FramesWasm.Models;
using Microsoft.AspNetCore.Components.Forms;
using System.Globalization;

namespace FramesWasm;

public static class Helper
{
    public static IEnumerable<DropdownDto> GetMonths()
    {
        // MonthNames always has 13 entries; the last is empty for 12-month calendars.
        return CultureInfo.CurrentCulture.DateTimeFormat.MonthNames
            .Take(12)
            .Select((x, i) => new DropdownDto { Value = i + 1, Text = x });
    }

    public static IEnumerable<DropdownDto> GetYears()
    {
        var yr = DateTime.Now.Year;
        var years = Enumerable.Range(yr - 5, 10);
        return years.Select(x => new DropdownDto { Value = x, Text = x.ToString() });
    }

    public static async Task<string?> ReadFileAsString(IBrowserFile file)
    {
        if (!Path.GetExtension(file.Name).Equals(".txt", StringComparison.OrdinalIgnoreCase))
            return null;

        await using var stream = file.OpenReadStream(maxAllowedSize: 5 * 1024 * 1024);
        using var reader = new StreamReader(stream);

        var fileContents = await reader.ReadToEndAsync();
        return fileContents;
    }

    /// <summary>
    /// Parses "dd/MM/yyyy - amount" lines, adding together payments made on the same date.
    /// </summary>
    /// <exception cref="FormatException">A line is not a valid payment.</exception>
    public static Dictionary<DateOnly, decimal> ParsePayments(string contents)
    {
        Dictionary<DateOnly, decimal> payments = [];
        var lines = contents.Split(["\r\n", "\n", "\r"], StringSplitOptions.None);

        for (var i = 0; i < lines.Length; i++)
        {
            if (string.IsNullOrWhiteSpace(lines[i]))
                continue;

            var parts = lines[i].Split(" - ", StringSplitOptions.RemoveEmptyEntries);

            if (parts.Length < 2
                || !DateOnly.TryParseExact(parts[0].Trim(), "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out var date)
                || !decimal.TryParse(parts[1], out var amount))
                throw new FormatException($"Line {i + 1} is not valid. Expected: dd/MM/yyyy - amount");

            payments[date] = payments.GetValueOrDefault(date) + amount;
        }

        return payments;
    }

    public static int GetNoOfDays(int year, int month)
    {
        var noOfDays = DateTime.DaysInMonth(year, month);
        return noOfDays;
    }

    public static string GetExcelTemplateName(int days) => days switch
    {
        28 => "28.xlsx",
        29 => "29.xlsx",
        30 => "30.xlsx",
        31 => "31.xlsx",
        _ => throw new InvalidDataException("Invalid no of days")
    };
}