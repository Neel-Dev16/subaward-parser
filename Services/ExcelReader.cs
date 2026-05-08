using ClosedXML.Excel;
using SubawardParser.Models;

namespace SubawardParser.Services;

public class ExcelReader
{
    public List<SubawardRecord> ReadSubawards(string folderPath)
    {
        if (!Directory.Exists(folderPath))
        {
            throw new DirectoryNotFoundException($"Could not find spreadsheet folder: {folderPath}");
        }

        var records = new List<SubawardRecord>();
        var files = Directory.GetFiles(folderPath, "*.xlsx").OrderBy(Path.GetFileName);

        foreach (var file in files)
        {
            records.AddRange(ReadSubawardsFromFile(file));
        }

        return records;
    }

    public List<SubawardRecord> ReadSubawardsFromFile(string filePath)
    {
        using var workbook = new XLWorkbook(filePath);
        var records = new List<SubawardRecord>();

        foreach (var worksheet in workbook.Worksheets)
        {
            records.AddRange(ReadSubawardsFromWorksheet(worksheet, Path.GetFileName(filePath)));
        }

        return records;
    }

    private static List<SubawardRecord> ReadSubawardsFromWorksheet(IXLWorksheet worksheet, string fileName)
    {
        var records = new List<SubawardRecord>();
        var sectionStart = FindOtherDirectCostsStartRow(worksheet);

        if (sectionStart is null)
        {
            return records;
        }

        var totalColumns = FindTotalColumns(worksheet, sectionStart.Value);
        var lastRow = worksheet.LastRowUsed()?.RowNumber() ?? sectionStart.Value;

        for (var rowNumber = sectionStart.Value + 1; rowNumber <= lastRow; rowNumber++)
        {
            var row = worksheet.Row(rowNumber);

            if (IsNextBudgetSection(row))
            {
                break;
            }

            var subawardCell = row.CellsUsed()
                .FirstOrDefault(cell => GetText(cell).StartsWith("Subaward:", StringComparison.OrdinalIgnoreCase));

            if (subawardCell is null)
            {
                continue;
            }

            var subrecipientName = GetSubrecipientName(row, subawardCell);

            if (string.IsNullOrWhiteSpace(subrecipientName))
            {
                continue;
            }

            var amount = SumColumns(row, totalColumns);
            var nextRow = worksheet.Row(rowNumber + 1);

            if (IsExemptSubawardCostsRow(nextRow))
            {
                amount += SumColumns(nextRow, totalColumns);
            }

            records.Add(new SubawardRecord
            {
                FileName = fileName,
                SubrecipientName = subrecipientName,
                Amount = amount
            });
        }

        return records;
    }

    private static int? FindOtherDirectCostsStartRow(IXLWorksheet worksheet)
    {
        foreach (var row in worksheet.RowsUsed())
        {
            var hasOtherDirectCosts = row.CellsUsed()
                .Any(cell => GetText(cell).Equals("Other Direct Costs", StringComparison.OrdinalIgnoreCase));

            if (hasOtherDirectCosts)
            {
                return row.RowNumber();
            }
        }

        return null;
    }

    private static List<int> FindTotalColumns(IXLWorksheet worksheet, int sectionStartRow)
    {
        for (var rowNumber = sectionStartRow - 1; rowNumber >= 1; rowNumber--)
        {
            var row = worksheet.Row(rowNumber);
            var totalCell = row.CellsUsed()
                .FirstOrDefault(cell =>
                    cell.Address.ColumnNumber >= 5
                    && GetText(cell).Equals("Total", StringComparison.OrdinalIgnoreCase));

            if (totalCell is null)
            {
                continue;
            }

            var mergedRange = totalCell.MergedRange();

            if (mergedRange != null)
            {
                return Enumerable
                    .Range(
                        mergedRange.RangeAddress.FirstAddress.ColumnNumber,
                        mergedRange.ColumnCount())
                    .ToList();
            }

            return [totalCell.Address.ColumnNumber];
        }

        var firstSubawardRow = worksheet
            .Rows(sectionStartRow + 1, worksheet.LastRowUsed()?.RowNumber() ?? sectionStartRow)
            .FirstOrDefault(row => row.CellsUsed()
                .Any(cell => GetText(cell).StartsWith("Subaward:", StringComparison.OrdinalIgnoreCase)));

        if (firstSubawardRow == null)
        {
            return new List<int>();
        }

        return firstSubawardRow
            .CellsUsed()
            .Where(IsNumeric)
            .Select(cell => cell.Address.ColumnNumber)
            .OrderByDescending(columnNumber => columnNumber)
            .Take(1)
            .ToList();
    }

    private static string GetSubrecipientName(IXLRow row, IXLCell subawardCell)
    {
        var label = GetText(subawardCell);
        var nameFromLabel = label["Subaward:".Length..].Trim();

        if (!string.IsNullOrWhiteSpace(nameFromLabel))
        {
            return nameFromLabel;
        }

        var lastCellNumber = row.LastCellUsed()?.Address.ColumnNumber ?? subawardCell.Address.ColumnNumber;

        for (var columnNumber = subawardCell.Address.ColumnNumber + 1; columnNumber <= lastCellNumber; columnNumber++)
        {
            var candidate = row.Cell(columnNumber);
            var candidateText = GetText(candidate);

            if (!string.IsNullOrWhiteSpace(candidateText) && !IsNumeric(candidate))
            {
                return candidateText;
            }
        }

        return "";
    }

    private static bool IsNextBudgetSection(IXLRow row)
    {
        var firstText = GetText(row.FirstCellUsed());

        return firstText.Length == 2
            && firstText[1] == '.'
            && firstText[0] >= 'H'
            && firstText[0] <= 'Z';
    }

    private static bool IsExemptSubawardCostsRow(IXLRow row)
    {
        return row.CellsUsed()
            .Any(cell => GetText(cell).StartsWith("Exempt Subaward Costs", StringComparison.OrdinalIgnoreCase));
    }

    private static decimal SumColumns(IXLRow row, IReadOnlyCollection<int> columns)
    {
        return columns.Sum(columnNumber =>
        {
            var cell = row.Cell(columnNumber);
            return TryGetNumericValue(cell, out var value) ? value : 0;
        });
    }

    private static bool IsNumeric(IXLCell cell)
    {
        return TryGetNumericValue(cell, out _);
    }

    private static bool TryGetNumericValue(IXLCell cell, out decimal value)
    {
        if (cell.TryGetValue(out value))
        {
            return true;
        }

        if (cell.CachedValue.IsNumber)
        {
            value = Convert.ToDecimal(cell.CachedValue.GetNumber());
            return true;
        }

        value = 0;
        return false;
    }

    private static string GetText(IXLCell? cell)
    {
        return cell?.GetFormattedString().Trim() ?? "";
    }
}
