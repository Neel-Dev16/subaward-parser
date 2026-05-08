using SubawardParser.Services;

var folderPath = args.Length > 0 ? args[0] : "Data";

var reader = new ExcelReader();

var records = reader.ReadSubawards(folderPath);

Console.WriteLine("Subaward Budget Summary");
Console.WriteLine("=======================");
Console.WriteLine($"Source folder: {Path.GetFullPath(folderPath)}");
Console.WriteLine();

foreach (var group in records.GroupBy(r => r.FileName))
{
    Console.WriteLine($"File: {group.Key}");

    foreach (var record in group)
    {
        Console.WriteLine($"  - {record.SubrecipientName,-20} {record.Amount,14:C}");
    }

    Console.WriteLine();
}

Console.WriteLine("Totals Across All Files");
Console.WriteLine("-----------------------");

var totals = records
    .GroupBy(r => r.SubrecipientName)
    .Select(g => new
    {
        Name = g.Key,
        Total = g.Sum(x => x.Amount)
    })
    .OrderBy(x => x.Name);

foreach (var total in totals)
{
    Console.WriteLine($"{total.Name,-20} {total.Total,14:C}");
}
