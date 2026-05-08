using SubawardParser.Services;

namespace SubawardParser.Tests;

public class ExcelReaderTests
{
    [Fact]
    public void ReadSubawardsFromFile_FindsExpectedSubrecipientsInExample1()
    {
        var reader = new ExcelReader();
        var filePath = FindRepositoryFile("Data/SubawardBudgetExample1.xlsx");

        var subrecipients = reader
            .ReadSubawardsFromFile(filePath)
            .Select(record => record.SubrecipientName)
            .Order()
            .ToList();

        var expected = new List<string> { "Florida", "Indiana", "Mayo", "Purdue" };

        Assert.Equal(expected, subrecipients);
    }

    private static string FindRepositoryFile(string relativePath)
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);

        while (directory is not null)
        {
            var candidate = Path.Combine(directory.FullName, relativePath);

            if (File.Exists(candidate))
            {
                return candidate;
            }

            directory = directory.Parent;
        }

        throw new FileNotFoundException($"Could not find {relativePath} from {AppContext.BaseDirectory}");
    }
}
