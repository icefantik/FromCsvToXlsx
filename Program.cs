
using OfficeOpenXml;

internal class Program
{
    private static string inputFilesPath = Directory.GetCurrentDirectory() + @"\csvFiles";

    private static string outputFilesPath = Directory.GetCurrentDirectory() + @"\xlsxFiles";

    private static string firstSheet = "Лист 1";

    private static int lineNumber = 1;

    [Obsolete]
    private static void Main(string[] args)
    {
        ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

        if (!Directory.Exists(inputFilesPath))
        {
            Directory.CreateDirectory(inputFilesPath);
            Console.WriteLine("папка для файлов csv создана перекинь туда файлы");
            Console.ReadLine();
            return;
        }

        if (!Directory.Exists(outputFilesPath))
        {
            Directory.CreateDirectory(outputFilesPath);
        }

        var files = Directory.GetFiles(inputFilesPath);

        foreach (var file in files)
        {
            var parser = new Microsoft.VisualBasic.FileIO.TextFieldParser(file);
            parser.TextFieldType = Microsoft.VisualBasic.FileIO.FieldType.Delimited;
            parser.SetDelimiters(new string[] { ";" });

            while (!parser.EndOfData)
            {
                string[] row = parser.ReadFields();
                WriteArrayHorizontally(outputFilesPath + @"\" + Path.GetFileNameWithoutExtension(file) + ".xlsx", row);
                ++lineNumber;
            }

            lineNumber = 1;

            //new StreamReader(@"");
        }
    }

    private static void WriteArrayHorizontally(string filePath, string[] data)
    {

        FileInfo fileInfo = new FileInfo(filePath);

        using (ExcelPackage package = new ExcelPackage(fileInfo))
        {
            ExcelWorksheet worksheet = package.Workbook.Worksheets[firstSheet];
            if (worksheet == null)
            {
                worksheet = package.Workbook.Worksheets.Add(firstSheet);
            }

            for (int i = 0; i < data.Length; i++)
            {
                worksheet.Cells[i + 1, lineNumber].Value = data[i];
            }

            package.Save();
        }
    }
}