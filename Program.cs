using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using System.Data;
using System.Data.OleDb;
using System.Diagnostics;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using DB_Comparator.Core;


public class Program
{
    public static void Main(string[] args)
    {
        string dbLeftOutput;
        string dbRightOutput;
        string? dbLeftInput = null;
        string? dbRightInput = null;
        string option;  //1. Input 2 DBs on the cli, 2. Input 2 generated excel workbooks on the cli, 3. Input 2 DBs using the args, 4. Input 2 generated excel wbs using args
        string? exportLocation = null;
        string? tempOption = null;

        var tableNameDict = new Dictionary<string, int>();
        var tableNum = 0;
        Console.WriteLine("Compare db on left with right");
        if (args.Length == 4)
        {
            tempOption = args[0];
            dbLeftInput = args[1];
            dbRightInput = args[2];
            exportLocation = args[3];
            if (exportLocation.EndsWith("\""))
            {
                exportLocation = args[3].Substring(0, args[3].Length - 1);
            }
        }

        Console.WriteLine("Select \n1. 2 dbs\n2. 2 generated excel workbook ?");
        if (tempOption != null)
            option = tempOption.Trim();
        else
            option = Console.ReadLine()!.Trim();
        var timeNow = ((long)(DateTime.Now - new DateTime(1970, 1, 1)).TotalSeconds).ToString();
        if (option == "1")
        {
            Console.WriteLine("Left DB location: ");

            dbLeftInput = Console.ReadLine()!;
            Console.WriteLine("\nDB Right Location: ");
            dbRightInput = Console.ReadLine()!;
            Console.WriteLine("Where to store the resulting files ?");
            exportLocation = Console.ReadLine()!;

            if (!checkDirs(dbLeftInput, dbRightInput)) throw new Exception("Either of the db files doesn't exist");
            checkExportLocation(exportLocation);

            dbLeftOutput = Path.Combine(exportLocation, "dbLeft_" + timeNow + ".xlsx");
            dbRightOutput = Path.Combine(exportLocation, "dbRight_" + timeNow + ".xlsx");

            DatabaseExporter.ExportDbToExcel(dbLeftInput, dbLeftOutput, ref tableNum, ref tableNameDict);
            DatabaseExporter.ExportDbToExcel(dbRightInput, dbRightOutput, ref tableNum, ref tableNameDict);
        }
        else if (option == "2")
        {
            Console.WriteLine("Left Excel location: ");

            dbLeftInput = Console.ReadLine()!;
            Console.WriteLine("\nExcel Right Location: ");
            dbRightInput = Console.ReadLine()!;
            Console.WriteLine("Where to store the resulting files ?");
            exportLocation = Console.ReadLine()!;

            if (!checkDirs(dbLeftInput, dbRightInput)) throw new Exception("Either of the excel files doesn't exist");

            dbLeftOutput = dbLeftInput;
            dbRightOutput = dbRightInput;
        }
        else if (option == "3" && dbLeftInput != null && dbRightInput != null && exportLocation != null)
        {
            Console.WriteLine($"Left DB location: {dbLeftInput}");

            Console.WriteLine($"\nDB Right Location: {dbRightInput}");
            Console.WriteLine($"Resulting files: {exportLocation}");

            if (!checkDirs(dbLeftInput, dbRightInput)) throw new Exception("Either of the db files doesn't exist");

            dbLeftOutput = Path.Combine(exportLocation, "dbLeft_" + timeNow + ".xlsx");
            dbRightOutput = Path.Combine(exportLocation, "dbRight_" + timeNow + ".xlsx");

            DatabaseExporter.ExportDbToExcel(dbLeftInput, dbLeftOutput, ref tableNum, ref tableNameDict);
            DatabaseExporter.ExportDbToExcel(dbRightInput, dbRightOutput, ref tableNum, ref tableNameDict);
        }
        else if (option == "4" && dbLeftInput != null && dbRightInput != null && exportLocation != null)
        {
            Console.WriteLine($"Left Excel location: {dbLeftInput}");

            Console.WriteLine($"\nExcel Right Location: {dbRightInput}");
            Console.WriteLine($"Resulting files: {exportLocation}");

            dbLeftOutput = dbLeftInput;
            dbRightOutput = dbRightInput;
        }
        else throw new Exception("Unknown option");

        if (exportLocation == null)
            throw new Exception("Unknown export location");
        try
        {
            checkExportLocation(exportLocation!);
            var mergeFile = Path.Combine(exportLocation!, "MergeResult_" + timeNow + ".xlsx");

            ExcelComparator.GenerateMergeFile(dbLeftOutput, dbRightOutput, mergeFile);
            var sInfo = new ProcessStartInfo(mergeFile);
            sInfo.Verb = "Open";
            sInfo.UseShellExecute = true;
            Process.Start(sInfo);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Export & Merge failed because {ex.Message}");
        }
    }

    private static void checkExportLocation(string exportLocation)
    {
        var dir = new DirectoryInfo(exportLocation);
        if (!dir.Exists)
            dir.Create();
    }

    private static bool checkDirs(string dbLeft, string dbRight)
    {
        return File.Exists(dbLeft) && File.Exists(dbRight);
    }

}
