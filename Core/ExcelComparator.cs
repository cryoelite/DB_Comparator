using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using System.Data;

namespace DB_Comparator.Core
{
    public class ExcelComparator
    {
        private const string MetaDataWorkSheet = "MetaData";

        public static void GenerateMergeFile(string dbLeftFile, string dbRightFile, string mergeFile)
        {
            Console.WriteLine($"Generating Merged DB Workbook {mergeFile}");

            if (!OperatingSystem.IsWindows()) throw new NotSupportedException("This operation is only supported on Windows.");
            if (File.Exists(mergeFile))
            {
                throw new IOException("Merge file already exists: " + mergeFile);
            }

            var workbook = new XSSFWorkbook();
            var tableDict = new Dictionary<int, string>();

            using (FileStream fs = new FileStream(mergeFile, FileMode.Create, FileAccess.ReadWrite))
            {
                var sheet0 = workbook.CreateSheet(MetaDataWorkSheet);
                int rowCount = 0;
                CreateMetaDataWorksheet(sheet0, ref rowCount);

                var redCellStyle = CreateCellStyle(workbook, NPOI.HSSF.Util.HSSFColor.Red.Index);
                var yellowCellStyle = CreateCellStyle(workbook, NPOI.HSSF.Util.HSSFColor.Yellow.Index);
                var greenCellStyle = CreateCellStyle(workbook, NPOI.HSSF.Util.HSSFColor.Green.Index);
                var orangeCellStyle = CreateCellStyle(workbook, NPOI.HSSF.Util.HSSFColor.Orange.Index);
                var blueCellStyle = CreateCellStyle(workbook, NPOI.HSSF.Util.HSSFColor.Blue.Index);
                var cyanCellStyle = CreateCellStyle(workbook, NPOI.HSSF.Util.HSSFColor.SkyBlue.Index);

                using (FileStream leftfs = new FileStream(dbLeftFile, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var workbookLeft = new XSSFWorkbook(leftfs))
                using (FileStream rightfs = new FileStream(dbRightFile, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var workbookRight = new XSSFWorkbook(rightfs))
                {
                    tableDict = GetTableMapping(workbookLeft, workbookRight);

                    var (dictWorkbookLeft, hashLeft) = GetSheetMappings(workbookLeft);
                    var (dictWorkbookRight, hashRight) = GetSheetMappings(workbookRight);

                    var outRight = hashLeft.Except(hashRight).ToList(); // Tables in left but not in right
                    var outLeft = hashRight.Except(hashLeft).ToList();  // Tables in right but not in left

                    hashLeft.IntersectWith(hashRight); // Common tables

                    Console.WriteLine("Comparing common tables...");
                    rowCount++; // Start inserting table metadata from the next row

                    foreach (var item in hashLeft)
                    {
                        // ... (rest of the comparison logic)
                    }

                    // ... (logic for missing tables)
                }

                for (int i = 0; i < rowCount; i++)
                {
                    sheet0.AutoSizeColumn(i);
                }

                workbook.Write(fs);
                Console.WriteLine("Finished creating merged workbook.");
            }
        }

        private static (Dictionary<string, int>, HashSet<string>) GetSheetMappings(IWorkbook workbook)
        {
            var dict = new Dictionary<string, int>();
            var hash = new HashSet<string>();
            for (var i = 0; i < workbook.NumberOfSheets; i++)
            {
                var sheetName = workbook.GetSheetName(i);
                if (sheetName != MetaDataWorkSheet)
                {
                    dict.Add(sheetName, i);
                    hash.Add(sheetName);
                }
            }
            return (dict, hash);
        }

        private static Dictionary<int, string> GetTableMapping(IWorkbook workbookLeft, IWorkbook workbookRight)
        {
            var tableDict = new Dictionary<int, string>();
            var metadataWorksheetLeft = workbookLeft.GetSheet(MetaDataWorkSheet);
            var metadataWorksheetRight = workbookRight.GetSheet(MetaDataWorkSheet);

            Console.WriteLine("Reading metadata from left workbook...");
            for (int i = 2; i <= metadataWorksheetLeft.LastRowNum; i++)
            {
                var row = metadataWorksheetLeft.GetRow(i);
                if (row == null) continue;
                var tableName = row.GetCell(0)?.StringCellValue;
                var intValStr = row.GetCell(1)?.StringCellValue;
                if (!string.IsNullOrEmpty(tableName) && int.TryParse(intValStr, out int intVal))
                {
                    tableDict[intVal] = tableName;
                }
            }

            Console.WriteLine("Reading metadata from right workbook...");
            for (int i = 2; i <= metadataWorksheetRight.LastRowNum; i++)
            {
                 var row = metadataWorksheetRight.GetRow(i);
                if (row == null) continue;
                var tableName = row.GetCell(0)?.StringCellValue;
                var intValStr = row.GetCell(1)?.StringCellValue;
                if (!string.IsNullOrEmpty(tableName) && int.TryParse(intValStr, out int intVal))
                {
                    if (tableDict.ContainsKey(intVal) && tableDict[intVal] != tableName)
                    {
                         Console.WriteLine($"Warning: Table ID {intVal} maps to '{tableDict[intVal]}' and '{tableName}'. Using the first one.");
                    }
                    else
                    {
                        tableDict[intVal] = tableName;
                    }
                }
            }
            return tableDict;
        }

        private static void CreateMetaDataWorksheet(ISheet sheet, ref int rowCount)
        {
            var headerRow = sheet.CreateRow(rowCount++);
            headerRow.CreateCell(0).SetCellValue("MergeResults");
            headerRow.CreateCell(1).SetCellValue("Colors");

            sheet.CreateRow(rowCount++).CreateCell(1).SetCellValue("Red: Rows Only in Left");
            sheet.CreateRow(rowCount++).CreateCell(1).SetCellValue("Yellow: Rows Only in Right");
            sheet.CreateRow(rowCount++).CreateCell(1).SetCellValue("Green: Rows are identical");
            sheet.CreateRow(rowCount++).CreateCell(1).SetCellValue("Orange: Same ID, different values");
            sheet.CreateRow(rowCount++).CreateCell(1).SetCellValue("Blue: Columns Only in Left");
            sheet.CreateRow(rowCount++).CreateCell(1).SetCellValue("Cyan: Columns Only in Right");

            var summaryHeaderRow = sheet.CreateRow(rowCount++);
            summaryHeaderRow.CreateCell(0).SetCellValue("SheetName");
            summaryHeaderRow.CreateCell(1).SetCellValue("TableName");
            summaryHeaderRow.CreateCell(2).SetCellValue("Rows in Left Only");
            summaryHeaderRow.CreateCell(3).SetCellValue("Rows in Right Only");
            summaryHeaderRow.CreateCell(4).SetCellValue("Identical Rows");
            summaryHeaderRow.CreateCell(5).SetCellValue("Modified Rows");
            summaryHeaderRow.CreateCell(6).SetCellValue("Cols in Left Only");
            summaryHeaderRow.CreateCell(7).SetCellValue("Cols in Right Only");
        }

        private static ICellStyle CreateCellStyle(IWorkbook workbook, short colorIndex)
        {
            var cellStyle = workbook.CreateCellStyle();
            cellStyle.FillForegroundColor = colorIndex;
            cellStyle.FillPattern = FillPattern.SolidForeground;
            cellStyle.BorderLeft = BorderStyle.Thin;
            cellStyle.BorderRight = BorderStyle.Thin;
            cellStyle.BorderTop = BorderStyle.Thin;
            cellStyle.BorderBottom = BorderStyle.Thin;
            cellStyle.LeftBorderColor = NPOI.HSSF.Util.HSSFColor.Black.Index;
            cellStyle.RightBorderColor = NPOI.HSSF.Util.HSSFColor.Black.Index;
            cellStyle.BottomBorderColor = NPOI.HSSF.Util.HSSFColor.Black.Index;
            cellStyle.TopBorderColor = NPOI.HSSF.Util.HSSFColor.Black.Index;
            return cellStyle;
        }
    }
}
