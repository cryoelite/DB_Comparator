using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using System.Data;
using System.Data.OleDb;

namespace DB_Comparator.Core
{
    public class DatabaseExporter
    {
        private const string MetaDataWorkSheet = "MetaData";

        public static void ExportDbToExcel(string dbLocation, string exportPath, ref int tableNum, ref Dictionary<string, int> tableNameDict)
        {
            Console.WriteLine($"Exporting {dbLocation}");
            var localTableNameDict = new Dictionary<string, int>();

            if (!OperatingSystem.IsWindows()) throw new NotSupportedException("This operation is only supported on Windows.");

            string connectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + dbLocation;
            using (var cn = new OleDbConnection(connectionString))
            {
                cn.Open();

                if (File.Exists(exportPath))
                {
                    throw new IOException("The destination file already exists: " + exportPath);
                }

                var workbook = new XSSFWorkbook();
                workbook.CreateSheet(MetaDataWorkSheet); // Assumption: index 0

                using (FileStream fs = new FileStream(exportPath, FileMode.Create, FileAccess.ReadWrite))
                {
                    DataTable tables = cn.GetSchema("Tables");
                    var tableNames = new List<string>();

                    foreach (DataRow row in tables.Rows)
                    {
                        var tableName = row[2].ToString()!;
                        if (tableName.ToLower().StartsWith("tbl"))
                        {
                            tableNames.Add(tableName);
                        }
                    }

                    foreach (var tableName in tableNames)
                    {
                        Console.WriteLine($"Exporting {tableName} of the db");

                        using (OleDbDataReader reader = new OleDbCommand("Select * from " + tableName, cn).ExecuteReader())
                        {
                            var sheetName = tableName;
                            if (string.IsNullOrEmpty(sheetName)) throw new Exception("Sheet name is empty!");

                            // BUG from original code: Excel sheet names must be <= 31 chars.
                            // This maps long table names to a unique integer to use as the sheet name.
                            if (!tableNameDict.ContainsKey(sheetName))
                            {
                                tableNameDict[sheetName] = ++tableNum;
                            }
                            localTableNameDict[sheetName] = tableNameDict[sheetName];
                            sheetName = tableNameDict[sheetName].ToString();

                            var sheet = workbook.CreateSheet(sheetName);

                            // Write header row
                            var headerRow = sheet.CreateRow(0);
                            var schemaTable = reader.GetSchemaTable()!;
                            for (int i = 0; i < schemaTable.Rows.Count; i++)
                            {
                                DataRow dataRow = schemaTable.Rows[i];
                                headerRow.CreateCell(i).SetCellValue(dataRow["ColumnName"].ToString());
                            }

                            // Write data rows
                            var dt = new DataTable();
                            FillErrorEventHandler errorEventHandler = (sender, args) =>
                            {
                                if (args != null)
                                {
                                    Console.WriteLine($"\nWarning: Invalid data in table '{tableName}', row ID '{args.Values[0]}'. Error: {args.Errors?.Message}. Skipping row.");
                                    args.Continue = true;
                                }
                            };
                            dt.Load(reader, LoadOption.PreserveChanges, errorEventHandler);
                            reader.Close();

                            int rowNum = 1;
                            foreach (DataRow dataRow in dt.Rows)
                            {
                                var sheetRow = sheet.CreateRow(rowNum);
                                for (int colNum = 0; colNum < dt.Columns.Count; colNum++)
                                {
                                    sheetRow.CreateCell(colNum).SetCellValue(dataRow[colNum].ToString());
                                }
                                Console.Write($"\rExported {rowNum} / {dt.Rows.Count} rows from {tableName}");
                                rowNum++;
                            }
                            Console.WriteLine($"\nExported {tableName}\n");
                        }
                    }

                    CreateMetaDataSheet(workbook, localTableNameDict);
                    workbook.Write(fs);
                    Console.WriteLine($"Exported db successfully at {exportPath}");
                }
                cn.Close();
            }
        }

        private static void CreateMetaDataSheet(IWorkbook workbook, Dictionary<string, int> tableNameDict)
        {
            var sheet = workbook.GetSheet(MetaDataWorkSheet);
            int rowCount = 0;
            var row = sheet.CreateRow(rowCount++);
            row.CreateCell(0).SetCellValue("MetaData");

            row = sheet.CreateRow(rowCount++);
            row.CreateCell(0).SetCellValue("Table Name");
            row.CreateCell(1).SetCellValue("Unique Int Value");

            foreach (var entry in tableNameDict)
            {
                var localRow = sheet.CreateRow(rowCount++);
                localRow.CreateCell(0).SetCellValue(entry.Key);
                localRow.CreateCell(1).SetCellValue(entry.Value.ToString());
            }
        }
    }
}
