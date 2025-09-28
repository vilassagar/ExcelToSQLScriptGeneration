using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using ExcelTOSQLUtility.Configs;
using ExcelTOSQLUtility.Enums;
using ExcelTOSQLUtility.InfoFiles;
using ExcelTOSQLUtility.Services;

namespace ExcelTOSQLUtility.Generator
{
    // Enhanced Excel SQL Generator
    public class ExcelSQLGenerator
    {
        private const int RECORDS_PER_FILE = 250;

        public void GenerateSQLScripts(string filePath, string worksheetName, DatabaseTableConfig config)
        {
            if (!File.Exists(filePath))
                throw new FileNotFoundException($"Excel file not found: {filePath}");

            using var workbook = new XLWorkbook(filePath);
            var worksheet = workbook.Worksheet(worksheetName);

            if (worksheet?.RangeUsed() == null)
                throw new InvalidOperationException("Worksheet is empty or not found");

            var sheetInfo = AnalyzeExcelSheet(worksheet);
            GenerateSQLFiles(worksheet, config, sheetInfo);
        }

        private ExcelSheetInfo AnalyzeExcelSheet(IXLWorksheet worksheet)
        {
            var sheetInfo = new ExcelSheetInfo
            {
                SheetName = worksheet.Name,
                TotalRows = worksheet.RangeUsed()?.RowCount() ?? 0
            };

            if (sheetInfo.TotalRows > 0)
            {
                var usedRange = worksheet.RangeUsed();
                int columnCount = usedRange?.ColumnCount() ?? 0;

                for (int col = 1; col <= columnCount; col++)
                {
                    string headerName = worksheet.Cell(1, col).GetString()?.Trim();
                    if (!string.IsNullOrEmpty(headerName))
                    {
                        string sampleValue = "";
                        if (sheetInfo.TotalRows > 1)
                        {
                            sampleValue = worksheet.Cell(2, col).GetString()?.Trim();
                        }

                        sheetInfo.Columns.Add(new ExcelColumnInfo
                        {
                            Name = headerName,
                            Index = col,
                            SampleValue = sampleValue
                        });
                    }
                }
            }

            return sheetInfo;
        }

        private void GenerateSQLFiles(IXLWorksheet worksheet, DatabaseTableConfig config, ExcelSheetInfo sheetInfo)
        {
            int dataRows = sheetInfo.DataRows;
            if (dataRows <= 0)
                throw new InvalidOperationException("No data rows to process");

            int fileCount = (int)Math.Ceiling((double)dataRows / RECORDS_PER_FILE);
            ISqlGenerator sqlGenerator = new PostgreSqlGenerator(); // Can be made configurable

            for (int fileIndex = 0; fileIndex < fileCount; fileIndex++)
            {
                int startRow = 2 + (fileIndex * RECORDS_PER_FILE);
                int endRow = Math.Min(startRow + RECORDS_PER_FILE - 1, sheetInfo.TotalRows);

                string fileName = fileCount == 1
                    ? $"{config.TableName}_insert_script.sql"
                    : $"{config.TableName}_insert_script_part{fileIndex + 1}.sql";

                GenerateSQLFile(worksheet, config, sqlGenerator, startRow, endRow, fileName);
            }
        }

        private void GenerateSQLFile(IXLWorksheet worksheet, DatabaseTableConfig config,
            ISqlGenerator sqlGenerator, int startRow, int endRow, string fileName)
        {
            var sql = new StringBuilder();

            sql.AppendLine($"-- SQL Script for {config.FullTableName}");
            sql.AppendLine($"-- Generated on: {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
            sql.AppendLine($"-- Database Type: {config.DatabaseType}");
            sql.AppendLine($"-- Records: {startRow - 1} to {endRow - 1}");
            sql.AppendLine();

            sql.AppendLine("-- Table Structure:");
            sql.AppendLine("/*");
            sql.AppendLine(sqlGenerator.GenerateCreateTableScript(config));
            sql.AppendLine("*/");
            sql.AppendLine();

            string insertPrefix = sqlGenerator.GenerateInsertPrefix(config);

            for (int row = startRow; row <= endRow; row++)
            {
                var values = new List<string>();

                foreach (var mapping in config.ColumnMappings)
                {
                    string value = null;

                    if (mapping.MappingType == ColumnMappingType.DirectMapping && mapping.ExcelColumnIndex > 0)
                    {
                        value = worksheet.Cell(row, mapping.ExcelColumnIndex).GetString()?.Trim();
                    }

                    string formattedValue = sqlGenerator.FormatValue(value, mapping, worksheet, row);
                    values.Add(formattedValue);
                }

                sql.AppendLine($"{insertPrefix} ({string.Join(", ", values)});");
            }
            // Get better file path
            string fullFilePath = GetOutputFilePath(fileName);
            File.WriteAllText(fullFilePath, sql.ToString(), Encoding.UTF8);
        }

        private string GetOutputFilePath(string fileName)
        {
            // Try to get output directory from app.config
            string outputDir = System.Configuration.ConfigurationManager.AppSettings["OutputDirectory"];

            if (string.IsNullOrEmpty(outputDir))
            {
                // Default to Documents folder
                outputDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "ExcelToSQL");
            }

            // Create directory if it doesn't exist
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            return Path.Combine(outputDir, fileName);
        }

        public void InsertDataDirectly(string filePath, string worksheetName, DatabaseTableConfig config, int batchSize, Action<int, int> progressCallback)
        {
            if (!File.Exists(filePath))
                throw new FileNotFoundException($"Excel file not found: {filePath}");

            using var workbook = new XLWorkbook(filePath);
            var worksheet = workbook.Worksheet(worksheetName);

            if (worksheet?.RangeUsed() == null)
                throw new InvalidOperationException("Worksheet is empty or not found");

            var sheetInfo = AnalyzeExcelSheet(worksheet);
            int totalRows = sheetInfo.DataRows;
            if (totalRows <= 0)
                throw new InvalidOperationException("No data rows to process");

            int currentRow = 0;
            for (int startRow = 2; startRow <= sheetInfo.TotalRows; startRow += batchSize)
            {
                int endRow = Math.Min(startRow + batchSize - 1, sheetInfo.TotalRows);
                var batchData = new List<List<object>>();
                for (int row = startRow; row <= endRow; row++)
                {
                    var values = new List<object>();
                    foreach (var mapping in config.ColumnMappings)
                    {
                        object value = null;
                        if (mapping.MappingType == ColumnMappingType.DirectMapping && mapping.ExcelColumnIndex > 0)
                        {
                            value = worksheet.Cell(row, mapping.ExcelColumnIndex).GetString()?.Trim();
                        }
                        else if (mapping.MappingType == ColumnMappingType.StaticValue)
                        {
                            value = mapping.StaticValue;
                        }
                        else
                        {
                            value = null;
                        }
                        values.Add(value ?? DBNull.Value);
                    }
                    batchData.Add(values);
                    currentRow++;
                }
                // Insert batch into database
                DatabaseService.InsertBatch(config, batchData);
                progressCallback?.Invoke(currentRow, totalRows);
            }
        }
    }
}
