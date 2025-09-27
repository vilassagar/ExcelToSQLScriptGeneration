using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Linq;
using System.Text;
using ClosedXML.Excel;
using Npgsql;
using MySql.Data.MySqlClient;

namespace ExcelToSQLScriptGeneration
{
    public enum DatabaseType
    {
        SqlServer,
        MySQL,
        PostgreSQL,
        Oracle
    }

    public enum ColumnMappingType
    {
        DirectMapping,      // Direct Excel column to DB column
        StaticValue,        // Static value (e.g., NOW(), true, 'default')
        LookupQuery,        // Subquery (e.g., SELECT id FROM table WHERE condition)
        ExcelLookup,        // Excel column used in lookup query
        Formula,            // Custom formula with Excel column references
        AutoIncrement       // Auto-increment/serial column (no value needed)
    }

    // Enhanced column definition with lookup support
    public class ColumnDefinitionDto
    {
        public string ColumnName { get; set; }
        public string DataType { get; set; }
        public string DefaultValue { get; set; }
        public bool IsNullable { get; set; } = true;
        public bool IsPrimaryKey { get; set; } = false;
        public bool IsAutoIncrement { get; set; } = false;
        public bool IsForeignKey { get; set; } = false;
        public string ReferencedTable { get; set; }
        public string ReferencedColumn { get; set; }
        public int? MaxLength { get; set; }
        public int? Precision { get; set; }
        public int? Scale { get; set; }

        public bool HasDefault => !string.IsNullOrEmpty(DefaultValue);

        public override string ToString()
        {
            return $"{ColumnName} ({DataType})" + (HasDefault ? $" DEFAULT: {DefaultValue}" : "");
        }
    }

    // Enhanced Excel column mapping with lookup support
    public class ExcelColumnMappingDto
    {
        public string ExcelColumnName { get; set; }
        public int ExcelColumnIndex { get; set; }
        public ColumnDefinitionDto DatabaseColumn { get; set; }
        public ColumnMappingType MappingType { get; set; } = ColumnMappingType.DirectMapping;

        // For lookup queries
        public string LookupTable { get; set; }
        public string LookupColumn { get; set; }
        public string LookupConditionColumn { get; set; }
        public string ExcelLookupColumn { get; set; }
        public int ExcelLookupColumnIndex { get; set; }

        // For static values and formulas
        public string StaticValue { get; set; }
        public string FormulaExpression { get; set; }

        public bool UseDefaultValue { get; set; } = false;

        public override string ToString()
        {
            return MappingType switch
            {
                ColumnMappingType.DirectMapping => $"Excel: '{ExcelColumnName}' -> DB: '{DatabaseColumn?.ColumnName}'",
                ColumnMappingType.StaticValue => $"Static: '{StaticValue}' -> DB: '{DatabaseColumn?.ColumnName}'",
                ColumnMappingType.LookupQuery => $"Lookup: '{LookupTable}.{LookupColumn}' WHERE {LookupConditionColumn} = Excel[{ExcelLookupColumn}] -> DB: '{DatabaseColumn?.ColumnName}'",
                ColumnMappingType.ExcelLookup => $"Excel Lookup: '{ExcelColumnName}' for lookup condition -> DB: '{DatabaseColumn?.ColumnName}'",
                ColumnMappingType.Formula => $"Formula: '{FormulaExpression}' -> DB: '{DatabaseColumn?.ColumnName}'",
                _ => $"Unknown mapping type -> DB: '{DatabaseColumn?.ColumnName}'"
            };
        }
    }

    // Database table information
    public class DatabaseTableInfo
    {
        public string TableName { get; set; }
        public string SchemaName { get; set; }
        public List<ColumnDefinitionDto> Columns { get; set; } = new List<ColumnDefinitionDto>();
        public string FullTableName => string.IsNullOrEmpty(SchemaName) ? TableName : $"{SchemaName}.{TableName}";
    }

    // Database connection configuration
    public class DatabaseConnectionConfig
    {
        public DatabaseType DatabaseType { get; set; }
        public string ConnectionString { get; set; }
        public string Server { get; set; }
        public string Database { get; set; }
        public string Username { get; set; }
        public string Password { get; set; }
        public int Port { get; set; }
    }

    // Enhanced configuration class
    public class DatabaseTableConfig
    {
        public DatabaseType DatabaseType { get; set; }
        public string TableName { get; set; }
        public string SchemaName { get; set; }
        public List<ColumnDefinitionDto> Columns { get; set; } = new List<ColumnDefinitionDto>();
        public List<ExcelColumnMappingDto> ColumnMappings { get; set; } = new List<ExcelColumnMappingDto>();
        public DatabaseConnectionConfig ConnectionConfig { get; set; }

        public string FullTableName => string.IsNullOrEmpty(SchemaName) ? TableName : $"{SchemaName}.{TableName}";
    }

    // Excel sheet information
    public class ExcelSheetInfo
    {
        public string SheetName { get; set; }
        public List<ExcelColumnInfo> Columns { get; set; } = new List<ExcelColumnInfo>();
        public int TotalRows { get; set; }
        public int DataRows => TotalRows - 1;
    }

    public class ExcelColumnInfo
    {
        public string Name { get; set; }
        public int Index { get; set; }
        public string SampleValue { get; set; }
        public Type SuggestedDataType { get; set; }

        public override string ToString()
        {
            return $"{Index}. {Name}" + (!string.IsNullOrEmpty(SampleValue) ? $" (Sample: {SampleValue})" : "");
        }
    }

    // Database service for schema operations
    public class DatabaseService
    {
        private readonly DatabaseConnectionConfig connectionConfig;

        public DatabaseService(DatabaseConnectionConfig config)
        {
            connectionConfig = config;
        }

        public bool TestConnection()
        {
            try
            {
                using var connection = CreateConnection();
                connection.Open();
                return true;
            }
            catch
            {
                return false;
            }
        }

        public List<string> GetTableNames()
        {
            var tables = new List<string>();

            try
            {
                using var connection = CreateConnection();
                connection.Open();

                string query = connectionConfig.DatabaseType switch
                {
                    DatabaseType.SqlServer => "SELECT TABLE_SCHEMA + '.' + TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_TYPE = 'BASE TABLE'",
                    DatabaseType.MySQL => "SELECT CONCAT(TABLE_SCHEMA, '.', TABLE_NAME) FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_TYPE = 'BASE TABLE' AND TABLE_SCHEMA = DATABASE()",
                    DatabaseType.PostgreSQL => "SELECT schemaname || '.' || tablename FROM pg_tables WHERE schemaname NOT IN ('information_schema', 'pg_catalog')",
                    DatabaseType.Oracle => "SELECT OWNER || '.' || TABLE_NAME FROM ALL_TABLES WHERE OWNER NOT IN ('SYS', 'SYSTEM')",
                    _ => throw new NotSupportedException($"Database type {connectionConfig.DatabaseType} not supported")
                };

                using var command = connection.CreateCommand();
                command.CommandText = query;

                using var reader = command.ExecuteReader();
                while (reader.Read())
                {
                    tables.Add(reader.GetString(0));
                }
            }
            catch (Exception ex)
            {
                throw new Exception($"Error retrieving table names: {ex.Message}", ex);
            }

            return tables;
        }

        public DatabaseTableInfo GetTableSchema(string tableName)
        {
            var tableInfo = new DatabaseTableInfo();
            var parts = tableName.Split('.');

            if (parts.Length == 2)
            {
                tableInfo.SchemaName = parts[0];
                tableInfo.TableName = parts[1];
            }
            else
            {
                tableInfo.TableName = tableName;
            }

            try
            {
                using var connection = CreateConnection();
                connection.Open();

                string query = connectionConfig.DatabaseType switch
                {
                    DatabaseType.SqlServer => GetSqlServerSchemaQuery(),
                    DatabaseType.MySQL => GetMySqlSchemaQuery(),
                    DatabaseType.PostgreSQL => GetPostgreSqlSchemaQuery(),
                    DatabaseType.Oracle => GetOracleSchemaQuery(),
                    _ => throw new NotSupportedException($"Database type {connectionConfig.DatabaseType} not supported")
                };

                using var command = connection.CreateCommand();
                command.CommandText = query;
                command.Parameters.Add(CreateParameter("@tableName", tableInfo.TableName));

                if (!string.IsNullOrEmpty(tableInfo.SchemaName))
                {
                    command.Parameters.Add(CreateParameter("@schemaName", tableInfo.SchemaName));
                }

                using var reader = command.ExecuteReader();
                while (reader.Read())
                {
                    var column = new ColumnDefinitionDto
                    {
                        ColumnName = reader["COLUMN_NAME"].ToString(),
                        DataType = reader["DATA_TYPE"].ToString(),
                        IsNullable = reader["IS_NULLABLE"].ToString().ToUpper() == "YES",
                        DefaultValue = reader["COLUMN_DEFAULT"] == DBNull.Value ? null : reader["COLUMN_DEFAULT"].ToString(),
                        MaxLength = reader["CHARACTER_MAXIMUM_LENGTH"] == DBNull.Value ? null : Convert.ToInt32(reader["CHARACTER_MAXIMUM_LENGTH"]),
                        Precision = reader["NUMERIC_PRECISION"] == DBNull.Value ? null : Convert.ToInt32(reader["NUMERIC_PRECISION"]),
                        Scale = reader["NUMERIC_SCALE"] == DBNull.Value ? null : Convert.ToInt32(reader["NUMERIC_SCALE"])
                    };

                    tableInfo.Columns.Add(column);
                }
            }
            catch (Exception ex)
            {
                throw new Exception($"Error retrieving table schema: {ex.Message}", ex);
            }

            return tableInfo;
        }

        private IDbConnection CreateConnection()
        {
            return connectionConfig.DatabaseType switch
            {
                DatabaseType.SqlServer => new SqlConnection(connectionConfig.ConnectionString),
                DatabaseType.MySQL => new MySqlConnection(connectionConfig.ConnectionString),
                DatabaseType.PostgreSQL => new NpgsqlConnection(connectionConfig.ConnectionString),
                _ => throw new NotSupportedException($"Database type {connectionConfig.DatabaseType} not supported")
            };
        }

        private IDbDataParameter CreateParameter(string name, object value)
        {
            return connectionConfig.DatabaseType switch
            {
                DatabaseType.SqlServer => new SqlParameter(name, value),
                DatabaseType.MySQL => new MySqlParameter(name, value),
                DatabaseType.PostgreSQL => new NpgsqlParameter(name, value),
                _ => throw new NotSupportedException($"Database type {connectionConfig.DatabaseType} not supported")
            };
        }

        private string GetSqlServerSchemaQuery()
        {
            return @"
                SELECT 
                    COLUMN_NAME,
                    DATA_TYPE,
                    IS_NULLABLE,
                    COLUMN_DEFAULT,
                    CHARACTER_MAXIMUM_LENGTH,
                    NUMERIC_PRECISION,
                    NUMERIC_SCALE
                FROM INFORMATION_SCHEMA.COLUMNS 
                WHERE TABLE_NAME = @tableName
                ORDER BY ORDINAL_POSITION";
        }

        private string GetMySqlSchemaQuery()
        {
            return @"
                SELECT 
                    COLUMN_NAME,
                    DATA_TYPE,
                    IS_NULLABLE,
                    COLUMN_DEFAULT,
                    CHARACTER_MAXIMUM_LENGTH,
                    NUMERIC_PRECISION,
                    NUMERIC_SCALE
                FROM INFORMATION_SCHEMA.COLUMNS 
                WHERE TABLE_NAME = @tableName AND TABLE_SCHEMA = DATABASE()
                ORDER BY ORDINAL_POSITION";
        }

        private string GetPostgreSqlSchemaQuery()
        {
            return @"
                SELECT 
                    c.column_name as COLUMN_NAME,
                    c.data_type as DATA_TYPE,
                    c.is_nullable as IS_NULLABLE,
                    c.column_default as COLUMN_DEFAULT,
                    c.character_maximum_length as CHARACTER_MAXIMUM_LENGTH,
                    c.numeric_precision as NUMERIC_PRECISION,
                    c.numeric_scale as NUMERIC_SCALE
                FROM information_schema.columns c
                WHERE c.table_name = @tableName 
                AND (@schemaName IS NULL OR c.table_schema = @schemaName)
                ORDER BY c.ordinal_position";
        }

        private string GetOracleSchemaQuery()
        {
            return @"
                SELECT 
                    COLUMN_NAME,
                    DATA_TYPE,
                    NULLABLE as IS_NULLABLE,
                    DATA_DEFAULT as COLUMN_DEFAULT,
                    CHAR_LENGTH as CHARACTER_MAXIMUM_LENGTH,
                    DATA_PRECISION as NUMERIC_PRECISION,
                    DATA_SCALE as NUMERIC_SCALE
                FROM ALL_TAB_COLUMNS 
                WHERE TABLE_NAME = UPPER(@tableName)
                ORDER BY COLUMN_ID";
        }
    }

    // Enhanced SQL Generator with lookup support
    public interface ISqlGenerator
    {
        string GenerateCreateTableScript(DatabaseTableConfig config);
        string GenerateInsertPrefix(DatabaseTableConfig config);
        string FormatValue(string value, ExcelColumnMappingDto mapping, IXLWorksheet worksheet, int row);
    }

    public class PostgreSqlGenerator : ISqlGenerator
    {
        public string GenerateCreateTableScript(DatabaseTableConfig config)
        {
            var sql = new StringBuilder();
            sql.AppendLine($"CREATE TABLE IF NOT EXISTS {config.FullTableName} (");

            var columnDefinitions = config.Columns.Select(col =>
            {
                var definition = $"    \"{col.ColumnName}\" {col.DataType}";

                definition += col.IsNullable ? " NULL" : " NOT NULL";

                if (col.HasDefault)
                    definition += $" DEFAULT {col.DefaultValue}";

                return definition;
            });

            sql.AppendLine(string.Join(",\n", columnDefinitions));

            var primaryKeys = config.Columns.Where(c => c.IsPrimaryKey).ToList();
            if (primaryKeys.Any())
            {
                sql.AppendLine($",    CONSTRAINT pk_{config.TableName} PRIMARY KEY ({string.Join(", ", primaryKeys.Select(pk => $"\"{pk.ColumnName}\""))})");
            }

            sql.AppendLine(");");
            return sql.ToString();
        }

        public string GenerateInsertPrefix(DatabaseTableConfig config)
        {
            var columns = string.Join(", ", config.ColumnMappings.Select(m => $"\"{m.DatabaseColumn.ColumnName}\""));
            return $"INSERT INTO {config.FullTableName} ({columns}) VALUES";
        }

        public string FormatValue(string value, ExcelColumnMappingDto mapping, IXLWorksheet worksheet, int row)
        {
            return mapping.MappingType switch
            {
                ColumnMappingType.DirectMapping => FormatDirectValue(value, mapping.DatabaseColumn),
                ColumnMappingType.StaticValue => mapping.StaticValue,
                ColumnMappingType.LookupQuery => GenerateLookupQuery(mapping, worksheet, row),
                ColumnMappingType.Formula => ProcessFormula(mapping.FormulaExpression, worksheet, row),
                ColumnMappingType.AutoIncrement => "DEFAULT", // Let database handle auto-increment
                _ => "NULL"
            };
        }

        private string FormatDirectValue(string value, ColumnDefinitionDto column)
        {
            if (string.IsNullOrEmpty(value))
                return "NULL";

            string dataType = column.DataType.ToUpper();

            if (IsNumericType(dataType))
            {
                if (decimal.TryParse(value, out _))
                    return value;
                return "NULL";
            }

            if (IsBooleanType(dataType))
            {
                if (bool.TryParse(value, out bool boolValue))
                    return boolValue.ToString().ToUpper();
                return "NULL";
            }

            if (IsDateType(dataType))
            {
                if (DateTime.TryParse(value, out DateTime dateValue))
                    return $"'{dateValue:yyyy-MM-dd HH:mm:ss}'";
                return "NULL";
            }

            string escapedValue = value.Replace("'", "''");
            return $"'{escapedValue}'";
        }

        private string GenerateLookupQuery(ExcelColumnMappingDto mapping, IXLWorksheet worksheet, int row)
        {
            string lookupValue = worksheet.Cell(row, mapping.ExcelLookupColumnIndex).GetString()?.Trim();

            if (string.IsNullOrEmpty(lookupValue))
                return "NULL";

            string escapedValue = lookupValue.Replace("'", "''");
            return $"(SELECT {mapping.LookupColumn} FROM {mapping.LookupTable} WHERE {mapping.LookupConditionColumn} = '{escapedValue}')";
        }

        private string ProcessFormula(string formula, IXLWorksheet worksheet, int row)
        {
            // Simple formula processing - can be extended
            // Example: "NOW()" -> "NOW()"
            // Example: "{{ExcelColumn1}} + {{ExcelColumn2}}" -> actual values
            return formula;
        }

        private bool IsNumericType(string dataType)
        {
            var numericTypes = new[] { "INTEGER", "BIGINT", "SMALLINT", "DECIMAL", "NUMERIC", "REAL", "DOUBLE" };
            return numericTypes.Any(t => dataType.Contains(t));
        }

        private bool IsBooleanType(string dataType)
        {
            return dataType.Contains("BOOLEAN");
        }

        private bool IsDateType(string dataType)
        {
            var dateTypes = new[] { "DATE", "TIMESTAMP", "TIME" };
            return dateTypes.Any(t => dataType.Contains(t));
        }
    }

    // Configuration manager for app.config
    public static class ConfigurationManager
    {
        public static DatabaseConnectionConfig GetDatabaseConnection(string connectionName)
        {
            var connectionString = System.Configuration.ConfigurationManager.ConnectionStrings[connectionName]?.ConnectionString;
            if (string.IsNullOrEmpty(connectionString))
                throw new ConfigurationErrorsException($"Connection string '{connectionName}' not found in app.config");

            var config = new DatabaseConnectionConfig
            {
                ConnectionString = connectionString
            };

            // Parse database type from connection string or app settings
            string dbType = System.Configuration.ConfigurationManager.AppSettings[$"{connectionName}_DatabaseType"];
            if (Enum.TryParse<DatabaseType>(dbType, out DatabaseType parsedType))
            {
                config.DatabaseType = parsedType;
            }

            return config;
        }
    }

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

            File.WriteAllText(fileName, sql.ToString(), Encoding.UTF8);
        }
    }

    // Extension methods for ClosedXML
    public static class ClosedXMLExtensions
    {
        public static string GetString(this IXLCell cell)
        {
            try
            {
                return cell.GetValue<string>();
            }
            catch
            {
                return cell.Value.ToString();
            }
        }
    }
}