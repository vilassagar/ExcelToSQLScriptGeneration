using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using ExcelTOSQLUtility.Configs;
using ExcelTOSQLUtility.DTO;
using ExcelTOSQLUtility.Enums;

namespace ExcelTOSQLUtility.Generator
{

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
}
