using MySql.Data.MySqlClient;
using Npgsql;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using ExcelTOSQLUtility.Configs;
using ExcelTOSQLUtility.DTO;
using ExcelTOSQLUtility.Enums;
using ExcelTOSQLUtility.InfoFiles;

namespace ExcelTOSQLUtility.Services
{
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

        public static void InsertBatch(DatabaseTableConfig config, List<List<object>> batchData)
        {
            var connectionConfig = config.ConnectionConfig;
            using var connection = CreateConnection(connectionConfig);
            connection.Open();
            using var transaction = connection.BeginTransaction();
            try
            {
                var columnNames = string.Join(", ", config.ColumnMappings.Select(m =>
                    config.ConnectionConfig.DatabaseType == DatabaseType.PostgreSQL
                        ? $"\"{m.DatabaseColumn.ColumnName}\""
                        : $"[{m.DatabaseColumn.ColumnName}]"));

                foreach (var rowValues in batchData)
                {
                    var valueParts = new List<string>();
                    var parameters = new List<IDbDataParameter>();
                    for (int i = 0; i < rowValues.Count; i++)
                    {
                        var mapping = config.ColumnMappings[i];
                        var dbType = mapping.DatabaseColumn.DataType?.ToLowerInvariant();
                        if (mapping.MappingType == ColumnMappingType.StaticValue)
                        {
                           
                            var staticValue = mapping.StaticValue?.Trim();

                            
                                valueParts.Add($"@p{i}");
                                var param = connection.CreateCommand().CreateParameter();
                                param.ParameterName = $"@p{i}";

                                // Type conversion for static values
                                if (string.IsNullOrEmpty(staticValue))
                                {
                                    param.Value = DBNull.Value;
                                }
                                else if (dbType == "timestamp" || dbType == "timestamp without time zone" || dbType == "datetime")
                                {
                                    if (DateTime.TryParse(staticValue, out var dt))
                                        param.Value = dt;
                                    else
                                        param.Value = DBNull.Value;
                                }
                                else if (dbType == "int" || dbType == "integer" || dbType == "bigint" || dbType == "smallint")
                                {
                                    if (int.TryParse(staticValue, out var intVal))
                                        param.Value = intVal;
                                    else
                                        param.Value = DBNull.Value;
                                }
                                else if (dbType == "decimal" || dbType == "numeric" || dbType == "float" || dbType == "double")
                                {
                                    if (decimal.TryParse(staticValue, out var decVal))
                                        param.Value = decVal;
                                    else
                                        param.Value = DBNull.Value;
                                }
                                else if (dbType == "bool" || dbType == "boolean")
                                {
                                    if (bool.TryParse(staticValue, out var boolVal))
                                        param.Value = boolVal;
                                    else
                                        param.Value = DBNull.Value;
                                }
                                else
                                {
                                    param.Value = staticValue;
                                }

                                parameters.Add(param);
                            
                        }
                        else
                        {
                            valueParts.Add($"@p{i}");
                            var param = connection.CreateCommand().CreateParameter();
                            param.ParameterName = $"@p{i}";

                            object value = rowValues[i];

                            // Type conversion logic
                            if (value == null || value is DBNull)
                            {
                                param.Value = DBNull.Value;
                            }
                            else if (dbType == "timestamp" || dbType == "timestamp without time zone" || dbType == "datetime")
                            {
                                if (value is string s && DateTime.TryParse(s, out var dt))
                                    param.Value = dt;
                                else if (value is DateTime dtVal)
                                    param.Value = dtVal;
                                else
                                    param.Value = DBNull.Value;
                            }
                            else if (dbType == "int" || dbType == "integer" || dbType == "bigint" || dbType == "smallint")
                            {
                                if (value is string s && int.TryParse(s, out var intVal))
                                    param.Value = intVal;
                                else if (value is int || value is long || value is short)
                                    param.Value = value;
                                else
                                    param.Value = DBNull.Value;
                            }
                            else if (dbType == "decimal" || dbType == "numeric" || dbType == "float" || dbType == "double")
                            {
                                if (value is string s && decimal.TryParse(s, out var decVal))
                                    param.Value = decVal;
                                else if (value is float || value is double || value is decimal)
                                    param.Value = value;
                                else
                                    param.Value = DBNull.Value;
                            }
                            else if (dbType == "bool" || dbType == "boolean")
                            {
                                if (value is string s && bool.TryParse(s, out var boolVal))
                                    param.Value = boolVal;
                                else if (value is bool)
                                    param.Value = value;
                                else
                                    param.Value = DBNull.Value;
                            }
                            else
                            {
                                // Default: treat as string
                                param.Value = value.ToString();
                            }

                            parameters.Add(param);
                        }
                    }

                    var tableName = string.IsNullOrEmpty(config.SchemaName) ? config.TableName : $"{config.SchemaName}.{config.TableName}";
                    string insertSql = $"INSERT INTO {tableName} ({columnNames}) VALUES ({string.Join(", ", valueParts)})";

                    using var cmd = connection.CreateCommand();
                    cmd.CommandText = insertSql;
                    foreach (var param in parameters)
                        cmd.Parameters.Add(param);
                    cmd.Transaction = transaction;
                    cmd.ExecuteNonQuery();
                }
                transaction.Commit();
            }
            catch
            {
                transaction.Rollback();
                throw;
            }
        }

        private static IDbConnection CreateConnection(DatabaseConnectionConfig config)
        {
            return config.DatabaseType switch
            {
                DatabaseType.SqlServer => new SqlConnection(config.ConnectionString),
                DatabaseType.MySQL => new MySqlConnection(config.ConnectionString),
                DatabaseType.PostgreSQL => new NpgsqlConnection(config.ConnectionString),
                _ => throw new NotSupportedException($"Database type {config.DatabaseType} not supported")
            };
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
}
