using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using ExcelTOSQLUtility.DTO;
using ExcelTOSQLUtility.Enums;

namespace ExcelTOSQLUtility.Configs
{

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
}
