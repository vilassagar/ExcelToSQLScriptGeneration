using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using WinFormsApp1.DTO;

namespace WinFormsApp1.InfoFiles
{
    // Database table information
    public class DatabaseTableInfo
    {
        public string TableName { get; set; }
        public string SchemaName { get; set; }
        public List<ColumnDefinitionDto> Columns { get; set; } = new List<ColumnDefinitionDto>();
        public string FullTableName => string.IsNullOrEmpty(SchemaName) ? TableName : $"{SchemaName}.{TableName}";
    }
}
