using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ExcelTOSQLUtility.DTO
{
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


}
