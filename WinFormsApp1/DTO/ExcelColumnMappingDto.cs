using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using ExcelTOSQLUtility.Enums;

namespace ExcelTOSQLUtility.DTO
{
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
}
