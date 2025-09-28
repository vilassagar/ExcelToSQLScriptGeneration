using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ExcelTOSQLUtility.Enums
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
}
