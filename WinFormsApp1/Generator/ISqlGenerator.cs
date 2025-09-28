using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using ExcelTOSQLUtility.Configs;
using ExcelTOSQLUtility.DTO;

namespace ExcelTOSQLUtility.Generator
{

    // Enhanced SQL Generator with lookup support
    public interface ISqlGenerator
    {
        string GenerateCreateTableScript(DatabaseTableConfig config);
        string GenerateInsertPrefix(DatabaseTableConfig config);
        string FormatValue(string value, ExcelColumnMappingDto mapping, IXLWorksheet worksheet, int row);
    }
}
