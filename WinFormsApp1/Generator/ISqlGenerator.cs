using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using WinFormsApp1.Configs;
using WinFormsApp1.DTO;

namespace WinFormsApp1.Generator
{

    // Enhanced SQL Generator with lookup support
    public interface ISqlGenerator
    {
        string GenerateCreateTableScript(DatabaseTableConfig config);
        string GenerateInsertPrefix(DatabaseTableConfig config);
        string FormatValue(string value, ExcelColumnMappingDto mapping, IXLWorksheet worksheet, int row);
    }
}
