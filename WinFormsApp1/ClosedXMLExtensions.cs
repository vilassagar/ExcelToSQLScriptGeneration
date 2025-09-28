using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ExcelTOSQLUtility
{
    // Extension methods for ClosedXML
    public static class ClosedXMLExtensions
    {
        public static string GetString(this IXLCell cell)
        {
            try
            {
                return cell.GetValue<string>() ?? "";
            }
            catch
            {
                return cell.Value.ToString() ?? "";
            }
        }
    }

}
