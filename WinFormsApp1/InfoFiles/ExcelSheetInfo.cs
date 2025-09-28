using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ExcelTOSQLUtility.InfoFiles
{
    // Excel sheet information
    public class ExcelSheetInfo
    {
        public string SheetName { get; set; }
        public List<ExcelColumnInfo> Columns { get; set; } = new List<ExcelColumnInfo>();
        public int TotalRows { get; set; }
        public int DataRows => TotalRows - 1;
    }

}
