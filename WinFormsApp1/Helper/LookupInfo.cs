using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ExcelTOSQLUtility.Helper
{
    // Helper class for lookup information
    // Helper class for lookup information
    public class LookupInfo
    {
        public string DatabaseColumn { get; set; }
        public string LookupTable { get; set; }
        public string LookupColumn { get; set; }
        public string WhereColumn { get; set; }
        public string ExcelColumn { get; set; }
        public string DataType { get; set; }
    }
}
