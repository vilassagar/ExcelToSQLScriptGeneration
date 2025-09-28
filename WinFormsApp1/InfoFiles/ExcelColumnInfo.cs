using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ExcelTOSQLUtility.InfoFiles
{

    public class ExcelColumnInfo
    {
        public string Name { get; set; }
        public int Index { get; set; }
        public string SampleValue { get; set; }
        public Type SuggestedDataType { get; set; }

        public override string ToString()
        {
            return $"{Index}. {Name}" + (!string.IsNullOrEmpty(SampleValue) ? $" (Sample: {SampleValue})" : "");
        }
    }
}
