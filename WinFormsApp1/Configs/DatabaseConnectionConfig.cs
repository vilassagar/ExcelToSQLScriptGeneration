using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using ExcelTOSQLUtility.Enums;

namespace ExcelTOSQLUtility.Configs
{
    // Database connection configuration
    public class DatabaseConnectionConfig
    {
        public DatabaseType DatabaseType { get; set; }
        public string ConnectionString { get; set; }
        public string Server { get; set; }
        public string Database { get; set; }
        public string Username { get; set; }
        public string Password { get; set; }
        public int Port { get; set; }
    }
}
