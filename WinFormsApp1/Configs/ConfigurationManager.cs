using System;
using System.Collections.Generic;
using System.Configuration;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using WinFormsApp1.Enums;


namespace WinFormsApp1.Configs
{
    // Configuration manager for app.config
    public static class ConfigurationManager
    {
        public static DatabaseConnectionConfig GetDatabaseConnection(string connectionName)
        {
            var connectionString = System.Configuration.ConfigurationManager.ConnectionStrings[connectionName]?.ConnectionString;
            if (string.IsNullOrEmpty(connectionString))
                throw new ConfigurationErrorsException($"Connection string '{connectionName}' not found in app.config");

            var config = new DatabaseConnectionConfig
            {
                ConnectionString = connectionString
            };

            // Parse database type from connection string or app settings
            string dbType = System.Configuration.ConfigurationManager.AppSettings[$"{connectionName}_DatabaseType"];
            if (Enum.TryParse<DatabaseType>(dbType, out DatabaseType parsedType))
            {
                config.DatabaseType = parsedType;
            }

            return config;
        }
    }
}
