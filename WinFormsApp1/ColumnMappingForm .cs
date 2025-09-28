
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelTOSQLUtility.Configs;
using ExcelTOSQLUtility.DTO;
using ExcelTOSQLUtility.Enums;

namespace ExcelTOSQLUtility
{
    public partial class ColumnMappingForm : Form
    {
        private List<string> excelColumns;
        private DatabaseTableConfig config;

        private DataGridView dgvColumnMapping;
        private Button btnOK;
        private Button btnCancel;
        private Button btnAutoMap;

        public ColumnMappingForm(List<string> excelColumns, DatabaseTableConfig config)
        {
            this.excelColumns = excelColumns;
            this.config = config;
            InitializeComponent();
            LoadData();
        }

        

        private void SetupDataGridView()
        {
            // Excel Column dropdown
            var excelColumnCol = new DataGridViewComboBoxColumn();
            excelColumnCol.Name = "ExcelColumn";
            excelColumnCol.HeaderText = "Excel Column";
            excelColumnCol.Width = 150;
            excelColumnCol.Items.Add("(None - Use Default)");
            foreach (string col in excelColumns)
            {
                excelColumnCol.Items.Add(col);
            }

            // Database Column Name
            var dbColumnCol = new DataGridViewTextBoxColumn();
            dbColumnCol.Name = "DatabaseColumn";
            dbColumnCol.HeaderText = "Database Column";
            dbColumnCol.Width = 150;

            // Data Type dropdown
            var dataTypeCol = new DataGridViewComboBoxColumn();
            dataTypeCol.Name = "DataType";
            dataTypeCol.HeaderText = "Data Type";
            dataTypeCol.Width = 120;
            dataTypeCol.Items.AddRange(GetDataTypesForDatabase());

            // Default Value
            var defaultValueCol = new DataGridViewTextBoxColumn();
            defaultValueCol.Name = "DefaultValue";
            defaultValueCol.HeaderText = "Default Value";
            defaultValueCol.Width = 120;

            // Nullable checkbox
            var nullableCol = new DataGridViewCheckBoxColumn();
            nullableCol.Name = "IsNullable";
            nullableCol.HeaderText = "Nullable";
            nullableCol.Width = 70;

            // Primary Key checkbox
            var pkCol = new DataGridViewCheckBoxColumn();
            pkCol.Name = "IsPrimaryKey";
            pkCol.HeaderText = "Primary Key";
            pkCol.Width = 90;

            dgvColumnMapping.Columns.AddRange(new DataGridViewColumn[] {
                excelColumnCol, dbColumnCol, dataTypeCol, defaultValueCol, nullableCol, pkCol
            });
        }

        private string[] GetDataTypesForDatabase()
        {
            return config.DatabaseType switch
            {
                DatabaseType.SqlServer => new string[] { "INT", "BIGINT", "VARCHAR(255)", "NVARCHAR(255)",
                    "DATETIME2", "BIT", "DECIMAL(10,2)", "FLOAT" },
                DatabaseType.MySQL => new string[] { "INT", "BIGINT", "VARCHAR(255)", "TEXT",
                    "DATETIME", "BOOLEAN", "DECIMAL(10,2)", "DOUBLE" },
                DatabaseType.PostgreSQL => new string[] { "INTEGER", "BIGINT", "VARCHAR(255)", "TEXT",
                    "TIMESTAMP", "BOOLEAN", "DECIMAL(10,2)", "DOUBLE PRECISION" },
                DatabaseType.Oracle => new string[] { "NUMBER(10)", "NUMBER(19)", "VARCHAR2(255)", "CLOB",
                    "DATE", "NUMBER(1)", "NUMBER(10,2)", "BINARY_FLOAT" },
                _ => new string[] { "VARCHAR(255)", "INT", "DATETIME", "BIT" }
            };
        }

        private void LoadData()
        {
            // Load existing mappings if any
            foreach (var mapping in config.ColumnMappings)
            {
                int rowIndex = dgvColumnMapping.Rows.Add();
                var row = dgvColumnMapping.Rows[rowIndex];

                row.Cells["ExcelColumn"].Value = mapping.UseDefaultValue ? "(None - Use Default)" : mapping.ExcelColumnName;
                row.Cells["DatabaseColumn"].Value = mapping.DatabaseColumn.ColumnName;
                row.Cells["DataType"].Value = mapping.DatabaseColumn.DataType;
                row.Cells["DefaultValue"].Value = mapping.DatabaseColumn.DefaultValue;
                row.Cells["IsNullable"].Value = mapping.DatabaseColumn.IsNullable;
                row.Cells["IsPrimaryKey"].Value = mapping.DatabaseColumn.IsPrimaryKey;
            }
        }

        private void BtnAutoMap_Click(object sender, EventArgs e)
        {
            dgvColumnMapping.Rows.Clear();

            foreach (string excelCol in excelColumns)
            {
                int rowIndex = dgvColumnMapping.Rows.Add();
                var row = dgvColumnMapping.Rows[rowIndex];

                row.Cells["ExcelColumn"].Value = excelCol;
                row.Cells["DatabaseColumn"].Value = excelCol.Replace(" ", "_").Replace("-", "_");
                row.Cells["DataType"].Value = "VARCHAR(255)";
                row.Cells["DefaultValue"].Value = "";
                row.Cells["IsNullable"].Value = true;
                row.Cells["IsPrimaryKey"].Value = false;
            }
        }

        private void BtnOK_Click(object sender, EventArgs e)
        {
            try
            {
                BuildConfiguration();
                this.DialogResult = DialogResult.OK;
                this.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error validating configuration: {ex.Message}", "Validation Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BuildConfiguration()
        {
            config.Columns.Clear();
            config.ColumnMappings.Clear();

            foreach (DataGridViewRow row in dgvColumnMapping.Rows)
            {
                if (row.IsNewRow) continue;

                string excelColumn = row.Cells["ExcelColumn"].Value?.ToString();
                string dbColumn = row.Cells["DatabaseColumn"].Value?.ToString()?.Trim();
                string dataType = row.Cells["DataType"].Value?.ToString();
                string defaultValue = row.Cells["DefaultValue"].Value?.ToString()?.Trim();
                bool isNullable = row.Cells["IsNullable"].Value is bool nullable ? nullable : true;
                bool isPrimaryKey = row.Cells["IsPrimaryKey"].Value is bool pk ? pk : false;

                var columnDef = new ColumnDefinitionDto
                {
                    ColumnName = dbColumn,
                    DataType = dataType,
                    DefaultValue = defaultValue,
                    IsNullable = isNullable,
                    IsPrimaryKey = isPrimaryKey
                };

                config.Columns.Add(columnDef);

                bool useDefault = excelColumn == "(None - Use Default)" || string.IsNullOrEmpty(excelColumn);
                int excelColumnIndex = useDefault ? -1 : excelColumns.IndexOf(excelColumn) + 1;

                var mapping = new ExcelColumnMappingDto
                {
                    ExcelColumnName = useDefault ? null : excelColumn,
                    ExcelColumnIndex = excelColumnIndex,
                    DatabaseColumn = columnDef,
                    UseDefaultValue = useDefault
                };

                config.ColumnMappings.Add(mapping);
            }
        }

        public DatabaseTableConfig GetConfiguration()
        {
            return config;
        }
    }


}
