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
    // Enhanced Column Mapping Form
    public partial class EnhancedColumnMappingForm : Form
    {
        private List<string> excelColumns;
        private DatabaseTableConfig config;

        private DataGridView dgvColumnMapping;
        private Button btnAddColumn;
        private Button btnRemoveColumn;
        private Button btnAddLookup;
        private Button btnOK;
        private Button btnCancel;
        private ComboBox cmbPresetMappings;
        private TextBox txtSampleLookup;

        public EnhancedColumnMappingForm(List<string> excelColumns, DatabaseTableConfig config)
        {
            this.excelColumns = excelColumns;
            this.config = config;
            InitializeComponent();
            LoadData();
        }

        private void InitializeComponent()
        {
            this.Text = "Enhanced Column Mapping Configuration";
            this.Size = new Size(1000, 700);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.Sizable;

            var lblTitle = new Label();
            lblTitle.Text = "Configure Advanced Column Mappings";
            lblTitle.Location = new Point(20, 20);
            lblTitle.Size = new Size(400, 20);
            lblTitle.Font = new Font("Segoe UI", 12, FontStyle.Bold);

            // Preset mappings
            var lblPreset = new Label();
            lblPreset.Text = "Quick Setup:";
            lblPreset.Location = new Point(20, 50);
            lblPreset.Size = new Size(80, 20);

            cmbPresetMappings = new ComboBox();
            cmbPresetMappings.Location = new Point(110, 48);
            cmbPresetMappings.Size = new Size(200, 25);
            cmbPresetMappings.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbPresetMappings.Items.AddRange(new string[] {
                "Auto Map All",
                "Districts/Blocks Template",
                "User Management Template",
                "Product Catalog Template"
            });
            cmbPresetMappings.SelectedIndexChanged += CmbPresetMappings_SelectedIndexChanged;

            // Sample lookup explanation
            var lblSample = new Label();
            lblSample.Text = "Sample Lookup Query:";
            lblSample.Location = new Point(350, 50);
            lblSample.Size = new Size(130, 20);

            txtSampleLookup = new TextBox();
            txtSampleLookup.Location = new Point(490, 48);
            txtSampleLookup.Size = new Size(480, 25);
            txtSampleLookup.ReadOnly = true;
            txtSampleLookup.Text = "(SELECT id FROM districts WHERE code = 'ExcelValue')";
            txtSampleLookup.BackColor = Color.LightYellow;

            // DataGridView for column mapping
            dgvColumnMapping = new DataGridView();
            dgvColumnMapping.Location = new Point(20, 85);
            dgvColumnMapping.Size = new Size(940, 480);
            dgvColumnMapping.AutoGenerateColumns = false;
            dgvColumnMapping.AllowUserToAddRows = false;
            dgvColumnMapping.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgvColumnMapping.MultiSelect = false;

            SetupDataGridView();

            // Control buttons
            btnAddColumn = new Button();
            btnAddColumn.Text = "Add Column";
            btnAddColumn.Location = new Point(20, 580);
            btnAddColumn.Size = new Size(100, 30);
            btnAddColumn.Click += BtnAddColumn_Click;

            btnRemoveColumn = new Button();
            btnRemoveColumn.Text = "Remove";
            btnRemoveColumn.Location = new Point(130, 580);
            btnRemoveColumn.Size = new Size(80, 30);
            btnRemoveColumn.Click += BtnRemoveColumn_Click;

            btnAddLookup = new Button();
            btnAddLookup.Text = "Add Lookup";
            btnAddLookup.Location = new Point(220, 580);
            btnAddLookup.Size = new Size(100, 30);
            btnAddLookup.Click += BtnAddLookup_Click;

            // Dialog buttons
            btnOK = new Button();
            btnOK.Text = "OK";
            btnOK.Location = new Point(800, 580);
            btnOK.Size = new Size(75, 30);
            btnOK.DialogResult = DialogResult.OK;
            btnOK.Click += BtnOK_Click;

            btnCancel = new Button();
            btnCancel.Text = "Cancel";
            btnCancel.Location = new Point(885, 580);
            btnCancel.Size = new Size(75, 30);
            btnCancel.DialogResult = DialogResult.Cancel;

            this.Controls.AddRange(new Control[] {
                lblTitle, lblPreset, cmbPresetMappings, lblSample, txtSampleLookup,
                dgvColumnMapping, btnAddColumn, btnRemoveColumn, btnAddLookup, btnOK, btnCancel
            });

            this.AcceptButton = btnOK;
            this.CancelButton = btnCancel;
        }

        private void SetupDataGridView()
        {
            // Database Column Name
            var dbColumnCol = new DataGridViewTextBoxColumn();
            dbColumnCol.Name = "DatabaseColumn";
            dbColumnCol.HeaderText = "Database Column";
            dbColumnCol.Width = 120;

            // Mapping Type dropdown
            var mappingTypeCol = new DataGridViewComboBoxColumn();
            mappingTypeCol.Name = "MappingType";
            mappingTypeCol.HeaderText = "Type";
            mappingTypeCol.Width = 100;
            mappingTypeCol.Items.AddRange(new string[] {
                "DirectMapping", "StaticValue", "LookupQuery", "Formula", "AutoIncrement"
            });

            // Excel Column dropdown
            var excelColumnCol = new DataGridViewComboBoxColumn();
            excelColumnCol.Name = "ExcelColumn";
            excelColumnCol.HeaderText = "Excel Column";
            excelColumnCol.Width = 120;
            excelColumnCol.Items.Add("(None)");
            foreach (string col in excelColumns)
            {
                excelColumnCol.Items.Add(col);
            }

            // Static Value
            var staticValueCol = new DataGridViewTextBoxColumn();
            staticValueCol.Name = "StaticValue";
            staticValueCol.HeaderText = "Static Value";
            staticValueCol.Width = 100;

            // Lookup Table
            var lookupTableCol = new DataGridViewTextBoxColumn();
            lookupTableCol.Name = "LookupTable";
            lookupTableCol.HeaderText = "Lookup Table";
            lookupTableCol.Width = 100;

            // Lookup Column
            var lookupColumnCol = new DataGridViewTextBoxColumn();
            lookupColumnCol.Name = "LookupColumn";
            lookupColumnCol.HeaderText = "Select Column";
            lookupColumnCol.Width = 100;

            // Lookup Condition Column
            var lookupConditionCol = new DataGridViewTextBoxColumn();
            lookupConditionCol.Name = "LookupConditionColumn";
            lookupConditionCol.HeaderText = "Where Column";
            lookupConditionCol.Width = 100;

            // Excel Lookup Column
            var excelLookupCol = new DataGridViewComboBoxColumn();
            excelLookupCol.Name = "ExcelLookupColumn";
            excelLookupCol.HeaderText = "Excel Lookup";
            excelLookupCol.Width = 100;
            excelLookupCol.Items.Add("(None)");
            foreach (string col in excelColumns)
            {
                excelLookupCol.Items.Add(col);
            }

            // Data Type
            var dataTypeCol = new DataGridViewTextBoxColumn();
            dataTypeCol.Name = "DataType";
            dataTypeCol.HeaderText = "Data Type";
            dataTypeCol.Width = 80;

            dgvColumnMapping.Columns.AddRange(new DataGridViewColumn[] {
                dbColumnCol, mappingTypeCol, excelColumnCol, staticValueCol,
                lookupTableCol, lookupColumnCol, lookupConditionCol, excelLookupCol, dataTypeCol
            });

            dgvColumnMapping.CellValueChanged += DgvColumnMapping_CellValueChanged;
        }

        private void LoadData()
        {
            // Load existing mappings if any
            foreach (var mapping in config.ColumnMappings)
            {
                int rowIndex = dgvColumnMapping.Rows.Add();
                var row = dgvColumnMapping.Rows[rowIndex];

                row.Cells["DatabaseColumn"].Value = mapping.DatabaseColumn.ColumnName;
                row.Cells["MappingType"].Value = mapping.MappingType.ToString();
                row.Cells["ExcelColumn"].Value = mapping.ExcelColumnName ?? "(None)";
                row.Cells["StaticValue"].Value = mapping.StaticValue;
                row.Cells["LookupTable"].Value = mapping.LookupTable;
                row.Cells["LookupColumn"].Value = mapping.LookupColumn;
                row.Cells["LookupConditionColumn"].Value = mapping.LookupConditionColumn;
                row.Cells["ExcelLookupColumn"].Value = mapping.ExcelLookupColumn ?? "(None)";
                row.Cells["DataType"].Value = mapping.DatabaseColumn.DataType;
            }

            // If no existing mappings and we have database schema, load those
            if (config.ColumnMappings.Count == 0 && config.Columns.Count > 0)
            {
                foreach (var dbCol in config.Columns)
                {
                    int rowIndex = dgvColumnMapping.Rows.Add();
                    var row = dgvColumnMapping.Rows[rowIndex];

                    row.Cells["DatabaseColumn"].Value = dbCol.ColumnName;
                    row.Cells["MappingType"].Value = "DirectMapping";
                    row.Cells["ExcelColumn"].Value = "(None)";
                    row.Cells["DataType"].Value = dbCol.DataType;
                }
            }
        }

        private void CmbPresetMappings_SelectedIndexChanged(object sender, EventArgs e)
        {
            switch (cmbPresetMappings.SelectedIndex)
            {
                case 0: // Auto Map All
                    AutoMapAllColumns();
                    break;
                case 1: // Districts/Blocks Template
                    CreateDistrictsBlocksTemplate();
                    break;
                case 2: // User Management Template
                    CreateUserManagementTemplate();
                    break;
                case 3: // Product Catalog Template
                    CreateProductCatalogTemplate();
                    break;
            }
        }

        private void AutoMapAllColumns()
        {
            dgvColumnMapping.Rows.Clear();

            foreach (string excelCol in excelColumns)
            {
                int rowIndex = dgvColumnMapping.Rows.Add();
                var row = dgvColumnMapping.Rows[rowIndex];

                row.Cells["DatabaseColumn"].Value = excelCol.Replace(" ", "_").Replace("-", "_").ToLower();
                row.Cells["MappingType"].Value = "DirectMapping";
                row.Cells["ExcelColumn"].Value = excelCol;
                row.Cells["DataType"].Value = "TEXT";
            }
        }

        private void CreateDistrictsBlocksTemplate()
        {
            dgvColumnMapping.Rows.Clear();

            // Example for your districts/blocks scenario
            var templateMappings = new[]
            {
                new { DB = "id", Type = "AutoIncrement", Excel = "(None)", Static = "", Lookup = "", LookupCol = "", Where = "", ExcelLookup = "(None)", DataType = "SERIAL" },
                new { DB = "name", Type = "DirectMapping", Excel = FindBestMatch(new[] { "name", "block_name", "taluka" }), Static = "", Lookup = "", LookupCol = "", Where = "", ExcelLookup = "(None)", DataType = "TEXT" },
                new { DB = "district_id", Type = "LookupQuery", Excel = "(None)", Static = "", Lookup = "public.districts", LookupCol = "id", Where = "code", ExcelLookup = FindBestMatch(new[] { "district_code", "code", "district" }), DataType = "INTEGER" },
                new { DB = "created_at", Type = "StaticValue", Excel = "(None)", Static = "NOW()", Lookup = "", LookupCol = "", Where = "", ExcelLookup = "(None)", DataType = "TIMESTAMP" },
                new { DB = "updated_at", Type = "StaticValue", Excel = "(None)", Static = "NOW()", Lookup = "", LookupCol = "", Where = "", ExcelLookup = "(None)", DataType = "TIMESTAMP" },
                new { DB = "is_active", Type = "StaticValue", Excel = "(None)", Static = "true", Lookup = "", LookupCol = "", Where = "", ExcelLookup = "(None)", DataType = "BOOLEAN" },
                new { DB = "code", Type = "DirectMapping", Excel = FindBestMatch(new[] { "code", "block_code", "taluka_code" }), Static = "", Lookup = "", LookupCol = "", Where = "", ExcelLookup = "(None)", DataType = "VARCHAR(10)" }
            };

            foreach (var mapping in templateMappings)
            {
                int rowIndex = dgvColumnMapping.Rows.Add();
                var row = dgvColumnMapping.Rows[rowIndex];

                row.Cells["DatabaseColumn"].Value = mapping.DB;
                row.Cells["MappingType"].Value = mapping.Type;
                row.Cells["ExcelColumn"].Value = mapping.Excel;
                row.Cells["StaticValue"].Value = mapping.Static;
                row.Cells["LookupTable"].Value = mapping.Lookup;
                row.Cells["LookupColumn"].Value = mapping.LookupCol;
                row.Cells["LookupConditionColumn"].Value = mapping.Where;
                row.Cells["ExcelLookupColumn"].Value = mapping.ExcelLookup;
                row.Cells["DataType"].Value = mapping.DataType;
            }

            txtSampleLookup.Text = "(SELECT id FROM public.districts WHERE code = Excel[district_code])";
        }

        private void CreateUserManagementTemplate()
        {
            dgvColumnMapping.Rows.Clear();

            var templateMappings = new[]
            {
                new { DB = "id", Type = "AutoIncrement", Excel = "(None)", Static = "", DataType = "SERIAL" },
                new { DB = "username", Type = "DirectMapping", Excel = FindBestMatch(new[] { "username", "user", "email" }), Static = "", DataType = "VARCHAR(255)" },
                new { DB = "email", Type = "DirectMapping", Excel = FindBestMatch(new[] { "email", "email_address" }), Static = "", DataType = "VARCHAR(255)" },
                new { DB = "full_name", Type = "DirectMapping", Excel = FindBestMatch(new[] { "name", "full_name", "display_name" }), Static = "", DataType = "VARCHAR(255)" },
                new { DB = "created_at", Type = "StaticValue", Excel = "(None)", Static = "NOW()", DataType = "TIMESTAMP" },
                new { DB = "is_active", Type = "StaticValue", Excel = "(None)", Static = "true", DataType = "BOOLEAN" }
            };

            foreach (var mapping in templateMappings)
            {
                int rowIndex = dgvColumnMapping.Rows.Add();
                var row = dgvColumnMapping.Rows[rowIndex];

                row.Cells["DatabaseColumn"].Value = mapping.DB;
                row.Cells["MappingType"].Value = mapping.Type;
                row.Cells["ExcelColumn"].Value = mapping.Excel;
                row.Cells["StaticValue"].Value = mapping.Static;
                row.Cells["DataType"].Value = mapping.DataType;
            }
        }

        private void CreateProductCatalogTemplate()
        {
            dgvColumnMapping.Rows.Clear();

            var templateMappings = new[]
            {
                new { DB = "id", Type = "AutoIncrement", Excel = "(None)", Static = "", DataType = "SERIAL" },
                new { DB = "product_name", Type = "DirectMapping", Excel = FindBestMatch(new[] { "name", "product_name", "title" }), Static = "", DataType = "VARCHAR(255)" },
                new { DB = "price", Type = "DirectMapping", Excel = FindBestMatch(new[] { "price", "cost", "amount" }), Static = "", DataType = "DECIMAL(10,2)" },
                new { DB = "category_id", Type = "LookupQuery", Excel = "(None)", Static = "", DataType = "INTEGER" },
                new { DB = "description", Type = "DirectMapping", Excel = FindBestMatch(new[] { "description", "desc", "details" }), Static = "", DataType = "TEXT" },
                new { DB = "stock_quantity", Type = "DirectMapping", Excel = FindBestMatch(new[] { "stock", "quantity", "qty" }), Static = "0", DataType = "INTEGER" },
                new { DB = "is_active", Type = "StaticValue", Excel = "(None)", Static = "true", DataType = "BOOLEAN" }
            };

            foreach (var mapping in templateMappings)
            {
                int rowIndex = dgvColumnMapping.Rows.Add();
                var row = dgvColumnMapping.Rows[rowIndex];

                row.Cells["DatabaseColumn"].Value = mapping.DB;
                row.Cells["MappingType"].Value = mapping.Type;
                row.Cells["ExcelColumn"].Value = mapping.Excel;
                row.Cells["StaticValue"].Value = mapping.Static;
                row.Cells["DataType"].Value = mapping.DataType;
            }
        }

        private string FindBestMatch(string[] searchTerms)
        {
            foreach (string term in searchTerms)
            {
                var match = excelColumns.FirstOrDefault(col =>
                    col.Equals(term, StringComparison.OrdinalIgnoreCase) ||
                    col.ToLower().Contains(term.ToLower()) ||
                    term.ToLower().Contains(col.ToLower()));
                if (match != null) return match;
            }
            return "(None)";
        }

        private void DgvColumnMapping_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && e.ColumnIndex >= 0)
            {
                var row = dgvColumnMapping.Rows[e.RowIndex];
                var mappingType = row.Cells["MappingType"].Value?.ToString();

                // Update cell styles and readonly status based on mapping type
                SetRowStyleBasedOnMappingType(row, mappingType);
            }
        }

        private void SetRowStyleBasedOnMappingType(DataGridViewRow row, string mappingType)
        {
            // Reset all cells to default
            foreach (DataGridViewCell cell in row.Cells)
            {
                cell.ReadOnly = false;
                cell.Style.BackColor = Color.White;
            }

            // Set styles based on mapping type
            switch (mappingType)
            {
                case "DirectMapping":
                    row.Cells["StaticValue"].ReadOnly = true;
                    row.Cells["LookupTable"].ReadOnly = true;
                    row.Cells["LookupColumn"].ReadOnly = true;
                    row.Cells["LookupConditionColumn"].ReadOnly = true;
                    row.Cells["ExcelLookupColumn"].ReadOnly = true;

                    row.Cells["StaticValue"].Style.BackColor = Color.LightGray;
                    row.Cells["LookupTable"].Style.BackColor = Color.LightGray;
                    row.Cells["LookupColumn"].Style.BackColor = Color.LightGray;
                    row.Cells["LookupConditionColumn"].Style.BackColor = Color.LightGray;
                    row.Cells["ExcelLookupColumn"].Style.BackColor = Color.LightGray;
                    break;

                case "StaticValue":
                    row.Cells["ExcelColumn"].Value = "(None)";
                    row.Cells["ExcelColumn"].ReadOnly = true;
                    row.Cells["LookupTable"].ReadOnly = true;
                    row.Cells["LookupColumn"].ReadOnly = true;
                    row.Cells["LookupConditionColumn"].ReadOnly = true;
                    row.Cells["ExcelLookupColumn"].ReadOnly = true;

                    row.Cells["ExcelColumn"].Style.BackColor = Color.LightGray;
                    row.Cells["LookupTable"].Style.BackColor = Color.LightGray;
                    row.Cells["LookupColumn"].Style.BackColor = Color.LightGray;
                    row.Cells["LookupConditionColumn"].Style.BackColor = Color.LightGray;
                    row.Cells["ExcelLookupColumn"].Style.BackColor = Color.LightGray;
                    row.Cells["StaticValue"].Style.BackColor = Color.LightYellow;
                    break;

                case "LookupQuery":
                    row.Cells["ExcelColumn"].Value = "(None)";
                    row.Cells["ExcelColumn"].ReadOnly = true;
                    row.Cells["StaticValue"].ReadOnly = true;

                    row.Cells["ExcelColumn"].Style.BackColor = Color.LightGray;
                    row.Cells["StaticValue"].Style.BackColor = Color.LightGray;
                    row.Cells["LookupTable"].Style.BackColor = Color.LightYellow;
                    row.Cells["LookupColumn"].Style.BackColor = Color.LightYellow;
                    row.Cells["LookupConditionColumn"].Style.BackColor = Color.LightYellow;
                    row.Cells["ExcelLookupColumn"].Style.BackColor = Color.LightYellow;
                    break;

                case "AutoIncrement":
                    row.Cells["ExcelColumn"].Value = "(None)";
                    row.Cells["ExcelColumn"].ReadOnly = true;
                    row.Cells["StaticValue"].ReadOnly = true;
                    row.Cells["LookupTable"].ReadOnly = true;
                    row.Cells["LookupColumn"].ReadOnly = true;
                    row.Cells["LookupConditionColumn"].ReadOnly = true;
                    row.Cells["ExcelLookupColumn"].ReadOnly = true;

                    // All fields disabled for auto-increment - database handles this
                    row.Cells["ExcelColumn"].Style.BackColor = Color.LightGray;
                    row.Cells["StaticValue"].Style.BackColor = Color.LightGray;
                    row.Cells["LookupTable"].Style.BackColor = Color.LightGray;
                    row.Cells["LookupColumn"].Style.BackColor = Color.LightGray;
                    row.Cells["LookupConditionColumn"].Style.BackColor = Color.LightGray;
                    row.Cells["ExcelLookupColumn"].Style.BackColor = Color.LightGray;
                    row.Cells["DatabaseColumn"].Style.BackColor = Color.LightBlue;
                    break;
            }
        }

        private void BtnAddColumn_Click(object sender, EventArgs e)
        {
            int rowIndex = dgvColumnMapping.Rows.Add();
            var row = dgvColumnMapping.Rows[rowIndex];

            row.Cells["DatabaseColumn"].Value = "new_column";
            row.Cells["MappingType"].Value = "DirectMapping";
            row.Cells["ExcelColumn"].Value = "(None)";
            row.Cells["DataType"].Value = "TEXT";

            dgvColumnMapping.CurrentCell = row.Cells["DatabaseColumn"];
            dgvColumnMapping.BeginEdit(true);
        }

        private void BtnRemoveColumn_Click(object sender, EventArgs e)
        {
            if (dgvColumnMapping.SelectedRows.Count > 0)
            {
                foreach (DataGridViewRow row in dgvColumnMapping.SelectedRows)
                {
                    if (!row.IsNewRow)
                    {
                        dgvColumnMapping.Rows.Remove(row);
                    }
                }
            }
        }

        private void BtnAddLookup_Click(object sender, EventArgs e)
        {
            using (var lookupForm = new LookupQueryBuilderForm(excelColumns))
            {
                if (lookupForm.ShowDialog() == DialogResult.OK)
                {
                    var lookupInfo = lookupForm.GetLookupInfo();

                    int rowIndex = dgvColumnMapping.Rows.Add();
                    var row = dgvColumnMapping.Rows[rowIndex];

                    row.Cells["DatabaseColumn"].Value = lookupInfo.DatabaseColumn;
                    row.Cells["MappingType"].Value = "LookupQuery";
                    row.Cells["ExcelColumn"].Value = "(None)";
                    row.Cells["LookupTable"].Value = lookupInfo.LookupTable;
                    row.Cells["LookupColumn"].Value = lookupInfo.LookupColumn;
                    row.Cells["LookupConditionColumn"].Value = lookupInfo.WhereColumn;
                    row.Cells["ExcelLookupColumn"].Value = lookupInfo.ExcelColumn;
                    row.Cells["DataType"].Value = lookupInfo.DataType;

                    SetRowStyleBasedOnMappingType(row, "LookupQuery");
                }
            }
        }

        private void BtnOK_Click(object sender, EventArgs e)
        {
            try
            {
                if (ValidateMapping())
                {
                    BuildConfiguration();
                    this.DialogResult = DialogResult.OK;
                    this.Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error validating configuration: {ex.Message}", "Validation Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private bool ValidateMapping()
        {
            if (dgvColumnMapping.Rows.Count == 0)
            {
                MessageBox.Show("Please add at least one column mapping.", "Validation Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            var duplicateColumns = new HashSet<string>();

            foreach (DataGridViewRow row in dgvColumnMapping.Rows)
            {
                if (row.IsNewRow) continue;

                string dbColumn = row.Cells["DatabaseColumn"].Value?.ToString()?.Trim();
                string mappingType = row.Cells["MappingType"].Value?.ToString();

                if (string.IsNullOrEmpty(dbColumn))
                {
                    MessageBox.Show("Database column name cannot be empty.", "Validation Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }

                if (duplicateColumns.Contains(dbColumn.ToLower()))
                {
                    MessageBox.Show($"Duplicate database column name: {dbColumn}", "Validation Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
                duplicateColumns.Add(dbColumn.ToLower());

                // Validate lookup queries
                if (mappingType == "LookupQuery")
                {
                    string lookupTable = row.Cells["LookupTable"].Value?.ToString();
                    string lookupColumn = row.Cells["LookupColumn"].Value?.ToString();
                    string whereColumn = row.Cells["LookupConditionColumn"].Value?.ToString();
                    string excelLookupColumn = row.Cells["ExcelLookupColumn"].Value?.ToString();

                    if (string.IsNullOrEmpty(lookupTable) || string.IsNullOrEmpty(lookupColumn) ||
                        string.IsNullOrEmpty(whereColumn) || excelLookupColumn == "(None)")
                    {
                        MessageBox.Show($"Lookup query for column '{dbColumn}' is incomplete. Please fill in all lookup fields.",
                            "Validation Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                }
            }

            return true;
        }

        private void BuildConfiguration()
        {
            config.Columns.Clear();
            config.ColumnMappings.Clear();

            foreach (DataGridViewRow row in dgvColumnMapping.Rows)
            {
                if (row.IsNewRow) continue;

                string dbColumnName = row.Cells["DatabaseColumn"].Value?.ToString()?.Trim();
                string mappingType = row.Cells["MappingType"].Value?.ToString();
                string dataType = row.Cells["DataType"].Value?.ToString() ?? "TEXT";

                var columnDef = new ColumnDefinitionDto
                {
                    ColumnName = dbColumnName,
                    DataType = dataType,
                    IsNullable = true
                };

                config.Columns.Add(columnDef);

                var mappingTypeEnum = Enum.Parse<ColumnMappingType>(mappingType);
                string excelColumn = row.Cells["ExcelColumn"].Value?.ToString();
                string staticValue = row.Cells["StaticValue"].Value?.ToString();
                string lookupTable = row.Cells["LookupTable"].Value?.ToString();
                string lookupColumn = row.Cells["LookupColumn"].Value?.ToString();
                string lookupConditionColumn = row.Cells["LookupConditionColumn"].Value?.ToString();
                string excelLookupColumn = row.Cells["ExcelLookupColumn"].Value?.ToString();

                var mapping = new ExcelColumnMappingDto
                {
                    DatabaseColumn = columnDef,
                    MappingType = mappingTypeEnum,
                    ExcelColumnName = excelColumn == "(None)" ? null : excelColumn,
                    ExcelColumnIndex = excelColumn == "(None)" ? -1 : excelColumns.IndexOf(excelColumn) + 1,
                    StaticValue = staticValue,
                    LookupTable = lookupTable,
                    LookupColumn = lookupColumn,
                    LookupConditionColumn = lookupConditionColumn,
                    ExcelLookupColumn = excelLookupColumn == "(None)" ? null : excelLookupColumn,
                    ExcelLookupColumnIndex = excelLookupColumn == "(None)" ? -1 : excelColumns.IndexOf(excelLookupColumn) + 1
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
