using ClosedXML.Excel;
using System.ComponentModel;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using System.Configuration;
using System.Drawing;
using System.IO;
using ExcelTOSQLUtility.Configs;
using ExcelTOSQLUtility.Services;
using ExcelTOSQLUtility.InfoFiles;
using ExcelTOSQLUtility.DTO;
using ExcelTOSQLUtility.Enums;
using ExcelTOSQLUtility.Generator;



namespace ExcelTOSQLUtility
{
    public partial class Form1 : Form
    {
        private string selectedExcelFilePath;
        private List<string> sheetNames = new List<string>();
        private List<string> columnHeaders = new List<string>();
        private DatabaseTableConfig config = new DatabaseTableConfig();
        private DatabaseService databaseService;
        private List<DatabaseTableInfo> availableTables = new List<DatabaseTableInfo>();

        // UI Controls
        private Label lblTitle;
        private GroupBox grpFileSelection;
        private TextBox txtFilePath;
        private Button btnBrowse;
        private Button btnSelectSheet;
        private Label lblSelectedSheet;

        // Enhanced Database Settings Group
        private GroupBox grpDatabaseSettings;
        private ComboBox cmbConnectionString;
        private Button btnTestConnection;
        private Label lblConnectionStatus;
        private ComboBox cmbDatabaseType;
        private ComboBox cmbExistingTables;
        private Button btnLoadFromDB;
        private TextBox txtTableName;
        private TextBox txtSchemaName;

        private GroupBox grpColumnMapping;
        private Button btnConfigureColumns;
        private ListBox lstColumnMappings;
        private Button btnGenerateSQL;
        private Button btnDirectInsert;
        private ProgressBar progressBar;
        private Label lblStatus;

        public Form1()
        {
            InitializeComponent();
        }

        private void InitializeComponent()
        {
            this.SuspendLayout();

            // Form properties
            this.Text = "Enhanced Excel to SQL Script Generator";
            this.Size = new Size(900, 800);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.Sizable;
            this.MinimumSize = new Size(900, 800);

            // Title
            lblTitle = new Label();
            lblTitle.Text = "Enhanced Excel to SQL Script Generator";
            lblTitle.Font = new Font("Segoe UI", 16, FontStyle.Bold);
            lblTitle.Location = new Point(20, 20);
            lblTitle.Size = new Size(500, 30);
            lblTitle.ForeColor = Color.DarkBlue;

            // File Selection Group
            CreateFileSelectionGroup();

            // Enhanced Database Settings Group
            CreateDatabaseSettingsGroup();

            // Column Mapping Group
            CreateColumnMappingGroup();

            // Generate SQL Section
            CreateGenerateSection();

            // Add all controls to form
            this.Controls.AddRange(new Control[] {
                lblTitle, grpFileSelection, grpDatabaseSettings, grpColumnMapping,
                btnGenerateSQL, btnDirectInsert, progressBar, lblStatus
            });

            this.ResumeLayout(false);
            LoadConnectionStrings();
        }

        private void CreateFileSelectionGroup()
        {
            grpFileSelection = new GroupBox();
            grpFileSelection.Text = "Excel File Selection";
            grpFileSelection.Location = new Point(20, 60);
            grpFileSelection.Size = new Size(840, 120);

            txtFilePath = new TextBox();
            txtFilePath.Location = new Point(20, 30);
            txtFilePath.Size = new Size(600, 25);
            txtFilePath.ReadOnly = true;
            txtFilePath.BackColor = Color.White;

            btnBrowse = new Button();
            btnBrowse.Text = "Browse...";
            btnBrowse.Location = new Point(640, 28);
            btnBrowse.Size = new Size(80, 28);
            btnBrowse.UseVisualStyleBackColor = true;
            btnBrowse.Click += BtnBrowse_Click;

            btnSelectSheet = new Button();
            btnSelectSheet.Text = "Select Sheet";
            btnSelectSheet.Location = new Point(730, 28);
            btnSelectSheet.Size = new Size(90, 28);
            btnSelectSheet.UseVisualStyleBackColor = true;
            btnSelectSheet.Enabled = false;
            btnSelectSheet.Click += BtnSelectSheet_Click;

            lblSelectedSheet = new Label();
            lblSelectedSheet.Text = "No sheet selected";
            lblSelectedSheet.Location = new Point(20, 70);
            lblSelectedSheet.Size = new Size(700, 20);
            lblSelectedSheet.ForeColor = Color.DarkGreen;

            grpFileSelection.Controls.AddRange(new Control[] {
                txtFilePath, btnBrowse, btnSelectSheet, lblSelectedSheet
            });
        }

        private void CreateDatabaseSettingsGroup()
        {
            grpDatabaseSettings = new GroupBox();
            grpDatabaseSettings.Text = "Database Settings";
            grpDatabaseSettings.Location = new Point(20, 200);
            grpDatabaseSettings.Size = new Size(840, 180);

            // Connection String Row
            var lblConnection = new Label();
            lblConnection.Text = "Connection:";
            lblConnection.Location = new Point(20, 30);
            lblConnection.Size = new Size(80, 20);

            cmbConnectionString = new ComboBox();
            cmbConnectionString.Location = new Point(110, 28);
            cmbConnectionString.Size = new Size(300, 25);
            cmbConnectionString.DropDownStyle = ComboBoxStyle.DropDownList;

            btnTestConnection = new Button();
            btnTestConnection.Text = "Test Connection";
            btnTestConnection.Location = new Point(430, 26);
            btnTestConnection.Size = new Size(120, 30);
            btnTestConnection.Click += BtnTestConnection_Click;

            lblConnectionStatus = new Label();
            lblConnectionStatus.Text = "Not connected";
            lblConnectionStatus.Location = new Point(570, 32);
            lblConnectionStatus.Size = new Size(200, 20);
            lblConnectionStatus.ForeColor = Color.Red;

            // Database Type Row
            var lblDatabase = new Label();
            lblDatabase.Text = "Database Type:";
            lblDatabase.Location = new Point(20, 70);
            lblDatabase.Size = new Size(100, 20);

            cmbDatabaseType = new ComboBox();
            cmbDatabaseType.Location = new Point(130, 68);
            cmbDatabaseType.Size = new Size(150, 25);
            cmbDatabaseType.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbDatabaseType.Items.AddRange(new string[] { "SQL Server", "MySQL", "PostgreSQL", "Oracle" });
            cmbDatabaseType.SelectedIndex = 2; // Default to PostgreSQL

            // Existing Tables Row
            var lblExistingTables = new Label();
            lblExistingTables.Text = "Load from DB:";
            lblExistingTables.Location = new Point(300, 70);
            lblExistingTables.Size = new Size(90, 20);

            cmbExistingTables = new ComboBox();
            cmbExistingTables.Location = new Point(400, 68);
            cmbExistingTables.Size = new Size(200, 25);
            cmbExistingTables.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbExistingTables.Enabled = false;

            btnLoadFromDB = new Button();
            btnLoadFromDB.Text = "Load Schema";
            btnLoadFromDB.Location = new Point(620, 66);
            btnLoadFromDB.Size = new Size(100, 30);
            btnLoadFromDB.Enabled = false;
            btnLoadFromDB.Click += BtnLoadFromDB_Click;

            // Table Name Row
            var lblTableName = new Label();
            lblTableName.Text = "Table Name:";
            lblTableName.Location = new Point(20, 110);
            lblTableName.Size = new Size(80, 20);

            txtTableName = new TextBox();
            txtTableName.Location = new Point(110, 108);
            txtTableName.Size = new Size(150, 25);

            var lblSchemaName = new Label();
            lblSchemaName.Text = "Schema:";
            lblSchemaName.Location = new Point(280, 110);
            lblSchemaName.Size = new Size(60, 20);

            txtSchemaName = new TextBox();
            txtSchemaName.Location = new Point(350, 108);
            txtSchemaName.Size = new Size(100, 25);
            txtSchemaName.Text = "public"; // Default schema

            grpDatabaseSettings.Controls.AddRange(new Control[] {
                lblConnection, cmbConnectionString, btnTestConnection, lblConnectionStatus,
                lblDatabase, cmbDatabaseType, lblExistingTables, cmbExistingTables, btnLoadFromDB,
                lblTableName, txtTableName, lblSchemaName, txtSchemaName
            });
        }

        private void CreateColumnMappingGroup()
        {
            grpColumnMapping = new GroupBox();
            grpColumnMapping.Text = "Column Mapping";
            grpColumnMapping.Location = new Point(20, 400);
            grpColumnMapping.Size = new Size(840, 220);

            btnConfigureColumns = new Button();
            btnConfigureColumns.Text = "Configure Advanced Mapping";
            btnConfigureColumns.Location = new Point(20, 30);
            btnConfigureColumns.Size = new Size(200, 30);
            btnConfigureColumns.UseVisualStyleBackColor = true;
            btnConfigureColumns.Enabled = false;
            btnConfigureColumns.Click += BtnConfigureColumns_Click;

            var btnAutoMap = new Button();
            btnAutoMap.Text = "Auto Map";
            btnAutoMap.Location = new Point(240, 30);
            btnAutoMap.Size = new Size(80, 30);
            btnAutoMap.Click += BtnAutoMap_Click;

            var btnClearMappings = new Button();
            btnClearMappings.Text = "Clear";
            btnClearMappings.Location = new Point(330, 30);
            btnClearMappings.Size = new Size(60, 30);
            btnClearMappings.Click += BtnClearMappings_Click;

            lstColumnMappings = new ListBox();
            lstColumnMappings.Location = new Point(20, 70);
            lstColumnMappings.Size = new Size(800, 130);
            lstColumnMappings.DisplayMember = "DisplayText";

            grpColumnMapping.Controls.AddRange(new Control[] {
                btnConfigureColumns, btnAutoMap, btnClearMappings, lstColumnMappings
            });
        }

        private void CreateGenerateSection()
        {
            btnGenerateSQL = new Button();
            btnGenerateSQL.Text = "Generate SQL Scripts";
            btnGenerateSQL.Location = new Point(20, 640);
            btnGenerateSQL.Size = new Size(150, 35);
            btnGenerateSQL.UseVisualStyleBackColor = true;
            btnGenerateSQL.BackColor = Color.Green;
            btnGenerateSQL.ForeColor = Color.White;
            btnGenerateSQL.Font = new Font("Segoe UI", 9, FontStyle.Bold);
            btnGenerateSQL.Enabled = false;
            btnGenerateSQL.Click += BtnGenerateSQL_Click;

            btnDirectInsert = new Button();
            btnDirectInsert.Text = "Insert Directly to Database";
            btnDirectInsert.Location = new Point(180, 640);
            btnDirectInsert.Size = new Size(200, 35);
            btnDirectInsert.UseVisualStyleBackColor = true;
            btnDirectInsert.BackColor = Color.DarkOrange;
            btnDirectInsert.ForeColor = Color.White;
            btnDirectInsert.Font = new Font("Segoe UI", 9, FontStyle.Bold);
            btnDirectInsert.Enabled = false;
            btnDirectInsert.Click += BtnDirectInsert_Click;

            progressBar = new ProgressBar();
            progressBar.Location = new Point(200, 645);
            progressBar.Size = new Size(400, 25);
            progressBar.Visible = false;

            lblStatus = new Label();
            lblStatus.Text = "Ready - Select Excel file and configure database connection";
            lblStatus.Location = new Point(20, 690);
            lblStatus.Size = new Size(840, 20);
            lblStatus.ForeColor = Color.Blue;
        }

        private void LoadConnectionStrings()
        {
            try
            {
                cmbConnectionString.Items.Clear();

                foreach (ConnectionStringSettings connString in System.Configuration.ConfigurationManager.ConnectionStrings)
                {
                    if (connString.Name != "LocalSqlServer")
                    {
                        cmbConnectionString.Items.Add(connString.Name);
                    }
                }

                if (cmbConnectionString.Items.Count > 0)
                {
                    cmbConnectionString.SelectedIndex = 0;
                }
                else
                {
                    cmbConnectionString.Items.Add("No connections found in app.config");
                    lblStatus.Text = "No database connections found. Please add connection strings to app.config";
                }
            }
            catch (Exception ex)
            {
                lblStatus.Text = $"Error loading connections: {ex.Message}";
            }
        }

        private void BtnTestConnection_Click(object sender, EventArgs e)
        {
            try
            {
                if (cmbConnectionString.SelectedItem == null)
                {
                    MessageBox.Show("Please select a connection string.", "No Connection Selected",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                string connectionName = cmbConnectionString.SelectedItem.ToString();
                if (connectionName.Contains("No connections found"))
                {
                    MessageBox.Show("Please configure connection strings in app.config file.", "Configuration Required",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                var connectionConfig = ExcelTOSQLUtility.Configs.ConfigurationManager.GetDatabaseConnection(connectionName);

                config.ConnectionConfig = connectionConfig;
                config.DatabaseType = connectionConfig.DatabaseType;
                cmbDatabaseType.SelectedIndex = (int)connectionConfig.DatabaseType;

                databaseService = new DatabaseService(connectionConfig);

                if (databaseService.TestConnection())
                {
                    lblConnectionStatus.Text = $"Connected to {connectionConfig.DatabaseType}";
                    lblConnectionStatus.ForeColor = Color.Green;

                    LoadAvailableTables();
                    cmbExistingTables.Enabled = true;
                    btnLoadFromDB.Enabled = true;
                    lblStatus.Text = "Database connected successfully. You can now load existing table schemas.";
                }
                else
                {
                    lblConnectionStatus.Text = "Connection failed";
                    lblConnectionStatus.ForeColor = Color.Red;
                    lblStatus.Text = "Database connection failed. Please check your connection string.";
                }
            }
            catch (Exception ex)
            {
                lblConnectionStatus.Text = "Connection error";
                lblConnectionStatus.ForeColor = Color.Red;
                lblStatus.Text = $"Connection error: {ex.Message}";
                MessageBox.Show($"Connection failed: {ex.Message}", "Connection Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void LoadAvailableTables()
        {
            try
            {
                cmbExistingTables.Items.Clear();
                cmbExistingTables.Items.Add("(Create New Table)");

                var tables = databaseService.GetTableNames();
                foreach (string table in tables)
                {
                    cmbExistingTables.Items.Add(table);
                }

                cmbExistingTables.SelectedIndex = 0;
            }
            catch (Exception ex)
            {
                lblStatus.Text = $"Error loading tables: {ex.Message}";
            }
        }

        private void BtnLoadFromDB_Click(object sender, EventArgs e)
        {
            try
            {
                if (cmbExistingTables.SelectedIndex <= 0)
                {
                    MessageBox.Show("Please select an existing table to load its schema.", "No Table Selected",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                string tableName = cmbExistingTables.SelectedItem.ToString();
                var tableInfo = databaseService.GetTableSchema(tableName);

                // Update form with loaded schema
                txtTableName.Text = tableInfo.TableName;
                txtSchemaName.Text = tableInfo.SchemaName ?? "public";

                config.TableName = tableInfo.TableName;
                config.SchemaName = tableInfo.SchemaName;
                config.Columns = tableInfo.Columns;

                lblStatus.Text = $"Loaded schema for {tableInfo.FullTableName} with {tableInfo.Columns.Count} columns.";

                // Enable column mapping if Excel is also loaded
                if (columnHeaders.Count > 0)
                {
                    btnConfigureColumns.Enabled = true;
                }

                MessageBox.Show($"Successfully loaded schema for {tableInfo.FullTableName}\n\n" +
                    $"Columns: {tableInfo.Columns.Count}\n" +
                    $"You can now configure column mappings.", "Schema Loaded",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading schema: {ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                lblStatus.Text = $"Error loading schema: {ex.Message}";
            }
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            using (var openFileDialog = new OpenFileDialog())
            {
                openFileDialog.Title = "Select Excel File";
                openFileDialog.Filter = "Excel Files (*.xlsx;*.xls)|*.xlsx;*.xls|All Files (*.*)|*.*";
                openFileDialog.FilterIndex = 1;

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    selectedExcelFilePath = openFileDialog.FileName;
                    txtFilePath.Text = selectedExcelFilePath;

                    LoadSheetNames();
                    btnSelectSheet.Enabled = true;
                    lblStatus.Text = "Excel file loaded. Please select a worksheet.";
                }
            }
        }

        private void LoadSheetNames()
        {
            try
            {
                sheetNames.Clear();
                using (var workbook = new XLWorkbook(selectedExcelFilePath))
                {
                    foreach (var worksheet in workbook.Worksheets)
                    {
                        sheetNames.Add(worksheet.Name);
                    }
                }
                lblStatus.Text = $"Found {sheetNames.Count} worksheet(s) in the Excel file.";
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading Excel file: {ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                lblStatus.Text = $"Error loading Excel file: {ex.Message}";
            }
        }

        private void BtnSelectSheet_Click(object sender, EventArgs e)
        {
            if (sheetNames.Count == 0)
            {
                MessageBox.Show("No worksheets found in the selected file.", "Warning",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using (var sheetSelectionForm = new SheetSelectionForm(sheetNames))
            {
                if (sheetSelectionForm.ShowDialog() == DialogResult.OK)
                {
                    string selectedSheet = sheetSelectionForm.SelectedSheet;
                    lblSelectedSheet.Text = $"Selected Sheet: {selectedSheet}";

                    LoadColumnHeaders(selectedSheet);

                    // Enable column mapping if database schema is also loaded
                    if (config.Columns.Count > 0 || !string.IsNullOrEmpty(txtTableName.Text))
                    {
                        btnConfigureColumns.Enabled = true;
                    }

                    lblStatus.Text = $"Worksheet '{selectedSheet}' selected with {columnHeaders.Count} columns.";
                }
            }
        }

        private void LoadColumnHeaders(string sheetName)
        {
            try
            {
                columnHeaders.Clear();
                using (var workbook = new XLWorkbook(selectedExcelFilePath))
                {
                    var worksheet = workbook.Worksheet(sheetName);
                    if (worksheet?.RangeUsed() != null)
                    {
                        var usedRange = worksheet.RangeUsed();
                        int columnCount = usedRange.ColumnCount();

                        for (int col = 1; col <= columnCount; col++)
                        {
                            string header = worksheet.Cell(1, col).GetString()?.Trim();
                            if (!string.IsNullOrEmpty(header))
                            {
                                columnHeaders.Add(header);
                            }
                        }
                    }
                    else
                    {
                        throw new InvalidOperationException("The selected worksheet appears to be empty.");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading column headers: {ex.Message}", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                lblStatus.Text = "Error loading column headers.";
            }
        }

        private void BtnAutoMap_Click(object sender, EventArgs e)
        {
            if (columnHeaders.Count == 0)
            {
                MessageBox.Show("Please load Excel columns first.", "Missing Excel Data",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Clear existing mappings
            config.ColumnMappings.Clear();

            if (config.Columns.Count > 0)
            {
                // Auto-map with existing database schema
                AutoMapWithDatabaseSchema();
            }
            else
            {
                // Auto-map creating new columns
                AutoMapCreateNewColumns();
            }

            UpdateColumnMappingDisplay();
            btnGenerateSQL.Enabled = config.ColumnMappings.Count > 0;
            btnDirectInsert.Enabled = config.ColumnMappings.Count > 0;
            lblStatus.Text = $"Auto-mapped {config.ColumnMappings.Count} columns.";
        }

        private void AutoMapWithDatabaseSchema()
        {
            foreach (var dbColumn in config.Columns)
            {
                // Try to find matching Excel column
                string matchingExcelColumn = columnHeaders.FirstOrDefault(h =>
                    h.Equals(dbColumn.ColumnName, StringComparison.OrdinalIgnoreCase) ||
                    h.Replace("_", "").Replace(" ", "").Equals(dbColumn.ColumnName.Replace("_", ""), StringComparison.OrdinalIgnoreCase));

                var mapping = new ExcelColumnMappingDto
                {
                    DatabaseColumn = dbColumn,
                    MappingType = matchingExcelColumn != null ? ColumnMappingType.DirectMapping : ColumnMappingType.StaticValue,
                    ExcelColumnName = matchingExcelColumn,
                    ExcelColumnIndex = matchingExcelColumn != null ? columnHeaders.IndexOf(matchingExcelColumn) + 1 : -1,
                    StaticValue = matchingExcelColumn == null ? (dbColumn.DefaultValue ?? "NULL") : null
                };

                config.ColumnMappings.Add(mapping);
            }
        }

        private void AutoMapCreateNewColumns()
        {
            // Create new database columns based on Excel columns
            config.Columns.Clear();
            config.DatabaseType = (DatabaseType)cmbDatabaseType.SelectedIndex;
            config.TableName = string.IsNullOrEmpty(txtTableName.Text) ? "imported_data" : txtTableName.Text;
            config.SchemaName = txtSchemaName.Text;

            foreach (var excelCol in columnHeaders)
            {
                var dbColumn = new ColumnDefinitionDto
                {
                    ColumnName = excelCol.Replace(" ", "_").Replace("-", "_").ToLower(),
                    DataType = GetDefaultDataType(config.DatabaseType),
                    IsNullable = true
                };

                config.Columns.Add(dbColumn);

                var mapping = new ExcelColumnMappingDto
                {
                    DatabaseColumn = dbColumn,
                    MappingType = ColumnMappingType.DirectMapping,
                    ExcelColumnName = excelCol,
                    ExcelColumnIndex = columnHeaders.IndexOf(excelCol) + 1
                };

                config.ColumnMappings.Add(mapping);
            }
        }

        private string GetDefaultDataType(DatabaseType dbType)
        {
            return dbType switch
            {
                DatabaseType.PostgreSQL => "TEXT",
                DatabaseType.MySQL => "VARCHAR(255)",
                DatabaseType.SqlServer => "NVARCHAR(255)",
                DatabaseType.Oracle => "VARCHAR2(255)",
                _ => "VARCHAR(255)"
            };
        }

        private void BtnClearMappings_Click(object sender, EventArgs e)
        {
            config.ColumnMappings.Clear();
            UpdateColumnMappingDisplay();
            btnGenerateSQL.Enabled = false;
            btnDirectInsert.Enabled = false;
            lblStatus.Text = "Column mappings cleared.";
        }

        private void BtnConfigureColumns_Click(object sender, EventArgs e)
        {
            if (columnHeaders.Count == 0)
            {
                MessageBox.Show("Please select an Excel worksheet first.", "Missing Excel Data",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Update config with current settings
            config.DatabaseType = (DatabaseType)cmbDatabaseType.SelectedIndex;
            config.TableName = txtTableName.Text.Trim();
            config.SchemaName = txtSchemaName.Text.Trim();

            if (string.IsNullOrEmpty(config.TableName))
            {
                MessageBox.Show("Please enter a table name.", "Validation Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtTableName.Focus();
                return;
            }

            using (var columnMappingForm = new EnhancedColumnMappingForm(columnHeaders, config))
            {
                if (columnMappingForm.ShowDialog() == DialogResult.OK)
                {
                    config = columnMappingForm.GetConfiguration();
                    UpdateColumnMappingDisplay();
                    btnGenerateSQL.Enabled = config.ColumnMappings.Count > 0;
                    btnDirectInsert.Enabled = config.ColumnMappings.Count > 0;
                    lblStatus.Text = $"Advanced column mapping configured. {config.ColumnMappings.Count} mappings defined.";
                }
            }
        }

        private void UpdateColumnMappingDisplay()
        {
            lstColumnMappings.Items.Clear();
            foreach (var mapping in config.ColumnMappings)
            {
                string displayText = mapping.MappingType switch
                {
                    ColumnMappingType.DirectMapping => $"[DIRECT] {mapping.ExcelColumnName} → {mapping.DatabaseColumn.ColumnName}",
                    ColumnMappingType.StaticValue => $"[STATIC] '{mapping.StaticValue}' → {mapping.DatabaseColumn.ColumnName}",
                    ColumnMappingType.LookupQuery => $"[LOOKUP] {mapping.LookupTable}.{mapping.LookupColumn} WHERE {mapping.LookupConditionColumn} = Excel[{mapping.ExcelLookupColumn}] → {mapping.DatabaseColumn.ColumnName}",
                    ColumnMappingType.Formula => $"[FORMULA] {mapping.FormulaExpression} → {mapping.DatabaseColumn.ColumnName}",
                    _ => $"[UNKNOWN] → {mapping.DatabaseColumn.ColumnName}"
                };

                lstColumnMappings.Items.Add(new { DisplayText = displayText });
            }
        }

        private async void BtnGenerateSQL_Click(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrEmpty(selectedExcelFilePath))
                {
                    MessageBox.Show("Please select an Excel file.", "Missing Excel File",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (config.ColumnMappings.Count == 0)
                {
                    MessageBox.Show("Please configure column mappings.", "Missing Mappings",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                btnGenerateSQL.Enabled = false;
                progressBar.Visible = true;
                progressBar.Style = ProgressBarStyle.Marquee;
                lblStatus.Text = "Generating SQL scripts with advanced mappings...";

                await System.Threading.Tasks.Task.Run(() =>
                {
                    var generator = new ExcelSQLGenerator();
                    string selectedSheet = lblSelectedSheet.Text.Replace("Selected Sheet: ", "");
                    generator.GenerateSQLScripts(selectedExcelFilePath, selectedSheet, config);
                });

                progressBar.Visible = false;
                lblStatus.Text = "SQL scripts generated successfully with lookup queries!";

                string message = $"SQL scripts have been generated successfully!\n\n" +
                    $"Table: {config.FullTableName}\n" +
                    $"Mappings: {config.ColumnMappings.Count}\n" +
                    $"- Direct mappings: {config.ColumnMappings.Count(m => m.MappingType == ColumnMappingType.DirectMapping)}\n" +
                    $"- Static values: {config.ColumnMappings.Count(m => m.MappingType == ColumnMappingType.StaticValue)}\n" +
                    $"- Lookup queries: {config.ColumnMappings.Count(m => m.MappingType == ColumnMappingType.LookupQuery)}";

                MessageBox.Show(message, "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                progressBar.Visible = false;
                lblStatus.Text = "Error generating SQL scripts.";
                MessageBox.Show($"Error generating SQL scripts: {ex.Message}\n\nStack Trace:\n{ex.StackTrace}",
                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                btnGenerateSQL.Enabled = true;
            }
        }

        private async void BtnDirectInsert_Click(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrEmpty(selectedExcelFilePath))
                {
                    MessageBox.Show("Please select an Excel file.", "Missing Excel File",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                if (config.ColumnMappings.Count == 0)
                {
                    MessageBox.Show("Please configure column mappings.", "Missing Mappings",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                btnDirectInsert.Enabled = false;
                btnGenerateSQL.Enabled = false;
                progressBar.Visible = true;
                progressBar.Style = ProgressBarStyle.Continuous;
                progressBar.Value = 0;
                lblStatus.Text = "Inserting data directly to database...";

                var generator = new ExcelSQLGenerator();
                string selectedSheet = lblSelectedSheet.Text.Replace("Selected Sheet: ", "");
                int totalRows = 0;
                int batchSize = 250;
                await System.Threading.Tasks.Task.Run(() =>
                {
                    generator.InsertDataDirectly(selectedExcelFilePath, selectedSheet, config, batchSize, (current, total) =>
                    {
                        totalRows = total;
                        this.Invoke(new Action(() =>
                        {
                            progressBar.Maximum = totalRows;
                            progressBar.Value = current;
                            lblStatus.Text = $"Inserted {current} of {totalRows} rows...";
                        }));
                    });
                });
                progressBar.Visible = false;
                lblStatus.Text = "Data inserted successfully!";
                MessageBox.Show("Data inserted successfully into the database.", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                progressBar.Visible = false;
                lblStatus.Text = "Error inserting data.";
                MessageBox.Show($"Error inserting data: {ex.Message}", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                btnDirectInsert.Enabled = true;
                btnGenerateSQL.Enabled = true;
            }
        }
    }
}




