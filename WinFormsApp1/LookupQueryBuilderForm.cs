using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelTOSQLUtility.Helper;

namespace ExcelTOSQLUtility
{
    // Lookup Query Builder Form
    public partial class LookupQueryBuilderForm : Form
    {
        private List<string> excelColumns;
        private LookupInfo lookupInfo = new LookupInfo();

        private TextBox txtDatabaseColumn;
        private TextBox txtLookupTable;
        private TextBox txtLookupColumn;
        private TextBox txtWhereColumn;
        private ComboBox cmbExcelColumn;
        private TextBox txtDataType;
        private TextBox txtPreview;
        private Button btnOK;
        private Button btnCancel;

        public LookupQueryBuilderForm(List<string> excelColumns)
        {
            this.excelColumns = excelColumns;
            InitializeComponent();
        }

        private void InitializeComponent()
        {
            this.Text = "Lookup Query Builder";
            this.Size = new Size(500, 400);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;

            var lblTitle = new Label();
            lblTitle.Text = "Build Lookup Query";
            lblTitle.Location = new Point(20, 20);
            lblTitle.Size = new Size(200, 20);
            lblTitle.Font = new Font("Segoe UI", 10, FontStyle.Bold);

            var lblExample = new Label();
            lblExample.Text = "Example: (SELECT id FROM districts WHERE code = ExcelValue)";
            lblExample.Location = new Point(20, 45);
            lblExample.Size = new Size(450, 20);
            lblExample.ForeColor = Color.DarkGreen;
            lblExample.Font = new Font("Segoe UI", 8, FontStyle.Italic);

            // Database Column
            var lblDbColumn = new Label();
            lblDbColumn.Text = "Database Column Name:";
            lblDbColumn.Location = new Point(20, 80);
            lblDbColumn.Size = new Size(150, 20);

            txtDatabaseColumn = new TextBox();
            txtDatabaseColumn.Location = new Point(180, 78);
            txtDatabaseColumn.Size = new Size(200, 25);
            txtDatabaseColumn.TextChanged += UpdatePreview;

            // Lookup Table
            var lblLookupTable = new Label();
            lblLookupTable.Text = "Lookup Table:";
            lblLookupTable.Location = new Point(20, 115);
            lblLookupTable.Size = new Size(150, 20);

            txtLookupTable = new TextBox();
            txtLookupTable.Location = new Point(180, 113);
            txtLookupTable.Size = new Size(200, 25);
            txtLookupTable.Text = "public.";
            txtLookupTable.TextChanged += UpdatePreview;

            // Lookup Column
            var lblLookupColumn = new Label();
            lblLookupColumn.Text = "Select Column:";
            lblLookupColumn.Location = new Point(20, 150);
            lblLookupColumn.Size = new Size(150, 20);

            txtLookupColumn = new TextBox();
            txtLookupColumn.Location = new Point(180, 148);
            txtLookupColumn.Size = new Size(200, 25);
            txtLookupColumn.Text = "id";
            txtLookupColumn.TextChanged += UpdatePreview;

            // Where Column
            var lblWhereColumn = new Label();
            lblWhereColumn.Text = "Where Column:";
            lblWhereColumn.Location = new Point(20, 185);
            lblWhereColumn.Size = new Size(150, 20);

            txtWhereColumn = new TextBox();
            txtWhereColumn.Location = new Point(180, 183);
            txtWhereColumn.Size = new Size(200, 25);
            txtWhereColumn.Text = "code";
            txtWhereColumn.TextChanged += UpdatePreview;

            // Excel Column
            var lblExcelColumn = new Label();
            lblExcelColumn.Text = "Excel Column for Value:";
            lblExcelColumn.Location = new Point(20, 220);
            lblExcelColumn.Size = new Size(150, 20);

            cmbExcelColumn = new ComboBox();
            cmbExcelColumn.Location = new Point(180, 218);
            cmbExcelColumn.Size = new Size(200, 25);
            cmbExcelColumn.DropDownStyle = ComboBoxStyle.DropDownList;
            foreach (string col in excelColumns)
            {
                cmbExcelColumn.Items.Add(col);
            }
            if (cmbExcelColumn.Items.Count > 0) cmbExcelColumn.SelectedIndex = 0;
            cmbExcelColumn.SelectedIndexChanged += UpdatePreview;

            // Data Type
            var lblDataType = new Label();
            lblDataType.Text = "Data Type:";
            lblDataType.Location = new Point(20, 255);
            lblDataType.Size = new Size(150, 20);

            txtDataType = new TextBox();
            txtDataType.Location = new Point(180, 253);
            txtDataType.Size = new Size(200, 25);
            txtDataType.Text = "INTEGER";

            // Preview
            var lblPreview = new Label();
            lblPreview.Text = "Query Preview:";
            lblPreview.Location = new Point(20, 290);
            lblPreview.Size = new Size(100, 20);

            txtPreview = new TextBox();
            txtPreview.Location = new Point(20, 315);
            txtPreview.Size = new Size(440, 25);
            txtPreview.ReadOnly = true;
            txtPreview.BackColor = Color.LightYellow;
            txtPreview.Font = new Font("Consolas", 9);

            // Buttons
            btnOK = new Button();
            btnOK.Text = "OK";
            btnOK.Location = new Point(300, 350);
            btnOK.Size = new Size(75, 25);
            btnOK.DialogResult = DialogResult.OK;
            btnOK.Click += BtnOK_Click;

            btnCancel = new Button();
            btnCancel.Text = "Cancel";
            btnCancel.Location = new Point(385, 350);
            btnCancel.Size = new Size(75, 25);
            btnCancel.DialogResult = DialogResult.Cancel;

            this.Controls.AddRange(new Control[] {
                lblTitle, lblExample, lblDbColumn, txtDatabaseColumn, lblLookupTable, txtLookupTable,
                lblLookupColumn, txtLookupColumn, lblWhereColumn, txtWhereColumn, lblExcelColumn, cmbExcelColumn,
                lblDataType, txtDataType, lblPreview, txtPreview, btnOK, btnCancel
            });

            this.AcceptButton = btnOK;
            this.CancelButton = btnCancel;

            UpdatePreview(null, null);
        }

        private void UpdatePreview(object sender, EventArgs e)
        {
            string table = txtLookupTable.Text;
            string selectCol = txtLookupColumn.Text;
            string whereCol = txtWhereColumn.Text;
            string excelCol = cmbExcelColumn.SelectedItem?.ToString();

            if (!string.IsNullOrEmpty(table) && !string.IsNullOrEmpty(selectCol) &&
                !string.IsNullOrEmpty(whereCol) && !string.IsNullOrEmpty(excelCol))
            {
                txtPreview.Text = $"(SELECT {selectCol} FROM {table} WHERE {whereCol} = Excel[{excelCol}])";
            }
            else
            {
                txtPreview.Text = "(SELECT column FROM table WHERE condition = ExcelValue)";
            }
        }

        private void BtnOK_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(txtDatabaseColumn.Text))
            {
                MessageBox.Show("Please enter a database column name.", "Validation Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrEmpty(txtLookupTable.Text) || string.IsNullOrEmpty(txtLookupColumn.Text) ||
                string.IsNullOrEmpty(txtWhereColumn.Text) || cmbExcelColumn.SelectedItem == null)
            {
                MessageBox.Show("Please fill in all lookup fields.", "Validation Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            lookupInfo.DatabaseColumn = txtDatabaseColumn.Text;
            lookupInfo.LookupTable = txtLookupTable.Text;
            lookupInfo.LookupColumn = txtLookupColumn.Text;
            lookupInfo.WhereColumn = txtWhereColumn.Text;
            lookupInfo.ExcelColumn = cmbExcelColumn.SelectedItem.ToString();
            lookupInfo.DataType = txtDataType.Text;

            this.DialogResult = DialogResult.OK;
            this.Close();
        }

        public LookupInfo GetLookupInfo()
        {
            return lookupInfo;
        }
    }


}
