namespace ExcelTOSQLUtility
{
    partial class ColumnMappingForm
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.Text = "Column Mapping Configuration";
            this.Size = new Size(800, 500);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.Sizable;

            var lblTitle = new Label();
            lblTitle.Text = "Map Excel columns to database table columns:";
            lblTitle.Location = new Point(20, 20);
            lblTitle.Size = new Size(400, 20);
            lblTitle.Font = new Font("Segoe UI", 9, FontStyle.Bold);

            btnAutoMap = new Button();
            btnAutoMap.Text = "Auto Map All";
            btnAutoMap.Location = new Point(20, 50);
            btnAutoMap.Size = new Size(100, 30);
            btnAutoMap.Click += BtnAutoMap_Click;

            // DataGridView for column mapping
            dgvColumnMapping = new DataGridView();
            dgvColumnMapping.Location = new Point(20, 90);
            dgvColumnMapping.Size = new Size(740, 320);
            dgvColumnMapping.AutoGenerateColumns = false;
            dgvColumnMapping.AllowUserToAddRows = false;
            dgvColumnMapping.SelectionMode = DataGridViewSelectionMode.FullRowSelect;

            SetupDataGridView();

            // Dialog buttons
            btnOK = new Button();
            btnOK.Text = "OK";
            btnOK.Location = new Point(600, 420);
            btnOK.Size = new Size(75, 30);
            btnOK.DialogResult = DialogResult.OK;
            btnOK.Click += BtnOK_Click;

            btnCancel = new Button();
            btnCancel.Text = "Cancel";
            btnCancel.Location = new Point(685, 420);
            btnCancel.Size = new Size(75, 30);
            btnCancel.DialogResult = DialogResult.Cancel;

            this.Controls.AddRange(new Control[] {
                lblTitle, btnAutoMap, dgvColumnMapping, btnOK, btnCancel
            });

            this.AcceptButton = btnOK;
            this.CancelButton = btnCancel;
        }



        #endregion
    }
}