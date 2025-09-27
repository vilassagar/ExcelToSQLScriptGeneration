// Sheet Selection Form
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using ClosedXML.Excel;
using ExcelToSQLScriptGeneration;

   

    namespace WinFormsApp1
    {
        // Sheet Selection Form
        public partial class SheetSelectionForm : Form
        {
            public string SelectedSheet { get; private set; }
            private ListBox lstSheets;
            private Button btnOK;
            private Button btnCancel;

            public SheetSelectionForm(List<string> sheetNames)
            {
                InitializeComponent();
                LoadSheets(sheetNames);
            }

            private void InitializeComponent()
            {
                this.Text = "Select Worksheet";
                this.Size = new Size(400, 300);
                this.StartPosition = FormStartPosition.CenterParent;
                this.FormBorderStyle = FormBorderStyle.FixedDialog;
                this.MaximizeBox = false;
                this.MinimizeBox = false;

                var lblTitle = new Label();
                lblTitle.Text = "Select a worksheet to process:";
                lblTitle.Location = new Point(20, 20);
                lblTitle.Size = new Size(350, 20);
                lblTitle.Font = new Font("Segoe UI", 9, FontStyle.Bold);

                lstSheets = new ListBox();
                lstSheets.Location = new Point(20, 50);
                lstSheets.Size = new Size(340, 180);
                lstSheets.DoubleClick += LstSheets_DoubleClick;

                btnOK = new Button();
                btnOK.Text = "OK";
                btnOK.Location = new Point(200, 240);
                btnOK.Size = new Size(75, 25);
                btnOK.DialogResult = DialogResult.OK;
                btnOK.Click += BtnOK_Click;

                btnCancel = new Button();
                btnCancel.Text = "Cancel";
                btnCancel.Location = new Point(285, 240);
                btnCancel.Size = new Size(75, 25);
                btnCancel.DialogResult = DialogResult.Cancel;

                this.Controls.AddRange(new Control[] { lblTitle, lstSheets, btnOK, btnCancel });
                this.AcceptButton = btnOK;
                this.CancelButton = btnCancel;
            }

            private void LoadSheets(List<string> sheetNames)
            {
                lstSheets.Items.Clear();
                foreach (string sheetName in sheetNames)
                {
                    lstSheets.Items.Add(sheetName);
                }

                if (lstSheets.Items.Count > 0)
                {
                    lstSheets.SelectedIndex = 0;
                }
            }

            private void LstSheets_DoubleClick(object sender, EventArgs e)
            {
                if (lstSheets.SelectedItem != null)
                {
                    BtnOK_Click(sender, e);
                }
            }

            private void BtnOK_Click(object sender, EventArgs e)
            {
                if (lstSheets.SelectedItem != null)
                {
                    SelectedSheet = lstSheets.SelectedItem.ToString();
                    this.DialogResult = DialogResult.OK;
                    this.Close();
                }
                else
                {
                    MessageBox.Show("Please select a worksheet.", "Selection Required",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

    }




