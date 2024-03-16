using System.Drawing;
using System.Windows.Forms;

namespace OfficeItemTransfer.Forms
{
    partial class FileNameForm
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose( bool disposing )
        {
            if( disposing && ( components != null ) )
            {
                components.Dispose();
            }
            base.Dispose( disposing );
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.buttonCancel = new System.Windows.Forms.Button();
            this.flowLayoutPanelBottom = new System.Windows.Forms.FlowLayoutPanel();
            this.buttonAccept = new System.Windows.Forms.Button();
            this.dataControl = new OfficeItemTransfer.Forms.FileNameForm.DataGridViewEx();
            this.textBoxFileName = new System.Windows.Forms.TextBox();
            this.groupBoxFileName = new System.Windows.Forms.GroupBox();
            this.labelHelp = new System.Windows.Forms.Label();
            this.flowLayoutPanelBottom.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dataControl)).BeginInit();
            this.groupBoxFileName.SuspendLayout();
            this.SuspendLayout();
            // 
            // buttonCancel
            // 
            this.buttonCancel.DialogResult = System.Windows.Forms.DialogResult.Cancel;
            this.buttonCancel.Location = new System.Drawing.Point(534, 3);
            this.buttonCancel.Name = "buttonCancel";
            this.buttonCancel.Size = new System.Drawing.Size(75, 23);
            this.buttonCancel.TabIndex = 1;
            this.buttonCancel.Text = "Cancel";
            this.buttonCancel.UseVisualStyleBackColor = true;
            this.buttonCancel.Click += new System.EventHandler(this.buttonCancel_Click);
            // 
            // flowLayoutPanelBottom
            // 
            this.flowLayoutPanelBottom.Controls.Add(this.buttonCancel);
            this.flowLayoutPanelBottom.Controls.Add(this.buttonAccept);
            this.flowLayoutPanelBottom.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.flowLayoutPanelBottom.FlowDirection = System.Windows.Forms.FlowDirection.RightToLeft;
            this.flowLayoutPanelBottom.Location = new System.Drawing.Point(0, 169);
            this.flowLayoutPanelBottom.Name = "flowLayoutPanelBottom";
            this.flowLayoutPanelBottom.Size = new System.Drawing.Size(612, 28);
            this.flowLayoutPanelBottom.TabIndex = 2;
            // 
            // buttonAccept
            // 
            this.buttonAccept.DialogResult = System.Windows.Forms.DialogResult.Cancel;
            this.buttonAccept.Enabled = false;
            this.buttonAccept.Location = new System.Drawing.Point(453, 3);
            this.buttonAccept.Name = "buttonAccept";
            this.buttonAccept.Size = new System.Drawing.Size(75, 23);
            this.buttonAccept.TabIndex = 2;
            this.buttonAccept.Text = "Accept";
            this.buttonAccept.UseVisualStyleBackColor = true;
            this.buttonAccept.Click += new System.EventHandler(this.buttonAccept_Click);
            // 
            // dataControl
            // 
            this.dataControl.AllowUserToAddRows = false;
            this.dataControl.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.dataControl.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill;
            this.dataControl.CellBorderStyle = System.Windows.Forms.DataGridViewCellBorderStyle.None;
            this.dataControl.ColumnHeadersVisible = false;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Window;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.ControlText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.Color.LightSkyBlue;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.ControlText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.dataControl.DefaultCellStyle = dataGridViewCellStyle1;
            this.dataControl.Location = new System.Drawing.Point(12, 35);
            this.dataControl.MultiSelect = false;
            this.dataControl.Name = "dataControl";
            this.dataControl.ReadOnly = true;
            this.dataControl.RowHeadersVisible = false;
            this.dataControl.Size = new System.Drawing.Size(588, 25);
            this.dataControl.TabIndex = 3;
            // 
            // textBoxFileName
            // 
            this.textBoxFileName.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.textBoxFileName.Location = new System.Drawing.Point(6, 19);
            this.textBoxFileName.Name = "textBoxFileName";
            this.textBoxFileName.Size = new System.Drawing.Size(326, 20);
            this.textBoxFileName.TabIndex = 4;
            this.textBoxFileName.TextChanged += new System.EventHandler(this.textBoxFileName_TextChanged);
            // 
            // groupBoxFileName
            // 
            this.groupBoxFileName.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.groupBoxFileName.Controls.Add(this.textBoxFileName);
            this.groupBoxFileName.Location = new System.Drawing.Point(262, 78);
            this.groupBoxFileName.Name = "groupBoxFileName";
            this.groupBoxFileName.Size = new System.Drawing.Size(338, 52);
            this.groupBoxFileName.TabIndex = 5;
            this.groupBoxFileName.TabStop = false;
            this.groupBoxFileName.Text = "FileName";
            // 
            // labelHelp
            // 
            this.labelHelp.AutoSize = true;
            this.labelHelp.Location = new System.Drawing.Point(12, 9);
            this.labelHelp.Name = "labelHelp";
            this.labelHelp.Size = new System.Drawing.Size(279, 13);
            this.labelHelp.TabIndex = 7;
            this.labelHelp.Text = "Click a table cell to use that value in the FileName textbox";
            // 
            // FileNameForm
            // 
            this.AcceptButton = this.buttonAccept;
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.CancelButton = this.buttonCancel;
            this.ClientSize = new System.Drawing.Size(612, 197);
            this.Controls.Add(this.labelHelp);
            this.Controls.Add(this.groupBoxFileName);
            this.Controls.Add(this.dataControl);
            this.Controls.Add(this.flowLayoutPanelBottom);
            this.Name = "FileNameForm";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "FileName Form";
            this.TopMost = true;
            this.flowLayoutPanelBottom.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.dataControl)).EndInit();
            this.groupBoxFileName.ResumeLayout(false);
            this.groupBoxFileName.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion
        private System.Windows.Forms.Button buttonCancel;
        private System.Windows.Forms.FlowLayoutPanel flowLayoutPanelBottom;
        private System.Windows.Forms.Button buttonAccept;
        private DataGridViewEx dataControl;
        private System.Windows.Forms.TextBox textBoxFileName;
        private System.Windows.Forms.GroupBox groupBoxFileName;
        private Label labelHelp;

        internal class DataGridViewEx : DataGridView
        {
            delegate void ClickedCellValueHandler( string value );
            event ClickedCellValueHandler ClickedCellValue;

            public DataGridViewEx()
            {
                ReadOnly = true;
                MultiSelect = false;
                AllowUserToAddRows = false;
                CellBorderStyle = DataGridViewCellBorderStyle.None;
                ColumnHeadersVisible = false;
                RowHeadersVisible = false;
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
                DataGridViewCellStyle dataGridViewCellStyle1 = new DataGridViewCellStyle();
                dataGridViewCellStyle1.SelectionBackColor = Color.LightSkyBlue;
                dataGridViewCellStyle1.SelectionForeColor = SystemColors.ControlText;
                this.DefaultCellStyle = dataGridViewCellStyle1;

                //this.CellClick += DataGridViewEx_CellClick;
            }

            //private void DataGridViewEx_CellClick( object sender, DataGridViewCellEventArgs e )
            //{
            //    if( this.CurrentCell != null )
            //        ClickedCellValue?.Invoke(this.CurrentCell.Value.ToString() );
            //}
        }

    }
}
