using System.Windows.Forms;

namespace OfficeItemTransfer.Forms
{
    partial class MainForm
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
            if( model != null ) model.Dispose( true );

            if( powerPointWorker != null )
                powerPointWorker.Dispose( true );

            if( excelWorker != null )
                excelWorker.Dispose( true );

            if( wordWorker != null )
                wordWorker.Dispose( true );

            if( nonWordWorker != null )
                nonWordWorker.Dispose( true );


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
            this.buttonRun = new System.Windows.Forms.Button();
            this.buttonClose = new System.Windows.Forms.Button();
            this.folderBrowserDialog = new System.Windows.Forms.FolderBrowserDialog();
            this.buttonFolder = new System.Windows.Forms.Button();
            this.flowLayoutPanelBottom = new System.Windows.Forms.TableLayoutPanel();
            this.labelMessage = new System.Windows.Forms.Label();
            this.listViewSources = new System.Windows.Forms.ListView();
            this.columnHeaderDate = ((System.Windows.Forms.ColumnHeader)(new System.Windows.Forms.ColumnHeader()));
            this.columnHeaderText = ((System.Windows.Forms.ColumnHeader)(new System.Windows.Forms.ColumnHeader()));
            this.listViewDestinations = new System.Windows.Forms.ListView();
            this.columnHeader1 = ((System.Windows.Forms.ColumnHeader)(new System.Windows.Forms.ColumnHeader()));
            this.columnHeader2 = ((System.Windows.Forms.ColumnHeader)(new System.Windows.Forms.ColumnHeader()));
            this.panelMain = new System.Windows.Forms.Panel();
            this.groupBoxDestinations = new System.Windows.Forms.GroupBox();
            this.groupBoxSources = new System.Windows.Forms.GroupBox();
            this.flowLayoutPanelTools = new System.Windows.Forms.FlowLayoutPanel();
            this.flowLayoutPanelBottom.SuspendLayout();
            this.panelMain.SuspendLayout();
            this.groupBoxDestinations.SuspendLayout();
            this.groupBoxSources.SuspendLayout();
            this.flowLayoutPanelTools.SuspendLayout();
            this.SuspendLayout();
            // 
            // buttonRun
            // 
            this.buttonRun.Enabled = false;
            this.buttonRun.Location = new System.Drawing.Point(109, 3);
            this.buttonRun.Name = "buttonRun";
            this.buttonRun.Size = new System.Drawing.Size(75, 23);
            this.buttonRun.TabIndex = 0;
            this.buttonRun.Text = "Run";
            this.buttonRun.UseVisualStyleBackColor = true;
            this.buttonRun.Click += new System.EventHandler(this.buttonRun_Click);
            // 
            // buttonClose
            // 
            this.buttonClose.DialogResult = System.Windows.Forms.DialogResult.Cancel;
            this.buttonClose.Location = new System.Drawing.Point(850, 3);
            this.buttonClose.Name = "buttonClose";
            this.buttonClose.Size = new System.Drawing.Size(75, 23);
            this.buttonClose.TabIndex = 1;
            this.buttonClose.Text = "Close";
            this.buttonClose.UseVisualStyleBackColor = true;
            this.buttonClose.Click += new System.EventHandler(this.buttonClose_Click);
            // 
            // buttonFolder
            // 
            this.buttonFolder.Location = new System.Drawing.Point(3, 3);
            this.buttonFolder.Name = "buttonFolder";
            this.buttonFolder.Size = new System.Drawing.Size(100, 23);
            this.buttonFolder.TabIndex = 2;
            this.buttonFolder.Text = "Set Config Folder";
            this.buttonFolder.UseVisualStyleBackColor = true;
            this.buttonFolder.Click += new System.EventHandler(this.buttonFolder_Click);
            // 
            // flowLayoutPanelBottom
            // 
            this.flowLayoutPanelBottom.ColumnCount = 2;
            this.flowLayoutPanelBottom.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle());
            this.flowLayoutPanelBottom.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Absolute, 847F));
            this.flowLayoutPanelBottom.Controls.Add(this.labelMessage);
            this.flowLayoutPanelBottom.Controls.Add(this.buttonClose, 1, 0);
            this.flowLayoutPanelBottom.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.flowLayoutPanelBottom.Location = new System.Drawing.Point(0, 695);
            this.flowLayoutPanelBottom.Name = "flowLayoutPanelBottom";
            this.flowLayoutPanelBottom.RowCount = 1;
            this.flowLayoutPanelBottom.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 30F));
            this.flowLayoutPanelBottom.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Absolute, 30F));
            this.flowLayoutPanelBottom.Size = new System.Drawing.Size(928, 30);
            this.flowLayoutPanelBottom.TabIndex = 3;
            // 
            // labelMessage
            // 
            this.labelMessage.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.labelMessage.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.labelMessage.Location = new System.Drawing.Point(3, 4);
            this.labelMessage.Margin = new System.Windows.Forms.Padding(3, 4, 3, 1);
            this.labelMessage.Name = "labelMessage";
            this.labelMessage.Size = new System.Drawing.Size(841, 22);
            this.labelMessage.TabIndex = 2;
            this.labelMessage.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // listViewSources
            // 
            this.listViewSources.Columns.AddRange(new System.Windows.Forms.ColumnHeader[] {
            this.columnHeaderDate,
            this.columnHeaderText});
            this.listViewSources.Dock = System.Windows.Forms.DockStyle.Fill;
            this.listViewSources.HideSelection = false;
            this.listViewSources.Location = new System.Drawing.Point(3, 16);
            this.listViewSources.Margin = new System.Windows.Forms.Padding(3, 0, 3, 0);
            this.listViewSources.MultiSelect = false;
            this.listViewSources.Name = "listViewSources";
            this.listViewSources.Size = new System.Drawing.Size(444, 616);
            this.listViewSources.TabIndex = 4;
            this.listViewSources.UseCompatibleStateImageBehavior = false;
            this.listViewSources.View = System.Windows.Forms.View.Details;
            // 
            // columnHeaderDate
            // 
            this.columnHeaderDate.Text = "Date";
            this.columnHeaderDate.Width = 150;
            // 
            // columnHeaderText
            // 
            this.columnHeaderText.Text = "Text";
            this.columnHeaderText.Width = 360;
            // 
            // listViewDestinations
            // 
            this.listViewDestinations.Columns.AddRange(new System.Windows.Forms.ColumnHeader[] {
            this.columnHeader1,
            this.columnHeader2});
            this.listViewDestinations.Dock = System.Windows.Forms.DockStyle.Fill;
            this.listViewDestinations.HideSelection = false;
            this.listViewDestinations.Location = new System.Drawing.Point(3, 16);
            this.listViewDestinations.MultiSelect = false;
            this.listViewDestinations.Name = "listViewDestinations";
            this.listViewDestinations.Size = new System.Drawing.Size(444, 616);
            this.listViewDestinations.TabIndex = 5;
            this.listViewDestinations.UseCompatibleStateImageBehavior = false;
            this.listViewDestinations.View = System.Windows.Forms.View.Details;
            // 
            // columnHeader1
            // 
            this.columnHeader1.Text = "Date";
            this.columnHeader1.Width = 130;
            // 
            // columnHeader2
            // 
            this.columnHeader2.Text = "Text";
            this.columnHeader2.Width = 200;
            // 
            // panelMain
            // 
            this.panelMain.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.panelMain.Controls.Add(this.groupBoxDestinations);
            this.panelMain.Controls.Add(this.groupBoxSources);
            this.panelMain.Location = new System.Drawing.Point(3, 36);
            this.panelMain.Name = "panelMain";
            this.panelMain.Size = new System.Drawing.Size(922, 656);
            this.panelMain.TabIndex = 6;
            // 
            // groupBoxDestinations
            // 
            this.groupBoxDestinations.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left)));
            this.groupBoxDestinations.Controls.Add(this.listViewDestinations);
            this.groupBoxDestinations.Location = new System.Drawing.Point(463, 11);
            this.groupBoxDestinations.Name = "groupBoxDestinations";
            this.groupBoxDestinations.Size = new System.Drawing.Size(450, 635);
            this.groupBoxDestinations.TabIndex = 1;
            this.groupBoxDestinations.TabStop = false;
            this.groupBoxDestinations.Text = "Destinations";
            // 
            // groupBoxSources
            // 
            this.groupBoxSources.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left)));
            this.groupBoxSources.Controls.Add(this.listViewSources);
            this.groupBoxSources.Location = new System.Drawing.Point(9, 11);
            this.groupBoxSources.Name = "groupBoxSources";
            this.groupBoxSources.Size = new System.Drawing.Size(450, 635);
            this.groupBoxSources.TabIndex = 0;
            this.groupBoxSources.TabStop = false;
            this.groupBoxSources.Text = "Sources";
            // 
            // flowLayoutPanelTools
            // 
            this.flowLayoutPanelTools.Controls.Add(this.buttonFolder);
            this.flowLayoutPanelTools.Controls.Add(this.buttonRun);
            this.flowLayoutPanelTools.Dock = System.Windows.Forms.DockStyle.Top;
            this.flowLayoutPanelTools.Location = new System.Drawing.Point(0, 0);
            this.flowLayoutPanelTools.Name = "flowLayoutPanelTools";
            this.flowLayoutPanelTools.Size = new System.Drawing.Size(928, 30);
            this.flowLayoutPanelTools.TabIndex = 7;
            // 
            // MainForm
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.CancelButton = this.buttonClose;
            this.ClientSize = new System.Drawing.Size(928, 725);
            this.ControlBox = false;
            this.Controls.Add(this.flowLayoutPanelTools);
            this.Controls.Add(this.panelMain);
            this.Controls.Add(this.flowLayoutPanelBottom);
            this.MaximumSize = new System.Drawing.Size(964, 784);
            this.Name = "MainForm";
            this.Text = "Excel2Word";
            this.Shown += new System.EventHandler(this.MainForm_Shown);
            this.flowLayoutPanelBottom.ResumeLayout(false);
            this.panelMain.ResumeLayout(false);
            this.groupBoxDestinations.ResumeLayout(false);
            this.groupBoxSources.ResumeLayout(false);
            this.flowLayoutPanelTools.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Button buttonRun;
        private System.Windows.Forms.Button buttonClose;
        private System.Windows.Forms.FolderBrowserDialog folderBrowserDialog;
        private System.Windows.Forms.Button buttonFolder;
        private System.Windows.Forms.TableLayoutPanel flowLayoutPanelBottom;
        //private System.Windows.Forms.FlowLayoutPanel flowLayoutPanelBottom;
        private System.Windows.Forms.ListView listViewSources;
        private System.Windows.Forms.ColumnHeader columnHeaderDate;
        private System.Windows.Forms.ColumnHeader columnHeaderText;
        private ListView listViewDestinations;
        private ColumnHeader columnHeader1;
        private ColumnHeader columnHeader2;
        private Panel panelMain;
        private FlowLayoutPanel flowLayoutPanelTools;
        private GroupBox groupBoxDestinations;
        private GroupBox groupBoxSources;
        private Label labelMessage;
    }
}

