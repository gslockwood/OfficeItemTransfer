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
            this.buttonClose = new System.Windows.Forms.Button();
            this.folderBrowserDialog = new System.Windows.Forms.FolderBrowserDialog();
            this.buttonFolder = new System.Windows.Forms.Button();
            this.labelMessage = new System.Windows.Forms.Label();
            this.flowLayoutPanelTools = new System.Windows.Forms.FlowLayoutPanel();
            this.buttonRun = new OfficeItemTransfer.Forms.RunButton();
            this.panelProgress = new System.Windows.Forms.Panel();
            this.groupBoxSources = new System.Windows.Forms.GroupBox();
            this.listViewSources = new System.Windows.Forms.ListView();
            this.columnHeaderDate = ((System.Windows.Forms.ColumnHeader)(new System.Windows.Forms.ColumnHeader()));
            this.columnHeaderText = ((System.Windows.Forms.ColumnHeader)(new System.Windows.Forms.ColumnHeader()));
            this.groupBoxDestinations = new System.Windows.Forms.GroupBox();
            this.listViewDestinations = new System.Windows.Forms.ListView();
            this.columnHeader1 = ((System.Windows.Forms.ColumnHeader)(new System.Windows.Forms.ColumnHeader()));
            this.columnHeader2 = ((System.Windows.Forms.ColumnHeader)(new System.Windows.Forms.ColumnHeader()));
            this.groupBoxConfig = new System.Windows.Forms.GroupBox();
            this.treeViewConfig = new System.Windows.Forms.TreeView();
            this.panelTreeView = new System.Windows.Forms.Panel();
            this.tableLayoutPanelBottom = new System.Windows.Forms.TableLayoutPanel();
            this.flowLayoutPanelTools.SuspendLayout();
            this.panelProgress.SuspendLayout();
            this.groupBoxSources.SuspendLayout();
            this.groupBoxDestinations.SuspendLayout();
            this.groupBoxConfig.SuspendLayout();
            this.panelTreeView.SuspendLayout();
            this.tableLayoutPanelBottom.SuspendLayout();
            this.SuspendLayout();
            // 
            // buttonClose
            // 
            this.buttonClose.DialogResult = System.Windows.Forms.DialogResult.Cancel;
            this.buttonClose.Dock = System.Windows.Forms.DockStyle.Fill;
            this.buttonClose.Location = new System.Drawing.Point(1198, 3);
            this.buttonClose.Name = "buttonClose";
            this.buttonClose.Size = new System.Drawing.Size(69, 25);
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
            // labelMessage
            // 
            this.labelMessage.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.labelMessage.Dock = System.Windows.Forms.DockStyle.Fill;
            this.labelMessage.Location = new System.Drawing.Point(3, 4);
            this.labelMessage.Margin = new System.Windows.Forms.Padding(3, 4, 3, 1);
            this.labelMessage.Name = "labelMessage";
            this.labelMessage.Size = new System.Drawing.Size(1189, 26);
            this.labelMessage.TabIndex = 2;
            this.labelMessage.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // flowLayoutPanelTools
            // 
            this.flowLayoutPanelTools.Controls.Add(this.buttonFolder);
            this.flowLayoutPanelTools.Controls.Add(this.buttonRun);
            this.flowLayoutPanelTools.Dock = System.Windows.Forms.DockStyle.Top;
            this.flowLayoutPanelTools.Location = new System.Drawing.Point(0, 0);
            this.flowLayoutPanelTools.Name = "flowLayoutPanelTools";
            this.flowLayoutPanelTools.Size = new System.Drawing.Size(1270, 30);
            this.flowLayoutPanelTools.TabIndex = 7;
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
            // panelProgress
            // 
            this.panelProgress.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left)));
            this.panelProgress.Controls.Add(this.groupBoxDestinations);
            this.panelProgress.Controls.Add(this.groupBoxSources);
            this.panelProgress.Location = new System.Drawing.Point(342, 36);
            this.panelProgress.Name = "panelProgress";
            this.panelProgress.Size = new System.Drawing.Size(924, 674);
            this.panelProgress.TabIndex = 6;
            // 
            // groupBoxSources
            // 
            this.groupBoxSources.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left)));
            this.groupBoxSources.Controls.Add(this.listViewSources);
            this.groupBoxSources.Location = new System.Drawing.Point(9, 11);
            this.groupBoxSources.Name = "groupBoxSources";
            this.groupBoxSources.Size = new System.Drawing.Size(450, 653);
            this.groupBoxSources.TabIndex = 0;
            this.groupBoxSources.TabStop = false;
            this.groupBoxSources.Text = "Sources";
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
            this.listViewSources.Size = new System.Drawing.Size(444, 634);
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
            this.columnHeaderText.Width = 300;
            // 
            // groupBoxDestinations
            // 
            this.groupBoxDestinations.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left)));
            this.groupBoxDestinations.Controls.Add(this.listViewDestinations);
            this.groupBoxDestinations.Location = new System.Drawing.Point(463, 11);
            this.groupBoxDestinations.Name = "groupBoxDestinations";
            this.groupBoxDestinations.Size = new System.Drawing.Size(450, 653);
            this.groupBoxDestinations.TabIndex = 1;
            this.groupBoxDestinations.TabStop = false;
            this.groupBoxDestinations.Text = "Destinations";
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
            this.listViewDestinations.Size = new System.Drawing.Size(444, 634);
            this.listViewDestinations.TabIndex = 5;
            this.listViewDestinations.UseCompatibleStateImageBehavior = false;
            this.listViewDestinations.View = System.Windows.Forms.View.Details;
            // 
            // columnHeader1
            // 
            this.columnHeader1.Text = "Date";
            this.columnHeader1.Width = 150;
            // 
            // columnHeader2
            // 
            this.columnHeader2.Text = "Text";
            this.columnHeader2.Width = 300;
            // 
            // groupBoxConfig
            // 
            this.groupBoxConfig.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.groupBoxConfig.Controls.Add(this.treeViewConfig);
            this.groupBoxConfig.Location = new System.Drawing.Point(9, 3);
            this.groupBoxConfig.Name = "groupBoxConfig";
            this.groupBoxConfig.Size = new System.Drawing.Size(317, 652);
            this.groupBoxConfig.TabIndex = 9;
            this.groupBoxConfig.TabStop = false;
            this.groupBoxConfig.Text = "Config";
            // 
            // treeViewConfig
            // 
            this.treeViewConfig.Dock = System.Windows.Forms.DockStyle.Fill;
            this.treeViewConfig.Location = new System.Drawing.Point(3, 16);
            this.treeViewConfig.Name = "treeViewConfig";
            this.treeViewConfig.Size = new System.Drawing.Size(311, 633);
            this.treeViewConfig.TabIndex = 0;
            // 
            // panelTreeView
            // 
            this.panelTreeView.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left)));
            this.panelTreeView.Controls.Add(this.groupBoxConfig);
            this.panelTreeView.Location = new System.Drawing.Point(3, 36);
            this.panelTreeView.Name = "panelTreeView";
            this.panelTreeView.Size = new System.Drawing.Size(334, 674);
            this.panelTreeView.TabIndex = 8;
            // 
            // tableLayoutPanelBottom
            // 
            this.tableLayoutPanelBottom.ColumnCount = 2;
            this.tableLayoutPanelBottom.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100F));
            this.tableLayoutPanelBottom.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Absolute, 75F));
            this.tableLayoutPanelBottom.Controls.Add(this.buttonClose, 1, 0);
            this.tableLayoutPanelBottom.Controls.Add(this.labelMessage, 0, 0);
            this.tableLayoutPanelBottom.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.tableLayoutPanelBottom.Location = new System.Drawing.Point(0, 716);
            this.tableLayoutPanelBottom.Name = "tableLayoutPanelBottom";
            this.tableLayoutPanelBottom.RowCount = 1;
            this.tableLayoutPanelBottom.RowStyles.Add(new System.Windows.Forms.RowStyle());
            this.tableLayoutPanelBottom.Size = new System.Drawing.Size(1270, 31);
            this.tableLayoutPanelBottom.TabIndex = 9;
            // 
            // MainForm
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.CancelButton = this.buttonClose;
            this.ClientSize = new System.Drawing.Size(1270, 747);
            this.ControlBox = false;
            this.Controls.Add(this.tableLayoutPanelBottom);
            this.Controls.Add(this.panelTreeView);
            this.Controls.Add(this.panelProgress);
            this.Controls.Add(this.flowLayoutPanelTools);
            this.Name = "MainForm";
            this.Text = "Excel2Word";
            this.Shown += new System.EventHandler(this.MainForm_Shown);
            this.flowLayoutPanelTools.ResumeLayout(false);
            this.panelProgress.ResumeLayout(false);
            this.groupBoxSources.ResumeLayout(false);
            this.groupBoxDestinations.ResumeLayout(false);
            this.groupBoxConfig.ResumeLayout(false);
            this.panelTreeView.ResumeLayout(false);
            this.tableLayoutPanelBottom.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private RunButton buttonRun;
        private System.Windows.Forms.Button buttonClose;
        private System.Windows.Forms.FolderBrowserDialog folderBrowserDialog;
        private System.Windows.Forms.Button buttonFolder;
        private FlowLayoutPanel flowLayoutPanelTools;
        private Label labelMessage;
        private Panel panelProgress;
        private GroupBox groupBoxDestinations;
        private ListView listViewDestinations;
        private ColumnHeader columnHeader1;
        private ColumnHeader columnHeader2;
        private GroupBox groupBoxSources;
        private ListView listViewSources;
        private ColumnHeader columnHeaderDate;
        private ColumnHeader columnHeaderText;
        private GroupBox groupBoxConfig;
        private TreeView treeViewConfig;
        private Panel panelTreeView;
        private TableLayoutPanel tableLayoutPanelBottom;
    }

    public class RunButton : Button
    {
        public new bool Enabled
        {
            set
            {
                base.Enabled = value;
                if( value )
                    this.ForeColor = System.Drawing.Color.Red;
                else
                    this.ForeColor = System.Drawing.SystemColors.ControlText;
            }
        }
    }
    //
}

