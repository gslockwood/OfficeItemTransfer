using OfficeItemTransfer.Model;
using OfficeItemTransfer.Utilities;
using System;
using System.Drawing;
using System.Windows.Forms;

namespace OfficeItemTransfer.Forms
{
    public partial class MainForm : Form
    {
        Settings settings = null;
        string folderPath = string.Empty;
        string configfileName = "config.Excel2Word";
        private readonly bool autoLoad;
        IWorker excelWorker = null;
        IWorker wordWorker = null;
        IWorker nonWordWorker = null;
        IWorker powerPointWorker = null;

        Model.Model model = null;

        private bool testing = true; //false true

        public MainForm( string[] args )
        {
            InitializeComponent();

            model = new Model.Model();
            model.UpdateMessage += Model_UpdateMessage;
            model.ErrorOccurred += Model_ErrorOccurred;
            model.ProcessingComplete += Model_ProcessingComplete;
            model.AllProcessingComplete += Model_AllProcessingComplete;
            //again:
            //    FileNameForm fileNameForm = new FileNameForm( new string[] { "System", "Reflection", "Assembly", "GetExecutingAssembly" } );
            //    fileNameForm.ShowDialog();
            //    goto again;


            System.Reflection.Assembly assembly = System.Reflection.Assembly.GetExecutingAssembly();
            System.Diagnostics.FileVersionInfo fvi = System.Diagnostics.FileVersionInfo.GetVersionInfo( assembly.Location );
#if DEBUG
            this.Text = string.Format( "{0} - v{1}D", fvi.ProductName, fvi.ProductVersion.Split( '+' )[0] );
#else
            this.Text = string.Format( "{0} - v{1}R", fvi.ProductName, fvi.ProductVersion.Split( '+' )[0] );
            testing = false;
#endif

            if( ( args != null ) && ( args.Length > 0 ) )
            {
                configfileName = args[0];
                this.autoLoad = true;
            }

        }

        private void Model_AllProcessingComplete()
        {
            if( this.InvokeRequired )
            {
                this.Invoke( new MethodInvoker( () => { Model_AllProcessingComplete(); } ) );
                return;
            }
            else
            {
                this.buttonRun.Enabled = true;
                UpdateListView( listViewDestinations, new Model.DestinationMessage( Model.Message.Type.Complete, "Done" ) );
            }
        }

        private void Model_ProcessingComplete( object sender, object data, object list )
        {
            if( this.InvokeRequired )
            {
                this.Invoke( new MethodInvoker( () => { this.Model_ProcessingComplete( sender, data, list ); } ) );
                return;
            }
            else
            {
                Model.Message message = sender as Model.Message;
                if( message != null )
                {
                    if( message is Model.SourceMessage )
                        UpdateListView( listViewSources, message );
                    else if( message is Model.DestinationMessage )
                        UpdateListView( listViewDestinations, message );
                }
            }

            //else
            //    UpdateListView( listViewSources, new Model.Message( sender.GetType().Name + " Complete" ) );
        }

        private void Model_ErrorOccurred( object sender, Exception ex )
        {
            ConsoleEx.Log( sender.GetType().Name + ex.Message );
            MessageBox.Show( ex.Message );

            if( this.InvokeRequired )
            {
                this.Invoke( new MethodInvoker( () => { this.Close(); } ) );
                return;
            }
            else
                this.Close();
            //
        }

        private void Model_UpdateMessage( object sender, Model.Message message )
        {
            if( this.InvokeRequired )
            {
                this.Invoke( new MethodInvoker( () => { this.Model_UpdateMessage( sender, message ); } ) );
                return;
            }
            else
            {
                if( message is Model.SourceMessage )
                    UpdateListView( listViewSources, message );
                else if( message is Model.DestinationMessage )
                    UpdateListView( listViewDestinations, message );
            }

        }

        private void MainForm_Shown( object sender, EventArgs e )
        {
            if( testing ) { buttonFolder_Click( this, null ); return; }

            if( autoLoad )
                buttonFolder_Click( this, null );
        }


        private void buttonFolder_Click( object sender, System.EventArgs e )
        {
            if( testing )
            {
                try
                {
                    settings = model.SetSettings( @"C:\Users\george s. lockwood\OneDrive\Documents\Excel2Word\" + "config.Excel2Word" );
                    settings = model.Settings;

                    Utilities.ConsoleEx.Log( settings );

                    try
                    {
                        settings.Validate();

                        SetupTreeView( settings );

                    }
                    catch( Exception ex )
                    {
                        Utilities.ConsoleEx.Log( ex.Message );
                        Utilities.ConsoleEx.Log( ex.StackTrace.ToString() );

                        return;
                    }


                    if( ( settings.FileNames == null ) || ( string.IsNullOrEmpty( settings.FileNames.Sheet ) ) || ( string.IsNullOrEmpty( settings.FileNames.ExcelNamedRangeName ) ) )
                        MessageBox.Show( "FileNames is null.  You will have to manually enter output file names." );


                    this.buttonRun.Enabled = true;
                    labelMessage.Text = "Configuration load. Ready to run";

                    this.buttonRun_Click( this, null );
                    //
                }
                catch( Exception ex )
                {
                    MessageBox.Show( ex.Message );
                    this.Close();
                }

                return;
            }

            if( autoLoad )
            {
                try
                {
                    settings = model.SetSettings( configfileName );
                    settings = model.Settings;

                    //Utilities.ConsoleEx.Log( settings );

                    try
                    {
                        settings.Validate();
                        SetupTreeView( settings );

                    }
                    catch( Exception ex )
                    {
                        Utilities.ConsoleEx.Log( ex.Message );
                        Utilities.ConsoleEx.Log( ex.StackTrace.ToString() );

                        return;
                    }

                    if( ( settings.FileNames == null ) || ( string.IsNullOrEmpty( settings.FileNames.Sheet ) ) || ( string.IsNullOrEmpty( settings.FileNames.ExcelNamedRangeName ) ) )
                        MessageBox.Show( "FileNames is null.  You will have to manually enter output file names." );

                    this.buttonRun.Enabled = true;
                    labelMessage.Text = "Configuration load. Ready to run";
                    //
                }
                catch( Exception ex )
                {
                    MessageBox.Show( ex.StackTrace.ToString() );
                    this.Close();
                }

            }

            else
            {
                folderBrowserDialog = new FolderBrowserDialog();
                var result = folderBrowserDialog.ShowDialog();
                if( result == DialogResult.OK )
                {
                    folderPath = folderBrowserDialog.SelectedPath;

                    try
                    {
                        settings = model.SetSettings( folderPath + @"\" + configfileName );
                        settings = model.Settings;

                        Utilities.ConsoleEx.Log( settings );

                        try
                        {
                            settings.Validate();
                            SetupTreeView( settings );

                        }
                        catch( Exception ex )
                        {
                            Utilities.ConsoleEx.Log( ex.Message );
                            Utilities.ConsoleEx.Log( ex.StackTrace.ToString() );

                            return;
                        }


                        this.buttonRun.Enabled = true;
                        labelMessage.Text = "Configuration load. Ready to run";

                        //this.buttonRun_Click( this, null );

                    }
                    catch( System.Exception ex )
                    {
                        MessageBox.Show(
                            string.Format( "{0} does not contain the \n\n{1} config file!\n\n", folderPath, configfileName ),
                            "Error",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Error );

                        this.Close();
                        //
                    }

                }

            }

        }

        private void SetupTreeView( Settings settings )
        {
            treeViewConfig.Nodes.Clear();

            if( settings.Sources.Excel != null )
            {
                TreeNode treeNode = new TreeNode( "Excel" );
                treeViewConfig.Nodes.Add( treeNode );
                foreach( Model.Settings.SourcesObject.ExcelSourceData.Worksheet item in settings.Sources.Excel.Worksheets )
                {
                    TreeNode subTreeNode = new TreeNode( item.Name );
                    treeNode.Nodes.Add( subTreeNode );
                    foreach( Model.Settings.ExcelXferObject obj in item.ExcelXferObjects )
                    {
                        TreeNode subSubTreeNode = new TreeNode( obj.SourceItemName );
                        subTreeNode.Nodes.Add( subSubTreeNode );
                    }
                }
            }

            if( settings.Sources.PowerPoint != null )
            {
                TreeNode treeNode = new TreeNode( "PowerPoint" );
                treeViewConfig.Nodes.Add( treeNode );
                foreach( Model.Settings.SourcesObject.PowerPointSourceData.Slide item in settings.Sources.PowerPoint.Slides )
                {
                    TreeNode subTreeNode = new TreeNode( item.Name );
                    treeNode.Nodes.Add( subTreeNode );
                    foreach( Model.Settings.XferObject obj in item.XferObjects )
                    {
                        TreeNode subSubTreeNode = new TreeNode( obj.SourceItemName );
                        subTreeNode.Nodes.Add( subSubTreeNode );
                    }
                }
            }

            if( settings.Sources.Word != null )
            {
                TreeNode treeNode = new TreeNode( "Word" );
                treeViewConfig.Nodes.Add( treeNode );
                foreach( Model.Settings.SourcesObject.WordSourceData.Document item in settings.Sources.Word.Documents )
                {
                    TreeNode subTreeNode = new TreeNode( item.Name );
                    treeNode.Nodes.Add( subTreeNode );
                    foreach( Model.Settings.XferObject obj in item.XferObjects )
                    {
                        TreeNode subSubTreeNode = new TreeNode( obj.SourceItemName );
                        subTreeNode.Nodes.Add( subSubTreeNode );
                    }
                }
            }


            treeViewConfig.Refresh();
            treeViewConfig.ExpandAll();
        }

        private void buttonClose_Click( object sender, System.EventArgs e )
        {
            this.Close();
        }

        private async void buttonRun_Click( object sender, System.EventArgs e )
        {
            try
            {
                this.listViewSources.Items.Clear();
                this.listViewDestinations.Items.Clear();
                this.buttonRun.Enabled = false;

                await model.RunAsync();

            }
            catch( Exception ex )
            {
                MessageBox.Show( ex.Message );
            }

        }



        private void WordWorker_ErrorOccurred( Exception ex )
        {
            throw new NotImplementedException();
        }

        private void UpdateListView( ListView listView, Model.Message message )
        {
            if( listView.InvokeRequired )
            {
                listView.Invoke( new MethodInvoker( () => { UpdateListView( listView, message ); } ) );
                return;
            }

            ListViewItem listViewItem = new ListViewItem();
            listViewItem.Text = DateTime.Now.ToString( "G" );
            listViewItem.SubItems.Add( message.Msg );

            if( message.type == Model.Message.Type.Error )
            {
                listViewItem.BackColor = SystemColors.ControlLight;
                listViewItem.ForeColor = Color.Red;
            }
            else if( message.type == Model.Message.Type.Output )
            {
                listViewItem.BackColor = Color.Navy;
                listViewItem.ForeColor = Color.White;
            }

            else if( message.type == Model.Message.Type.Complete )
            {
                listViewItem.BackColor = Color.White;
                listViewItem.ForeColor = Color.Navy;
            }

            listView.Items.Add( listViewItem );
        }

    }

}
