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

            /*// for auto loading a path  depracted idea
            if( ( args != null ) && ( args.Length > 0 ) )
                folderPath = args[0];
            else
            {
                //folderPath = System.Environment.GetEnvironmentVariable( "Green Flash Software" );
                //if( string.IsNullOrEmpty( folderPath ) )
                folderPath = @"C:\Users\george s. lockwood\OneDrive\Documents\Excel2Word\";// config.json";

            }*/

            //CreateSettingsFile( path + @"config.json");
            //settings = FileUtils.ReadFileEx<Settings>( path  + @"config.json");

            //SetupExcel();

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

#if asdf

        private void SetupPowerPoint()
        {
            if( powerPointWorker != null )
            {
                powerPointWorker.Dispose( true );
                powerPointWorker = null;
            }

            powerPointWorker = new Model.PowerPoint.PowerPointWorker();

            powerPointWorker.UpdateMessage += ( message ) =>
            {
                UpdateListView( listViewSources, message );
            };

            powerPointWorker.ErrorOccurred += ( ex ) =>
            {
                ConsoleEx.Log( this.GetType().Name + ex.Message );
                MessageBox.Show( ex.Message );

                if( this.InvokeRequired )
                    this.Invoke( new MethodInvoker( () => { this.Close(); } ) );
                else
                    this.Close();

            };

            powerPointWorker.ProcessingComplete += ( wordData, customData ) =>
            {
                UpdateListView( listViewSources, new Model.Message( "PowerPointWorker Complete" ) );

                WriteToWord( wordData, customData );
                //powerPointWorker.Dispose( false );
            };

            powerPointWorker.Read( settings );
            //powerPointWorker.Read( @"C:\Users\george s. lockwood\OneDrive\Documents\Excel2Word\Intoduction Slide.pptx" );

            //powerPointWorker.Read( @"C:\Users\george s. lockwood\OneDrive\Documents\Excel2Word\Intoduction Slide.pptx" );
            //powerPointWorker.Dispose( true );
            //int ddd = 9;
        }

        private void SetupExcel()
        {
            if( excelWorker != null )
            {
                excelWorker.Dispose( true );
                excelWorker = null;
            }

            excelWorker = new Model.Excel.ExcelWorker();
            excelWorker.UpdateMessage += ( message ) =>
            {
                UpdateListView( listViewSources, message );
            };

            excelWorker.ErrorOccurred += ( ex ) =>
            {
                ConsoleEx.Log( this.GetType().Name + ex.Message );
                MessageBox.Show( ex.Message );

                if( this.InvokeRequired )
                    this.Invoke( new MethodInvoker( () => { this.Close(); } ) );
                else
                    this.Close();

            };

            excelWorker.ProcessingComplete += ( wordData, customData ) =>
            {
                UpdateListView( listViewSources, new Model.Message( "ExcelWorker Complete" ) );

                WriteToWord( wordData, customData );

                ////wordData = null;// testing

                //if( wordData != null )
                //{
                //    if( wordWorker == null )
                //    {
                //        wordWorker = new WordWorker();
                //        wordWorker.UpdateMessage += ( message ) =>
                //        {
                //            UpdateListView( listViewDestinaations, message );
                //        };

                //        wordWorker.ErrorOccurred += ( ex ) =>
                //        {
                //            ConsoleEx.Log( this.GetType().Name + ex.Message );
                //            MessageBox.Show( ex.Message );
                //        };

                //        wordWorker.ProcessingComplete += ( data, list ) =>
                //        {
                //            UpdateListView( listViewDestinaations, new Model.Message( "WordWorker Complete" ) );
                //        };

                //    }

                //    //
                //    // *** start word now *** \\
                //    //
                //    try
                //    {
                //        if( ( excelWorker != null ) && ( wordData != null ) && ( wordData is WordOutputInfo ) )
                //            wordWorker.Write( (WordOutputInfo)wordData );
                //    }
                //    catch( Exception ex )
                //    {
                //        MessageBox.Show( ex.Message );
                //        this.Close();
                //        return;
                //    }

                //}

                ////customData = null;// testing

                //if( customData != null )
                //{
                //    //NonWordWorker nonWordWorker = null;
                //    try
                //    {
                //        IList<Settings.OutputCustom> customSingleCustomOutputList = customData as IList<Settings.OutputCustom>;
                //        if( customSingleCustomOutputList == null )
                //            return;

                //        nonWordWorker = new NonWordWorker( (Microsoft.Office.Interop.Excel.Application)excelWorker.Application );
                //        nonWordWorker.UpdateMessage += ( message ) =>
                //        {
                //            UpdateListView( listViewDestinaations, message );
                //        };

                //        nonWordWorker.ErrorOccurred += ( ex ) =>
                //        {
                //            ConsoleEx.Log( this.GetType().Name + ex.Message );
                //            MessageBox.Show( ex.Message );
                //        };

                //        nonWordWorker.ProcessingComplete += ( data, list ) =>
                //        {
                //            UpdateListView( listViewDestinaations, new Model.Message( "NonWordWorker Complete" ) );
                //            if( nonWordWorker != null )
                //            {
                //                nonWordWorker.Dispose( true );
                //                nonWordWorker = null;
                //            }
                //        };

                //        nonWordWorker.Write( customSingleCustomOutputList );
                //        //
                //    }
                //    catch( Exception ex )
                //    {
                //        //throw ex;
                //    }
                //    finally
                //    {
                //    }

                //}
                ////
            };
        }


        private void WriteToWord( object wordData, object customData )
        {
            //wordData = null;// testing

            if( wordData != null )
            {
                if( wordWorker == null )
                {
                    wordWorker = new Model.Word.WordWorker();
                    wordWorker.UpdateMessage += ( message ) =>
                    {
                        UpdateListView( listViewDestinaations, message );
                    };

                    wordWorker.ErrorOccurred += ( ex ) =>
                    {
                        ConsoleEx.Log( this.GetType().Name + ex.Message );
                        MessageBox.Show( ex.Message );
                    };

                    wordWorker.ProcessingComplete += ( data, list ) =>
                    {
                        UpdateListView( listViewDestinaations, new Model.Message( "WordWorker Complete" ) );
                    };

                }

                //
                // *** start word now *** \\
                //
                try
                {
                    if( ( wordWorker != null ) && ( wordData != null ) && ( wordData is WordOutputInfo ) )
                        wordWorker.Write( (WordOutputInfo)wordData );
                }
                catch( Exception ex )
                {
                    MessageBox.Show( ex.Message );
                    this.Close();
                    return;
                }

            }

            //customData = null;// testing

            if( customData != null )
            {
                //NonWordWorker nonWordWorker = null;
                try
                {
                    IList<Settings.OutputCustom> customSingleCustomOutputList = customData as IList<Settings.OutputCustom>;
                    if( customSingleCustomOutputList == null )
                        return;

                    //nonWordWorker = new NonWordWorker( (Microsoft.Office.Interop.Excel.Application)excelWorker.Application );
                    nonWordWorker = new Model.NonWord.NonWordWorker();
                    nonWordWorker.UpdateMessage += ( message ) =>
                    {
                        UpdateListView( listViewDestinaations, message );
                    };

                    nonWordWorker.ErrorOccurred += ( ex ) =>
                    {
                        ConsoleEx.Log( this.GetType().Name + ex.Message );
                        MessageBox.Show( ex.Message );
                    };

                    nonWordWorker.ProcessingComplete += ( data, list ) =>
                    {
                        UpdateListView( listViewDestinaations, new Model.Message( "NonWordWorker Complete" ) );
                        if( nonWordWorker != null )
                        {
                            nonWordWorker.Dispose( true );
                            nonWordWorker = null;
                        }
                    };

                    nonWordWorker.Write( customSingleCustomOutputList );
                    //
                }
                catch( Exception ex )
                {
                    //throw ex;
                }
                finally
                {
                }

            }
            //
        }
#endif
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

                    ////settings = FileUtils.ReadFileEx<Settings>( @"C:\Users\george s. lockwood\OneDrive\Documents\Excel2Word\" + "config.Excel2Word" );

                    //string data = System.IO.File.ReadAllText( @"C:\Users\george s. lockwood\OneDrive\Documents\Excel2Word\" + "config.Excel2Word" );
                    //settings = JsonConvert.DeserializeObject<Model.Settings>( data, new Model.Settings.SettingsConverter() );//

                    Utilities.ConsoleEx.Log( settings );

                    //throw new Exception();

                    try
                    {
                        settings.Validate();
                    }
                    catch( Exception ex )
                    {
                        Utilities.ConsoleEx.Log( ex.Message );
                        Utilities.ConsoleEx.Log( ex.StackTrace.ToString() );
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
                    ////settings = FileUtils.ReadFileEx<Settings>( folderPath + configfileName );

                    ////string data = System.IO.File.ReadAllText( @"C:\Users\george s. lockwood\OneDrive\Documents\Excel2Word\" + "config.Excel2Word" );
                    //string data = System.IO.File.ReadAllText( folderPath + configfileName );// + "config.Excel2Word"
                    //settings = JsonConvert.DeserializeObject<Model.Settings>( data, new Model.Settings.SettingsConverter() );

                    settings = model.SetSettings( @"C:\Users\george s. lockwood\OneDrive\Documents\Excel2Word\" + "config.Excel2Word" );
                    settings = model.Settings;

                    Utilities.ConsoleEx.Log( settings );

                    settings.Validate();

                    if( ( settings.FileNames == null ) || ( string.IsNullOrEmpty( settings.FileNames.Sheet ) ) || ( string.IsNullOrEmpty( settings.FileNames.ExcelNamedRangeName ) ) )
                        MessageBox.Show( "FileNames is null.  You will have to manually enter output file names." );

                    this.buttonRun.Enabled = true;
                    labelMessage.Text = "Configuration load. Ready to run";
                    //
                }
                catch( Exception ex )
                {
                    MessageBox.Show( ex.Message );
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
                        ////settings = FileUtils.ReadFileEx<Settings>( folderPath + configfileName );//@"\config.json"

                        //string data = System.IO.File.ReadAllText( @"C:\Users\george s. lockwood\OneDrive\Documents\Excel2Word\" + "config.Excel2Word" );
                        //settings = JsonConvert.DeserializeObject<Model.Settings>( data, new Model.Settings.SettingsConverter() );

                        settings = model.SetSettings( folderPath + configfileName );
                        settings = model.Settings;


                        Utilities.ConsoleEx.Log( settings );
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

                await model.RunAsync();

                /*
                SetupPowerPoint();


                //SetupExcel();

                //
                // *** start it off *** \\
                //
                try
                {
                    if( excelWorker != null && settings.Sources != null & settings.Sources.Excel != null )
                        excelWorker.Read( settings );
                }
                catch( Exception ex )
                {
                    MessageBox.Show( ex.Message );
                    this.Close();
                    return;
                }
                finally
                {
                }
                */
            }
            catch( Exception ex )
            {
                MessageBox.Show( ex.Message );
                //MessageBox.Show( ex.ToString() );
            }
            finally
            {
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
