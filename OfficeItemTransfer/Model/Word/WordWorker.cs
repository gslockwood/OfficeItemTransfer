using OfficeItemTransfer.Utilities;
using Microsoft.Office.Interop.Word;
using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OfficeItemTransfer.Model.Word
{
    public partial class WordWorker : IWorker, IMessaging //Worker
    {
        public event IMessaging.UpdateMessageHandler UpdateMessage;
        public event IMessaging.ProcessingCompleteHandler ProcessingComplete;
        public event IMessaging.ErrorOccurredHandler ErrorOccurred;

        private Microsoft.Office.Interop.Word.Application application;
        private Document mainItem = null;

        object IWorker.Application { get { return application; } }

        public WordWorker() : base()
        {
            application = new Microsoft.Office.Interop.Word.Application();
            application.Visible = false;
        }

        public OutputPackage Read( object data )
        {
            if( application == null )
                throw new Exception( "Word Application is null" );

            //mainItem = application.Documents.Open( (string)data );

            return null;
        }

        public void Write( object data )
        {
            if( data == null ) throw new ArgumentNullException( "data parmeter is null" );
            if( !( data is WordOutputInfo ) ) throw new ArgumentException( "data parmeter is incorrect type" );


            Document document = null;

            WordOutputInfo outputInfo = data as WordOutputInfo;

            //try            {
            outputInfo.Validate();

            UpdateMessage?.Invoke( this, new DestinationMessage( string.Format( "Preparing files in {0} folder", outputInfo.DestinationPath ) ) );

            object oMissing = System.Reflection.Missing.Value;

            int indexMax = 0;

            if( outputInfo.multiGroupingWordItems != null )
                indexMax = outputInfo.multiGroupingWordItems.Count;

            else
                indexMax = outputInfo.FileNames.FileNamesList.Count;

            for( int index = 0; index < indexMax; index++ )//outputInfo.multiGroupingWordItems.Count
            {
#if DEBUG
                if( index > 0 ) break; // testing only
                                       //outputInfo.FileNames = null; // testing only
#endif

                string fileName = null;

                if( ( outputInfo.FileNames != null ) && ( outputInfo.FileNames.FileNamesList != null ) && ( outputInfo.FileNames.FileNamesList.Count > 0 ) )
                    fileName = outputInfo.FileNames.FileNamesList[index];

                else
                {
                    if( outputInfo.multiGroupingWordItems != null )
                    {
                        Settings.WordOutputRangeDataItem wordItem = (Settings.WordOutputRangeDataItem)outputInfo.multiGroupingWordItems[index];

                        OfficeItemTransfer.Forms.FileNameForm fileNameForm = new OfficeItemTransfer.Forms.FileNameForm( wordItem.ExcelDataValues );
                        System.Windows.Forms.DialogResult dialogResult = fileNameForm.ShowDialog();
                        if( dialogResult == DialogResult.OK )
                            fileName = fileNameForm.FileName;
                    }
                    //
                }

                if( string.IsNullOrEmpty( fileName ) )
                    continue;

                else
                {
#if DEBUG
                    fileName = "TEST" + fileName; // testing
#endif
                }

                UpdateMessage?.Invoke( this, new DestinationMessage( string.Format( "Processing {0}", fileName ) ) );


                try
                {
                    string destinationPath = outputInfo.DestinationPath;
                    if( !destinationPath.EndsWith( @"\" ) )
                        destinationPath += @"\";

                    document = application.Documents.Open( outputInfo.WordFullFileNamePath );

                    if( outputInfo.multiGroupingWordItems != null )
                        SetUpMultiGroupFromWordItems( document, (Settings.WordOutputRangeDataItem)outputInfo.multiGroupingWordItems[index] );

                    SetUpSingleGroupFromWordItems( document, outputInfo.wordItems );

                    FileInfo fileInfoWordFullFileNamePath = new FileInfo( outputInfo.WordFullFileNamePath );
                    if( fileInfoWordFullFileNamePath.Extension.ToLower().Equals( ".dotx" ) )
                    {
                        FileInfo fileInfo = new FileInfo( destinationPath + fileName );
                        document.SaveAs( fileInfo.FullName, WdSaveFormat.wdFormatDocumentDefault, ref oMissing, ref oMissing, ref oMissing, ref oMissing, ref oMissing, ref oMissing, ref oMissing, ref oMissing, ref oMissing, ref oMissing, ref oMissing, ref oMissing, ref oMissing, ref oMissing );
                    }
                    else
                    {
                        document.Save();
                    }

                    UpdateMessage?.Invoke( this, new DestinationMessage( Message.Type.Output, string.Format( "Saved {0}", fileName ) ) );
                    //
                }
                catch( Exception ex )
                {
                    UpdateMessage?.Invoke( this, new DestinationMessage( Message.Type.Error, ex.Message ) );
                    //throw ex;
                }
                finally
                {
                    if( document != null )
                    {
                        document.Close( false );// do not save changes, the savaAs should have happened, it not don't save the original
                        //document.Close( null, null, null );
                        //System.Runtime.InteropServices.Marshal.ReleaseComObject( document );
                        while( Marshal.ReleaseComObject( document ) != 0 ) { }
                        document = null;
                    }

                }

            }

            ProcessingComplete?.Invoke( new DestinationMessage( Message.Type.Complete, this.GetType().Name + " Complete" ), null, null );

            //}
            //catch( System.Exception ex )
            //{
            //    ErrorOccurred?.Invoke( ex );
            //    //throw ex;
            //}
            //finally
            //{
            //    Dispose( false );

            //    ProcessingComplete?.Invoke( null, null );
            //}

        }


        private void SetUpSingleGroupFromWordItems( Document document, IList<Settings.WordItem> wordItems )
        {
            foreach( Settings.WordItem wordItem in wordItems )
            {
                if( wordItem is Settings.WordOutputRangeDataItem )
                {
                    Settings.WordOutputRangeDataItem item = wordItem as Settings.WordOutputRangeDataItem;
                    Table tableToUse = WordUtilities.GetTableByWordItem( document.Tables, item );
                    if( tableToUse == null )
                        continue;


                    try
                    {
                        WordUtilities.SetValuesByWordItem( tableToUse, item );

                    }
                    catch( Exception ex )
                    {
                        string errorMsg = string.Format( "Error: {0} {1}", this.GetType().Name, ex.Message );
                        ConsoleEx.Log( errorMsg );
                        UpdateMessage?.Invoke( this, new DestinationMessage( Message.Type.Error, errorMsg ) );

                        continue;
                    }

                    //continue;

                }

                else if( wordItem is Settings.WordOutputObjectItem )
                {
                    Settings.WordOutputObjectItem item = wordItem as Settings.WordOutputObjectItem;
                    if( item.CopyTableData != null )
                    {
                        try
                        {
                            if( item.CopyTableData is Microsoft.Office.Interop.Excel.Range )
                            {
                                Microsoft.Office.Interop.Excel.Range tempRange =
                                    (Microsoft.Office.Interop.Excel.Range)item.CopyTableData;

                                // only Bookmarks make sense
                                Bookmark bookmarkToUse = WordUtilities.GetBookmarkByWordItem( document.Bookmarks, wordItem );
                                if( bookmarkToUse == null ) continue;

                                // copy and pasting
                                var result = tempRange.Copy();
                                if( result is bool && (bool)result )
                                    bookmarkToUse.Range.PasteExcelTable( false, false, true );

                                //continue;
                                //
                            }

                            else
                            {
                                // only Bookmarks make sense
                                Bookmark bookmarkToUse = WordUtilities.GetBookmarkByWordItem( document.Bookmarks, wordItem );
                                if( bookmarkToUse == null ) continue;

                                if( item.CopyTableData is Microsoft.Office.Interop.Excel.Shape )
                                {
                                    Microsoft.Office.Interop.Excel.Shape tempRange = (Microsoft.Office.Interop.Excel.Shape)item.CopyTableData;

                                    tempRange.Select();
                                    tempRange.Copy();

                                }
                                else if( item.CopyTableData is Microsoft.Office.Interop.PowerPoint.Slide )
                                {
                                    Microsoft.Office.Interop.PowerPoint.Slide tempRange = (Microsoft.Office.Interop.PowerPoint.Slide)item.CopyTableData;

                                    //tempRange.Application.Visible = Microsoft.Office.Core.MsoTriState.msoCTrue;
                                    tempRange.Application.ActiveWindow.View.GotoSlide( tempRange.SlideNumber );

                                    tempRange.Select();
                                    tempRange.Copy();

                                }
                                else if( item.CopyTableData is Microsoft.Office.Interop.PowerPoint.Shape )
                                {
                                    Microsoft.Office.Interop.PowerPoint.Shape tempRange = (Microsoft.Office.Interop.PowerPoint.Shape)item.CopyTableData;

                                    int slideNumber = ( (Microsoft.Office.Interop.PowerPoint.Slide)tempRange.Parent ).SlideNumber;

                                    //( (Microsoft.Office.Interop.PowerPoint.Application)tempRange.Application ).Visible = Microsoft.Office.Core.MsoTriState.msoCTrue;
                                    ( (Microsoft.Office.Interop.PowerPoint.Application)tempRange.Application ).ActiveWindow.View.GotoSlide( slideNumber );

                                    tempRange.Select();
                                    tempRange.Copy();


                                    //continue;

                                }
                                //else
                                //{
                                //    continue;
                                //}

                                bookmarkToUse.Range.Select();
                                document.Application.Selection.PasteAndFormat( Microsoft.Office.Interop.Word.WdRecoveryType.wdFormatOriginalFormatting );

                                //continue;
                                //
                            }

                        }
                        catch( Exception ex )
                        {
                            UpdateMessage?.Invoke( this, new DestinationMessage( Message.Type.Error, string.Format( "Transfered: {0} failed. Exception: {1}", wordItem.Name, ex.Message ) ) );
                            continue;
                        }

                        //UpdateMessage?.Invoke( this, new DestinationMessage( string.Format( "Transfered: {0}", wordItem.Name ) ) );

                    }
                }

                UpdateMessage?.Invoke( this, new DestinationMessage( string.Format( "Transfered: {0}", wordItem.Name ) ) );

            }
            //
        }

        private void SetUpMultiGroupFromWordItems( Document document, Settings.WordOutputRangeDataItem wordItem )
        {
            Table tableToUse = WordUtilities.GetTableByWordItem( document.Tables, wordItem );
            if( tableToUse == null )
                return;

            WordUtilities.SetValuesByWordItem( tableToUse, wordItem );

            UpdateMessage?.Invoke( this, new DestinationMessage( Message.Type.Output, string.Format( "WordOutputRangeDataItem: {0} set", wordItem.Name ) ) );

        }

        public void Dispose( bool all )
        {
            if( mainItem != null )
            {
                mainItem.Close( false );
                //mainItem.Close( null, null, null );
                //System.Runtime.InteropServices.Marshal.ReleaseComObject( mainItem );
                while( Marshal.ReleaseComObject( mainItem ) != 0 ) { }

                mainItem = null;
                ConsoleEx.Log( this.GetType().Name + " closed mainItem" );
            }

            if( all && application != null )
            {
                try
                {
                    application.Application.Quit();// THIS IS WHAT IS CAUSES EXCEL TO CLOSE
                    //wordApplication.Quit();
                    //System.Runtime.InteropServices.Marshal.ReleaseComObject( wordApplication );
                    while( Marshal.ReleaseComObject( application ) != 0 ) { }
                    application = null;
                    ConsoleEx.Log( this.GetType().Name + " closed application" );
                }
                catch( Exception ex )
                {
                    application = null;
                    throw ex;
                }

            }

            GC.Collect();
            GC.WaitForPendingFinalizers();

        }
    }
}
