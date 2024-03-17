using Microsoft.Office.Interop.Excel;
using OfficeItemTransfer.Model;
using OfficeItemTransfer.Utilities;
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace OfficeItemTransfer.Excel
{
    public class ExcelWorker : IWorker, IMessaging //Worker
    {
        public event IMessaging.UpdateMessageHandler UpdateMessage;
        public event IMessaging.ProcessingCompleteHandler ProcessingComplete;
        public event IMessaging.ErrorOccurredHandler ErrorOccurred;

        private Microsoft.Office.Interop.Excel.Application application;
        Workbook mainItem = null;


        public ExcelWorker() : base()
        {
            application = new Microsoft.Office.Interop.Excel.Application();
            application.Visible = false;
        }

        public ExcelWorker( Microsoft.Office.Interop.Excel.Application application ) : base()
        {
            this.application = application;
            this.application.Visible = false;
        }

        public void Dispose( bool all )
        {
            if( mainItem != null )
            {
                mainItem.Close( false );
                //mainItem.Close( null, null, null );

                while( Marshal.ReleaseComObject( mainItem ) != 0 ) { }
                while( Marshal.ReleaseComObject( application.Workbooks ) != 0 ) { }

                mainItem = null;
                ConsoleEx.Log( this.GetType().Name + " closed mainItem" );
            }

            if( all && application != null )
            {
                application.Application.Quit();// THIS IS WHAT IS CAUSES EXCEL TO CLOSE
                application.Quit();

                while( Marshal.ReleaseComObject( application ) != 0 ) { }

                application = null;
                ConsoleEx.Log( this.GetType().Name + " closed application" );
            }

            GC.Collect();
            GC.WaitForPendingFinalizers();

        }

        public void Write( object data )
        {
            if( application == null )
                throw new Exception( "Excel Application is null" );

            mainItem = application.Workbooks.Open( (string)data );

        }


        public OutputPackage Read( object data )
        {
            if( application == null )
                throw new Exception( "Excel Application is null" );


            Settings settings = data as Settings;
            if( settings == null )
                throw new Exception( "Settings is null" );

            //try            {

            //if( settings.FileNames == null )
            //    throw new Exceptions.NoFileNamesException();


            if( settings.Sources.Excel == null || settings.Sources.Excel.Worksheets == null )
                throw new Exception( "settings.Sources.Excel == null" );


            settings.Sources.Excel.Validate();

            IList<Settings.SourcesObject.ExcelSourceData.Worksheet> sheets = settings.Sources.Excel.Worksheets;

            foreach( Settings.SourcesObject.ExcelSourceData.Worksheet ws in sheets )
            {
                bool found = false;
                foreach( Settings.ExcelXferObject excelXferObject in ws.ExcelXferObjects )
                {
                    if( excelXferObject.MultiLine )
                    {
                        if( found )
                            throw new Exceptions.TooManyMultiException();
                        found = true;
                    }
                }
            }


            mainItem = application.Workbooks.Open( settings.Sources.Excel.ExcelFullFileNamePath );


            //aaaa:
            FileNamesEx fileNamesEx = null;

            if( settings.FileNames != null && !string.IsNullOrEmpty( settings.FileNames.Sheet ) )
            {
                fileNamesEx = new FileNamesEx();
                Worksheet worksheetFileNames = (Worksheet)mainItem.Worksheets[(object)settings.FileNames.Sheet];
                if( worksheetFileNames != null )
                {
                    foreach( Name name in mainItem.Names )
                    {
                        if( name.Name.Equals( (string)settings.FileNames.ExcelNamedRangeName ) )
                        {
                            System.Collections.Generic.IList<string> dataList = new System.Collections.Generic.List<string>();
                            for( int rowIndex = 1; rowIndex <= name.RefersToRange.Rows.Count; rowIndex++ )
                                dataList.Add( Convert.ToString( ( (Range)name.RefersToRange.Cells[rowIndex, 1] ).Value2 ) );

                            fileNamesEx.FileNamesList = dataList;
                            break;
                        }
                    }
                }
                else
                    throw new Exceptions.NoFileNamesException( "'Sheet' element is missing" );

            }

            IList<Settings.OutputCustom> customOutputList = new List<Settings.OutputCustom>();

            IList<Settings.WordItem> wordItems = new List<Settings.WordItem>();
            IList<Settings.WordItem> multiGroupingWordItems = new List<Settings.WordItem>();

            foreach( Settings.SourcesObject.ExcelSourceData.Worksheet ws in sheets )
            {
                Worksheet worksheet = null;

                try
                {
                    worksheet = (Worksheet)mainItem.Worksheets[ws.Name];
                }
                catch( Exception ex )
                {
                    continue;
                }

                if( worksheet != null )
                {
                    foreach( Settings.ExcelXferObject excelXferObject in ws.ExcelXferObjects )
                    {
                        Settings.OutputCustom customOutput = excelXferObject.CustomOutput;
                        Settings.WordItem wordItem = excelXferObject.WordOutput;

                        string title = string.Empty;

                        if( excelXferObject.MultiLine )
                        {
                            foreach( Name name in mainItem.Names )
                            {
                                if( !name.Name.Equals( excelXferObject.SourceItemName ) ) continue;

                                Range range = name.RefersToRange;

                                for( int rowIndex = 1; rowIndex <= range.Rows.Count; rowIndex++ )
                                {
                                    System.Collections.Generic.IList<string> dataList = new System.Collections.Generic.List<string>();
                                    title = Convert.ToString( ( (Range)range.Cells[rowIndex, excelXferObject.SourceItemNameColumns[0]] ).Value2 );

                                    for( int columnsIndex = 0; columnsIndex < excelXferObject.SourceItemNameColumns.Count; columnsIndex++ )
                                        dataList.Add( Convert.ToString( ( (Range)range.Cells[rowIndex, excelXferObject.SourceItemNameColumns[columnsIndex]] ).Value2 ) );

                                    if( wordItem != null )
                                    {
                                        Settings.WordOutputRangeDataItem tempWordItem = new Settings.WordOutputRangeDataItem
                                        {
                                            Index = ( (Settings.WordOutputRangeDataItem)wordItem ).Index,
                                            Name = ( (Settings.WordOutputRangeDataItem)wordItem ).Name,
                                            ExcelDataValues = dataList,
                                            WordTableDataPoints = ( (Settings.WordOutputRangeDataItem)wordItem ).WordTableDataPoints
                                        };

                                        multiGroupingWordItems.Add( tempWordItem );
                                        //
                                    }
                                    UpdateMessage?.Invoke( this, new SourceMessage( string.Format( "MultiLineGrouping: {0}-{1}", name.Name, title ) ) );
                                    //
                                }
                                //
                            }

                        }

                        else  // single not multi
                        {
                            foreach( Name name in mainItem.Names )
                            {
                                if( !name.Name.Equals( excelXferObject.SourceItemName ) ) continue;

                                Range range = name.RefersToRange;


                                if( ( wordItem != null ) && ( wordItem is Settings.WordOutputObjectItem ) )
                                {
                                    title = name.Name + ": Entire object xfer";

                                    ( (Settings.WordOutputObjectItem)wordItem ).CopyTableData = range;
                                    wordItems.Add( wordItem );

                                    UpdateMessage?.Invoke( this, new SourceMessage( string.Format( "SingleGrouping: {0}-{1}", name.Name, title ) ) );

                                    break;
                                    //
                                }

                                else
                                {
                                    if( ( wordItem != null ) && ( wordItem is Settings.WordOutputRangeDataItem ) )
                                    {
                                        System.Collections.Generic.IList<string> dataList = new System.Collections.Generic.List<string>();
                                        title = Convert.ToString( ( (Range)range.Cells[1, excelXferObject.SourceItemNameColumns[0]] ).Value2 );

                                        for( int columnsIndex = 0; columnsIndex < excelXferObject.SourceItemNameColumns.Count; columnsIndex++ )
                                            dataList.Add( Convert.ToString( ( (Range)range.Cells[1, excelXferObject.SourceItemNameColumns[columnsIndex]] ).Value2 ) );

                                        if( customOutput != null )
                                        {
                                            customOutput.DataList = dataList;
                                            customOutputList.Add( customOutput );
                                        }

                                        if( wordItem != null )
                                        {
                                            ( (Settings.WordOutputRangeDataItem)wordItem ).ExcelDataValues = dataList;
                                            wordItems.Add( wordItem );
                                        }

                                    }


                                    //else  where would this go?
                                    //{
                                    //    object[,] dataList = new object[range.Rows.Count, range.Columns.Count];

                                    //    for( int rowIndex = 1; rowIndex <= range.Rows.Count; rowIndex++ )
                                    //    {
                                    //        for( int columnsIndex = 1; columnsIndex <= range.Columns.Count; columnsIndex++ )
                                    //        {
                                    //            dataList[rowIndex - 1, columnsIndex - 1] =
                                    //                ( (Range)range.Cells[rowIndex, columnsIndex] ).Value2;
                                    //        }
                                    //        //DataList.Add( range.EntireRow );
                                    //    }

                                    // something like wordItems.Add( new Settings.WordOutputObjectItem( wordItem, range ) );

                                    //}

                                    UpdateMessage?.Invoke( this, new SourceMessage( string.Format( "SingleGrouping: {0}-{1}", name.Name, title ) ) );

                                    break;

                                }

                                //UpdateMessage?.Invoke( new Message( string.Format( "SingleGrouping: {0}-{1}", name.Name, title ) ) );
                                //

                            }


                            //shapes and things
                            if( ( wordItem != null ) && ( wordItem is Settings.WordOutputObjectItem ) )
                            {
                                Microsoft.Office.Interop.Excel.Shapes shapes = worksheet.Shapes;
                                if( shapes != null && shapes.Count > 0 )
                                {
                                    foreach( Shape shape in shapes )
                                    {
                                        ConsoleEx.Log( worksheet.Name + " - " + wordItem.Name + " - " + shape.Name );

                                        try
                                        {
                                            ( (Settings.WordOutputObjectItem)wordItem ).MsoShapeType = shape.Type;

                                            if( shape.Name.Equals( excelXferObject.SourceItemName ) )
                                            {
                                                ( (Settings.WordOutputObjectItem)wordItem ).CopyTableData = shape;
                                                wordItems.Add( wordItem );

                                                title = shape.Name + ": Entire object xfer";

                                                UpdateMessage?.Invoke( this, new SourceMessage( string.Format( "SingleGrouping: {0}-{1}", wordItem.Name, title ) ) );

                                                break;
                                            }

                                            continue;


                                            if( Microsoft.Office.Core.MsoShapeType.msoChart == shape.Type )
                                            {
                                                Microsoft.Office.Interop.Excel.Chart chart = shape.Chart;
                                                if( chart != null )
                                                {
                                                    ConsoleEx.Log( "chart:" + chart.Name );
                                                    if( chart.Name.Equals( worksheet.Name + " " + excelXferObject.SourceItemName ) )
                                                    {
                                                        title = chart.Name + ": Chart xfer";

                                                        ( (Settings.WordOutputObjectItem)wordItem ).CopyTableData = chart;
                                                        wordItems.Add( wordItem );

                                                        UpdateMessage?.Invoke( this, new SourceMessage( string.Format( "SingleGrouping: {0}-{1}", wordItem.Name, title ) ) );

                                                        break;
                                                        //
                                                    }
                                                    //
                                                }
                                                //
                                            }
                                            else if( Microsoft.Office.Core.MsoShapeType.msoPicture == shape.Type )
                                            {
                                                Microsoft.Office.Interop.Excel.Picture picture = (Picture)shape.DrawingObject;

                                                //ConsoleEx.Log( "picture:" + picture.Name );
                                                //if( picture.Name.Equals( worksheet.Name + " " + excelXferObject.ExcelNamedRangeName ) )
                                                if( picture.Name.Equals( excelXferObject.SourceItemName ) )
                                                {
                                                    title = shape.Name + ": Picture xfer";

                                                    ( (Settings.WordOutputObjectItem)wordItem ).CopyTableData = picture;
                                                    wordItems.Add( wordItem );

                                                    UpdateMessage?.Invoke( this, new SourceMessage( string.Format( "SingleGrouping: {0}-{1}", shape.Name, title ) ) );

                                                    break;
                                                }

                                            }

                                            else if( Microsoft.Office.Core.MsoShapeType.msoGroup == shape.Type )// flowchartgroup
                                            {
                                                if( shape.Name.Equals( excelXferObject.SourceItemName ) )
                                                {
                                                    title = shape.Name + ": Group xfer";

                                                    ( (Settings.WordOutputObjectItem)wordItem ).CopyTableData = shape;
                                                    wordItems.Add( wordItem );

                                                    UpdateMessage?.Invoke( this, new SourceMessage( string.Format( "SingleGrouping: {0}-{1}", shape.Name, title ) ) );

                                                    break;

                                                }

                                            }

                                            else if( Microsoft.Office.Core.MsoShapeType.msoTextBox == shape.Type )
                                            {
                                                if( shape.Name.Equals( excelXferObject.SourceItemName ) )
                                                {
                                                    title = shape.Name + ": TextBox xfer";

                                                    ( (Settings.WordOutputObjectItem)wordItem ).CopyTableData = shape;
                                                    wordItems.Add( wordItem );

                                                    UpdateMessage?.Invoke( this, new SourceMessage( string.Format( "SingleGrouping: {0}-{1}", shape.Name, title ) ) );

                                                    break;

                                                }

                                            }

                                            else if( Microsoft.Office.Core.MsoShapeType.msoLinkedPicture == shape.Type )
                                            {
                                            }
                                            else if( Microsoft.Office.Core.MsoShapeType.msoCanvas == shape.Type )
                                            {
                                            }
                                            else if( Microsoft.Office.Core.MsoShapeType.msoDiagram == shape.Type )
                                            {
                                            }
                                            else
                                            {
                                            }

                                            continue;


                                        }
                                        catch( Exception ex )
                                        {
                                        }
                                    }
                                }
                            }

                        }

                    }

                }//if( worksheet != null )

            }//foreach( Settings.Worksheet ws in settings.Worksheets )


            /////////////////////////

            //throw new Exception();// testing

            WordOutputInfo wordOutputInfo = new WordOutputInfo();
            wordOutputInfo.WordFullFileNamePath = settings.Sources.Excel.WordFullFileNamePath;
            wordOutputInfo.DestinationPath = settings.Sources.Excel.DestinationPath;
            wordOutputInfo.FileNames = fileNamesEx;

            wordOutputInfo.multiGroupingWordItems = multiGroupingWordItems;
            wordOutputInfo.wordItems = wordItems;

            //throw new Exception();// testing

            ProcessingComplete?.Invoke( new SourceMessage( Message.Type.Complete, this.GetType().Name + " Complete" ), wordOutputInfo, customOutputList );

            return new OutputPackage( wordOutputInfo, customOutputList );


            /////////////////////////

            //}
            //catch( System.Exception ex )
            //{
            //    ErrorOccurred?.Invoke( ex );
            //    Dispose( false );
            //    //ConsoleEx.Log( this.GetType().Name + ex.Message );
            //    //throw ex;
            //}
            //finally
            //{
            //    //Dispose();
            //    //ProcessingComplete?.Invoke();
            //}

        }

    }
}
