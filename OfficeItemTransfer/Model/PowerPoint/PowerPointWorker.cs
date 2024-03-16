using OfficeItemTransfer.Utilities;
using Microsoft.Office.Interop.PowerPoint;
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace OfficeItemTransfer.Model.PowerPoint
{
    public class PowerPointWorker : IWorker, IMessaging //Worker
    {
        public event IMessaging.UpdateMessageHandler UpdateMessage;
        public event IMessaging.ProcessingCompleteHandler ProcessingComplete;
        public event IMessaging.ErrorOccurredHandler ErrorOccurred;

        private Microsoft.Office.Interop.PowerPoint.Application application;
        private readonly float applicationTop;
        private readonly float applicationLeft;
        Presentation mainItem = null;

        object IWorker.Application { get { return application; } }


        public PowerPointWorker() : base()
        {
            application = new Microsoft.Office.Interop.PowerPoint.Application();
            //application.Visible = Microsoft.Office.Core.MsoTriState.msoFalse;

            applicationTop = this.application.Top;
            applicationLeft = this.application.Left;

            // this will more or less hide the window (which must be open to do the transfer to Word
            this.application.Top = -5000;

        }

        public void Write( object data )
        {
            if( application == null )
                throw new Exception( "powerPointApplication is null" );
            //
        }

        public OutputPackage Read( object data )
        {
            if( application == null )
                throw new Exception( "powerPointApplication is null" );

            Settings settings = data as Settings;
            if( settings == null )
                throw new Exception( "Settings is null" );

            //PowerPointSourceData powerPointSourceData = data as PowerPointSourceData;
            //if( powerPointSourceData == null )
            //    throw new Exception( "PowerPointSourceData is null" );

            Settings.SourcesObject.PowerPointSourceData powerPointSourceData = settings.Sources.PowerPoint;


            string fileName = powerPointSourceData.ExcelFullFileNamePath;
            //string fileName = @"C:\Users\george s. lockwood\OneDrive\Documents\Excel2Word\Intoduction Slide.pptx";

            mainItem = application.Presentations.Open(
                fileName,
                Microsoft.Office.Core.MsoTriState.msoTrue,
                Microsoft.Office.Core.MsoTriState.msoTrue,
                Microsoft.Office.Core.MsoTriState.msoTrue );//msoFalse  msoTrue 


            if( powerPointSourceData == null || powerPointSourceData.Slides == null )
                throw new Exception( "settings.Sources.PowerPoint == null" );

            powerPointSourceData.Validate();

            // do things here
            foreach( Microsoft.Office.Interop.PowerPoint.Slide slide in mainItem.Slides )
                foreach( Shape shape in slide.Shapes )
                    ConsoleEx.Log( "shape.Name={0} shape.Id={1} shape.Title={2}", shape.Name, shape.Id, shape.Title );


            IList<Settings.WordItem> wordItems = new List<Settings.WordItem>();

            System.Collections.Generic.IList<Settings.SourcesObject.PowerPointSourceData.Slide> slides = powerPointSourceData.Slides;

            foreach( Settings.SourcesObject.PowerPointSourceData.Slide sl in slides )
            {
                Slide slide = mainItem.Slides[sl.Name];
                if( slide != null && sl.XferObjects != null )
                {
                    foreach( Settings.XferObject xferObject in sl.XferObjects )
                    {
                        Settings.WordItem wordItem = xferObject.WordOutput;

                        if( slide.Name.Equals( xferObject.ExcelNamedRangeName ) )
                        {
                            //( (Settings.WordOutputObjectItem)wordItem ).MsoShapeType = 
                            ( (Settings.WordOutputObjectItem)wordItem ).CopyTableData = slide;
                            wordItems.Add( wordItem );

                            string title = sl.Name + ": Entire slide object xfer";

                            UpdateMessage?.Invoke( this, new SourceMessage( string.Format( "SingleGrouping: {0}", title ) ) );
                            continue;
                        }

                        foreach( Microsoft.Office.Interop.PowerPoint.Shape shape in slide.Shapes )
                        {
                            ConsoleEx.Log( sl.Name + " - " + wordItem.Name + " - " + shape.Name );

                            if( !shape.Name.Equals( xferObject.ExcelNamedRangeName ) ) continue;

                            ( (Settings.WordOutputObjectItem)wordItem ).MsoShapeType = shape.Type;
                            ( (Settings.WordOutputObjectItem)wordItem ).CopyTableData = shape;
                            wordItems.Add( wordItem );

                            string title = shape.Name + ": Entire object xfer";

                            UpdateMessage?.Invoke( this, new SourceMessage( string.Format( "SingleGrouping: {0}", title ) ) );
                            break;

                        }
                        //if( !name.Name.Equals( excelXferObject.ExcelNamedRangeName ) ) continue;

                        //if( sl.Name.Equals( slide.Name ) )
                        //{
                        //}
                    }
                }
            }

            FileNamesEx fileNamesEx = new FileNamesEx();
            IList<string> list = new List<string>();
            list.Add( powerPointSourceData.WordFullFileNamePath );
            fileNamesEx.FileNamesList = list;


            WordOutputInfo wordOutputInfo = new WordOutputInfo();
            wordOutputInfo.WordFullFileNamePath = powerPointSourceData.WordFullFileNamePath;
            wordOutputInfo.DestinationPath = powerPointSourceData.DestinationPath;
            wordOutputInfo.FileNames = fileNamesEx;

            wordOutputInfo.multiGroupingWordItems = null;
            wordOutputInfo.wordItems = wordItems;

            //throw new Exception();// testing

            ProcessingComplete?.Invoke( new SourceMessage( Message.Type.Complete, this.GetType().Name + " Complete" ), wordOutputInfo, null );

            return new OutputPackage( wordOutputInfo, null );
            //
        }

        public void Dispose( bool all )
        {
            if( mainItem != null )
            {
                mainItem.Close();//false
                //mainItem.Close( null, null, null );

                while( Marshal.ReleaseComObject( mainItem ) != 0 ) { }
                //while( Marshal.ReleaseComObject( powerPointApplication.Presentations ) != 0 ) { }

                Marshal.ReleaseComObject( application.Presentations );

                mainItem = null;
                ConsoleEx.Log( this.GetType().Name + " closed mainItem" );
            }

            if( all && application != null )
            {
                application.Top = this.applicationTop;
                application.Left = this.applicationLeft;

                //powerPointApplication.Application.Quit();// THIS IS WHAT IS CAUSES EXCEL TO CLOSE
                application.Quit();
                Marshal.ReleaseComObject( application );
                application = null;
                ConsoleEx.Log( this.GetType().Name + " closed application" );
            }

            GC.Collect();
            GC.WaitForPendingFinalizers();

        }

    }
}
