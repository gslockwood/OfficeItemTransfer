using Microsoft.Office.Interop.PowerPoint;
using OfficeItemTransfer.Utilities;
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

        public PowerPointWorker() : base()
        {
            application = new Microsoft.Office.Interop.PowerPoint.Application();

            applicationTop = this.application.Top;
            applicationLeft = this.application.Left;

            // this will more or less hide the window (which must be open to do the transfer to Word
            this.application.Top = -5000;

        }
        public PowerPointWorker( Microsoft.Office.Interop.PowerPoint.Application application ) : base()
        {
            this.application = application;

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

            Settings.SourcesObject.PowerPointSourceData powerPointSourceData = settings.Sources.PowerPoint;


            string fileName = powerPointSourceData.ExcelFullFileNamePath;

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

                        if( slide.Name.Equals( xferObject.SourceItemName ) )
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

                            if( !shape.Name.Equals( xferObject.SourceItemName ) ) continue;

                            ( (Settings.WordOutputObjectItem)wordItem ).MsoShapeType = shape.Type;
                            ( (Settings.WordOutputObjectItem)wordItem ).CopyTableData = shape;
                            wordItems.Add( wordItem );

                            string title = shape.Name + ": Entire object xfer";

                            UpdateMessage?.Invoke( this, new SourceMessage( string.Format( "SingleGrouping: {0}", title ) ) );
                            break;

                        }
                        //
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
                while( Marshal.ReleaseComObject( application.Presentations ) != 0 ) { }

                mainItem = null;
                ConsoleEx.Log( this.GetType().Name + " closed mainItem" );
            }

            if( all && application != null )
            {
                application.Top = this.applicationTop;
                application.Left = this.applicationLeft;

                //application.Application.Quit();// THIS IS WHAT IS CAUSES EXCEL TO CLOSE
                application.Quit();

                while( Marshal.ReleaseComObject( application ) != 0 ) { }

                application = null;
                ConsoleEx.Log( this.GetType().Name + " closed application" );
            }

            GC.Collect();
            GC.WaitForPendingFinalizers();

        }

    }
}
