using Newtonsoft.Json;
using System.Collections.Generic;
using System.Threading.Tasks;

namespace OfficeItemTransfer.Model
{
    public class Model : IMessaging
    {
        private Settings settings = null;

        private Word.WordWorker wordWorker = null;
        private IList<IWorker> workers = new List<IWorker>();

        public event IMessaging.UpdateMessageHandler UpdateMessage;
        public event IMessaging.ProcessingCompleteHandler ProcessingComplete;
        public event IMessaging.ErrorOccurredHandler ErrorOccurred;

        public delegate void AllProcessingCompleteHandler();
        public event AllProcessingCompleteHandler AllProcessingComplete;


        public enum Sources { Excel, PowerPoint, Word }

        public Settings Settings
        {
            get { return settings; }
        }

        private Microsoft.Office.Interop.PowerPoint.Application powerPointApplication;
        private Microsoft.Office.Interop.Excel.Application excelApplication;
        private Microsoft.Office.Interop.Word.Application wordApplication;

        internal Task RunAsync()
        {
            return Task.Run( () =>
            {
                this.Dispose( false );

                foreach( string source in settings.Sources.Sources )
                {
                    if( source.Equals( Sources.PowerPoint.ToString() ) )
                    {
                        if( powerPointApplication == null )
                            powerPointApplication = new Microsoft.Office.Interop.PowerPoint.Application();

                        workers.Add( new PowerPoint.PowerPointWorker( powerPointApplication ) );
                    }

                    else if( source.Equals( Sources.Excel.ToString() ) )
                    {
                        if( excelApplication == null )
                            excelApplication = new Microsoft.Office.Interop.Excel.Application();
                        workers.Add( new Excel.ExcelWorker( excelApplication ) );

                    }
                    else if( source.Equals( Sources.Word.ToString() ) )
                    {
                        if( wordApplication == null )
                            wordApplication = new Microsoft.Office.Interop.Word.Application();
                        workers.Add( new Word.WordWorker( wordApplication ) );
                    }
                }

                foreach( IWorker worker in workers )
                {
                    worker.UpdateMessage += ( sender, message ) => { UpdateMessage?.Invoke( sender, message ); };
                    worker.ErrorOccurred += ( sender, error ) => { ErrorOccurred?.Invoke( sender, error ); };
                    worker.ProcessingComplete += ( sender, data, list ) => { ProcessingComplete?.Invoke( sender, data, list ); };


                    OutputPackage outputPackage = worker.Read( settings );
                    if( outputPackage == null ) continue;

                    if( outputPackage.WordOutputInfo != null )
                    {
                        if( wordWorker == null )
                        {
                            if( wordApplication == null )
                                wordApplication = new Microsoft.Office.Interop.Word.Application();

                            wordWorker = new Word.WordWorker( wordApplication );

                            wordWorker.UpdateMessage += ( sender, message ) => { UpdateMessage?.Invoke( sender, message ); };
                            wordWorker.ErrorOccurred += ( sender, error ) => { ErrorOccurred?.Invoke( sender, error ); };
                            wordWorker.ProcessingComplete += ( sender, data, list ) => { ProcessingComplete?.Invoke( sender, data, list ); };
                        }

                        wordWorker.Write( outputPackage.WordOutputInfo );
                        wordWorker.Dispose( false );
                        //
                    }

                    if( outputPackage.CustomOutputList != null )
                    {
                        IWorker nonWordWorker = new NonWord.NonWordWorker();
                        nonWordWorker.Write( outputPackage.CustomOutputList );
                        nonWordWorker.Dispose( true );
                    }

                    worker.Dispose( false );
                    //
                }

                AllProcessingComplete?.Invoke();
                //
            } );
            //
        }

        internal Settings SetSettings( string filePath )
        {
            string data = System.IO.File.ReadAllText( filePath );
            settings = JsonConvert.DeserializeObject<Settings>( data, new Settings.SettingsConverter() );

        again:
            if( settings.Sources != null )
            {
                SortedDictionary<int, Sources> list = new SortedDictionary<int, Sources>();

                int indexSources = data.IndexOf( "Sources" );
                int indexExcel = data.IndexOf( Sources.Excel.ToString() + "\"", indexSources );
                int indexWord = data.IndexOf( Sources.Word.ToString() + "\"", indexSources );
                int indexPowerPoint = data.IndexOf( Sources.PowerPoint.ToString() + "\"", indexSources );

                if( indexWord != -1 )
                    list.Add( indexWord, Sources.Word );
                if( indexPowerPoint != -1 )
                    list.Add( indexPowerPoint, Sources.PowerPoint );
                if( indexExcel != -1 )
                    list.Add( indexExcel, Sources.Excel );

                settings.Sources.Sources = new List<string>();
                foreach( Sources source in list.Values )
                    settings.Sources.Sources.Add( source.ToString() );

            }

            return settings;
            //
        }

        internal void Dispose( bool all )
        {
            foreach( IWorker worker in workers )
                worker.Dispose( all );

            workers.Clear();

            if( wordWorker != null )
                wordWorker.Dispose( all );

        }
    }
}
