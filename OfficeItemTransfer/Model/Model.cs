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
        public enum Sources { Excel, PowerPoint, Word }

        public Settings Settings
        {
            get { return settings; }
        }


        internal Task RunAsync()
        {
            return Task.Run( () =>
            {
                this.Dispose( false );

                foreach( string source in settings.Sources.Sources )
                {
                    //ConsoleEx.Log( source );
                    //System.Threading.Thread.Sleep( 5000 );
                    if( source.Equals( Sources.PowerPoint.ToString() ) )
                        workers.Add( new PowerPoint.PowerPointWorker() );

                    else if( source.Equals( Sources.Excel.ToString() ) )
                        workers.Add( new Excel.ExcelWorker() );

                    else if( source.Equals( Sources.Word.ToString() ) )
                        workers.Add( new Word.WordWorker() );
                }

                //IWorker wordWorker = null;

                foreach( IWorker worker in workers )
                {
                    //wordWorker.Write( worker.Read( settings.Sources.PowerPoint ) );

                    worker.UpdateMessage += ( sender, message ) => { UpdateMessage?.Invoke( sender, message ); };
                    worker.ErrorOccurred += ( sender, error ) => { ErrorOccurred?.Invoke( sender, error ); };
                    worker.ProcessingComplete += ( sender, data, list ) => { ProcessingComplete?.Invoke( sender, data, list ); };


                    OutputPackage outputPackage = worker.Read( settings );
                    if( outputPackage == null ) continue;

                    if( outputPackage.WordOutputInfo != null )
                    {
                        if( wordWorker == null )
                        {
                            wordWorker = new Word.WordWorker();
                            wordWorker.UpdateMessage += ( sender, message ) => { UpdateMessage?.Invoke( sender, message ); };
                            wordWorker.ErrorOccurred += ( sender, error ) => { ErrorOccurred?.Invoke( sender, error ); };
                            wordWorker.ProcessingComplete += ( sender, data, list ) => { ProcessingComplete?.Invoke( sender, data, list ); };
                        }

                        wordWorker.Write( outputPackage.WordOutputInfo );
                        wordWorker.Dispose( false );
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

                //

            } );

            //SetupPowerPoint();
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
