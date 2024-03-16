//using System.Xml.Linq;

using OfficeItemTransfer.Utilities;
using System.Collections.Generic;

namespace OfficeItemTransfer.Model.NonWord
{
    //Office Form App
    public class NonWordWorker : IWorker, IMessaging //Worker
    {
        public event IMessaging.UpdateMessageHandler UpdateMessage;
        public event IMessaging.ProcessingCompleteHandler ProcessingComplete;
        public event IMessaging.ErrorOccurredHandler ErrorOccurred;
        object IWorker.Application { get { return null; } }

        private object application;
        //private Microsoft.Office.Interop.Excel.Application application;

        //public NonWordWorker( object application )
        public NonWordWorker()
        {
            //if( application == null ) throw new System.Exception( "application is null" );
            //this.application = application;

        }

        public void Dispose( bool all ) { }

        public OutputPackage Read( object data )
        {
            return null;
        }

        public void Write( object data )
        {
            if( data is Settings.OutputCustom )
            {
                Settings.OutputCustom outputCustom = data as Settings.OutputCustom;
                ExecuteIt( outputCustom );
                return;
            }

            else if( data is IList<Settings.OutputCustom> )
            {
                IList<Settings.OutputCustom> customSingleCustomOutputList = data as IList<Settings.OutputCustom>;
                foreach( Settings.OutputCustom outputCustom in customSingleCustomOutputList )
                    ExecuteIt( outputCustom );
            }

            ProcessingComplete?.Invoke( new SourceMessage( Message.Type.Complete, this.GetType().Name + " Complete" ), null, null );
            //
        }

        private void ExecuteIt( Settings.OutputCustom outputCustom )
        {

            //SendKeysToApp sendKeysToApp = new SendKeysToAppCustom( this.application, outputCustom.AppName, outputCustom.SubName );
            SendKeysToApp sendKeysToApp = new SendKeysToAppCustom( outputCustom.AppName, outputCustom.SubName );

            sendKeysToApp.SendKeys( "%{l}" );// for the office form test app this "clears" the form 

            for( int index = 0; index < outputCustom.DataList.Count; index++ )
            {
                ConsoleEx.Log( outputCustom.DataList[index] );

                sendKeysToApp.SendKeys( outputCustom.DataList[index] );
                int tabs = outputCustom.Tabs[index];
                ConsoleEx.Log( tabs );
                for( int tabIndex = 0; tabIndex < tabs; tabIndex++ )
                    sendKeysToApp.SendKeys( "{TAB}" );
            }

            sendKeysToApp.SendKeys( "%{S}" );

        }

    }

}
/*
public class NonWordWorkerData
{
    public string AppName { get; }
    public string SubName { get; }
    public NonWordWorkerData( string appName, string subName )
    {
        AppName = appName;
        SubName = subName;

    }

}*/