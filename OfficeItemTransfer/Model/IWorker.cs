namespace OfficeItemTransfer.Model
{
    public interface IWorker : IMessaging
    {
        //object Application { get; }

        //delegate void UpdateMessageHandler( Message message );
        //event UpdateMessageHandler UpdateMessage;
        //delegate void ProcessingCompleteHandler( object data, object list );
        //event ProcessingCompleteHandler ProcessingComplete;
        //delegate void ErrorOccurredHandler( System.Exception ex );
        //event ErrorOccurredHandler ErrorOccurred;

        OutputPackage Read( object data );
        void Write( object data );
        void Dispose( bool all );
    }

    public interface IMessaging
    {
        delegate void UpdateMessageHandler( object sender, Message message );
        event UpdateMessageHandler UpdateMessage;
        delegate void ProcessingCompleteHandler( object sender, object data, object list );
        event ProcessingCompleteHandler ProcessingComplete;
        delegate void ErrorOccurredHandler( object sender, System.Exception ex );
        event ErrorOccurredHandler ErrorOccurred;

    }
}