namespace OfficeItemTransfer.Model
{
    public abstract class Message
    {
        //public enum Type { SourceRegular, SourceError, SourceOutput, DestinationRegular, DestinationError, DestinationOutput }
        //public enum Type { Regular, Error, Output }
        public enum Type
        {
            Regular, Error, Output,
            Complete
        }

        //public MessageTypeBase MessageType { get; set; }

        public Type type;
        public string Msg;

        public Message( string message )
        {
            this.type = Type.Regular;
            this.Msg = message;
        }
        public Message( Type type, string message )
        {
            this.type = type;
            this.Msg = message;
        }


        //public class MessageTypeBase
        //{
        //    public static Message.Type Regular = Message.Type.Regular;
        //    public static Message.Type Error = Message.Type.Error;
        //    public static Message.Type Output = Message.Type.Output;
        //}

        //public class SourceMessage : MessageTypeBase { }
        //public class DestinationMessage : MessageTypeBase { }

    }

    public class SourceMessage : Message
    {
        public SourceMessage( string message ) : base( message )
        {
        }

        public SourceMessage( Type type, string message ) : base( type, message )
        {
        }
    }
    public class DestinationMessage : Message
    {
        public DestinationMessage( string message ) : base( message )
        {
        }

        public DestinationMessage( Type type, string message ) : base( type, message )
        {
        }
    }

}
