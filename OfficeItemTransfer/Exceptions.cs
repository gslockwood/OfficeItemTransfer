using System;
using System.Runtime.Serialization;

namespace OfficeItemTransfer.Model
{
    public class Exceptions
    {
        public class TooManyMultiException : Exception
        {
            string message = "Only allowed 1 MultiLine item";
            public override string Message
            {
                get { if( string.IsNullOrEmpty( base.Message ) ) return message; else return base.Message; }
            }

            public TooManyMultiException()
            {
            }

            public TooManyMultiException( string message ) : base( message )
            {
            }
        }

        [Serializable]
        internal class NoFileNamesException : Exception
        {
            string message = "FileNames element is missing";
            public override string Message
            {
                get { if( string.IsNullOrEmpty( base.Message ) ) return message; else return base.Message; }
            }
            public NoFileNamesException()
            {
            }

            public NoFileNamesException( string message ) : base( message )
            {
            }

            public NoFileNamesException( string message, Exception innerException ) : base( message, innerException )
            {
            }

            protected NoFileNamesException( SerializationInfo info, StreamingContext context ) : base( info, context )
            {
            }
        }
    }
}
