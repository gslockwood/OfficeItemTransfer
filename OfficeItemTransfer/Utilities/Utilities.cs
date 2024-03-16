using Newtonsoft.Json;
using System.IO;

namespace OfficeItemTransfer.Utilities
{
    public class ConsoleEx
    {
        public static void Log( object value )
        {
#if DEBUG
            System.Diagnostics.Debug.WriteLine( value );
#else
                System.Console.WriteLine( value );
#endif
        }

        public static void Log( string message )
        {
#if DEBUG
            System.Diagnostics.Debug.WriteLine( message );
#else
                System.Console.WriteLine( message );
#endif
        }
        public static void Log( string format, params object?[] args )
        {
#if DEBUG
            System.Diagnostics.Debug.WriteLine( format, args );
#else
                System.Console.WriteLine( format, args );
#endif
        }

        public static void Log()
        {
#if DEBUG
            System.Diagnostics.Debug.WriteLine( "" );
#else
                System.Console.WriteLine("");
#endif
        }
    }

    public class FileUtils
    {
        public static T ReadFileEx<T>( string fileName )
        {
            if( !File.Exists( fileName ) )
                throw new System.IO.FileNotFoundException( string.Format( "File {0} does not Exists", fileName ) );

            string data = File.ReadAllText( fileName );
            return JsonConvert.DeserializeObject<T>( data );
            //
        }

        internal static void SaveFileEx<T>( string fileName, T dataPoints )
        {
            string data = JsonConvert.SerializeObject( dataPoints );
            File.WriteAllText( fileName, data );
        }
    }



}

