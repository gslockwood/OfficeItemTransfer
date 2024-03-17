//using System.Xml.Linq;

using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
//using static Excel2Word.NativeMethods;

namespace OfficeItemTransfer.Model.NonWord
{
    public class NativeMethodsHome
    {
        [DllImport( "user32.dll", SetLastError = true )]
        public static extern void GetWindowThreadProcessId( IntPtr hWnd, out uint lpdwProcessId );

        [DllImport( "User32.dll" )]
        public static extern int SetForegroundWindow( IntPtr point );

        [DllImport( "User32.dll" )]
        public static extern IntPtr GetForegroundWindow();

        //[DllImport( "user32.dll" )]
        //public static extern int SendMessage( IntPtr hWnd, int uMsg, int wParam, string lParam );

        [DllImport( "user32.dll", EntryPoint = "FindWindow", SetLastError = true )]
        public static extern IntPtr FindWindowByCaption( IntPtr ZeroOnly, string lpWindowName );

        [DllImport( "User32.dll", EntryPoint = "FindWindow" )]
        public static extern Int32 FindWindow( String lpClassName, String lpWindowName );

        [DllImport( "User32.Dll", EntryPoint = "PostMessageA" )]
        public static extern bool PostMessageA( IntPtr hWnd, uint msg, int wParam, int lParam );

        [DllImport( "user32.dll" )]
        public static extern IntPtr PostMessage( IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam );

        /*
        [DllImport( "user32.dll", CharSet = CharSet.Auto )]
        public static extern IntPtr SendMessage( IntPtr hWnd, UInt32 Msg, IntPtr wParam, IntPtr lParam );//UInt32 
        */

        /*
        [DllImport( "User32.dll", EntryPoint = "SendMessage" )]
        public static extern int SendMessage( IntPtr hWnd, UInt32 Msg, IntPtr wParam, ref COPYDATASTRUCT lParam );
        //public static extern int SendMessage( int hWnd, int Msg, int wParam, ref COPYDATASTRUCT lParam );

        [DllImport( "user32.dll" )]
        public static extern int PostMessage( IntPtr hWnd, UInt32 Msg, IntPtr wParam, ref COPYDATASTRUCT lParam );
        //public static extern bool PostMessage( IntPtr hWnd, UInt32 Msg, IntPtr wParam, IntPtr lParam );
        */

        //[DllImport( "User32.dll" )]
        //private static extern int RegisterWindowMessage( string lpString );

        /*
        //For use with WM_COPYDATA and COPYDATASTRUCT
        [DllImport( "User32.dll", EntryPoint = "SendMessage" )]
        public static extern int SendMessage( int hWnd, int Msg, int wParam, ref COPYDATASTRUCT lParam );

        //For use with WM_COPYDATA and COPYDATASTRUCT
        [DllImport( "User32.dll", EntryPoint = "PostMessage" )]
        public static extern int PostMessage( int hWnd, int Msg, int wParam, ref COPYDATASTRUCT lParam );

        [DllImport( "User32.dll", EntryPoint = "SendMessage" )]
        public static extern int SendMessage( int hWnd, int Msg, int wParam, int lParam );

        [DllImport( "User32.dll", EntryPoint = "PostMessage" )]
        public static extern int PostMessage( int hWnd, int Msg, int wParam, int lParam );*/

        [StructLayout( LayoutKind.Sequential, CharSet = CharSet.Unicode )]
        public struct CopyData
        {
            /// <summary>
            /// data to be passed, can be used as a message type identifier
            /// </summary>
            public IntPtr dwData;
            /// <summary>
            /// sizeof lpData
            /// </summary>
            public int cbData;
            /// <summary>
            /// data to be passed, can be null
            /// </summary>
            [MarshalAs( UnmanagedType.LPWStr )]
            public string lpData;
        }

        [DllImport( "user32.dll", CharSet = CharSet.Auto )]
        public static extern IntPtr SendMessage( IntPtr hWnd, int Msg, IntPtr wParam, ref CopyData lParam );

        [DllImport( "user32" )]
        public static extern int RegisterWindowMessage( string message );

        // TODO: possibly could send custom structs by changing CopyData.lpData to an IntPtr
        public static IntPtr IntPtrAlloc<T>( T param )
        {
            IntPtr retval = Marshal.AllocHGlobal( Marshal.SizeOf( param ) );
            Marshal.StructureToPtr( param, retval, false );
            return retval;
        }

        public static void IntPtrFree( IntPtr preAllocated )
        {
            if( IntPtr.Zero == preAllocated ) throw new InvalidOperationException( "IntPtr is already 0" );
            Marshal.FreeHGlobal( preAllocated );
            preAllocated = IntPtr.Zero;
        }

        public static T GetStruct<T>( IntPtr param )
        {
            return (T)Marshal.PtrToStructure( param, typeof( T ) );
        }

        public static IntPtr StringToIntPtr( string data )
        {
            return Marshal.StringToHGlobalAnsi( data );
        }

        public static string IntPtrToString( IntPtr data )
        {
            return Marshal.PtrToStringAnsi( data );
        }

        /*
        public static bool CloseWindow( IntPtr hWnd )
        {
            SendMessage( hWnd, (UInt32)WindowsMessage.WM_CLOSE, IntPtr.Zero, IntPtr.Zero );
            return true;
        }
        */
    }

    public static class MessagePasser
    {
        /// <summary>
        /// ReceiveData will throw if Message.Msg isn't WindowsMessageId
        /// </summary>
        public static bool ThrowOnBadMessage = true;
        /// <summary>
        /// Defaults to MS COPYDATA, can use NativeMethods.RegisterWindowMessage to create a new MessageId
        /// </summary>
        public static int WindowsMessageId = (int)NonWord.WindowsMessage.WM_COPYDATA;

        /// <summary>
        /// Sends "data" to the target window
        /// </summary>
        /// <param name="targetWindowHandle"></param>
        /// <param name="messageId">Usually WM_COPYDATA</param>
        /// <param name="id"></param>
        /// <param name="message"></param>
        /// <returns></returns>
        public static int SendData( IntPtr targetWindowHandle, int messageId, int id, string message )
        {
            var data = new NativeMethodsHome.CopyData();
            data.dwData = new IntPtr( id );
            data.cbData = ( message.Length + 1 ) * Marshal.SystemDefaultCharSize;
            data.lpData = message;

            var resp = NativeMethodsHome.SendMessage(
                targetWindowHandle,
                messageId,
                IntPtr.Zero,
                ref data
            );
            var er = Marshal.GetLastWin32Error();
            var errorMessage = new Win32Exception( er ).Message;
            if( er != 0 )
                throw new InvalidOperationException( "Last Error isn't success:" + er + Environment.NewLine + errorMessage );

            return resp.ToInt32();
        }

        /// <summary>
        /// Send a string with an id
        /// </summary>
        /// <param name="targetWindowHandle"></param>
        /// <param name="id"></param>
        /// <param name="message"></param>
        /// <returns></returns>
        public static int SendString( IntPtr targetWindowHandle, int id, string message )
        {
            return SendData( targetWindowHandle, WindowsMessageId, id, message );
        }

        /// <summary>
        /// Call to send a string with message type 1.
        /// </summary>
        /// <param name="targetWindowHandle"></param>
        /// <param name="message"></param>
        /// <returns></returns>
        public static int SendString( IntPtr targetWindowHandle, string message )
        {
            return SendString( targetWindowHandle, 1, message );
        }

        /// <summary>
        /// Call this from WndProc to switch on dwData
        /// </summary>
        /// <param name="m"></param>
        /// <returns></returns>
        public static NativeMethodsHome.CopyData ReceiveData( System.Windows.Forms.Message m )
        {
            if( m.Msg != WindowsMessageId )
            {
                if( ThrowOnBadMessage )
                    throw new InvalidOperationException( "Message isn't WM_COPYDATA" );
                return default( NativeMethodsHome.CopyData );
            }

            m.Result = new IntPtr( 1 );
            var data = (NativeMethodsHome.CopyData)m.GetLParam( typeof( NativeMethodsHome.CopyData ) );

            m.Result = new IntPtr( 0 );
            return data;
        }

        /// <summary>
        /// Call this from WndProc if you don't care about message types
        /// </summary>
        /// <param name="m"></param>
        /// <returns></returns>
        public static string ReceiveString( System.Windows.Forms.Message m )
        {
            return ReceiveData( m ).lpData;
        }
    }

}