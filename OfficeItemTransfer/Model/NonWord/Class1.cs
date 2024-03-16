//using System;
//using System.Collections.Generic;
//using System.Linq;
//using System.Text;
//using System.Threading.Tasks;
//using System.Runtime.InteropServices.ComTypes;
//using System.Collections;
//using System.ComponentModel;
//using System.Globalization;
//using System.Runtime.InteropServices;
//using System.Security;
//using System.Threading;
//using System.Windows.Forms;

//using Microsoft.Win32.SafeHandles;

//namespace System.Windows.Forms;
////namespace System.ComponentModel;

////namespace Excel2Word.Model.NonWord
////{
//public class NativeMethods
//{ 
//}
//public class SafeNativeMethods
//{
//    internal static int OemKeyScan( short v )
//    {
//        throw new NotImplementedException();
//    }

//    internal static object GetTickCount()
//    {
//        throw new NotImplementedException();
//    }
//}
//public class UnsafeNativeMethods
//{
//    internal static void CallNextHookEx( HandleRef handleRef, int code, IntPtr wparam, IntPtr lparam )
//    {
//        throw new NotImplementedException();
//    }

//    internal static int GetAsyncKeyState( int v )
//    {
//        throw new NotImplementedException();
//    }

//    internal static NativeMethods.EVENTMSG PtrToStructure( IntPtr lparam, Type type )
//    {
//        throw new NotImplementedException();
//    }

//    internal static int VkKeyScan( char character )
//    {
//        throw new NotImplementedException();
//    }

//    internal static IntPtr SetWindowsHookEx( int v1, NativeMethods.HookProc hook, HandleRef handleRef, int v2 )
//    {
//        throw new NotImplementedException();
//    }

//    internal static IntPtr GetModuleHandle( object value )
//    {
//        throw new NotImplementedException();
//    }

//    internal static void UnhookWindowsHookEx( HandleRef handleRef )
//    {
//        throw new NotImplementedException();
//    }

//    internal static uint SendInput( uint v, NativeMethods.INPUT[] array, int num )
//    {
//        throw new NotImplementedException();
//    }


//    internal static void GetKeyboardState( byte[] array )
//    {
//        throw new NotImplementedException();
//    }

//    internal static void SetKeyboardState( byte[] keystate )
//    {
//        throw new NotImplementedException();
//    }

//    internal static bool BlockInput( bool fBlockIt )
//    {
//        throw new NotImplementedException();
//    }
//}
//public class SendKeys
//{
//    private enum SendMethodTypes
//    {
//        Default = 1,
//        JournalHook,
//        SendInput
//    }

//    private class SKWindow : Control
//    {
//        public SKWindow()
//        {
//            SetState( 524288, value: true );
//            SetState2( 8, value: false );
//            SetBounds( -1, -1, 0, 0 );
//            base.Visible = false;
//        }

//        protected override void WndProc( ref Message m )
//        {
//            if( m.Msg == 75 )
//            {
//                try
//                {
//                    JournalCancel();
//                }
//                catch
//                {
//                }
//            }
//        }
//    }

//    private class SKEvent
//    {
//        internal int wm;

//        internal int paramL;

//        internal int paramH;

//        internal IntPtr hwnd;

//        public SKEvent( int a, int b, bool c, IntPtr hwnd )
//        {
//            wm = a;
//            paramL = b;
//            paramH = ( c ? 1 : 0 );
//            this.hwnd = hwnd;
//        }

//        public SKEvent( int a, int b, int c, IntPtr hwnd )
//        {
//            wm = a;
//            paramL = b;
//            paramH = c;
//            this.hwnd = hwnd;
//        }
//    }

//    private class KeywordVk
//    {
//        internal string keyword;

//        internal int vk;

//        public KeywordVk( string key, int v )
//        {
//            keyword = key;
//            vk = v;
//        }
//    }

//    private class SendKeysHookProc
//    {
//        private bool gotNextEvent;

//        public virtual IntPtr Callback( int code, IntPtr wparam, IntPtr lparam )
//        {
//            NativeMethods.EVENTMSG eVENTMSG = (NativeMethods.EVENTMSG)UnsafeNativeMethods.PtrToStructure( lparam, typeof( NativeMethods.EVENTMSG ) );
//            if( UnsafeNativeMethods.GetAsyncKeyState( 19 ) != 0 )
//            {
//                stopHook = true;
//            }

//            if( code != 1 )
//            {
//                if( code == 2 )
//                {
//                    if( gotNextEvent )
//                    {
//                        if( events != null && events.Count > 0 )
//                        {
//                            events.Dequeue();
//                        }

//                        stopHook = events == null || events.Count == 0;
//                    }
//                }
//                else if( code < 0 )
//                {
//                    UnsafeNativeMethods.CallNextHookEx( new HandleRef( null, hhook ), code, wparam, lparam );
//                }
//            }
//            else
//            {
//                gotNextEvent = true;
//                SKEvent sKEvent = (SKEvent)events.Peek();
//                eVENTMSG.message = sKEvent.wm;
//                eVENTMSG.paramL = sKEvent.paramL;
//                eVENTMSG.paramH = sKEvent.paramH;
//                eVENTMSG.hwnd = sKEvent.hwnd;
//                eVENTMSG.time = SafeNativeMethods.GetTickCount();
//                Marshal.StructureToPtr( (object)eVENTMSG, lparam, fDeleteOld: true );
//            }

//            if( stopHook )
//            {
//                UninstallJournalingHook();
//                gotNextEvent = false;
//            }

//            return IntPtr.Zero;
//        }
//    }

//    private const int HAVESHIFT = 0;

//    private const int HAVECTRL = 1;

//    private const int HAVEALT = 2;

//    private const int UNKNOWN_GROUPING = 10;

//    private static KeywordVk[] keywords;

//    private const int SHIFTKEYSCAN = 256;

//    private const int CTRLKEYSCAN = 512;

//    private const int ALTKEYSCAN = 1024;

//    private static bool stopHook;

//    private static IntPtr hhook;

//    private static NativeMethods.HookProc hook;

//    private static Queue events;

//    private static bool fStartNewChar;

//    private static SKWindow messageWindow;

//    private static SendMethodTypes? sendMethod;

//    private static bool? hookSupported;

//    private static bool capslockChanged;

//    private static bool numlockChanged;

//    private static bool scrollLockChanged;

//    private static bool kanaChanged;

//    static SendKeys()
//    {
//        keywords = new KeywordVk[49]
//        {
//            new KeywordVk("ENTER", 13),
//            new KeywordVk("TAB", 9),
//            new KeywordVk("ESC", 27),
//            new KeywordVk("ESCAPE", 27),
//            new KeywordVk("HOME", 36),
//            new KeywordVk("END", 35),
//            new KeywordVk("LEFT", 37),
//            new KeywordVk("RIGHT", 39),
//            new KeywordVk("UP", 38),
//            new KeywordVk("DOWN", 40),
//            new KeywordVk("PGUP", 33),
//            new KeywordVk("PGDN", 34),
//            new KeywordVk("NUMLOCK", 144),
//            new KeywordVk("SCROLLLOCK", 145),
//            new KeywordVk("PRTSC", 44),
//            new KeywordVk("BREAK", 3),
//            new KeywordVk("BACKSPACE", 8),
//            new KeywordVk("BKSP", 8),
//            new KeywordVk("BS", 8),
//            new KeywordVk("CLEAR", 12),
//            new KeywordVk("CAPSLOCK", 20),
//            new KeywordVk("INS", 45),
//            new KeywordVk("INSERT", 45),
//            new KeywordVk("DEL", 46),
//            new KeywordVk("DELETE", 46),
//            new KeywordVk("HELP", 47),
//            new KeywordVk("F1", 112),
//            new KeywordVk("F2", 113),
//            new KeywordVk("F3", 114),
//            new KeywordVk("F4", 115),
//            new KeywordVk("F5", 116),
//            new KeywordVk("F6", 117),
//            new KeywordVk("F7", 118),
//            new KeywordVk("F8", 119),
//            new KeywordVk("F9", 120),
//            new KeywordVk("F10", 121),
//            new KeywordVk("F11", 122),
//            new KeywordVk("F12", 123),
//            new KeywordVk("F13", 124),
//            new KeywordVk("F14", 125),
//            new KeywordVk("F15", 126),
//            new KeywordVk("F16", 127),
//            new KeywordVk("MULTIPLY", 106),
//            new KeywordVk("ADD", 107),
//            new KeywordVk("SUBTRACT", 109),
//            new KeywordVk("DIVIDE", 111),
//            new KeywordVk("+", 107),
//            new KeywordVk("%", 65589),
//            new KeywordVk("^", 65590)
//        };
//        sendMethod = null;
//        hookSupported = null;
//        Application.ThreadExit += OnThreadExit;
//        messageWindow = new SKWindow();
//        messageWindow.CreateControl();
//    }

//    private SendKeys()
//    {
//    }

//    private static void AddEvent( SKEvent skevent )
//    {
//        if( events == null )
//        {
//            events = new Queue();
//        }

//        events.Enqueue( skevent );
//    }

//    private static bool AddSimpleKey( char character, int repeat, IntPtr hwnd, int[] haveKeys, bool fStartNewChar, int cGrp )
//    {
//        int num = UnsafeNativeMethods.VkKeyScan( character );
//        if( num != -1 )
//        {
//            if( haveKeys[0] == 0 && ( (uint)num & 0x100u ) != 0 )
//            {
//                AddEvent( new SKEvent( 256, 16, fStartNewChar, hwnd ) );
//                fStartNewChar = false;
//                haveKeys[0] = 10;
//            }

//            if( haveKeys[1] == 0 && ( (uint)num & 0x200u ) != 0 )
//            {
//                AddEvent( new SKEvent( 256, 17, fStartNewChar, hwnd ) );
//                fStartNewChar = false;
//                haveKeys[1] = 10;
//            }

//            if( haveKeys[2] == 0 && ( (uint)num & 0x400u ) != 0 )
//            {
//                AddEvent( new SKEvent( 256, 18, fStartNewChar, hwnd ) );
//                fStartNewChar = false;
//                haveKeys[2] = 10;
//            }

//            AddMsgsForVK( num & 0xFF, repeat, haveKeys[2] > 0 && haveKeys[1] == 0, hwnd );
//            CancelMods( haveKeys, 10, hwnd );
//        }
//        else
//        {
//            int num2 = SafeNativeMethods.OemKeyScan( (short)( 0xFF & character ) );
//            for( int i = 0; i < repeat; i++ )
//            {
//                AddEvent( new SKEvent( 258, character, num2 & 0xFFFF, hwnd ) );
//            }
//        }

//        if( cGrp != 0 )
//        {
//            fStartNewChar = true;
//        }

//        return fStartNewChar;
//    }

//    private static void AddMsgsForVK( int vk, int repeat, bool altnoctrldown, IntPtr hwnd )
//    {
//        for( int i = 0; i < repeat; i++ )
//        {
//            AddEvent( new SKEvent( altnoctrldown ? 260 : 256, vk, fStartNewChar, hwnd ) );
//            AddEvent( new SKEvent( altnoctrldown ? 261 : 257, vk, fStartNewChar, hwnd ) );
//        }
//    }

//    private static void CancelMods( int[] haveKeys, int level, IntPtr hwnd )
//    {
//        if( haveKeys[0] == level )
//        {
//            AddEvent( new SKEvent( 257, 16, c: false, hwnd ) );
//            haveKeys[0] = 0;
//        }

//        if( haveKeys[1] == level )
//        {
//            AddEvent( new SKEvent( 257, 17, c: false, hwnd ) );
//            haveKeys[1] = 0;
//        }

//        if( haveKeys[2] == level )
//        {
//            AddEvent( new SKEvent( 261, 18, c: false, hwnd ) );
//            haveKeys[2] = 0;
//        }
//    }

//    private static void InstallHook()
//    {
//        if( hhook == IntPtr.Zero )
//        {
//            hook = new SendKeysHookProc().Callback;
//            stopHook = false;
//            hhook = UnsafeNativeMethods.SetWindowsHookEx( 1, hook, new HandleRef( null, UnsafeNativeMethods.GetModuleHandle( null ) ), 0 );
//            if( hhook == IntPtr.Zero )
//            {
//                throw new SecurityException( SR.GetString( "SendKeysHookFailed" ) );
//            }
//        }
//    }

//    private static void TestHook()
//    {
//        hookSupported = false;
//        try
//        {
//            NativeMethods.HookProc pfnhook = EmptyHookCallback;
//            IntPtr intPtr = UnsafeNativeMethods.SetWindowsHookEx( 1, pfnhook, new HandleRef( null, UnsafeNativeMethods.GetModuleHandle( null ) ), 0 );
//            hookSupported = intPtr != IntPtr.Zero;
//            if( intPtr != IntPtr.Zero )
//            {
//                UnsafeNativeMethods.UnhookWindowsHookEx( new HandleRef( null, intPtr ) );
//            }
//        }
//        catch
//        {
//        }
//    }

//    private static IntPtr EmptyHookCallback( int code, IntPtr wparam, IntPtr lparam )
//    {
//        return IntPtr.Zero;
//    }

//    private static void LoadSendMethodFromConfig()
//    {
//        if( sendMethod.HasValue )
//        {
//            return;
//        }

//        sendMethod = SendMethodTypes.Default;
//        try
//        {
//            string text = ConfigurationManager.AppSettings.Get( "SendKeys" );
//            if( !string.IsNullOrEmpty( text ) )
//            {
//                if( text.Equals( "JournalHook", StringComparison.OrdinalIgnoreCase ) )
//                {
//                    sendMethod = SendMethodTypes.JournalHook;
//                }
//                else if( text.Equals( "SendInput", StringComparison.OrdinalIgnoreCase ) )
//                {
//                    sendMethod = SendMethodTypes.SendInput;
//                }
//            }
//        }
//        catch
//        {
//        }
//    }

//    private static void JournalCancel()
//    {
//        if( hhook != IntPtr.Zero )
//        {
//            stopHook = false;
//            if( events != null )
//            {
//                events.Clear();
//            }

//            hhook = IntPtr.Zero;
//        }
//    }

//    private static byte[] GetKeyboardState()
//    {
//        byte[] array = new byte[256];
//        UnsafeNativeMethods.GetKeyboardState( array );
//        return array;
//    }

//    private static void SetKeyboardState( byte[] keystate )
//    {
//        UnsafeNativeMethods.SetKeyboardState( keystate );
//    }

//    private static void ClearKeyboardState()
//    {
//        byte[] keyboardState = GetKeyboardState();
//        keyboardState[20] = 0;
//        keyboardState[144] = 0;
//        keyboardState[145] = 0;
//        SetKeyboardState( keyboardState );
//    }

//    private static int MatchKeyword( string keyword )
//    {
//        for( int i = 0; i < keywords.Length; i++ )
//        {
//            if( string.Equals( keywords[i].keyword, keyword, StringComparison.OrdinalIgnoreCase ) )
//            {
//                return keywords[i].vk;
//            }
//        }

//        return -1;
//    }

//    private static void OnThreadExit( object sender, EventArgs e )
//    {
//        try
//        {
//            UninstallJournalingHook();
//        }
//        catch
//        {
//        }
//    }

//    private static void ParseKeys( string keys, IntPtr hwnd )
//    {
//        int i = 0;
//        int[] array = new int[3];
//        int num = 0;
//        fStartNewChar = true;
//        for( int length = keys.Length; i < length; i++ )
//        {
//            int repeat = 1;
//            char c = keys[i];
//            int num2 = 0;
//            switch( c )
//            {
//                case '}':
//                    throw new ArgumentException( SR.GetString( "InvalidSendKeysString", keys ) );
//                case '{':
//                    {
//                        int j = i + 1;
//                        if( j + 1 < length && keys[j] == '}' )
//                        {
//                            int k;
//                            for( k = j + 1; k < length && keys[k] != '}'; k++ )
//                            {
//                            }

//                            if( k < length )
//                            {
//                                j++;
//                            }
//                        }

//                        for( ; j < length && keys[j] != '}' && !char.IsWhiteSpace( keys[j] ); j++ )
//                        {
//                        }

//                        if( j >= length )
//                        {
//                            throw new ArgumentException( SR.GetString( "SendKeysKeywordDelimError" ) );
//                        }

//                        string text = keys.Substring( i + 1, j - ( i + 1 ) );
//                        if( char.IsWhiteSpace( keys[j] ) )
//                        {
//                            for( ; j < length && char.IsWhiteSpace( keys[j] ); j++ )
//                            {
//                            }

//                            if( j >= length )
//                            {
//                                throw new ArgumentException( SR.GetString( "SendKeysKeywordDelimError" ) );
//                            }

//                            if( char.IsDigit( keys[j] ) )
//                            {
//                                int num3 = j;
//                                for( ; j < length && char.IsDigit( keys[j] ); j++ )
//                                {
//                                }

//                                repeat = int.Parse( keys.Substring( num3, j - num3 ), CultureInfo.InvariantCulture );
//                            }
//                        }

//                        if( j >= length )
//                        {
//                            throw new ArgumentException( SR.GetString( "SendKeysKeywordDelimError" ) );
//                        }

//                        if( keys[j] != '}' )
//                        {
//                            throw new ArgumentException( SR.GetString( "InvalidSendKeysRepeat" ) );
//                        }

//                        num2 = MatchKeyword( text );
//                        if( num2 != -1 )
//                        {
//                            if( array[0] == 0 && ( (uint)num2 & 0x10000u ) != 0 )
//                            {
//                                AddEvent( new SKEvent( 256, 16, fStartNewChar, hwnd ) );
//                                fStartNewChar = false;
//                                array[0] = 10;
//                            }

//                            if( array[1] == 0 && ( (uint)num2 & 0x20000u ) != 0 )
//                            {
//                                AddEvent( new SKEvent( 256, 17, fStartNewChar, hwnd ) );
//                                fStartNewChar = false;
//                                array[1] = 10;
//                            }

//                            if( array[2] == 0 && ( (uint)num2 & 0x40000u ) != 0 )
//                            {
//                                AddEvent( new SKEvent( 256, 18, fStartNewChar, hwnd ) );
//                                fStartNewChar = false;
//                                array[2] = 10;
//                            }

//                            AddMsgsForVK( num2, repeat, array[2] > 0 && array[1] == 0, hwnd );
//                            CancelMods( array, 10, hwnd );
//                        }
//                        else
//                        {
//                            if( text.Length != 1 )
//                            {
//                                throw new ArgumentException( SR.GetString( "InvalidSendKeysKeyword", keys.Substring( i + 1, j - ( i + 1 ) ) ) );
//                            }

//                            fStartNewChar = AddSimpleKey( text[0], repeat, hwnd, array, fStartNewChar, num );
//                        }

//                        i = j;
//                        break;
//                    }
//                case '+':
//                    if( array[0] != 0 )
//                    {
//                        throw new ArgumentException( SR.GetString( "InvalidSendKeysString", keys ) );
//                    }

//                    AddEvent( new SKEvent( 256, 16, fStartNewChar, hwnd ) );
//                    fStartNewChar = false;
//                    array[0] = 10;
//                    break;
//                case '^':
//                    if( array[1] != 0 )
//                    {
//                        throw new ArgumentException( SR.GetString( "InvalidSendKeysString", keys ) );
//                    }

//                    AddEvent( new SKEvent( 256, 17, fStartNewChar, hwnd ) );
//                    fStartNewChar = false;
//                    array[1] = 10;
//                    break;
//                case '%':
//                    if( array[2] != 0 )
//                    {
//                        throw new ArgumentException( SR.GetString( "InvalidSendKeysString", keys ) );
//                    }

//                    AddEvent( new SKEvent( ( array[1] != 0 ) ? 256 : 260, 18, fStartNewChar, hwnd ) );
//                    fStartNewChar = false;
//                    array[2] = 10;
//                    break;
//                case '(':
//                    num++;
//                    if( num > 3 )
//                    {
//                        throw new ArgumentException( SR.GetString( "SendKeysNestingError" ) );
//                    }

//                    if( array[0] == 10 )
//                    {
//                        array[0] = num;
//                    }

//                    if( array[1] == 10 )
//                    {
//                        array[1] = num;
//                    }

//                    if( array[2] == 10 )
//                    {
//                        array[2] = num;
//                    }

//                    break;
//                case ')':
//                    if( num < 1 )
//                    {
//                        throw new ArgumentException( SR.GetString( "InvalidSendKeysString", keys ) );
//                    }

//                    CancelMods( array, num, hwnd );
//                    num--;
//                    if( num == 0 )
//                    {
//                        fStartNewChar = true;
//                    }

//                    break;
//                case '~':
//                    num2 = 13;
//                    AddMsgsForVK( num2, repeat, array[2] > 0 && array[1] == 0, hwnd );
//                    break;
//                default:
//                    fStartNewChar = AddSimpleKey( keys[i], repeat, hwnd, array, fStartNewChar, num );
//                    break;
//            }
//        }

//        if( num != 0 )
//        {
//            throw new ArgumentException( SR.GetString( "SendKeysGroupDelimError" ) );
//        }

//        CancelMods( array, 10, hwnd );
//    }

//    private static void SendInput( byte[] oldKeyboardState, Queue previousEvents )
//    {
//        AddCancelModifiersForPreviousEvents( previousEvents );
//        NativeMethods.INPUT[] array = new NativeMethods.INPUT[2];
//        array[0].type = 1;
//        array[1].type = 1;
//        array[1].inputUnion.ki.wVk = 0;
//        array[1].inputUnion.ki.dwFlags = 6;
//        array[0].inputUnion.ki.dwExtraInfo = IntPtr.Zero;
//        array[0].inputUnion.ki.time = 0;
//        array[1].inputUnion.ki.dwExtraInfo = IntPtr.Zero;
//        array[1].inputUnion.ki.time = 0;
//        int num = Marshal.SizeOf( typeof( NativeMethods.INPUT ) );
//        uint num2 = 0u;
//        int count;
//        lock( events.SyncRoot )
//        {
//            bool flag = UnsafeNativeMethods.BlockInput( fBlockIt: true );
//            try
//            {
//                count = events.Count;
//                ClearGlobalKeys();
//                for( int i = 0; i < count; i++ )
//                {
//                    SKEvent sKEvent = (SKEvent)events.Dequeue();
//                    array[0].inputUnion.ki.dwFlags = 0;
//                    if( sKEvent.wm == 258 )
//                    {
//                        array[0].inputUnion.ki.wVk = 0;
//                        array[0].inputUnion.ki.wScan = (short)sKEvent.paramL;
//                        array[0].inputUnion.ki.dwFlags = 4;
//                        array[1].inputUnion.ki.wScan = (short)sKEvent.paramL;
//                        num2 += UnsafeNativeMethods.SendInput( 2u, array, num ) - 1;
//                    }
//                    else
//                    {
//                        array[0].inputUnion.ki.wScan = 0;
//                        if( sKEvent.wm == 257 || sKEvent.wm == 261 )
//                        {
//                            array[0].inputUnion.ki.dwFlags |= 2;
//                        }

//                        if( IsExtendedKey( sKEvent ) )
//                        {
//                            array[0].inputUnion.ki.dwFlags |= 1;
//                        }

//                        array[0].inputUnion.ki.wVk = (short)sKEvent.paramL;
//                        num2 += UnsafeNativeMethods.SendInput( 1u, array, num );
//                        CheckGlobalKeys( sKEvent );
//                    }

//                    Thread.Sleep( 1 );
//                }

//                ResetKeyboardUsingSendInput( num );
//            }
//            finally
//            {
//                SetKeyboardState( oldKeyboardState );
//                if( flag )
//                {
//                    UnsafeNativeMethods.BlockInput( fBlockIt: false );
//                }
//            }
//        }

//        if( num2 != count )
//        {
//            throw new Win32Exception();
//        }
//    }

//    private static void AddCancelModifiersForPreviousEvents( Queue previousEvents )
//    {
//        if( previousEvents == null )
//        {
//            return;
//        }

//        bool flag = false;
//        bool flag2 = false;
//        bool flag3 = false;
//        while( previousEvents.Count > 0 )
//        {
//            SKEvent sKEvent = (SKEvent)previousEvents.Dequeue();
//            bool flag4;
//            if( sKEvent.wm == 257 || sKEvent.wm == 261 )
//            {
//                flag4 = false;
//            }
//            else
//            {
//                if( sKEvent.wm != 256 && sKEvent.wm != 260 )
//                {
//                    continue;
//                }

//                flag4 = true;
//            }

//            if( sKEvent.paramL == 16 )
//            {
//                flag = flag4;
//            }
//            else if( sKEvent.paramL == 17 )
//            {
//                flag2 = flag4;
//            }
//            else if( sKEvent.paramL == 18 )
//            {
//                flag3 = flag4;
//            }
//        }

//        if( flag )
//        {
//            AddEvent( new SKEvent( 257, 16, c: false, IntPtr.Zero ) );
//        }
//        else if( flag2 )
//        {
//            AddEvent( new SKEvent( 257, 17, c: false, IntPtr.Zero ) );
//        }
//        else if( flag3 )
//        {
//            AddEvent( new SKEvent( 261, 18, c: false, IntPtr.Zero ) );
//        }
//    }

//    private static bool IsExtendedKey( SKEvent skEvent )
//    {
//        if( skEvent.paramL != 38 && skEvent.paramL != 40 && skEvent.paramL != 37 && skEvent.paramL != 39 && skEvent.paramL != 33 && skEvent.paramL != 34 && skEvent.paramL != 36 && skEvent.paramL != 35 && skEvent.paramL != 45 )
//        {
//            return skEvent.paramL == 46;
//        }

//        return true;
//    }

//    private static void ClearGlobalKeys()
//    {
//        capslockChanged = false;
//        numlockChanged = false;
//        scrollLockChanged = false;
//        kanaChanged = false;
//    }

//    private static void CheckGlobalKeys( SKEvent skEvent )
//    {
//        if( skEvent.wm == 256 )
//        {
//            switch( skEvent.paramL )
//            {
//                case 20:
//                    capslockChanged = !capslockChanged;
//                    break;
//                case 144:
//                    numlockChanged = !numlockChanged;
//                    break;
//                case 145:
//                    scrollLockChanged = !scrollLockChanged;
//                    break;
//                case 21:
//                    kanaChanged = !kanaChanged;
//                    break;
//            }
//        }
//    }

//    private static void ResetKeyboardUsingSendInput( int INPUTSize )
//    {
//        if( capslockChanged || numlockChanged || scrollLockChanged || kanaChanged )
//        {
//            NativeMethods.INPUT[] array = new NativeMethods.INPUT[2];
//            array[0].type = 1;
//            array[0].inputUnion.ki.dwFlags = 0;
//            array[1].type = 1;
//            array[1].inputUnion.ki.dwFlags = 2;
//            if( capslockChanged )
//            {
//                array[0].inputUnion.ki.wVk = 20;
//                array[1].inputUnion.ki.wVk = 20;
//                UnsafeNativeMethods.SendInput( 2u, array, INPUTSize );
//            }

//            if( numlockChanged )
//            {
//                array[0].inputUnion.ki.wVk = 144;
//                array[1].inputUnion.ki.wVk = 144;
//                UnsafeNativeMethods.SendInput( 2u, array, INPUTSize );
//            }

//            if( scrollLockChanged )
//            {
//                array[0].inputUnion.ki.wVk = 145;
//                array[1].inputUnion.ki.wVk = 145;
//                UnsafeNativeMethods.SendInput( 2u, array, INPUTSize );
//            }

//            if( kanaChanged )
//            {
//                array[0].inputUnion.ki.wVk = 21;
//                array[1].inputUnion.ki.wVk = 21;
//                UnsafeNativeMethods.SendInput( 2u, array, INPUTSize );
//            }
//        }
//    }

//    //
//    // Summary:
//    //     Sends keystrokes to the active application.
//    //
//    // Parameters:
//    //   keys:
//    //     The string of keystrokes to send.
//    //
//    // Exceptions:
//    //   T:System.InvalidOperationException:
//    //     There is not an active application to send keystrokes to.
//    //
//    //   T:System.ArgumentException:
//    //     keys does not represent valid keystrokes
//    public static void Send( string keys )
//    {
//        Send( keys, null, wait: false );
//    }

//    private static void Send( string keys, Control control, bool wait )
//    {
//        IntSecurity.UnmanagedCode.Demand();
//        if( keys == null || keys.Length == 0 )
//        {
//            return;
//        }

//        if( !wait && !Application.MessageLoop )
//        {
//            throw new InvalidOperationException( SR.GetString( "SendKeysNoMessageLoop" ) );
//        }

//        Queue previousEvents = null;
//        if( events != null && events.Count != 0 )
//        {
//            previousEvents = (Queue)events.Clone();
//        }

//        ParseKeys( keys, control?.Handle ?? IntPtr.Zero );
//        if( events == null )
//        {
//            return;
//        }

//        LoadSendMethodFromConfig();
//        byte[] keyboardState = GetKeyboardState();
//        if( sendMethod.Value != SendMethodTypes.SendInput )
//        {
//            if( !hookSupported.HasValue && sendMethod.Value == SendMethodTypes.Default )
//            {
//                TestHook();
//            }

//            if( sendMethod.Value == SendMethodTypes.JournalHook || hookSupported.Value )
//            {
//                ClearKeyboardState();
//                InstallHook();
//                SetKeyboardState( keyboardState );
//            }
//        }

//        if( sendMethod.Value == SendMethodTypes.SendInput || ( sendMethod.Value == SendMethodTypes.Default && !hookSupported.Value ) )
//        {
//            SendInput( keyboardState, previousEvents );
//        }

//        if( wait )
//        {
//            Flush();
//        }
//    }

//    //
//    // Summary:
//    //     Sends the given keys to the active application, and then waits for the messages
//    //     to be processed.
//    //
//    // Parameters:
//    //   keys:
//    //     The string of keystrokes to send.
//    public static void SendWait( string keys )
//    {
//        SendWait( keys, null );
//    }

//    private static void SendWait( string keys, Control control )
//    {
//        Send( keys, control, wait: true );
//    }

//    //
//    // Summary:
//    //     Processes all the Windows messages currently in the message queue.
//    public static void Flush()
//    {
//        Application.DoEvents();
//        while( events != null && events.Count > 0 )
//        {
//            Application.DoEvents();
//        }
//    }

//    private static void UninstallJournalingHook()
//    {
//        if( hhook != IntPtr.Zero )
//        {
//            stopHook = false;
//            if( events != null )
//            {
//                events.Clear();
//            }

//            UnsafeNativeMethods.UnhookWindowsHookEx( new HandleRef( null, hhook ) );
//            hhook = IntPtr.Zero;
//        }
//    }
//}
////}
