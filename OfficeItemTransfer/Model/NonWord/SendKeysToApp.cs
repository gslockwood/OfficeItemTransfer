//using System.Xml.Linq;

using OfficeItemTransfer.Utilities;
using System;
using System.Diagnostics;
//https://learn.microsoft.com/en-us/dotnet/api/microsoft.office.interop.excel._application.sendkeys?view=excel-pia

namespace OfficeItemTransfer.Model.NonWord
{
    public class SendKeysToAppCustom : SendKeysToApp
    {
        //public SendKeysToAppCustom( object application, string appName, string subName = null ) : base( excelApplication, appName, subName )
        public SendKeysToAppCustom( string appName, string subName = null ) : base( appName, subName )
        {
        }

        protected override void FindProcess()
        {
            base.FindProcess();
        }

    }

    public class SendKeysToApp
    {

        //https://wiki.winehq.org/List_Of_Windows_Messages

        readonly string AppName;// { get; }
        readonly string SubName;//; { get; }

        ////readonly Microsoft.Office.Interop.Excel.Application application;
        //private Microsoft.Office.Interop.Excel.Application excelApplication = null;
        //private Microsoft.Office.Interop.PowerPoint.Application powerPointApplication = null;

        IntPtr handle = IntPtr.Zero;
        Process process = null;

        //public SendKeysToApp( string appName, Microsoft.Office.Interop.Excel.Application excelApplication )
        //{
        //    this.AppName = appName;
        //    this.application = excelApplication;
        //    Process process = null;
        //}

        //public SendKeysToApp( object application, string appName, string subName = null )
        public SendKeysToApp( string appName, string subName = null )
        {
            this.AppName = appName;
            this.SubName = subName;
            //this.application = excelApplication;
            handle = IntPtr.Zero;
            /*
            if( application is Microsoft.Office.Interop.Excel.Application )
                this.excelApplication = (Microsoft.Office.Interop.Excel.Application)application;
            else if( application is Microsoft.Office.Interop.PowerPoint.Application )
                this.powerPointApplication = (Microsoft.Office.Interop.PowerPoint.Application)application;
            */

            FindProcess();
            //
        }

        protected virtual void FindProcess()
        {
        again:
            string captionToLookFor = AppName;// string.Empty;
            if( this.SubName != null )
                captionToLookFor = string.Format( "{0} - {1}", this.AppName, this.SubName );

            //WinFunctions.FindWindowByCaption( IntPtr.Zero, captionToLookFor );
            //IntPtr hWnd3 = (IntPtr)NativeMethods.FindWindow(null, captionToLookFor );

            IntPtr hWnd = NativeMethodsHome.FindWindowByCaption( IntPtr.Zero, captionToLookFor );//"cover.txt - Notepad++"
            if( hWnd != IntPtr.Zero )
            {
                UInt32 processid = 0;
                NativeMethodsHome.GetWindowThreadProcessId( hWnd, out processid );
                if( processid != 0 )
                    process = Process.GetProcessById( (int)processid );

                if( process.MainWindowHandle != IntPtr.Zero )
                {
                    process.WaitForInputIdle();
                    handle = process.MainWindowHandle;
                }

                //bool ret = WinFunctions.CloseWindow( hWnd );// works!!
            }

            return;


            //IntPtr hWnd = WinFunctions.FindWindowByCaption( IntPtr.Zero, "cover.txt - Notepad++" );
            //if( hWnd != IntPtr.Zero )
            //{
            //    UInt32 processid = 0;
            //    //uint threadid = 
            //    WinFunctions.GetWindowThreadProcessId( hWnd, out processid );
            //    if( processid != 0 )
            //        process = Process.GetProcessById( (int)processid );
            //    //bool ret = WinFunctions.CloseWindow( hWnd );
            //}
            /*
            //process = Process.GetProcessesByName( "notepad++" ).FirstOrDefault();//
            process = Process.GetProcessesByName( AppName ).FirstOrDefault();//
            if( process != null )
            {
                process.WaitForInputIdle();
                handle = process.MainWindowHandle;
                return;
            }
            */
            //return;


            Process[] procsChrome = Process.GetProcessesByName( captionToLookFor );
            if( procsChrome != null )
            {
                foreach( Process proc in procsChrome )
                {
                    if( proc.MainWindowHandle == IntPtr.Zero )
                        continue;

                    if( !string.IsNullOrEmpty( SubName ) )
                    {
                        if( proc.MainWindowTitle.Equals( SubName ) )
                        {
                            ConsoleEx.Log( "Chrome URL found: " + proc.MainWindowTitle );
                            process = proc;

                            process.WaitForInputIdle();
                            handle = process.MainWindowHandle;

                            break;

                        }

                    }
                    else
                    {
                        process.WaitForInputIdle();
                        handle = process.MainWindowHandle;

                        break;

                    }

                    //else
                    //{
                    //    //if( chrome.MainWindowTitle.Contains( subName ) || chrome.MainWindowTitle.Equals( subName + " - Google Chrome" ) )
                    //    //{
                    //    //    ConsoleEx.Log( "Chrome URL found: " + chrome.MainWindowTitle );
                    //    //    process = chrome;

                    //    //    process.WaitForInputIdle();
                    //    //    handle = process.MainWindowHandle;

                    //    //    break;
                    //    //}
                    //    //else
                    //    //    ConsoleEx.Log( chrome.MainWindowTitle );

                    //}

                }

            }

            //goto again;

            /*
            Process process = Process.GetProcessesByName( AppName ).FirstOrDefault();
            if( process == null )
            {
                process = Process.Start( appName );
                if( process != null )
                    process.WaitForInputIdle();
            }
            */

        }

        internal void SendKeys( string message )
        {
            if( handle == IntPtr.Zero )
                return;

            if( NativeMethodsHome.GetForegroundWindow() != handle )
                NativeMethodsHome.SetForegroundWindow( handle );

            System.Windows.Forms.SendKeys.SendWait( message );
            //application.SendKeys( message, true );
        }

        //internal void SendKeysAndWait( string message )
        //{
        //    if( handle == IntPtr.Zero )
        //        return;

        //    if( NativeMethods.GetForegroundWindow() != handle )
        //        NativeMethods.SetForegroundWindow( handle );

        //    System.Windows.Forms.SendKeys.SendWait( message );
        //    //application.SendKeys( message, true );
        //}

    }


}