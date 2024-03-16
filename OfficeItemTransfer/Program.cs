using System;
using System.Windows.Forms;

namespace OfficeItemTransfer
{
    internal static class Program
    {
        /// <summary>
        /// The main entry point for the application.
        /// </summary>
        [STAThread]
        static void Main( string[] args )
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault( false );

            try
            {
                Application.Run( new Forms.MainForm( args ) );
            }
            catch( Exception ex )
            {
                //throw ex;
            }
        }
    }
}
