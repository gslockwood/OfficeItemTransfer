using OfficeItemTransfer.Utilities;

namespace OfficeItemTransfer
{
    public class Worker : System.IDisposable//, IWorker
        {
            //public event IWorker.UpdateMessageHandler UpdateMessage;
            //public event IWorker.ProcessingCompleteHandler ProcessingComplete;
            //public event IWorker.ErrorOccurredHandler ErrorOccurred;

            protected Microsoft.Office.Interop.Word._Application wordApplication;
            protected Microsoft.Office.Interop.Excel._Application excelApplication;

            public Worker()
            {
                wordApplication = new Microsoft.Office.Interop.Word.Application();
                wordApplication.Visible = false;
                excelApplication = new Microsoft.Office.Interop.Excel.Application();
                excelApplication.Visible = false;

            }

            public void Dispose()
            {
                if( wordApplication != null )
                {
                    wordApplication.Quit();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject( wordApplication );
                    wordApplication = null;
                    ConsoleEx.Log( this.GetType().Name + " closed application" );
                }
                wordApplication = null;

                if( excelApplication != null )
                {
                    excelApplication.Quit();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject( excelApplication );
                    excelApplication = null;
                    ConsoleEx.Log( this.GetType().Name + " closed application" );
                }
                excelApplication = null;
            }
        }
}
