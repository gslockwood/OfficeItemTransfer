using Microsoft.Office.Core;
using System.Collections.Generic;
using System.Text;

namespace OfficeItemTransfer.Model
{
    public partial class Settings
    {
        public class WordTableOrBookmarkIndex
        {
            public int Index { get; set; } // untested! // untested! // untested!
        }
        public class WordItem : WordTableOrBookmarkIndex
        {
            public string Name { get; set; }

            public WordItem() { }

            public override string ToString()
            {
                return string.Format( "Name={0} Index={1}", this.Name, this.Index );
            }
        }

        ///        ////        /// 

        public class WordOutputRangeDataItem : WordItem
        {
            public IList<DataPoint> WordTableDataPoints { get; set; }
            public IList<string> ExcelDataValues { get; set; }

            public WordOutputRangeDataItem() : base() { }


            public override string ToString()
            {
                StringBuilder stringBuilder = new StringBuilder();
                stringBuilder.AppendLine( base.ToString() );
                stringBuilder.AppendLine( string.Format( "ExcelDataValues={0}", ( this.ExcelDataValues is null ) ? "empty" : string.Join( ",", ExcelDataValues ) ) );
                stringBuilder.AppendLine( string.Format( "WordTableDataPoints={0}", ( this.WordTableDataPoints is null ) ? "empty" : string.Join( ",", WordTableDataPoints ) ) );

                return stringBuilder.ToString();
            }

        }

        public class WordOutputObjectItem : WordItem
        {
            public object CopyTableData { get; set; }
            public MsoShapeType MsoShapeType { get; internal set; }

            public WordOutputObjectItem() : base() { }

            public override string ToString()
            {
                StringBuilder stringBuilder = new StringBuilder();
                stringBuilder.AppendLine( base.ToString() );
                stringBuilder.AppendLine( string.Format( "CopyTableData={0}", ( this.CopyTableData is null ) ? "empty" : this.CopyTableData.ToString() ) );
                return stringBuilder.ToString();
            }

        }


    }


}
