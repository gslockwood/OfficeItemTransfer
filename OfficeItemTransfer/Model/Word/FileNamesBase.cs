using System.Collections.Generic;
using System.Text;

namespace OfficeItemTransfer.Model
{
    public partial class Settings
    {
        public class FileNamesBase
        {
            public string Sheet { get; set; }
            public string ExcelNamedRangeName { get; set; }

            public override string ToString()
            {
                StringBuilder stringBuilder = new StringBuilder();
                stringBuilder.AppendLine( "Sheet=" + this.Sheet );
                stringBuilder.AppendLine( "ExcelNamedRangeName=" + this.ExcelNamedRangeName );

                return stringBuilder.ToString();
            }

        }

    }

    public class FileNamesEx //: FileNamesBase
    {
        public IList<string> FileNamesList { get; set; }
    }

}
