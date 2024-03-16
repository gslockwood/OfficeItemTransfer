using Newtonsoft.Json;
using System.Collections.Generic;
using System.Text;

namespace OfficeItemTransfer.Model
{
    public partial class Settings
    {
        public class XferObjectBase
        {
            public string ExcelNamedRangeName { get; set; }
            public IList<int> ExcelNamedRangeNameColumns { get; set; }

            [JsonProperty( ItemConverterType = typeof( SettingsConverter ) )]
            public WordItem WordOutput { get; set; }

            public OutputCustom CustomOutput { get; set; }

            public override string ToString()
            {
                StringBuilder stringBuilder = new StringBuilder();

                //stringBuilder.AppendLine( "MultiLine=" + this.MultiLine );
                stringBuilder.AppendLine( "ExcelNamedRangeName=" + this.ExcelNamedRangeName );
                stringBuilder.AppendLine( string.Format( "ExcelNamedRangeNameColumns={0}", ( this.ExcelNamedRangeNameColumns is null ) ? "empty" : string.Join( ",", ExcelNamedRangeNameColumns ) ) );

                if( WordOutput != null )
                    stringBuilder.AppendLine( "WordOutput=\n" + this.WordOutput.ToString() );
                if( CustomOutput != null )
                    stringBuilder.AppendLine( "CustomOutput=\n" + this.CustomOutput.ToString() );

                return stringBuilder.ToString();
                //
            }
        }
        public class XferObject : XferObjectBase
        {
        }
        public class ExcelXferObject : XferObjectBase
        {
            public bool MultiLine { get; set; }
            //public string ExcelNamedRangeName { get; set; }
            //public IList<int> ExcelNamedRangeNameColumns { get; set; }

            //[JsonProperty( ItemConverterType = typeof( WordItemConverter ) )]
            //public WordItem WordOutput { get; set; }

            //public OutputCustom CustomOutput { get; set; }

            public override string ToString()
            {
                StringBuilder stringBuilder = new StringBuilder();

                stringBuilder.AppendLine( "MultiLine=" + this.MultiLine );
                stringBuilder.AppendLine( base.ToString() );
                //stringBuilder.AppendLine( string.Format( "ExcelNamedRangeNameColumns={0}", ( this.ExcelNamedRangeNameColumns is null ) ? "empty" : string.Join( ",", ExcelNamedRangeNameColumns ) ) );

                //if( WordOutput != null )
                //    stringBuilder.AppendLine( "WordOutput=\n" + this.WordOutput.ToString() );
                //if( CustomOutput != null )
                //    stringBuilder.AppendLine( "CustomOutput=\n" + this.CustomOutput.ToString() );

                return stringBuilder.ToString();
                //
            }

        }

    }


}
