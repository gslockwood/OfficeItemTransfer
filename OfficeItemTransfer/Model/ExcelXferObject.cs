using Newtonsoft.Json;
using System.Collections.Generic;
using System.Text;

namespace OfficeItemTransfer.Model
{
    public partial class Settings
    {
        public class XferObjectBase
        {
            public string SourceItemName { get; set; }

            [JsonProperty( ItemConverterType = typeof( SettingsConverter ) )]
            public WordItem WordOutput { get; set; }

            public OutputCustom CustomOutput { get; set; }

            public override string ToString()
            {
                StringBuilder stringBuilder = new StringBuilder();

                stringBuilder.AppendLine( "SourceItemName=" + this.SourceItemName );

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
            public IList<int> SourceItemNameColumns { get; set; }

            public override string ToString()
            {
                StringBuilder stringBuilder = new StringBuilder();

                stringBuilder.AppendLine( "MultiLine=" + this.MultiLine );
                stringBuilder.AppendLine( base.ToString() );
                stringBuilder.AppendLine( string.Format( "SourceItemNameColumns={0}", ( this.SourceItemNameColumns is null ) ? "empty" : string.Join( ",", SourceItemNameColumns ) ) );

                return stringBuilder.ToString();
                //
            }

        }

    }


}
