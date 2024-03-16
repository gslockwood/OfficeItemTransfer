using System.Collections.Generic;
using System.Text;

namespace OfficeItemTransfer.Model
{
    public partial class Settings
    {
        //public string ExcelFullFileNamePath { get; set; }
        //public string WordFullFileNamePath { get; set; }
        //public string DestinationPath { get; set; }

        public FileNamesBase FileNames { get; set; }

        public SourcesObject Sources { get; set; }

        public Settings()
        {
        }

        public bool Validate()
        {

            //if( ( this.FileNames == null ) || ( string.IsNullOrEmpty( this.FileNames.Sheet ) ) || ( string.IsNullOrEmpty( this.FileNames.ExcelNamedRangeName ) ) )
            //    throw new System.Exception( "FileNames is null or empty" );

            if( this.Sources == null )
                throw new System.Exception( "Sources element is null: nothing to do!" );

            Sources.Validate();

            return true;

        }

        public override string ToString()
        {
            StringBuilder stringBuilder = new StringBuilder();

            if( FileNames != null )
                stringBuilder.AppendLine( this.FileNames.ToString() );
            else
                stringBuilder.AppendLine( "FileNames is null.  You will have to manually enter output file names." );

            if( this.Sources != null )
                stringBuilder.AppendLine( this.Sources.ToString() );

            return stringBuilder.ToString();
            //
        }

        public partial class SourcesObject
        {
            [Newtonsoft.Json.JsonIgnore]
            public IList<string> Sources { get; set; }

            public ExcelSourceData Excel { get; set; }
            public WordSourceData Word { get; set; }
            public PowerPointSourceData PowerPoint { get; set; }

            public bool Validate()
            {
                if( this.Excel != null )
                    Excel.Validate();
                if( this.Word != null )
                    Word.Validate();
                if( this.PowerPoint != null )
                    PowerPoint.Validate();

                return true;
            }

            public override string ToString()
            {
                StringBuilder stringBuilder = new StringBuilder();
                if( this.Excel != null )
                    stringBuilder.AppendLine( Excel.ToString() );
                if( this.Word != null )
                    stringBuilder.AppendLine( Word.ToString() );
                if( this.PowerPoint != null )
                    stringBuilder.AppendLine( PowerPoint.ToString() );

                stringBuilder.AppendLine( string.Format( "Sources={0}", ( this.Sources is null ) ? "empty" : string.Join( ",", Sources ) ) );

                return stringBuilder.ToString();
                //
            }


            public class SourceDataBase
            {
                public string ExcelFullFileNamePath { get; set; }
                public string WordFullFileNamePath { get; set; }
                public string DestinationPath { get; set; }

                public override string ToString()
                {
                    StringBuilder stringBuilder = new StringBuilder();

                    stringBuilder.AppendLine( "ExcelFullFileNamePath=" + this.ExcelFullFileNamePath );
                    stringBuilder.AppendLine( "WordFullFileNamePath=" + this.WordFullFileNamePath );
                    stringBuilder.AppendLine( "DestinationPath=" + this.DestinationPath );

                    return stringBuilder.ToString();
                }

                public virtual bool Validate()
                {
                    if( string.IsNullOrEmpty( this.ExcelFullFileNamePath ) )
                        throw new System.Exception( this.GetType().Name + ": ExcelFullFileNamePath is missing" );

                    if( string.IsNullOrEmpty( this.WordFullFileNamePath ) )
                        throw new System.Exception( this.GetType().Name + ": WordFullFileNamePath is missing" );

                    if( string.IsNullOrEmpty( this.DestinationPath ) )
                        throw new System.Exception( this.GetType().Name + ": DestinationPath is missing" );

                    //if( ( this.FileNames == null ) || ( string.IsNullOrEmpty( this.FileNames.Sheet ) ) || ( string.IsNullOrEmpty( this.FileNames.ExcelNamedRangeName ) ) )
                    //    throw new System.Exception( "FileNames is null or empty" );

                    return true;
                }

            }

            public partial class WordSourceData : SourceDataBase
            {
                public IList<Document> Documents { get; set; }

                public override bool Validate()
                {
                    base.Validate();

                    // other validation code
                    if( this.Documents == null || Documents.Count == 0 )
                        throw new System.Exception( "null or empty Documents" );

                    foreach( Document item in this.Documents )
                        item.Validate();

                    return true;
                }

                public override string ToString()
                {
                    StringBuilder stringBuilder = new StringBuilder();

                    if( this.Documents != null )
                        foreach( Document document in this.Documents )
                            stringBuilder.AppendLine( document.ToString() );

                    return stringBuilder.ToString();
                }

            }

            public class Document : BasicEntity
            {
                //public string Name { get; set; }

                public IList<XferObject> XferObjects { get; set; }

                public override bool Validate()
                {
                    base.Validate();

                    if( this.XferObjects == null || XferObjects.Count == 0 )
                        throw new System.Exception( "no or empty XferObjects" );

                    return true;
                }

                public override string ToString()
                {
                    StringBuilder stringBuilder = new StringBuilder();
                    //stringBuilder.AppendLine( "Name=" + this.Name );
                    base.ToString();

                    if( this.XferObjects != null )
                        foreach( Settings.XferObject xferObjects in this.XferObjects )
                            stringBuilder.AppendLine( xferObjects.ToString() );

                    return stringBuilder.ToString();
                }

            }

            public class PowerPointSourceData : SourceDataBase
            {
                public IList<Slide> Slides { get; set; }

                public override bool Validate()
                {
                    base.Validate();

                    // other validation code
                    if( this.Slides == null || Slides.Count == 0 )
                        throw new System.Exception( "null or empty slides" );

                    foreach( Slide item in this.Slides )
                        item.Validate();

                    return true;
                }

                public override string ToString()
                {
                    StringBuilder stringBuilder = new StringBuilder();

                    if( this.Slides != null )
                        foreach( PowerPointSourceData.Slide slide in this.Slides )
                            stringBuilder.AppendLine( slide.ToString() );

                    return stringBuilder.ToString();
                }

                public class Slide : BasicEntity
                {
                    public IList<XferObject> XferObjects { get; set; }

                    public override bool Validate()
                    {
                        base.Validate();

                        if( this.XferObjects == null || XferObjects.Count == 0 )
                            throw new System.Exception( "no or empty XferObjects" );

                        return true;
                    }

                    public override string ToString()
                    {
                        StringBuilder stringBuilder = new StringBuilder();
                        //stringBuilder.AppendLine( "Name=" + this.Name );
                        base.ToString();

                        if( this.XferObjects != null )
                            foreach( Settings.XferObject xferObjects in this.XferObjects )
                                stringBuilder.AppendLine( xferObjects.ToString() );

                        return stringBuilder.ToString();
                    }

                }
            }

            public class ExcelSourceData : SourceDataBase
            {
                public IList<Worksheet> Worksheets { get; set; }

                public override bool Validate()
                {
                    base.Validate();

                    // other validation code
                    if( this.Worksheets == null || Worksheets.Count == 0 )
                        throw new System.Exception( "null or empty Worksheets" );

                    foreach( Worksheet item in this.Worksheets )
                        item.Validate();

                    return true;
                }

                public override string ToString()
                {
                    StringBuilder stringBuilder = new StringBuilder();

                    if( this.Worksheets != null )
                        foreach( ExcelSourceData.Worksheet worksheet in this.Worksheets )
                            stringBuilder.AppendLine( worksheet.ToString() );

                    return stringBuilder.ToString();
                }

                public class Worksheet : BasicEntity
                {
                    //public string Name { get; set; }

                    public IList<ExcelXferObject> ExcelXferObjects { get; set; }

                    public override bool Validate()
                    {
                        base.Validate();

                        if( this.ExcelXferObjects == null || ExcelXferObjects.Count == 0 )
                            throw new System.Exception( "no or empty ExcelXferObjects" );

                        return true;
                    }

                    public override string ToString()
                    {
                        StringBuilder stringBuilder = new StringBuilder();
                        //stringBuilder.AppendLine( "Name=" + this.Name );
                        base.ToString();

                        if( this.ExcelXferObjects != null )
                            foreach( Settings.ExcelXferObject excelXferObjects in this.ExcelXferObjects )
                                stringBuilder.AppendLine( excelXferObjects.ToString() );

                        return stringBuilder.ToString();
                    }

                }
            }

        }



    }

}
