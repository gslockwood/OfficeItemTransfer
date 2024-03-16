using System.Text;

namespace OfficeItemTransfer.Model
{
    //public partial class SourcesObject
    //{
    public class BasicEntity
    {
        public string Name { get; set; }

        public virtual bool Validate()
        {
            if( string.IsNullOrEmpty( Name ) )
                throw new System.Exception( this.GetType().Name + ": Name is null or empty" );

            return true;
        }

        public override string ToString()
        {
            StringBuilder stringBuilder = new StringBuilder();
            stringBuilder.AppendLine( "Name=" + this.Name );
            return stringBuilder.ToString();
        }

    }

    //}

}