namespace OfficeItemTransfer.Model
{
    public partial class Settings
    {
        public class DataPoint
        {
            public int Row { get; set; }
            public int Column { get; set; }
            public DataPoint( int row, int column )
            {
                this.Row = row;
                this.Column = column;
            }

            public override string ToString()
            {
                return string.Format( "({0}, {1})", Row, Column );
            }

        }

    }


}
