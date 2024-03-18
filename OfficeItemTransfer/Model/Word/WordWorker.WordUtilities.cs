using Microsoft.Office.Interop.Word;
using System;
using System.Collections.Generic;
//using Settings;

namespace OfficeItemTransfer.Model.Word
{
    public class WordUtilities
    {
        public static Table GetTableByWordItem( Tables collection, Settings.WordItem wordItem )
        {
            if( string.IsNullOrEmpty( wordItem.Name ) )
            {
                // not tested !!  not tested !!  not tested !!  not tested !! 
                if( wordItem.Index == 0 ) throw new Exception( "wordItem.Index cannot be 0" );
                return collection[wordItem.Index];
            }
            else
            {
                foreach( Table item in collection )
                {
                    if( ( item.Title == null ) || ( wordItem.Name == null ) ) continue;
                    if( !item.Title.Equals( wordItem.Name ) ) continue;

                    return item;
                }
            }

            return null;
            //
        }

        public static Bookmark GetBookmarkByWordItem( Bookmarks collection, Settings.WordItem wordItem )
        {
            if( string.IsNullOrEmpty( wordItem.Name ) )
            {
                // not tested !!  not tested !!  not tested !!  not tested !! 
                if( wordItem.Index == 0 ) throw new Exception( "wordItem.Index cannot be 0" );
                return collection[wordItem.Index];
            }
            else
            {
                foreach( Bookmark item in collection )
                {
                    if( ( item.Name == null ) || ( wordItem.Name == null ) ) continue;
                    if( !item.Name.Equals( wordItem.Name ) ) continue;

                    return item;
                }
            }

            return null;
            //
        }

        public static Bookmark GetBookmarkBySourceItemName( Bookmarks collection, string sourceItemName )
        {
            foreach( Bookmark item in collection )
            {
                if( ( item.Name == null ) || ( sourceItemName == null ) ) continue;
                if( !item.Name.Equals( sourceItemName ) ) continue;

                return item;
            }

            return null;
        }
        public static Table GetTableBySourceItemName( Tables collection, string sourceItemName )
        {
            foreach( Table item in collection )
            {
                if( ( item.Title == null ) || ( sourceItemName == null ) ) continue;
                if( !item.Title.Equals( sourceItemName ) ) continue;

                return item;
            }

            return null;
        }
        public static Shape GetShapeBySourceItemName( Shapes collection, string sourceItemName )
        {
            foreach( Shape item in collection )
            {
                if( ( item.Name == null ) || ( sourceItemName == null ) ) continue;
                if( !item.Name.Equals( sourceItemName ) ) continue;

                return item;
            }

            return null;

        }


        internal static Shape GetShapeByWordItem( Shapes collection, Settings.WordOutputObjectItem wordItem )
        {
            if( string.IsNullOrEmpty( wordItem.Name ) )
            {
                // not tested !!  not tested !!  not tested !!  not tested !! 
                if( wordItem.Index == 0 ) throw new Exception( "wordItem.Index cannot be 0" );
                return collection[wordItem.Index];
            }
            else
            {
                foreach( Shape item in collection )
                {
                    if( ( item.Name == null ) || ( wordItem.Name == null ) ) continue;
                    if( !item.Name.Equals( wordItem.Name ) ) continue;

                    return item;
                }
            }

            return null;
            //
        }




        public static void SetValuesByWordItem( Table tableToUse, Settings.WordOutputRangeDataItem wordItem )
        {
            Queue<string> queue = new Queue<string>( wordItem.ExcelDataValues );

            foreach( Settings.DataPoint location in wordItem.WordTableDataPoints )
            {
                string value = queue.Dequeue();
                try
                {
                    tableToUse.Rows[location.Row].Cells[location.Column].Range.Text = value;
                }
                catch( Exception ex )
                {
                    throw new Exception( string.Format( "{0} location={1} value={2}", ex.Message, location.ToString(), value ) );
                    //string errorMsg = string.Format( "Error: {0} {1} location={2} value=|{3}|", this.GetType().Name, ex.Message, location.ToString(), value );
                    //ConsoleEx.Log( errorMsg );
                    //UpdateMessage?.Invoke( new Model.Message( Model.Message.Type.Error, errorMsg ) );
                }
            }
        }




        /*
        public static Section GetSection( Sections collection, Settings.Grouping grouping )
        {
            if( string.IsNullOrEmpty( grouping.WordTableName ) )
                return collection[grouping.WordTableIndex];
            else
            {
                foreach( Section item in collection )
                {
        //if( ( grouping.? == null ) ) continue;
                    //if( !item.Title.Equals( grouping.WordTableName ) ) continue;

                    //return item;
                }
            }

            return null;
            //
        }
        */

    }
}
