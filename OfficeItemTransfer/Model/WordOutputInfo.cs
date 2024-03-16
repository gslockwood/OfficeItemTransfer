using System.Collections.Generic;

namespace OfficeItemTransfer.Model
{
    public class WordOutputInfo
    {
        public string WordFullFileNamePath { get; set; }

        public string DestinationPath { get; set; }
        public FileNamesEx FileNames { get; set; }

        public IList<Settings.WordItem> multiGroupingWordItems { get; internal set; }
        public IList<Settings.WordItem> wordItems { get; internal set; }

        public bool Validate()
        {
            if( string.IsNullOrEmpty( this.WordFullFileNamePath ) )
                throw new System.Exception( "WordFullFileNamePath is missing" );

            if( string.IsNullOrEmpty( this.DestinationPath ) )
                throw new System.Exception( "DestinationPath is missing" );

            //if( ( this.FileNames == null ) || ( this.FileNames.FileNamesList == null ) || ( this.FileNames.FileNamesList.Count == 0 ) )
            //    throw new System.Exception( "FileNames is null or empty" );



            //if( ( this.multiGroupingWordItems == null ) || ( this.multiGroupingWordItems.Count == 0 ) )
            //    throw new System.Exception( "multiGroupingWordItems is null or empty" );

            return true;

        }
    }


}
