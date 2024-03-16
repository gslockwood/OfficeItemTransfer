using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using System;
using System.Collections.Generic;

namespace OfficeItemTransfer.Model
{
    public partial class Settings
    {
        public class BasicConverter : JsonConverter
        {
            public override bool CanConvert( Type objectType )
            {
                return typeof( SourcesObject ).IsAssignableFrom( objectType );
            }

            public override bool CanRead
            {
                get { return true; }
            }
            public override object ReadJson( JsonReader reader, Type objectType, object existingValue, JsonSerializer serializer )
            {
                JObject jo = JObject.Load( reader );
                return null;
            }

            public override bool CanWrite
            {
                get { return false; }
            }

            public override void WriteJson( JsonWriter writer, object value, JsonSerializer serializer )
            {
                throw new NotImplementedException();
            }
        }

        public class SourcesObjectConverter : JsonConverter
        {
            public override bool CanConvert( Type objectType )
            {
                return typeof( SourcesObject ).IsAssignableFrom( objectType );
            }

            public override bool CanRead
            {
                get { return true; }
            }
            public override object ReadJson( JsonReader reader, Type objectType, object existingValue, JsonSerializer serializer )
            {
                JObject jo = JObject.Load( reader );

                System.Diagnostics.Debug.WriteLine( jo.ToString() );

                SourcesObject sourcesObject = JsonConvert.DeserializeObject<SourcesObject>( jo.ToString() );
                sourcesObject.Sources = new List<string>();
                foreach( JProperty property in jo.Properties() )
                {
                    if( ( property.Name.Equals( "PowerPoint" ) ) || ( property.Name.Equals( "Excel" ) ) || ( property.Name.Equals( "Word" ) ) )
                        sourcesObject.Sources.Add( property.Name );
                }

                return sourcesObject;


                return null;
            }

            public override bool CanWrite
            {
                get { return false; }
            }

            public override void WriteJson( JsonWriter writer, object value, JsonSerializer serializer )
            {
                throw new NotImplementedException();
            }
        }

        public class SettingsConverter : JsonConverter
        {
            public override bool CanConvert( Type objectType )
            {
                //if( objectType.Name.Equals( "SourcesObject" ) )
                //    return typeof( SourcesObject ).IsAssignableFrom( objectType );

                //else
                return typeof( WordItem ).IsAssignableFrom( objectType );
                //
            }

            public override bool CanRead
            {
                get { return true; }
            }

            public override object ReadJson( JsonReader reader,
                Type objectType, object existingValue, JsonSerializer serializer )
            {

                JObject jo = null;
                try
                {
                    jo = JObject.Load( reader );
                }
                catch( Exception ex )
                {
                    return null;
                }



            /*
            if( objectType == typeof( SourcesObject ) )
            {
                SourcesObject sourcesObject = JsonConvert.DeserializeObject<SourcesObject>( jo.ToString() );
                sourcesObject.Sources = new List<string>();
                foreach( JProperty property in jo.Properties() )
                {
                    if( ( property.Name.Equals( "PowerPoint" ) ) || ( property.Name.Equals( "Excel" ) ) || ( property.Name.Equals( "Word" ) ) )
                        sourcesObject.Sources.Add( property.Name );
                }

                return sourcesObject;
            }
            */

            again:
                bool? isObjectTransferType = (bool?)jo["ObjectTransferType"];

                WordItem item = null;

                string name = null;
                int index = 0;
                var jToken = jo.GetValue( "WordBookmarkName" );
                if( jToken != null )
                    name = jToken.ToString();

                else
                {
                    jToken = jo.GetValue( "WordTableName" );
                    if( jToken != null )
                        name = jToken.ToString();
                }

                if( jToken == null )
                    throw new Exception( "WordBookmarkName or WordTableName is missing.  Must have one or the other." );


                //nameJToken = jo.GetValue( "WordTableIndex" );
                //if( nameJToken != null )
                //    index = ( (int)nameJToken );

                //if( index == 0 )
                //    throw new Exception( "WordTableIndex = 0.  Not allowed. " );



                if( isObjectTransferType.GetValueOrDefault() )
                {
                    WordOutputObjectItem temp = new WordOutputObjectItem();

                    temp.Name = name;
                    temp.Index = index;

                    item = temp;
                }
                else
                {
                    WordOutputRangeDataItem temp = new WordOutputRangeDataItem();

                    temp.Name = name;
                    temp.Index = index;

                    int i = 0;
                    JArray jArray = (JArray)jo.SelectToken( "WordTableDataPoints" );
                    if( jArray != null )
                    {

                        //var fuckface = jo.SelectToken( "WordTableDataPoints" ).ToObject<IList<Settings.DataPoint>>();
                        temp.WordTableDataPoints = jArray.ToObject<IList<Settings.DataPoint>>();

                        //IList<DataPoint> categoriesText = jArray.Select( c => c).ToList();
                    }

                    item = temp;

                }

                //goto again;

                if( item == null )
                    return null;

                //System.Diagnostics.Debug.WriteLine( item.ToString() );

                return item;

            }

            public override bool CanWrite
            {
                get { return false; }
            }


            public override void WriteJson( JsonWriter writer,
                object value, JsonSerializer serializer )
            {
                throw new NotImplementedException();
            }
        }

    }


}
