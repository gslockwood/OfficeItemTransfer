using System.Collections.Generic;

namespace OfficeItemTransfer.Model
{
    public partial class Settings
    {
        public class OutputCustom
        {
            public string AppName { get; set; }
            public string SubName { get; set; }
            public IList<int> Tabs { get; set; }
            public IList<string> DataList { get; set; }
        }

    }

    public class OutputPackage
    {
        public OutputPackage( WordOutputInfo wordOutputInfo, IList<Settings.OutputCustom> customOutputList )
        {
            WordOutputInfo = wordOutputInfo;
            CustomOutputList = customOutputList;
        }

        public Settings.OutputCustom OutputCustom { get; set; }
        public WordOutputInfo WordOutputInfo { get; set; }
        public IList<Settings.OutputCustom> CustomOutputList { get; }
    }


}
