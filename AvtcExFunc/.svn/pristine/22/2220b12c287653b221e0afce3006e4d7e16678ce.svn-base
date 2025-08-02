using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using CommonDefine;
using Newtonsoft.Json;

namespace AvtcExFunc
{
    public class ArrayObjectUtility
    {

        [Description("returnString = setString")]
        public static DllResult DictionaryGetValue(
            [Description("return value")] ref object rtnValue,
            [Description("Dictory")] object dict,
            [Description("key")] string key = "")
        {
            DllResult rtnResult = new DllResult(TestStatus.NG);

            Type tpe = dict.GetType();
            key = key.Trim();
            if (tpe.Equals(typeof(Dictionary<string, string>)))
            {
                if (((Dictionary<string, string>)dict).TryGetValue(key, out string dictValue))
                {
                    rtnResult = new DllResult(TestStatus.OK, $"key({key}), value({dictValue})");
                    rtnValue = dictValue;
                }
                else
                    rtnResult = new DllResult($"key({key}) get value error");
            }

            return rtnResult;
        }

        public static DllResult Json2Dictionary(string json, ref Dictionary<string, string> rtnDict)
        {
            DllResult rtn = new DllResult(TestStatus.NG);
            if (rtnDict == null)
                rtnDict = new Dictionary<string, string>();

            List<KppnTypeSn> lstKppn = JsonConvert.DeserializeObject<List<KppnTypeSn>>(json);
            if (lstKppn.Count > 0)
            {
                foreach (var each in lstKppn)
                {
                    rtnDict.Add(each.kppn_type, each.kppn_sn);
                }
                rtn = new DllResult(TestStatus.OK);
            }
            else
                rtn.ErrMsg = $"Can't transfer KppnTypeSn({json})";
            return rtn;
        }
    }
}
