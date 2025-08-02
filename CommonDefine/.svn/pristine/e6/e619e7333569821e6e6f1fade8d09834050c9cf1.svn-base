using Newtonsoft.Json;
using Newtonsoft.Json.Converters;
using System;
using System.Collections.Generic;
using System.Runtime.ConstrainedExecution;
using System.Security.Cryptography;

namespace CommonDefine
{
    [Serializable]
    public class DllResult
    {
        [JsonConverter(typeof(StringEnumConverter))]
        public TestStatus State = TestStatus.UnTest;

        [JsonConverter(typeof(StringEnumConverter))]
        public AmtranErrDef ErrCode;     

        public string ErrMsg = "";
        public string NormalMsg = "";

        //public ResultCollect CellResults = new ResultCollect();
        public List<ResultValueClass> CellResults = new List<ResultValueClass>();
        public DllResult()
        {

        }

        public DllResult(TestStatus state)
        {
            State = state;
        }
        public DllResult(string errMsg)
        {
            State = TestStatus.NG;
            ErrMsg = errMsg;
        }

        public DllResult(string errMsg, AmtranErrDef errCode)
        {
            State = TestStatus.NG;
            ErrMsg = errMsg;
            ErrCode = errCode;
        }


        public DllResult(TestStatus status, string msg)
        {
            State = status;
            if (status == TestStatus.OK)
                NormalMsg = msg;
            else if(status == TestStatus.NG)
                ErrMsg = msg;
        }

        public override string ToString()
        {
            if (string.IsNullOrEmpty(ErrMsg))
                return $"Msg:{NormalMsg}";
            else
                return $"Msg:{NormalMsg}, Err:{ErrMsg}";
        }
        public void Reset()
        {
            State = TestStatus.UnTest;
            ErrMsg = "";
            NormalMsg = "";
            CellResults.Clear();
        }
    }

    [Serializable]
    public enum TestStatus
    {
        UnTest = 0,
        OK = 1,
        NG = 2,
        NgJump = 3
    }

    public class EventIgnoreFlagAttribute : Attribute
    {
    }

    [AttributeUsage(AttributeTargets.Method)]
    public class AvtcMethodDefAttribute : Attribute
    {
        private string description;
        public virtual string Description => description;
        private bool hasResult = false;
        public virtual bool HasResult => hasResult;

        //protected string DescriptionValue
        //{
        //    get
        //    {
        //        return description;
        //    }
        //    set
        //    {
        //        description = value;
        //    }
        //}

        public AvtcMethodDefAttribute()
        {
        }
        public AvtcMethodDefAttribute(string description)
        {
            this.description = description;
        }

        public AvtcMethodDefAttribute(string description, bool existResult)
        {
            this.description = description;
            this.hasResult = existResult;
        }
    }

}
