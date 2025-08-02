using System;
using System.Collections.Generic;
using System.Diagnostics.Eventing.Reader;
using System.Linq;
using System.Text;
using CommonDefine;

namespace AvtcExFunc
{
    
    public class ExKeithley2400
    {
        [EventIgnoreFlag] //use IsSpecialName to ignore
        public event Action<string> Event2;  // rdktest
        [EventIgnoreFlag]
        public static event Action<string> Event1;  // rdktest
        public static double staticVar = 99.9;  // rdktest
        public string strDyn = "dynamic";  // rdktest
        public static DllResult InfoCheck(string strIn, string strCmp)
        {
            DllResult rtn = new DllResult();
            //strIn = "KEITHLEY INSTRUMENTS INC.,MODEL 2400,1217188,C30   Mar 17 2006 09:29:29/A"
            string[] rtnData = strIn.Split(',');
            if (rtnData.Length == 4)
            {
                if (rtnData[1].Equals(strCmp))
                {
                    rtn.State = TestStatus.OK;
                }
                else
                {
                    rtn.State = TestStatus.NG;
                    rtn.ErrMsg = $"InfoCheck2-{rtnData[1]} != {strCmp}";
                }
            }
            else
            {
                rtn.State = TestStatus.NG;
                rtn.ErrMsg = $"InfoCheck-rtnData.Length != 4";
            }
            if (Event1 != null)  // rdktest
                Event1(rtnData[1]);
            return rtn;
        }

        public DllResult InfoCheck2(string strIn, string strCmp)
        {
            DllResult rtn = new DllResult();
            //strIn = "KEITHLEY INSTRUMENTS INC.,MODEL 2400,1217188,C30   Mar 17 2006 09:29:29/A"
            string[] rtnData = strIn.Split(',');
            if (rtnData.Length == 4)
            {
                if (rtnData[1].Equals(strCmp))
                {
                    rtn.State = TestStatus.OK;
                }else
                {
                    rtn.State = TestStatus.NG;
                    rtn.ErrMsg = $"InfoCheck2-{rtnData[1]} != {strCmp}";
                }
            }
            else
            {
                rtn.State = TestStatus.NG;
                rtn.ErrMsg = $"InfoCheck2-rtnData.Length != 4";
            }
            if (Event2 != null)  // rdktest
                Event2(rtnData[1]);
            return rtn;
        }

        public static DllResult OutputCheck(string strIn, string strCmp)
        {
            DllResult rtn = new DllResult();
            try
            {
                strIn = strIn.Replace("\r", "");
                if (strIn.Equals(strCmp))
                {
                    rtn.State = TestStatus.OK;
                }
                else
                {
                    rtn.State = TestStatus.NG;
                    rtn.ErrMsg = $"OutputCheck-{strIn} != {strCmp}";
                }
            }
            catch (Exception ex)
            {

            }
            return rtn;
        }

        //public static DllResult CompareVoltCurr(string strIn, string upLoLmt, KeithleyMeter meterData)
        //{
        //    DllResult rtn = new DllResult(TestStatus.NG);
        //    //strIn = "+3.000000E+01,+5.000984E-05,+9.910000E+37,+1.299554E+04,+2.151600E+04"
        //    string[] rtnData = strIn.Split(',');
        //    string[] voltCurrLmt = upLoLmt.Split(',');
        //    try
        //    {   //3 method
        //        //double[] rtnData = arrStr.Select(double.Parse).ToArray(); //method-1
        //        //double?[] rtnData3 = Array.ConvertAll(arrStr, TryParseInt32); //method-2
        //        double[] inData = Array.ConvertAll(rtnData, Convert.ToDouble); //method-3
        //        double[] lmtData = Array.ConvertAll(voltCurrLmt, Convert.ToDouble);

        //        if (inData.Length >= 4 && lmtData.Length == 4)
        //        {
        //            meterData.VoltHiLmt = lmtData[0];
        //            meterData.VoltLoLmt = lmtData[1];
        //            meterData.CurrentHiLmt = lmtData[2];
        //            meterData.CurrentLoLmt = lmtData[3];

        //            meterData.Volt = inData[0];
        //            meterData.Current = inData[1];
                    
        //            if (meterData.Volt <= meterData.VoltHiLmt && meterData.Volt >= meterData.VoltLoLmt)
        //                rtn.State = TestStatus.OK;
        //            else
        //                rtn.ErrMsg = $"CompareVoltCurr-Volt: {meterData.Volt} > {meterData.VoltHiLmt} or < {meterData.VoltLoLmt}\n";
                    
        //            if (meterData.Current <= meterData.CurrentHiLmt && meterData.Current >= meterData.CurrentLoLmt)
        //                rtn.State = TestStatus.OK;
        //            else
        //                rtn.ErrMsg += $"CompareVoltCurr-Current: {meterData.Current} > {meterData.CurrentHiLmt} or < {meterData.CurrentLoLmt}\n";
        //        }
        //        else
        //        {
        //            rtn.State = TestStatus.NG;
        //            rtn.ErrMsg = $"CompareVoltCurr-inData.Length < 4";
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //    }
        //    return rtn;
        //}
    }
}
