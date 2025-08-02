using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using NEAT_HARRIS_AUDIO.SDriver;
using System.Text.RegularExpressions;
using System.Data.OleDb;
using NEAT_HARRIS_AUDIO.UDFs;
using NEAT_HARRIS_AUDIO.WebReference;
//using DIXIE_TEST.WebReference;
using System.Web.Services;

namespace NEAT_HARRIS_AUDIO.SDriver
{
    public class SDriverX
    {
       // static clsWinSockClass g_winsock = new clsWinSockClass();   //全局 winsock 对象
        static bool g_bRecvFlag = false;     //服务器返回消息开关
        public static string g_sRecvMsg = "";    //服务器返回的消息
        public static UDF.ModelInfo g_modelInfo = new UDF.ModelInfo();   //查询的机种信息
        public static NEAT_HARRIS_AUDIO.WebReference.AVTC_webservice webService = new AVTC_webservice();

        #region SDriver 相关
        ///*++++++++++++++++++++++++++++++++++++++++++++++++++++
        //* SDriver 机种测试流程卡相关,查询或传递 PASS 信息
        //* --------------------------------------------------*/
        /// <summary>
        /// 初始化 SDriver
        /// </summary>
        /// <returns></returns>
        public static bool SDriverInit()
        {
           // if (g_winsock.SDinitialize(g_winsock.RCVTYPE_EVENT, "10.2.235.92", 6090, 6080) == false)
          //  {
          //      return false;
          //  }
          //  g_winsock.SDrcvMessage += new __clsWinSock_SDrcvMessageEventHandler(winsock_SDrcvMessage);
            return true;
        }
        /// <summary>
        /// 接收 SDriver 返回的消息
        /// </summary>
        /// <param name="ReplyMessage">SDriver 服务器返回的消息</param>
        private static void winsock_SDrcvMessage(string ReplyMessage)
        {
            g_sRecvMsg = ReplyMessage;
            g_bRecvFlag = true;
            //throw new NotImplementedException();
        }
        /// <summary>
        /// 站别查询函数,并返回机种的相关信息
        /// </summary>
        /// <param name="meseid">MESEID</param>
        /// <param name="sn">机台SN 序列号</param>
        /// <param name="user">用户名</param>
        /// <returns></returns>
        /// 
        public static bool STCK(string meseid, string sn, string user)
        {
            int iRetryTime = new int();
            string msg = string.Empty;
            UDF.ModelInfo modelInfoTmp = new UDF.ModelInfo();

            g_modelInfo = modelInfoTmp;
            g_bRecvFlag = false;
            g_sRecvMsg = "";
            msg = "STCK EQP=" + meseid + " SET_SERIAL_NO=" + sn + " CARRIER_NAME= USER=" + user + " TXN_DATE=(" + System.DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss") + ")";
            //g_winsock.SDsendMessage(msg);
            iRetryTime = 0;
            do
            {
                if (iRetryTime > 100) return false;
                iRetryTime++;
                Delay(100);
            } while (!g_bRecvFlag);
            modelInfoTmp.sSn = sn;
            modelInfoTmp.sMode = Regex.Match(g_sRecvMsg, @"(?<= MODE=).*(?= HOST_DATE=)").ToString().Trim();
            modelInfoTmp.sTv_offline = Regex.Match(g_sRecvMsg, @"(?<= TV_OFFLINE=).*(?= FINISH_TYPE=)").ToString().Trim();
            modelInfoTmp.sFinish_type = Regex.Match(g_sRecvMsg, @"(?<= FINISH_TYPE=).*(?= PRODUCTNAME=)").ToString().Trim();
            modelInfoTmp.sProductname = Regex.Match(g_sRecvMsg, @"(?<= PRODUCTNAME=).*(?= WORD=)").ToString().Trim();
            modelInfoTmp.sWord = Regex.Match(g_sRecvMsg, @"(?<= WORD=).*(?= PART_NO=)").ToString().Trim();
            modelInfoTmp.sPart_no = Regex.Match(g_sRecvMsg, @"(?<= PART_NO=).*(?= MODEL=)").ToString().Trim();
            modelInfoTmp.sModel = Regex.Match(g_sRecvMsg, @"(?<= MODEL=).*(?= SIMPLE_MODEL=)").ToString().Trim();
            modelInfoTmp.sSimple_model = Regex.Match(g_sRecvMsg, @"(?<= SIMPLE_MODEL=).*(?= RTN_CD=)").ToString().Trim();
            modelInfoTmp.sRtn_cd = Regex.Match(g_sRecvMsg, @"(?<= RTN_CD=).*(?= ERR_ENG_MSG=)").ToString().Trim();
            modelInfoTmp.sErr_eng_msg = Regex.Match(g_sRecvMsg, @"(?<= ERR_ENG_MSG=\().*(?=\) ERR_MSG=)").ToString().Trim();
            modelInfoTmp.sErr_msg = Regex.Match(g_sRecvMsg, @"(?<= ERR_MSG=\().*(?=\))").ToString().Trim();
            modelInfoTmp.sUseFlag = 0;
            g_modelInfo = modelInfoTmp;
            if (modelInfoTmp.sPart_no == string.Empty) return false;

            if ((modelInfoTmp.sPart_no.IndexOf("0395") != -1))
            {
                string sql = string.Empty;
                string strmac = string.Empty;
                bool bErr = new bool();
                string db = string.Empty;

                OleDbDataReader reader;
                sql = string.Format("select MDL_G_NAME  from Ccs_Lbl_Tmtmdl WHERE MDL_NAME = '" + modelInfoTmp.sPart_no + "'");
                bErr = Database.Oracle.ServerExecute(sql, out reader);
                if (bErr)
                {
                    reader.Read();
                    if (reader.HasRows)
                    {
                        SDriverX.g_modelInfo.sPart_no = reader[0].ToString();
                    }
                }
            }
            return true;
        }
        /// <summary>
        /// 机台序列号过站函数
        /// </summary>
        /// <param name="meseid">MESEID</param>
        /// <param name="sn">机台 SN 序列号</param>
        /// <param name="user">用户名</param>
        /// <param name="pf">'P' Or 'F'(PASS OR FAIL)</param>
        /// <param name="comment">注释</param>
        /// <returns></returns>
        /// 
        public static string errormsg = "";
        public static bool CHK_MES_ROUTE_Webservice(string meseid, string sn, string user)
        {
            int iRetryTime = new int();
            string msg = string.Empty;
            UDF.ModelInfo modelInfoTmp = new UDF.ModelInfo();

            g_modelInfo = modelInfoTmp;
            g_bRecvFlag = false;
            g_sRecvMsg = "";
            string RTN = string.Empty;

            // g_sRecvMsg = webService.SD_STCK(meseid, sn, user);
            g_sRecvMsg = webService.CHK_MES_ROUTE(meseid, sn);
            RTN = g_sRecvMsg.Replace(":", "");

            if (CheckResult(g_sRecvMsg, "result:false") == true)
            {
                g_sRecvMsg = g_sRecvMsg.Replace("result:false","");
                modelInfoTmp.sErr_msg = g_sRecvMsg;
                errormsg = g_sRecvMsg;
                g_modelInfo = modelInfoTmp;
                // modelInfoTmp.sErr_eng_msg = Regex.Match(g_sRecvMsg, @"(?<= sErr_msg\().*(?=\) sErr_msg)").ToString().Trim();
                return false;
            }
            else
            {
                //RTN
                modelInfoTmp.sSn = sn;
                modelInfoTmp.sMode = MidStrEx(RTN, "sMode", ",");
                modelInfoTmp.sMode = modelInfoTmp.sMode.Replace("\"", "");

                modelInfoTmp.sTv_offline = MidStrEx(RTN, "sTv_offline", ",");
                modelInfoTmp.sTv_offline = modelInfoTmp.sTv_offline.Replace("\"", "");

                modelInfoTmp.sFinish_type = MidStrEx(RTN, "sFinish_type", ",");
                modelInfoTmp.sFinish_type = modelInfoTmp.sFinish_type.Replace("\"", "");

                modelInfoTmp.sProductname = MidStrEx(RTN, "sProductname", ",");
                modelInfoTmp.sProductname = modelInfoTmp.sProductname.Replace("\"", "");

                modelInfoTmp.sWord = MidStrEx(RTN, "sWord", ",");
                modelInfoTmp.sWord = modelInfoTmp.sWord.Replace("\"", "");

                modelInfoTmp.sPart_no = MidStrEx(RTN, "sPart_no", ",");
                modelInfoTmp.sPart_no = modelInfoTmp.sPart_no.Replace("\"", "");

                modelInfoTmp.sModel = MidStrEx(RTN, "sModel", ",");
                modelInfoTmp.sModel = modelInfoTmp.sModel.Replace("\"", "");

                modelInfoTmp.sSimple_model = MidStrEx(RTN, "sSimple_model", ",");
                modelInfoTmp.sSimple_model = modelInfoTmp.sSimple_model.Replace("\"", "");

                modelInfoTmp.sRtn_cd = MidStrEx(RTN, "sRtn_cd", ",");
                modelInfoTmp.sRtn_cd = modelInfoTmp.sRtn_cd.Replace("\"", "");

                modelInfoTmp.sErr_msg = MidStrEx(RTN, "sErr_msg", ",");
                modelInfoTmp.sErr_msg = modelInfoTmp.sErr_msg.Replace("\"", "");
            }
            modelInfoTmp.sUseFlag = 0;
            g_modelInfo = modelInfoTmp;
            if (modelInfoTmp.sPart_no == string.Empty) return false;

            return true;
        }
        public static bool INS_MES_STATION_Webservice(string meseid, string sn, string errorCode)
        {
            
            int iRetryTime = new int();
            string msg = string.Empty;
            UDF.ModelInfo modelInfoTmp = new UDF.ModelInfo();

            g_modelInfo = modelInfoTmp;
            g_bRecvFlag = false;
            g_sRecvMsg = "";
            string RTN = string.Empty;

            // g_sRecvMsg = webService.SD_STCK(meseid, sn, user);
            g_sRecvMsg = webService.INS_MES_STATION(meseid, sn,"TestUser", errorCode);
            RTN = g_sRecvMsg.Replace(":", "");
            if (CheckResult(g_sRecvMsg, "result:true") == false)
            {
                g_sRecvMsg = g_sRecvMsg.Replace("result:false", "");
                modelInfoTmp.sErr_msg = g_sRecvMsg;
                errormsg = g_sRecvMsg;
                g_modelInfo = modelInfoTmp;
                // modelInfoTmp.sErr_eng_msg = Regex.Match(g_sRecvMsg, @"(?<= sErr_msg\().*(?=\) sErr_msg)").ToString().Trim();
                return false;
            }
            modelInfoTmp.sUseFlag = 0;
            g_modelInfo = modelInfoTmp;
            //if (modelInfoTmp.sPart_no == string.Empty) return false;

            return true;
        }
        public static bool INS_check_3T_Webservice(string meseid, string sn,string OKNG)
        {
            int iRetryTime = new int();
            string msg = string.Empty;
            ///// step 5.1set modelInfoTmp = new => modelInfoTmp.sn = null
            UDF.ModelInfo modelInfoTmp = new UDF.ModelInfo();

            g_modelInfo = modelInfoTmp;
            g_bRecvFlag = false;
            g_sRecvMsg = "";
            string RTN = string.Empty;

            /* public string INS_check_3T(
             string x_sn,
             string x_ST_ID, 
            string x_result, 
            string x_error_code, 
            string x_error_contect, 
            string user_id)
            */

            // g_sRecvMsg = webService.SD_STCK(meseid, sn, user);
            try
            {
                g_sRecvMsg = webService.INS_check_3T(sn, meseid, OKNG, "", "", "TestUser");
            }
            catch(Exception ex)
            {

                return false; 
            }
            //RTN = g_sRecvMsg.Replace(":", "");
            if (CheckResult(g_sRecvMsg, "result:true") == false)
            {
                g_sRecvMsg = g_sRecvMsg.Replace("result:false", "");
                modelInfoTmp.sErr_msg = g_sRecvMsg;
                errormsg = g_sRecvMsg;
                g_modelInfo = modelInfoTmp;
                // modelInfoTmp.sErr_eng_msg = Regex.Match(g_sRecvMsg, @"(?<= sErr_msg\().*(?=\) sErr_msg)").ToString().Trim();
                return false;
            }
            modelInfoTmp.sUseFlag = 0;
            g_modelInfo = modelInfoTmp;
            //if (modelInfoTmp.sPart_no == string.Empty) return false;

            return true;
        }

        public static bool CheckResult(string strSrouce, string pattern)
        {
            return Regex.Match(strSrouce, pattern).Success;
        }
        public static string MidStrEx(string sourse, string startstr, string endstr)
        {
            string result = string.Empty;
            int startindex, endindex;

            try
            {
                startindex = sourse.IndexOf(startstr);
                if (startindex == -1)
                    return result;
                string tmpstr = sourse.Substring(startindex + startstr.Length);
                endindex = tmpstr.IndexOf(endstr);
                if (endindex == -1)
                    return result;
                result = tmpstr.Remove(endindex);
            }
            catch (Exception ex)
            {
                //string Log.WriteLog("MidStrEx Err:" + ex.Message);
            }
            return result;
        }
        public static bool WBER(string meseid, string sn, string user, string pf, string comment)
        {
            int iRetryTime = new int();
            //int i = new int();
            string msg = string.Empty;

            g_bRecvFlag = false;
            g_sRecvMsg = "";
            msg = "WBER EQP=" + meseid + " SET_SERIAL_NO=" + sn + " PF=" + pf + " USER=" + user + " TXN_DATE=(" + System.DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss") + ") COMMENT=(NoCMT)";
            //g_winsock.SDsendMessage(msg);
            iRetryTime = 0;
            do
            {
                if (iRetryTime > 100) return false;
                iRetryTime++;
                Delay(100);
            } while (!g_bRecvFlag);
            g_modelInfo.sMode = Regex.Match(g_sRecvMsg, @"(?<= MODE=).*(?= HOST_DATE=)").ToString().Trim();
            g_modelInfo.sProductname = Regex.Match(g_sRecvMsg, @"(?<= PRODUCTNAME=).*(?= RTN_CD=)").ToString().Trim();
            g_modelInfo.sRtn_cd = Regex.Match(g_sRecvMsg, @"(?<= RTN_CD=).*(?= ERR_ENG_MSG=)").ToString().Trim();
            g_modelInfo.sErr_eng_msg = Regex.Match(g_sRecvMsg, @"(?<= ERR_ENG_MSG=\().*(?=\) ERR_MSG=)").ToString().Trim();
            g_modelInfo.sErr_msg = Regex.Match(g_sRecvMsg, @"(?<= ERR_MSG=\().*(?=\))").ToString().Trim();
            if (g_modelInfo.sRtn_cd != "0") return false;

            return true;
        }

        /// <summary>
        /// 延时函数,单位毫秒,精度 40毫秒
        /// </summary>
        /// <param name="milliSecond">要延时的毫秒数</param>
        public static void Delay(int milliSecond)
        {
            if (milliSecond <= 0) return;
            int i = new int();
            int j = (int)(milliSecond / 40);
            do
            {
                i++;
                System.Windows.Forms.Application.DoEvents();
                System.Threading.Thread.Sleep(40);
            } while (i < j);
        }
        #endregion
    }
}
