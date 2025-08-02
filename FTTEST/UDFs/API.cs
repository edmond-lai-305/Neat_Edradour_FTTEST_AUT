using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using NEAT_HARRIS_AUDIO;
using NEAT_HARRIS_AUDIO.UDFs;
using NEAT_HARRIS_AUDIO.AppConfig;
using System.IO;
using System.Threading;
using System.Drawing;
using System.Windows.Forms;

using System.Text.RegularExpressions;
using System.Diagnostics;
using System.Data.SqlClient;
using System.Runtime.InteropServices;
using System.Data.OleDb;
using NEAT_HARRIS_AUDIO.Database;
using NEAT_HARRIS_AUDIO.SDriver;
using Microsoft.Office.Interop.Excel;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;


namespace NEAT_HARRIS_AUDIO.UDFs
{
    public class API { }

}

namespace NEAT_HARRIS_AUDIO
{
    public partial class FormMain
    {
        /// <summary>
        /// 延时函数,单位毫秒,精度 40毫秒
        /// </summary>
        /// <param name="milliSecond">要延时的毫秒数</param>
        public int cmd_Delay;
        public static void Delay(int milliSecond)
        {
            if (milliSecond <= 0) return;
            int i = new int();
            int j = (int)(milliSecond / 40);
            do
            {
                i++;
                System.Windows.Forms.Application.DoEvents();
                Thread.Sleep(40);
            } while (i < j);
        }
        public DateTime GetComputerStartTime()
        {
            int result = Environment.TickCount & Int32.MaxValue;     //获取系统启动后运行的毫秒数
            TimeSpan m_WorkTimeTemp = new TimeSpan(Convert.ToInt64(Convert.ToInt64(result) * 10000));
            //this.toolStripStatusLabel3.Text = "系统开机时间：" + Convert.ToString(m_WorkTimeTemp + "秒");
            DateTime startTime = System.DateTime.Now.AddDays(m_WorkTimeTemp.Days);
            startTime = startTime.AddHours(-m_WorkTimeTemp.Hours);
            startTime = startTime.AddMinutes(-m_WorkTimeTemp.Minutes);
            startTime = startTime.AddSeconds(-m_WorkTimeTemp.Seconds);
            //MessageBox.Show(startTime.ToString());
            return startTime;   //返回转换后的时间
        }
        //public bool AutoWrite(ref string returnString, [string sn = ], [string eth = ], [string did = ], [string signatureKey = ], [string snWriteCmdId = 1474], [string snReadCmdId = 1475], [string ethWriteCmdId = 147a], [string ethReadCmdId = 147b], [string didWriteCmdId = 149e], [string didReadCmdId = 149d], [string signatureKeyWriteCmdId = 120a], [string signatureKeyReadCmdId = 120e]) 
        //{

        //    return true;
        //}

        /// <summary>
        /// 写log文件
        /// </summary>
        /// <param name="fileName">文件名(不包含路径)</param>
        /// <param name="text">文本信息</param>
        public static void WriteLog(string fileName, string text)
        {
            StreamWriter sWrite = new StreamWriter(System.Windows.Forms.Application.StartupPath + "\\" + fileName, true);
            sWrite.WriteLine(text);
            sWrite.Close();
        }
        /// <summary>
        /// 清空流程信息显示
        /// </summary>
        private void ClearMsg()
        {
            listBoxSetup.Items.Clear();
            return;
        }

       
        /// <summary>
        /// 消息通知函数，更新界面提示
        /// </summary>
        /// <param name="msg">要显示的提示信息</param>
        /// <param name="col">自定义的工作颜色</param>
        private void SetMsg(string msg, UDF.COLOR col)
        {
            msg = msg ?? "[空消息。这可能是程序的1个bug或错误，请向 TE 报告此问题。]";
            if (col == UDF.COLOR.FAIL)  //记录失败记录到本地 log文件
            {
                WriteLog(g_sLogFileName, System.DateTime.Now.ToString("HH:mm:ss") + "\t" + textBoxSn.Text.Trim().ToUpper() + "\tFAIL\tMSG(" + msg + ")");
            }

            //if (msg.Length > 16)    //调节信息提示框字体大小，根据内容量
            //{
            //    labelMsgtip.Font = new System.Drawing.Font("宋体", g_fHeightScaling * 14F, System.Drawing.FontStyle.Bold);
            //}
            //else
            //{
            //    labelMsgtip.Font = new System.Drawing.Font("宋体", g_fHeightScaling * 26F, System.Drawing.FontStyle.Bold);
            //}
            labelMsgtip.Text = msg;
            savelogs("[" + DateTime.Now + "] " + msg);
            switch (col)
            {
                case UDF.COLOR.PASS:
                    this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(136)))), ((int)(((byte)(255)))), ((int)(((byte)(136)))));
                    break;
                case UDF.COLOR.FAIL:
                    this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(136)))), ((int)(((byte)(136)))));
                    break;
                case UDF.COLOR.WORK:
                    this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(128)))), ((int)(((byte)(128)))), ((int)(((byte)(255)))));
                    break;
                case UDF.COLOR.WORK2:
                    this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(163)))), ((int)(((byte)(73)))), ((int)(((byte)(164)))));
                    break;
                case UDF.COLOR.WARN:
                    this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(201)))), ((int)(((byte)(14)))));
                    break;
                default:
                    break;
            }
            //if (listBoxSetup.Items.Count > 100)
            //{
            //    listBoxSetup.Items.Clear();
            //}
            listBoxSetup.Items.Add((listBoxSetup.Items.Count + 1) + ": " + msg);
            listBoxSetup.SelectedIndex = listBoxSetup.Items.Count - 1;
            return;
        }
        private void SetMsgCntA1T5App(string msg, UDF.COLOR col)
        {
            msg = msg ?? "[空消息。这可能是程序的1个bug或错误，请向 TE 报告此问题。]";
            if (col == UDF.COLOR.FAIL)  //记录失败记录到本地 log文件
            {
                WriteLog(g_sLogFileName, System.DateTime.Now.ToString("HH:mm:ss") + "\t" + textBoxSn.Text.Trim().ToUpper() + "\tFAIL\tMSG(" + msg + ")");
            }

            //if (msg.Length > 16)    //调节信息提示框字体大小，根据内容量
            //{
            //    labelMsgtip.Font = new System.Drawing.Font("宋体", g_fHeightScaling * 14F, System.Drawing.FontStyle.Bold);
            //}
            //else
            //{
            //    labelMsgtip.Font = new System.Drawing.Font("宋体", g_fHeightScaling * 26F, System.Drawing.FontStyle.Bold);
            //}
            labelMsgtip.Text = msg;
            //savelogs("[" + DateTime.Now + "] " + msg);
            switch (col)
            {
                case UDF.COLOR.PASS:
                    this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(136)))), ((int)(((byte)(255)))), ((int)(((byte)(136)))));
                    break;
                case UDF.COLOR.FAIL:
                    this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(136)))), ((int)(((byte)(136)))));
                    break;
                case UDF.COLOR.WORK:
                    this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(128)))), ((int)(((byte)(128)))), ((int)(((byte)(255)))));
                    break;
                case UDF.COLOR.WORK2:
                    this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(163)))), ((int)(((byte)(73)))), ((int)(((byte)(164)))));
                    break;
                case UDF.COLOR.WARN:
                    this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(201)))), ((int)(((byte)(14)))));
                    break;
                default:
                    break;
            }
            //if (listBoxSetup.Items.Count > 100)
            //{
            //    listBoxSetup.Items.Clear();
            //}
            listBoxSetup.Items.Add((listBoxSetup.Items.Count + 1) + ": " + msg);
            listBoxSetup.SelectedIndex = listBoxSetup.Items.Count - 1;
            return;
        }
        /// <summary>
        /// 逻辑十六进制字符串 至 二进制命令转换
        /// 自动测算数据长度
        /// </summary>
        /// <param name="str">字符串命令</param>
        private void StrToCmd(string str)
        {
            string strBuf = string.Empty;
            int len = new int();
            int crc = new int();
            int tepmCRC = 0;

            strBuf = str.Replace(" ", "");
            len = Convert.ToInt32(strBuf.Length/2);

            for (int k = 1; k < len ; k++)
            {
                tepmCRC = tepmCRC + Convert.ToByte("0x" + strBuf.Substring(k * 2, 2), 16);
            }
            crc = 256 * (tepmCRC / 256 + 1) - tepmCRC;
            if (crc == 256)
            {
               crc = 0;
            }
            if (Convert.ToString(crc, 16).Length == 1)
            {
                strBuf = strBuf + "0" + Convert.ToString(crc, 16) + "FE";
            }
            else
            {
                strBuf = strBuf + Convert.ToString(crc, 16) + "FE";
            }
            for (int i = 0; i < len + 2; i++)
            {
                g_byCmdBuf[i] = Convert.ToByte("0x" + strBuf.Substring(i * 2, 2), 16);
            }
            return;
        }
        private void StrTo_TW_Cmd(string str)
        {
            string strBuf = string.Empty;
            int len = new int();

            strBuf = str.Replace(" ", "");
            len = Convert.ToInt32(strBuf.Length / 2);

            for (int i = 0; i < len; i++)
            {
                g_byCmdBuf[i] = Convert.ToByte("0x" + strBuf.Substring(i * 2, 2), 16);
            }
            return;
        }

        /// <summary>
        /// 逻辑十六进制字符串 至 二进制命令转换
        /// </summary>
        /// <param name="str">字符串命令</param>
        /// <param name="len">命令字节长度</param>
        private void StrToCmd(string str, int len)
        {
            string strBuf = string.Empty;
            strBuf = str.Replace(" ", "");
            for (int i = 0; i < len - 1; i++)
            {
                g_IOCmdBuf[i] = Convert.ToByte("0x" + strBuf.Substring(i * 2, 2), 16);
            }
            return;
        }
        /// <summary>
        /// 串口发送与接收函数
        /// </summary>
        /// <param name="cmd">包含指令的字节数组</param>
        /// <param name="len">命令字节长度</param>
        /// <param name="cycle
        /// ">延时参数,50毫秒的倍数</param>
        /// <param name="rtnLen">指定接收到的回传值字节长度</param>
        /// <param name="rtn">接收到的回传值数组</param>
        /// <returns></returns>
        private bool WriteRs232Command_XM(byte[] cmd, int len, int cycleDelay, int rtnLen, out byte[] rtn)
        {
            //textBoxAck.Text = "";   //清空 ACK 框内容
            rtn = null;
            //if (g_bCmdWorkFlag) return false;
            g_bCmdWorkFlag = true;
            g_bPortErr = false;

            int i = new int();
            //int j = new int();
            int retryCount = new int();
            byte[] cmdBuf = new byte[len];
            byte[] tmp = new byte[256];
            byte[] rtack = new byte[len];

            if (serialPortTV.IsOpen == false)
            {
                try
                {
                    serialPortTV.Open();
                }
                catch (Exception e)
                {
                    g_bCmdWorkFlag = false;
                    g_bPortErr = true;
                    MessageBox.Show(null, e.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
            }

            for (i = 0; i < len; i++)
            {
                cmdBuf[i] = cmd[i];
            }
            //cmdBuf[len - 1] = 0;
            //j = 0;
            ////calc checksum
            //for (i = 0; i < len - 1; i++)
            //{
            //    j = j ^ (int)cmdBuf[i];
            //}
            //cmdBuf[len - 1] = (byte)j;

            g_sCmdRtnHexText = "CMD:";
            for (i = 0; i < len; i++)
            {
                g_sCmdRtnHexText = g_sCmdRtnHexText + string.Format(" {0:X02}", cmdBuf[i]);
            }
            //textBoxAck.Text = g_sCmdRtnHexText;   //输出到窗口界面 CMD/ACK 框;
            textBoxAck.AppendText("CMD:\r\n" + g_sCmdRtnHexText + "\r\n"); //cmd

            serialPortTV.DiscardInBuffer();
            serialPortTV.DiscardOutBuffer();
            serialPortTV.WriteTimeout = 5000;
            serialPortTV.ReadTimeout = 5000;
            try
            {
                serialPortTV.Write(cmdBuf, 0, len); //write cmd
            }
            catch (Exception e)
            {
                g_bCmdWorkFlag = false;
                MessageBox.Show(null, "写入串口指令失败\n" + e.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }

            i = Convert.ToInt32(comboBoxCmdDelay.SelectedItem.ToString());
            Delay(i);
            System.Windows.Forms.Application.DoEvents();
            Thread.Sleep(20);

            try
            {
                do
                {
                    retryCount += 1;
                    if (retryCount > 100)
                    {
                        serialPortTV.Write(cmd, 0, len); //write rtk cmd

                        //if (serialPortTV.IsOpen == true) serialPortTV.Close();
                        g_bCmdWorkFlag = false;
                        return false;
                    }
                    System.Windows.Forms.Application.DoEvents(); //处理消息队列
                    Thread.Sleep(cycleDelay);
                    if (g_iCmdDelay != 0)
                    {
                        System.Windows.Forms.Application.DoEvents();
                        Delay(g_iCmdDelay);
                        g_iCmdDelay = 0;
                    }
                } while (serialPortTV.BytesToRead < rtnLen);
                serialPortTV.Read(tmp, 0, rtnLen);  //get ack
            }
            catch (Exception e)
            {
                g_bCmdWorkFlag = false;
                MessageBox.Show(null, "Get ACK Fail\n" + e.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
            rtn = tmp;
            for (i = 0; i < len; i++)
            {
                rtack[i] = tmp[i];
            }
            serialPortTV.Write(rtack, 0, len); //write rtk cmd

            g_sCmdRtnHexText = "ACK:";
            for (i = 0; i < rtnLen; i++)
            {
                g_sCmdRtnHexText = g_sCmdRtnHexText + string.Format(" {0:X02}", tmp[i]);
            }
            g_sCmdRtnHexText = g_sCmdRtnHexText.Trim();

            //textBoxAck.Text = textBoxAck.Text + g_sCmdRtnHexText;   //输出到窗口界面 CMD/ACK 框
            textBoxAck.AppendText("ACK:\r\n" + g_sCmdRtnHexText + "\r\n");

            if (g_bRTACKFlag == true)
            {
                if ((tmp[0] != cmd[0]) || (tmp[2] != cmd[2]) || (tmp[3] != cmd[3]) || (tmp[11] != cmd[2]) || (tmp[12] != cmd[3]) || (tmp[13] != 1) || (tmp[14] != 0))
                {
                    g_bCmdWorkFlag = false;
                    return false;
                }
            }
            else
            {
                if ((tmp[0] != cmd[0]) || (tmp[2] != cmd[2]) || (tmp[3] != cmd[3]) || (tmp[11] != cmd[2]) || (tmp[12] != cmd[3]))
                {
                    g_bCmdWorkFlag = false;
                    return false;
                }
            }
            if (serialPortTV.IsOpen) serialPortTV.Close();
            g_bCmdWorkFlag = false;
            return true;
        }


        private bool WriteRs232Command_XM_ACK(byte[] cmd, int len, int cycleDelay)
        {
            //if (g_bCmdWorkFlag) return false;
            g_bCmdWorkFlag = true;
            g_bPortErr = false;
            int i = new int();
            byte[] ComReceiveBuffer = new byte[500];
            byte[] bData = new byte[500];
            byte[] cmdBuf = new byte[len];
            byte[] tmp = new byte[256];
            byte[] rtack = new byte[len];
            byte[] btack = new byte[8];

            if (serialPortTV.IsOpen == false)
            {
                try
                {
                    serialPortTV.Open();
                }
                catch (Exception e)
                {
                    g_bCmdWorkFlag = false;
                    g_bPortErr = true;
                    MessageBox.Show(null, e.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
            }
            serialPortTV.DiscardInBuffer();
            serialPortTV.DiscardOutBuffer();
            serialPortTV.WriteTimeout = 5000;
            serialPortTV.ReadTimeout = 5000;

            g_sCmdRtnHexText = "CMD:";
            for (i = 0; i < len; i++)
            {
                cmdBuf[i] = cmd[i];
                g_sCmdRtnHexText = g_sCmdRtnHexText + string.Format(" {0:X02}", cmdBuf[i]);
            }
            textBoxAck.AppendText("CMD:\r\n" + g_sCmdRtnHexText + "\r\n"); ////输出到窗口界面 CMD/ACK 框;
            System.Windows.Forms.Application.DoEvents();
            Thread.Sleep(20);

            try
            {
                serialPortTV.Write(cmdBuf, 0, len); //write cmd
            }
            catch (Exception e)
            {
                g_bCmdWorkFlag = false;
                MessageBox.Show(null, "写入串口指令失败\n" + e.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }

            Thread.Sleep(cycleDelay);
            return true;
        }
        private bool WriteRs232CommandMI(byte[] cmd, int len, int cycleDelay, int rtnLen, out byte[] rtn)
        {
            rtn = null;
            //if (g_bCmdWorkFlag) return false;
            g_bCmdWorkFlag = true;
            g_bPortErr = false;
            bool bCmdOK = false;
            int i = new int();
            int ii = new int();
            int j = new int();
            int Marki = new int();
            byte[] ComReceiveBuffer = new byte[500];
            byte[] bData = new byte[500];
            int nLenBuffer2 = new int();
            int retryCount = new int();
            byte[] cmdBuf = new byte[len];
            byte[] tmp = new byte[256];
            byte[] rtack = new byte[len];
            byte[] btack = new byte[10];

            if (serialPortTV.IsOpen == false)
            {
                try
                {
                    serialPortTV.Open();
                }
                catch (Exception e)
                {
                    g_bCmdWorkFlag = false;
                    g_bPortErr = true;
                    MessageBox.Show(null, e.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
            }
            g_sCmdRtnHexText = "CMD:";
            for (i = 0; i < len; i++)
            {
                cmdBuf[i] = cmd[i];
                g_sCmdRtnHexText = g_sCmdRtnHexText + string.Format(" {0:X02}", cmdBuf[i]);
            }
            textBoxAck.AppendText("CMD:\r\n" + g_sCmdRtnHexText + "\r\n"); ////输出到窗口界面 CMD/ACK 框;
            serialPortTV.DiscardInBuffer();
            serialPortTV.DiscardOutBuffer();
            serialPortTV.WriteTimeout = 5000;
            serialPortTV.ReadTimeout = 5000;
            try
            {
                serialPortTV.Write(cmdBuf, 0, len); //write cmd
            }
            catch (Exception e)
            {
                g_bCmdWorkFlag = false;
                MessageBox.Show(null, "写入串口指令失败\n" + e.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            //i = Convert.ToInt32(comboBoxCmdDelay.SelectedItem.ToString());
            //Delay(i);
            System.Windows.Forms.Application.DoEvents();
            Thread.Sleep(5);

            try
            {
                do
                {
                    System.Windows.Forms.Application.DoEvents(); //处理消息队列
                    Thread.Sleep(cycleDelay);
                    retryCount += 1;
                    if (retryCount > 100)
                    {
                        serialPortTV.Write(cmd, 0, len); //write rtk cmd
                        if (serialPortTV.IsOpen == true) serialPortTV.Close();
                        g_bCmdWorkFlag = false;
                        return false;
                    }
                    int nLenBuffer = serialPortTV.BytesToRead;
                    serialPortTV.Read(tmp, 0, rtnLen);  //get ack
                    if (nLenBuffer > rtnLen)
                    {
                        rtn = tmp;
                        for (i = 0; i < nLenBuffer; i++)
                        {
                            ComReceiveBuffer[i] = tmp[i];
                            nLenBuffer2++;
                        }
                    }
                    if (nLenBuffer2 < rtnLen)
                    {
                        bCmdOK = false;
                    }
                    else
                    {
                        for (i = 0; i < nLenBuffer2; i++)
                        {
                            if (ComReceiveBuffer[i] == 121 && ComReceiveBuffer[i + 2] == cmd[2] && ComReceiveBuffer[i + 3] == cmd[3] && ComReceiveBuffer[i + 8] == 254)
                            {
                                for (j = 0; j < 10; j++)
                                {
                                    btack[j] = ComReceiveBuffer[j];
                                }
                                if (WriteRs232Command_XM_ACK(btack, 9, 20) == false)
                                {
                                    return false;
                                }
                                Marki = i;
                                bCmdOK = true;
                                goto CMDPASS; //退出for循环
                            }
                            else
                            {
                                bCmdOK = false;
                            }
                            ii = nLenBuffer2 - rtnLen;
                            if  (i >=ii)
                            {
                                bCmdOK = false;
                                continue; //退出for循环
                            }
                        }
                    }
                } 
                while (bCmdOK==true);
                //serialPortTV.Read(tmp, 0, rtnLen);  //get ack
            }
            catch (Exception e)
            {
                g_bCmdWorkFlag = false;
                //MessageBox.Show(null, "Get ACK Fail\n" + e.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                SetMsg("Get RETURE ACK ...." + e.Message, UDF.COLOR.FAIL );
                g_bCmdWorkFlag = false;
                if (serialPortTV.IsOpen) serialPortTV.Close();
                return false;
            }
            //rtn = tmp;
            CMDPASS:

            for (i = 0; i < len; i++)
            {
                rtack[i] = tmp[i];
            }
            serialPortTV.Write(rtack, 0, len); //write rtk cmd

            g_sCmdRtnHexText = "ACK:";
            for (i = 0; i < rtnLen; i++)
            {
                g_sCmdRtnHexText = g_sCmdRtnHexText + string.Format(" {0:X02}", tmp[i]);
            }
            g_sCmdRtnHexText = g_sCmdRtnHexText.Trim();

            //textBoxAck.Text = textBoxAck.Text + g_sCmdRtnHexText;   //输出到窗口界面 CMD/ACK 框
            textBoxAck.AppendText("ACK:\r\n" + g_sCmdRtnHexText + "\r\n");

            if (g_bRTACKFlag == true)
            {
                if ((tmp[0] != cmd[0]) || (tmp[2] != cmd[2]) || (tmp[3] != cmd[3]) || (tmp[11] != cmd[2]) || (tmp[12] != cmd[3]) || (tmp[13] != 1) || (tmp[14] != 0))
                {
                    g_bCmdWorkFlag = false;
                    if(serialPortTV.IsOpen) serialPortTV.Close();
                    return false;
                }
            }
            else
            {
                if ((tmp[0] != cmd[0]) || (tmp[2] != cmd[2]) || (tmp[3] != cmd[3]) || (tmp[11] != cmd[2]) || (tmp[12] != cmd[3]))
                {
                    g_bCmdWorkFlag = false;
                    if(serialPortTV.IsOpen) serialPortTV.Close();
                    return false;
                }
            }
            if (serialPortTV.IsOpen) serialPortTV.Close();
            g_bCmdWorkFlag = false;
            return true;
        }
        private Boolean WriteRS232CommandMI (byte[] btData, int nLen, int nByteDelay, int nRecLen, out byte[] VarReturn)
        {
            byte[] btACK = new byte[9];
            VarReturn = null;

            if (serialPortTV.IsOpen == false)
            {
                try
                {
                    serialPortTV.Open();
                }
                catch (Exception err1)
                {
                    MessageBox.Show(null, err1.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
            }

            int i = new int();
            //int j = new int();
            int retryCount = 0;
            byte[] Tbyte = new byte[nLen];
            byte[] tmp = new byte[256];


            g_sCmdRtnHexText = "CMD:";
            for (i = 0; i < nLen; i++)
            {
                Tbyte[i] = btData[i];
                g_sCmdRtnHexText = g_sCmdRtnHexText + string.Format(" {0:X02}", btData[i]);
            }
            textBoxAck.AppendText("CMD:\r\n" + g_sCmdRtnHexText + "\r\n"); ////输出到窗口界面 CMD/ACK 框;
            savelogs("CMD:\r\n" +"[" + DateTime.Now +"]" + g_sCmdRtnHexText);
            serialPortTV.DiscardInBuffer();
            serialPortTV.DiscardOutBuffer();
            serialPortTV.WriteTimeout = 2500;
            serialPortTV.ReadTimeout = 5000;

            try
            {
                serialPortTV.Write(Tbyte, 0, nLen);
            }
            catch (Exception ex)
            {
                SetMsg("发送指令失败，请检查通讯线。" +ex.Message , UDF.COLOR.FAIL);
                return false;
            }
            Thread.Sleep(10);
            try
            {
                do
                {
                    retryCount += 1;
                    if (retryCount > 150)
                    {
                        return false;
                    }
                    System.Windows.Forms.Application.DoEvents();
                    Thread.Sleep(nByteDelay);
                    if (cmd_Delay != 0)
                    {
                        Delay(cmd_Delay);
                        cmd_Delay = 0;
                    }
                } while (serialPortTV.BytesToRead < nRecLen);
                serialPortTV.Read(tmp, 0, nRecLen);
            }
            catch (Exception err1)
            {
                MessageBox.Show(null, err1.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            VarReturn = tmp;

            g_sCmdRtnHexText = "ACK:";
            for (i = 0; i < nRecLen; i++)
            {
                g_sCmdRtnHexText = g_sCmdRtnHexText + string.Format(" {0:X02}", VarReturn[i]);
            }
            g_sCmdRtnHexText = g_sCmdRtnHexText.Trim();

            //textBoxAck.Text = textBoxAck.Text + g_sCmdRtnHexText;   //输出到窗口界面 CMD/ACK 框
            textBoxAck.AppendText("ACK:\r\n" + g_sCmdRtnHexText + "\r\n");
            savelogs("ACK:\r\n" + "[" + DateTime.Now + "]" + g_sCmdRtnHexText);
            if (g_bRTACKFlag == true)
            {

                if ((tmp[0] != VarReturn[0]) || (tmp[2] != VarReturn[2]) || (tmp[3] != VarReturn[3]) || (VarReturn[11] != tmp[2]) || (VarReturn[12] != tmp[3]) || (VarReturn[13] != 1) || (VarReturn[14] != 0))
                {
                    g_bCmdWorkFlag = false;
                    if (serialPortTV.IsOpen) serialPortTV.Close();
                    return false;
                }
                else
                {
                    for (i = 0; i < 9; i++)
                    {
                        btACK[i] = VarReturn[i];
                    }
                    if (WriteRs232CommandMIACK(btACK, 9, 10) == false)
                    {
                        SetMsg("SET REACK CMD FAIL", UDF.COLOR.FAIL);
                        return false;
                    }
                }
            }
            else
            {
                if ((tmp[0] != VarReturn[0]) || (tmp[2] != VarReturn[2]) || (tmp[3] != VarReturn[3]) || (VarReturn[11] != tmp[2]) || (VarReturn[12] != tmp[3]))
                {
                    g_bCmdWorkFlag = false;
                    if (serialPortTV.IsOpen) serialPortTV.Close();
                    return false;
                }
                else
                {
                    for (i = 0; i < 9; i++)
                    {
                        btACK[i] = VarReturn[i];
                    }
                    if (WriteRs232CommandMIACK(btACK, 9, 10) == false)
                    {
                        SetMsg("SET REACK CMD FAIL", UDF.COLOR.FAIL);
                        return false;
                    }
                }
            }
            if (serialPortTV.IsOpen) serialPortTV.Close();
            g_bCmdWorkFlag = false;
            return true;
        }

        private Boolean WriteRs232CommandMIACK(byte[] btData, int nLen, int nByteDelay)
        {
            if (serialPortTV.IsOpen == false)
            {
                try
                {
                    serialPortTV.Open();
                }
                catch (Exception err1)
                {
                    MessageBox.Show(null, err1.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
            }

            int i = new int();
            //int j = new int();
            //int retryCount = 0;
            byte[] Tbyte = new byte[nLen];
            byte[] tmp = new byte[256];
            for (i = 0; i < nLen; i++)
            {
                Tbyte[i] = btData[i];
            }

            serialPortTV.DiscardInBuffer();
            serialPortTV.DiscardOutBuffer();
            serialPortTV.WriteTimeout = 2500;
            serialPortTV.ReadTimeout = 5000;

            try
            {
                serialPortTV.Write(Tbyte, 0, nLen);
            }
            catch (Exception err1)
            {
                SetMsg("发送指令失败，请检查通讯线。"+ err1.Message , UDF.COLOR.FAIL);
                return false;
            }
            return true;
        }
        private Boolean WriteRS232CommandTW(byte[] btData, int nLen, int nByteDelay, int nRecLen, out string ReACK)
        {
            ReACK ="";
            byte[] VarReturn = new byte[256];
            VarReturn = null;

            if (serialPortTV.IsOpen == false)
            {
                try
                {
                    serialPortTV.Open();
                }
                catch (Exception err1)
                {
                    MessageBox.Show(null, err1.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false ;
                }
            }

            int i = new int();
            int retryCount = 0;
            byte[] Tbyte = new byte[nLen];
            byte[] tmp = new byte[256];


            g_sCmdRtnHexText = "CMD:";
            for (i = 0; i < nLen; i++)
            {
                Tbyte[i] = btData[i];
                g_sCmdRtnHexText = g_sCmdRtnHexText + string.Format(" {0:X02}", btData[i]);
            }
            textBoxAck.AppendText("CMD:\r\n" + g_sCmdRtnHexText + "\r\n"); ////输出到窗口界面 CMD/ACK 框;
            savelogs("CMD:\r\n" + "[" + DateTime.Now + "]" + g_sCmdRtnHexText);
            serialPortTV.DiscardInBuffer();
            serialPortTV.DiscardOutBuffer();
            serialPortTV.WriteTimeout = 2500;
            serialPortTV.ReadTimeout = 5000;

            try
            {
                serialPortTV.Write(Tbyte, 0, nLen);
            }
            catch (Exception ex)
            {
                SetMsg("发送指令失败，请检查通讯线。" + ex.Message, UDF.COLOR.FAIL);
                return false;
            }
            Thread.Sleep(10);
            try
            {
                do
                {
                    retryCount += 1;
                    if (retryCount > 150)
                    {
                        return false;
                    }
                    System.Windows.Forms.Application.DoEvents();
                    Thread.Sleep(nByteDelay);
                    if (cmd_Delay != 0)
                    {
                        Delay(cmd_Delay);
                        cmd_Delay = 0;
                    }
                } while (serialPortTV.BytesToRead < nRecLen);
                serialPortTV.Read(tmp, 0, nRecLen);
            }
            catch (Exception err1)
            {
                MessageBox.Show(null, err1.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            VarReturn = tmp;

            g_sCmdRtnHexText = "ACK:";
            for (i = 0; i < nRecLen; i++)
            {
                g_sCmdRtnHexText = g_sCmdRtnHexText + string.Format(" {0:X02}", VarReturn[i]);
            }
            g_sCmdRtnHexText = g_sCmdRtnHexText.Trim();

            //textBoxAck.Text = textBoxAck.Text + g_sCmdRtnHexText;   //输出到窗口界面 CMD/ACK 框
            textBoxAck.AppendText("ACK:\r\n" + g_sCmdRtnHexText + "\r\n");
            savelogs("ACK:\r\n" + "[" + DateTime.Now + "]" + g_sCmdRtnHexText);
            if (g_bRTACKFlag == true)
            {
                for (i = 0; i < nRecLen; i++)
                {
                    ReACK = ReACK + Convert.ToChar( VarReturn[i]);
                }
                //If InStr(1, ReACK, "OK") < 1 Then Exit Function
                if (ResultCheck(ReACK, "OK") == false)
                {
                    g_bCmdWorkFlag = false;
                    if (serialPortTV.IsOpen) serialPortTV.Close();
                    return false;
                }
            }
            else
            {
                for (i = 0; i < nRecLen; i++)
                {
                    ReACK = ReACK + Convert.ToChar(VarReturn[i]);
                }
            }
            if (serialPortTV.IsOpen) serialPortTV.Close();
            g_bCmdWorkFlag = false;
            return true;
        }
        private void  Write_IOCARD_OUT(string Sendcmd, int len, int cycleDelay, int rtnLen)
        {
            //textBoxAck.Text = "";   //清空 ACK 框内容
            int i = new int();
            byte[] cmdBuf = new byte[len];
            byte[] tmp = new byte[256];
            byte[] rtack = new byte[len];
            byte[] rtn = new byte[255];

            rtn = null;
            g_bPortErr = false;
            StrToCmd(Sendcmd, 7);

            if (serialPortIOCard.IsOpen == false)
            {
                try
                {
                    serialPortIOCard.Open();
                }
                catch (Exception ex)
                {
                    g_bCmdWorkFlag = false;
                    g_bPortErr = true;
                    //MessageBox.Show(null, e.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    SetMsg("提示" + ex.Message, UDF.COLOR.FAIL);
                    return;
                }
            }
            for (i = 0; i < len; i++)
            {
                cmdBuf[i] = g_IOCmdBuf[i];
            }

            g_sCmdRtnHexText = "CMD:";
            for (i = 0; i < len; i++)
            {
                g_sCmdRtnHexText = g_sCmdRtnHexText + string.Format(" {0:X02}", cmdBuf[i]);
            }
            textBoxAck.Text = g_sCmdRtnHexText;   //输出到窗口界面 CMD/ACK 框;

            serialPortIOCard.DiscardInBuffer();
            serialPortIOCard.DiscardOutBuffer();
            serialPortIOCard.WriteTimeout = 500;
            serialPortIOCard.ReadTimeout = 500;

            serialPortIOCard.Write(cmdBuf, 0, len); //write cmd
            //if (serialPortIOCard.IsOpen) serialPortIOCard.Close();
        }
        /// <summary>
        /// 如果网络上的程序比当前版本新,则自动更新程序
        /// </summary>
        private void AutoUpdate()
        {
            try
            {
                //网络位置定义
                const string sNetExePath = @"\\192.168.158.25\te\setup\PreTest\pre_new\PRETEST.exe";

                //获得当前程序信息
                Process cur = Process.GetCurrentProcess();
                FileInfo fi = new FileInfo(cur.MainModule.FileName);

                string MM = System.Reflection.Assembly.GetExecutingAssembly().GetName().CodeBase.ToString();
                // MessageBox.Show(MM);
                MM = wbc.iniFile.Right(MM, 11).ToUpper();
                //获得网络位置程序信息
                if (MM != "PRETEST.EXE")
                {
                    return;
                }
                //获得网络位置程序信息
                FileInfo fi2 = new FileInfo(sNetExePath);

                //比较文件修改日期信息
                //如果网络上的文件比当前文件新,则...
                if (DateTime.Compare(fi2.LastWriteTime, fi.LastWriteTime) > 0)
                {
                    try
                    {
                        Process subPro = new Process();
                        subPro.StartInfo.UseShellExecute = true;
                        subPro.StartInfo.FileName = "cmd";
                        subPro.StartInfo.Arguments = " /q /c echo 请勿中断,正在更新程序... & ping -n 3 127.1 1>nul 2>nul & taskkill /pid "
                            + cur.Id + " 1>nul 2>nul & copy /y \""
                            + sNetExePath + "\" \""
                            + cur.MainModule.FileName
                            + "\" 1>nul 2>nul && start \"\" /Normal \""
                            + cur.MainModule.FileName + "\"";
                        subPro.StartInfo.CreateNoWindow =false ;
                        subPro.Start();
                    }
                    catch
                    {

                    }
                    finally
                    {
                        Close();
                    }
                }
            }
            catch
            {

            }

         }
        private void AutoUpdateFile()
        {
            try
            {
                //网络位置定义
                string LocalFile = System.Windows.Forms.@Application.StartupPath + "\\TDXK.dll";
                FileInfo file = new FileInfo(LocalFile);
                if(!file.Exists )
                {
                    string ServerFile = @"\\192.168.158.25\te\setup\CmdShell\TDXK.dll";
                    System.IO.File.Copy(ServerFile, LocalFile);
                }

                string LocalFile2 = System.Windows.Forms.@Application.StartupPath + "\\TDXK.lib";
                FileInfo file2 = new FileInfo(LocalFile2);
                if (!file2.Exists)
                {
                    string ServerFile = @"\\192.168.158.25\te\setup\CmdShell\TDXK.lib";
                    System.IO.File.Copy(ServerFile, LocalFile2);
                }
            }
            catch
            {

            }

        }
        /// <summary>
        /// 重启程序
        /// </summary>
        private void Restart()
        {
            try
            {
                //获得当前程序信息
                Process cur = Process.GetCurrentProcess();
                FileInfo fi = new FileInfo(cur.MainModule.FileName);

                try
                {
                    Process subPro = new Process();
                    subPro.StartInfo.UseShellExecute = true;
                    subPro.StartInfo.FileName = "cmd";
                    subPro.StartInfo.Arguments = " /q /c echo 请勿中断,正在重启程序... & ping -n 3 127.1 1>nul 2>nul & taskkill /pid "
                        + cur.Id + " 1>nul 2>nul & start \"\" /max \""
                        + cur.MainModule.FileName + "\"";
                    subPro.StartInfo.CreateNoWindow = false;
                    subPro.Start();
                }
                catch
                {

                }
                finally
                {
                    Close();
                }
            }
            catch
            {

            }
        }
        /*++++++++++++++++++++++++++++++++++++++++++++++++++++
       * 串口设置函数
       * 例如：InitPort (TvPort, 2, "115200,N,8,1")
       * --------------------------------------------------*/
        /// <summary>
        /// 串口初始化函数
        /// </summary>
        /// <param name="SerPort">SerialPort</param>
        /// <param name="com">串口号</param>
        /// <param name="setting">串口设置</param>
        private void InitPort(System.IO.Ports.SerialPort SerPort, int com, string setting)
        {
            string strBuf = string.Empty;

            SerPort.PortName = "COM" + com; //设置 COM 口
            strBuf = Regex.Match(setting, @"^\d+(?=,)").ToString().Trim();
            if (strBuf != string.Empty)
            {
                SerPort.BaudRate = Convert.ToInt32(strBuf); //设置 BaudRate
            }
            strBuf = Regex.Match(setting, @"(?<=^\d+,)[a-z A-Z]+").ToString().Trim();
            if (strBuf != string.Empty) //设置 Parity
            {
                switch (strBuf)
                {
                    case "E":
                        SerPort.Parity = System.IO.Ports.Parity.Even;
                        break;
                    case "M":
                        SerPort.Parity = System.IO.Ports.Parity.Mark;
                        break;
                    case "N":
                        SerPort.Parity = System.IO.Ports.Parity.None;
                        break;
                    case "O":
                        SerPort.Parity = System.IO.Ports.Parity.Odd;
                        break;
                    case "S":
                        SerPort.Parity = System.IO.Ports.Parity.Space;
                        break;
                    default:
                        break;
                }
            }
            strBuf = Regex.Match(setting, @"(?<=[a-z A-Z]+,)\d+").ToString().Trim();
            if (strBuf != string.Empty)
            {
                SerPort.DataBits = Convert.ToInt32(strBuf); //设置 DataBits
            }
            strBuf = Regex.Match(setting, @"(?<=,)[0-9 \.]+$").ToString().Trim();
            if (strBuf != string.Empty) //设置 StopBits
            {
                switch (strBuf)
                {
                    case "0":
                        SerPort.StopBits = System.IO.Ports.StopBits.None;
                        break;
                    case "1":
                        SerPort.StopBits = System.IO.Ports.StopBits.One;
                        break;
                    case "1.5":
                        SerPort.StopBits = System.IO.Ports.StopBits.OnePointFive;
                        break;
                    case "2":
                        SerPort.StopBits = System.IO.Ports.StopBits.Two;
                        break;
                    default:
                        SerPort.StopBits = System.IO.Ports.StopBits.One;
                        break;
                }
            }
        }
        /// <summary>
        /// 根据配置文件初始化串口设置
        /// </summary>
        void InitSerPort()
        {
            checkBoxJES.Checked = false;
            if (GlobalConfig.sTvEnable != "N")
            {
                InitPort(serialPortTV, GlobalConfig.iTvPort, GlobalConfig.sTvSettings);
                try
                {
                    //toolStripStatusLabel1.Text = toolStripStatusLabel1.Text + "Com_TV--" + GlobalConfig.iTvPort;
                    if (!serialPortTV.IsOpen)
                    {
                        serialPortTV.Open();
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message);
                }
            }
            if (GlobalConfig.sGdmEnable != "N")
            {
                InitPort(serialPortGDM, GlobalConfig.iGdmPort, GlobalConfig.sGdmSettings);
            }
            if (GlobalConfig.sIOCardEnable != "N")
            {
                InitPort(serialPortIOCard, GlobalConfig.iIOCardPort, GlobalConfig.sIOCardSettings);
                try
                {
                    if (!serialPortIOCard.IsOpen)
                    {
                        serialPortIOCard.Open();
                        serialPortIOCard.ReceivedBytesThreshold = 8;
                        //toolStripStatusLabel1.Text = toolStripStatusLabel1.Text + ";Com_IOCard--" + GlobalConfig.iIOCardPort;
                        IO_Card_Reset();
                        this.timerIO_CARD.Enabled = true;
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message);
                }
            }
            if (GlobalConfig.sSickEnable!= "N")
            {
                InitPort(serialPortSick, GlobalConfig.iSickPort, GlobalConfig.sSickSettings);
                try
                {
                    if (!serialPortSick.IsOpen)
                    {
                        serialPortSick.Open();
                        this.timertest.Enabled = true;
                        //toolStripStatusLabel1.Text = toolStripStatusLabel1.Text + "Com_Sick--" + GlobalConfig.iSickPort;
                        g_bAutoScan = true;
                        if (GlobalConfig.sJESEnable == "Y")
                        {
                            checkBoxJES.Checked = true;
                        }
                        else
                        {
                            checkBoxJES.Checked = false;
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message);
                }

            }
            if (GlobalConfig.sMhlEnable != "N")
            {
                InitPort(serialPortMHL, GlobalConfig.iMhlPort, "115200,N,8,1");
            }
            if (GlobalConfig.sDoorEnable != "N")
            {
                InitPort(serialPortDoor, GlobalConfig.iDoorPort, "9600,N,8,1");
            }
        }
        bool StrToSn(string strSrc, out string sn)
        {
            sn = string.Empty;

            if (ResultCheck(strSrc, @"\d+/\d+"))    //SN -> SN
            {
                sn = strSrc;
            }
            else if (ResultCheck(strSrc, @"S12.*"))  // MN -> SN
            {
                string sql = string.Empty;
                bool bErr = new bool();
                OleDbDataReader reader;

                sql = string.Format("select productname from consumable t where t.consumabletype = 'MBDMN' and t.consumablename =  '{0}'",
                    strSrc
                    );
                bErr = Oracle.ServerExecute(sql, out reader);
                if (bErr)
                {
                    reader.Read();
                    if (reader.HasRows)
                    {
                        //已有数据
                        sn = reader[0].ToString();
                    }
                    else
                    {
                        //没有数据
                        SetMsg("MN索引失败，请扫 SN 作业.", UDF.COLOR.FAIL);
                        reader.Close();
                        return false;
                    }
                    reader.Close();
                }
                else
                {
                    SetMsg("数据库操作失败", UDF.COLOR.FAIL);
                    return false;
                }

                if (sn.Length == 0)
                {
                    SetMsg("MN索引失败，请扫 SN 作业.", UDF.COLOR.FAIL);
                    return false;
                }
            }

            return true;
        }
        bool QueryMI_MAC()
        {
            string sql = string.Empty;
            bool bErr = new bool();
            //string SDriverX.g_modelInfo.sMn = string.Empty;
            OleDbDataReader reader;
            SetMsg("正在从数据库索引SN绑定的ETH MAC信息...", UDF.COLOR.WORK);
            if (g_bXM_RZ2L == true || g_bXM_RZ7L == true || g_bXM_RZ8L == true || g_bXM_RZ9L == true || g_bXM_RZAL == true || g_bXM_RZBL == true || g_bXM_RZCL == true)
            {
                sql = string.Format("select keycode,didkey from rknmgr.mikey_RZ2L where use_mode=0 and ssn='" + SDriverX.g_modelInfo.sSn + "'");
            }
            else if (g_bXM_RZ3L == true || g_bXM_RZ4L == true || g_bXM_RZ5L == true || g_bXM_RZ6L == true || g_bXM_RZEL == true || g_bXM_RZFL == true || g_bXM_RZGL == true)
            {
                sql = string.Format("select keycode,didkey from rknmgr.mikey_RZ3L where use_mode=0 and ssn='" + SDriverX.g_modelInfo.sSn + "'");
            }
            else if (g_bXM_DZ5L == true || g_bXM_DZJL == true || g_bXM_DZ7L == true || g_bXM_DZ8L == true || g_bXM_DZHL == true || g_bXM_DZIL == true || g_bXM_DZLL == true || g_bXM_DZKL == true || g_bXM_DZNL == true || g_bXM_DZML == true 
                || g_bXM_DZQL == true || g_bXM_DZUL == true || g_bXM_DZPL == true || g_bXM_DZVL == true || g_bXM_DZTL == true || g_bXM_DZOL == true)
            {
                sql = string.Format("select keycode,didkey from rknmgr.mikey_DZXL where use_mode=0 and ssn='" + SDriverX.g_modelInfo.sSn + "'");
            }
            else if (g_bXM_DZ3L == true || g_bXM_DZ4L == true || g_bXM_DZ9L == true || g_bXM_DZCL == true || g_bXM_DZDL == true  || g_bXM_DZEL == true || g_bXM_DZWL==true || g_bXM_DZXL == true || g_bXM_DZYL == true || g_bXM_DZZL == true)
            {
                sql = string.Format("select keycode,didkey from rknmgr.mikey_DZ3L where use_mode=0 and ssn='" + SDriverX.g_modelInfo.sSn + "'");
            }
            else if (g_bXM_DZFL == true || g_bXM_DZGL == true )
            {
                sql = string.Format("select keycode,didkey from rknmgr.mikey_RZ1L where use_mode=0 and  ssn='" + SDriverX.g_modelInfo.sSn + "'");
            }
            else if (g_bXM_WZ2L==true || g_bXM_WZ3L == true || g_bXM_WZ4L == true || g_bXM_WZ5L == true || g_bXM_WZ6L == true || g_bXM_WZ7L == true)
            {
                sql = string.Format("select keycode,didkey from rknmgr.mikey_WZXL where use_mode=0 and  ssn='" + SDriverX.g_modelInfo.sSn + "'");
            }
            else 
            {
                SetMsg("MI ETH MAC数据库为定义，请联系TE...", UDF.COLOR.FAIL);
                return false;
            }
            this.textBoxAck.Text = textBoxAck.Text + sql;
            bErr = Oracle.ServerExecute(sql, out reader);
            if (bErr)
            {
                reader.Read();
                if (reader.HasRows)
                {
                    //已有数据
                    SDriver.SDriverX.g_modelInfo.sEthMac = reader[0].ToString();
                    SDriver.SDriverX.g_modelInfo.sDidKey = reader[1].ToString();
                    if (SDriver.SDriverX.g_modelInfo.sDidKey == null)
                    {
                        SetMsg("DIDKEY资料未空，请联系TE...", UDF.COLOR.FAIL);
                        return false;
                    }
                    g_bAuto_Write_SN_ETH_DIDEKY = false;
                }
                else
                {
                    //没有数据
                    if (QueryMI_SN_ETH_DIDEKY()==false)
                    {
                        SetMsg("没有从数据库检索到SN对应的ETH MAC，请通知TE.", UDF.COLOR.FAIL);
                        g_bAuto_Write_SN_ETH_DIDEKY = false;
                        reader.Close();
                        return false;
                    }
                    else
                    {
                        g_bAuto_Write_SN_ETH_DIDEKY=true;
                    }

                }
                reader.Close();
            }
            else
            {
                SetMsg("数据库无法查询SN对应的ETH MAC地址，请联系MES", UDF.COLOR.FAIL);
                return false;
            }
            return true;
        }

        bool QueryMI_SN_ETH_DIDEKY()
        {
            string sql = string.Empty;
            bool bErr = new bool();
            //string SDriverX.g_modelInfo.sMn = string.Empty;
            OleDbDataReader reader;
            SetMsg("正在从数据库索引SN绑定的ETH DIDKEY签名信息...", UDF.COLOR.WORK);

            sql = string.Format("select keycode,eth_mac from rknmgr.Insp_Mi_Mac_Did where trid='" + SDriverX.g_modelInfo.sSn + "'");
 
            this.textBoxAck.Text = textBoxAck.Text + sql;
            bErr = Oracle.ServerExecute(sql, out reader);
            if (bErr)
            {
                reader.Read();
                if (reader.HasRows)
                {
                    //已有数据
                    
                    //SDriver.SDriverX.g_modelInfo.sDidKey = reader[1].ToString();
                    SDriver.SDriverX.g_modelInfo.sSnEmacDidkey = reader[0].ToString();
                    SDriver.SDriverX.g_modelInfo.sEthMac = reader[1].ToString();
                    //if (SDriver.SDriverX.g_modelInfo.sDidKey == null)
                    //{
                    //    SetMsg("DIDKEY资料未空，请联系TE...", UDF.COLOR.FAIL);
                    //    return false;
                    //}
                }
                else
                {
                    //没有数据
                    SetMsg("没有从数据库查询到SN绑定的ETH DIDKEY签名信息，请通知MES或者TE.", UDF.COLOR.FAIL);
                    reader.Close();
                    return false;
                }
                reader.Close();
            }
            else
            {
                SetMsg("数据库无法查询SN对应的ETH DIDKEY签名信息，请联系MES", UDF.COLOR.FAIL);
                return false;
            }
            return true;
        }
        bool Insert_MI_MAC(int macindx)
        {
            DateTime dt1 = DateTime.Now;
            string sql = string.Empty;
            string strmac = string.Empty;
            bool bErr = new bool();
            string db = string.Empty;
            //string SDriverX.g_modelInfo.sMn = string.Empty;
            OleDbDataReader reader;
            if (macindx == 0 || macindx>2)
            {
                SetMsg("MI MAC标志位设定错误，请联系TE...", UDF.COLOR.FAIL);
                return false;
            }
            else if (macindx==1)
            {
                strmac = SDriver.SDriverX.g_modelInfo.sWifiMac;
            }
            else if (macindx == 2)
            {
                strmac = SDriver.SDriverX.g_modelInfo.sBtMac;
            }

            SetMsg("保存WIFI MAC信息...", UDF.COLOR.WORK);

            if (g_bXM_RZ2L == true || g_bXM_RZ7L == true || g_bXM_RZ8L == true || g_bXM_RZ9L == true || g_bXM_RZAL == true || g_bXM_RZBL == true || g_bXM_RZCL == true )
            {
                db = "rknmgr.mikey_RZ2L";
            }
            else if (g_bXM_RZ3L == true || g_bXM_RZ4L == true || g_bXM_RZ5L == true || g_bXM_RZ6L == true || g_bXM_RZ6L == true || g_bXM_RZEL == true || g_bXM_RZFL == true || g_bXM_RZGL == true)
            {
                db = "rknmgr.mikey_RZ3L";
            }
            else if (g_bXM_DZ5L == true || g_bXM_DZJL == true || g_bXM_DZ7L == true || g_bXM_DZ8L == true || g_bXM_DZHL == true || g_bXM_DZIL == true || g_bXM_DZLL == true || g_bXM_DZKL == true || g_bXM_DZNL == true || g_bXM_DZML == true 
                || g_bXM_DZQL == true || g_bXM_DZUL == true || g_bXM_DZPL == true || g_bXM_DZVL == true || g_bXM_DZTL == true || g_bXM_DZOL == true)
            {
                db = "rknmgr.mikey_DZXL";
            }
            else if (g_bXM_DZ3L == true || g_bXM_DZ4L == true || g_bXM_DZ9L == true || g_bXM_DZCL == true || g_bXM_DZDL == true || g_bXM_DZEL == true || g_bXM_DZWL == true || g_bXM_DZXL == true || g_bXM_DZYL == true || g_bXM_DZZL == true)
            {
                db = "rknmgr.mikey_DZ3L";
            }
            else if (g_bXM_DZFL == true || g_bXM_DZGL == true)
            {
                db = "rknmgr.mikey_RZ1L";
            }
            else if (g_bXM_WZ2L == true || g_bXM_WZ3L == true || g_bXM_WZ4L == true || g_bXM_WZ5L == true || g_bXM_WZ6L == true || g_bXM_WZ7L == true)
            {
                db = "rknmgr.mikey_WZXL";
            }
            else
            {
                SetMsg("MI ETH MAC数据库为定义，请联系TE...", UDF.COLOR.FAIL);
                return false;
            }
            sql = string.Format("select *  from "+ db +" where use_mode='" + macindx + "' and keycode='" + strmac + "'");
            this.textBoxAck.Text = textBoxAck.Text + sql;
            bErr = Oracle.ServerExecute(sql, out reader);
            if (bErr==true)
            {
                reader.Read();
                if (reader.HasRows)
                {
                    //已有数据
                    if (SDriverX.g_modelInfo.sSn != reader[1].ToString())
                    {
                        SetMsg("MAC地址重复...", UDF.COLOR.FAIL);
                        return false;
                    }
                }
                else
                {
                    sql = string.Format("select * from " + db + " where use_mode='" + macindx + "' and ssn='" + SDriverX.g_modelInfo.sSn + "'");
                    this.textBoxAck.Text = textBoxAck.Text + sql;
                    bErr = Oracle.ServerExecute(sql, out reader);
                    if (bErr == true)
                    {
                        reader.Read();
                        if (reader.HasRows)
                        { 
                            sql = string.Format("update " + db + "  set keycode='" + strmac + "',use_flag=use_flag+1,use_date=to_date('" + dt1 + "', 'yyyy-mm-dd hh24:mi:ss')  where ssn='" + SDriverX.g_modelInfo.sSn + "' and use_mode='" + macindx + "'");
                            this.textBoxAck.Text = textBoxAck.Text + sql;
                            bErr = Oracle.UpdateServer(sql);
                            if (bErr == false)
                            {
                                SetMsg("更新数据库插入失败", UDF.COLOR.FAIL);
                                reader.Close();
                                return false;
                            }
                        }
                        else
                        {
                            sql = string.Format("insert into " + db + " (keycode,ssn,use_flag,use_mode,use_date) values ('" + SDriverX.g_modelInfo.sWifiMac + "','" + SDriverX.g_modelInfo.sSn + "','1','" + macindx + "', sysdate)");
                            this.textBoxAck.Text = textBoxAck.Text + sql;
                            bErr = Oracle.UpdateServer(sql);
                            if (bErr == false)
                            {
                                SetMsg("数据库插入失败", UDF.COLOR.FAIL);
                                reader.Close();
                                return false;
                            }
                        }
                    }

                }
                reader.Close();
            }
            else
            {
                SetMsg("数据库查询失败", UDF.COLOR.FAIL);
                reader.Close();
                return false;
            }
            return true;
        }

        bool Insert_FW_Info(string FW)
        {
            DateTime dt1 = DateTime.Now;
            string sql = string.Empty;
            string strmac = string.Empty;
            bool bErr = new bool();
            string db = string.Empty;
            //string SDriverX.g_modelInfo.sMn = string.Empty;
            OleDbDataReader reader;

            //SetMsg("MI MAC标志位设定错误，请联系TE...", UDF.COLOR.WORK);

            sql = string.Format("select fw_data  from rknmgr.insp_xiaomi_fw t where t.ssn='" + SDriverX.g_modelInfo.sSn + "'");
            this.textBoxAck.Text = textBoxAck.Text + sql;
            bErr = Oracle.ServerExecute(sql, out reader);
            if (bErr == true)
            { 
                reader.Read();
                if (reader.HasRows)
                {
                    //已有数据
                    if (FW != reader[0].ToString())
                    {
                        sql = string.Format("update rknmgr.insp_xiaomi_fw  set fw_data='" + FW + "',sysdat=to_date('" + dt1 + "', 'yyyy-mm-dd hh24:mi:ss')  where ssn='" + SDriverX.g_modelInfo.sSn + "'");
                        this.textBoxAck.Text = textBoxAck.Text + sql;
                        bErr = Oracle.UpdateServer(sql);
                        if (bErr == false)
                        {
                            SetMsg("更新数据库插入失败", UDF.COLOR.FAIL);
                            reader.Close();
                            return false;
                        }
                    }
                }
                else
                {
                    sql = string.Format("insert into rknmgr.insp_xiaomi_fw (ssn,model,workorder,fw_data,sysdat,remark) values ('" + SDriverX.g_modelInfo.sSn + "','" + SDriverX.g_modelInfo.sPart_no + "','" + SDriverX.g_modelInfo.sWord + "','" + FW + "',sysdate,'OK')");
                    this.textBoxAck.Text = textBoxAck.Text + sql;
                    bErr = Oracle.UpdateServer(sql);
                    if (bErr == false)
                    {
                        SetMsg("数据库插入失败", UDF.COLOR.FAIL);
                        reader.Close();
                        return false;
                    }
                }
            }
            else
            {
                SetMsg("数据库查询失败", UDF.COLOR.FAIL);
                reader.Close();
                return false;
            }
            reader.Close();
            return true;
        }

        bool Insert_MAC_Info(string mactype,string mac)
        {
            DateTime dt1 = DateTime.Now;
            string sql = string.Empty;
            string strmac = string.Empty;
            bool bErr = new bool();
            string db = string.Empty;
            //string SDriverX.g_modelInfo.sMn = string.Empty;
            OleDbDataReader reader;

            //SetMsg("MI MAC标志位设定错误，请联系TE...", UDF.COLOR.WORK);

            sql = string.Format("select key_code  from rknmgr.insp_onsum_key t where t.serial_number='" + SDriverX.g_modelInfo.sSn + "' and t.key_type='"+ mactype + "'");
            this.textBoxAck.Text = textBoxAck.Text + sql;
            bErr = Oracle.ServerExecute(sql, out reader);
            if (bErr == true)
            {
                reader.Read();
                if (reader.HasRows)
                {
                    //已有数据
                    if (mac != reader[0].ToString())
                    {
                        sql = string.Format("update rknmgr.insp_onsum_key set key_code='" + mac + "',insert_date=to_date('" + dt1 + "', 'yyyy-mm-dd hh24:mi:ss')  where serial_number='" + SDriverX.g_modelInfo.sSn + "'and key_type='" + mactype + "'");
                        this.textBoxAck.Text = textBoxAck.Text + sql;
                        bErr = Oracle.UpdateServer(sql);
                        if (bErr == false)
                        {
                            SetMsg("更新数据库插入失败", UDF.COLOR.FAIL);
                            reader.Close();
                            return false;
                        }
                    }
                }
                else
                {
                    sql = string.Format("insert into rknmgr.insp_onsum_key (serial_number,key_code,key_type,insert_date,use_date,line,station) values ('" + SDriverX.g_modelInfo.sSn + "','" + mac + "','" + mactype + "',to_date('" + dt1 + "', 'yyyy-mm-dd hh24:mi:ss'),'','" + GlobalConfig.sMesEid.Substring(5, 3) + "','" + GlobalConfig.sMesEid.Substring(2, 3) + "')");
                    this.textBoxAck.Text = textBoxAck.Text + sql;
                    bErr = Oracle.UpdateServer(sql);
                    if (bErr == false)
                    {
                        SetMsg("数据库插入失败", UDF.COLOR.FAIL);
                        reader.Close();
                        return false;
                    }
                }
            }
            else
            {
                SetMsg("数据库查询失败", UDF.COLOR.FAIL);
                reader.Close();
                return false;
            }
            reader.Close();
            return true;
        }
        bool QueryMN()
        {
            string sql = string.Empty;
            bool bErr = new bool();
            //string SDriverX.g_modelInfo.sMn = string.Empty;
            OleDbDataReader reader;
            SetMsg("正在从数据库索引SN绑定的MB MN信息...", UDF.COLOR.WORK);
            sql = string.Format("select consumablename from consumable t where t.consumabletype = 'MBD' and t.productname in (select PRODUCTNAME from product  where set_serial_no='" + SDriverX.g_modelInfo.sSn +"')");
            bErr = Oracle.ServerExecute(sql, out reader);
            if (bErr)
            { 
                reader.Read();
                if (reader.HasRows)
                {
                    //已有数据
                    SDriver.SDriverX.g_modelInfo.sMBMn = reader[0].ToString();
                }
                else
                {
                    //没有数据
                    SetMsg("没有从数据库检索到MN，请通知TE.", UDF.COLOR.FAIL);
                    reader.Close();
                    return false;
                }
                reader.Close();
            }
            else
            {
                SetMsg("无法查询到MB MN信息", UDF.COLOR.FAIL);
                return false;
            }

            SetMsg("正在从数据库索引SN绑定的TV MN信息...", UDF.COLOR.WORK);
            sql = string.Format("select mn_no from ccs_lbl_tseriallabel t where t.serial_bcd='" + SDriverX.g_modelInfo.sSn + "'");
            bErr = Oracle.ServerExecute(sql, out reader);
            if (bErr)
            {
                reader.Read();
                if (reader.HasRows)
                {
                    //已有数据
                    SDriver.SDriverX.g_modelInfo.sMn = reader[0].ToString();
                }
                else
                {
                    //没有数据
                    SetMsg("没有从数据库检索到MN，请通知TE.", UDF.COLOR.FAIL);
                    reader.Close();
                    return false;
                }
                reader.Close();
            }
            else
            {
                SetMsg("无法查询到TV MN信息", UDF.COLOR.FAIL);
                return false;
            }
            return true;
         }

        bool SnMnCheck()
        {
            int retryTime = 0;
            Match match = null;

        CheckMn:
            SetMsg("Read and check mn...", UDF.COLOR.WORK);
            if (WriteRs232CommandS12(true, "MSTC_MNRead", 0) == false)
            {
                if (retryTime > 1)
                {
                    SetMsg("Write mn fail，请检查通讯线连接状况！", UDF.COLOR.FAIL);
                    return false;
                }
                retryTime++;
                goto CheckMn;
            }
            match = Regex.Match(g_sCmdRtnStrText, @"(?<=MSTC_R_MN_)[A-Za-z0-9]{1,}(?=\r\n)"); //old regular:(?<=MSTC_R_MN_)(\d{5}/\d{9})
            if (match.Success)
            {
                SetMsg("Read mn:" + match.Value, UDF.COLOR.WORK);

                //查询标签SN对应MN
                string sql = string.Empty;
                bool bErr = new bool();
                OleDbDataReader reader;

                SetMsg("正在从数据库索引SN绑定的MN信息...", UDF.COLOR.WORK);
                //先查询是否已申请
                sql = string.Format("select consumablename from consumable t where t.consumabletype = 'MBDMN' and t.productname = '{0}'",
                    SDriver.SDriverX.g_modelInfo.sSn
                    );
                bErr = Oracle.ServerExecute(sql, out reader);
                if (bErr)
                {
                    reader.Read();
                    if (reader.HasRows)
                    {
                        //已有数据
                        SDriver.SDriverX.g_modelInfo.sMn = reader[0].ToString();
                    }
                    else
                    {
                        //没有数据
                        SetMsg("没有从数据库检索到MN，请通知TE.", UDF.COLOR.FAIL);
                        reader.Close();
                        return false;
                    }
                    reader.Close();
                }
                else
                {
                    SetMsg("数据库操作失败", UDF.COLOR.FAIL);
                    return false;
                }

                //比对MN
                SetMsg("Check mn...", UDF.COLOR.WORK);
                if (match.Value != SDriver.SDriverX.g_modelInfo.sMn)
                {
                    SetMsg("MN 读取值与SN绑定的MN不符!可能是标签机台不符", UDF.COLOR.FAIL);
                    return false;
                }
            }
            else
            {
                SetMsg(@"Read mn fail,未匹配到MN,匹配规则：(?<=MSTC_R_MN_)(\d{5}/\d{9})", UDF.COLOR.FAIL);
                return false;
            }

            return true;
        }
        bool CheckTRID_ForNeatframeModel(string sn)
        {
            string sql = string.Empty;

            SDriverX.g_modelInfo = new UDF.ModelInfo
            {
                sSn = sn,
                sModelName = "Neatframe Model"
            };

            OleDbDataReader rdr = null;
            bool bErr = new bool();
            SetMsg("检查Reset站过站记录...", UDFs.UDF.COLOR.WORK);
            if (SDriverX.STCK("1AWBCY31", sn, "TestUser") == false)
            {
                if (SDriverX.g_modelInfo.sErr_msg.Contains("ReSet"))
                {
                    SetMsg(SDriverX.g_modelInfo.sErr_msg + ",请返回[Reset]站。", UDF.COLOR.FAIL);
                    return false;
                }
            }
            SetMsg("检查SN信息...", UDFs.UDF.COLOR.WORK);
            bErr = Oracle.ServerExecute("select PRODUCTSPECNAME, PRODUCTREQUESTNAME from product where SET_SERIAL_NO = '" + sn + "'", out rdr);
            if (bErr)
            {
                rdr.Read();
                if (rdr.HasRows)
                {
                    SDriverX.g_modelInfo.sPart_no = rdr[0].ToString();
                    SDriverX.g_modelInfo.sWord = rdr[1].ToString();
                    textBoxPn.Text = SDriverX.g_modelInfo.sPart_no;
                }
                else
                {
                    SetMsg("SN信息为空！KPPN未作业，请返回[KPPN]站。", UDF.COLOR.FAIL);
                    return false;
                }
            }
            else
            {
                SetMsg("数据库操作失败！(检查网络连接或重启程序)", UDF.COLOR.FAIL);
                return false;
            }

            
            //bErr = Oracle.ServerExecute("SELECT * FROM rknmgr.progdata where trid = '" + sn + "' and prog_sta='RST' ORDER BY PROG_DATE ", out rdr);
            //if (bErr)
            //{
            //    rdr.Read();
            //    if (rdr.HasRows)
            //    {

            //    }
            //    else
            //    {
            //        SetMsg("没有Reset站记录，请返回[Reset]站。", UDF.COLOR.FAIL);
            //        return false;
            //    }
            //}
            //else
            //{
            //    SetMsg("数据库操作失败！(检查网络连接或重启程序)", UDF.COLOR.FAIL);
            //    return false;
            //}

            return true;
        }
        /// <summary>
        /// 流程卡验证函数,验证当前机台序列号所在站别是否在本站
        /// </summary>
        /// <param name="sn"></param>
        /// <returns></returns>
        ///
        bool PreCheckTRID(string sn)
        {
            //if (!StrToSn(sn, out sn)) return false;
            if (g_runMode >= UDF.RunMode.FTA && g_runMode <= UDF.RunMode.RST)
            {
                SetMsg("Check mes route...", UDF.COLOR.WORK);
                System.Windows.Forms.Application.DoEvents();
                //if (SDriverX.STCK(GlobalConfig.sMesEid, sn, "TestUser")
                if (SDriverX.CHK_MES_ROUTE_Webservice(GlobalConfig.sMesEid, sn, "TestUser") == true)
                {
                    if ((SDriverX.g_modelInfo.sPart_no != textBoxPn.Text) && (textBoxPn.Text != string.Empty))
                    {
                        //DialogResult UserSelete = MessageBox.Show(null, "是否切换到工单[" + SDriver.SDriverX.g_modelInfo.sWord + "]？", "提示", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
                        //if (UserSelete != DialogResult.Yes)
                        //{
                        //    SetMsg("标签序列号验证失败！用户否定了切换工单", UDF.COLOR.FAIL);
                        //    return false;
                        //}
                        //else
                        //{
                            g_iPtInitFlag = INIT_ZERO;
                            g_bChangeModel = true;
                        //}
                    }
                    textBoxModel.Text = SDriver.SDriverX.g_modelInfo.sModel;
                    textBoxPn.Text = SDriver.SDriverX.g_modelInfo.sPart_no;
                    if (SDriver.SDriverX.g_modelInfo.sTv_offline == "Y")
                    {
                        SetMsg("流程卡验证失败！离线机台", UDF.COLOR.FAIL);
                        return false;
                    }
                }
                else
                {
                    
                    if (g_bAutoScan==true)
                    {
                        if ((ResultCheck(SDriver.SDriverX.g_modelInfo.sErr_msg, "ULPK") == true) || (ResultCheck(SDriver.SDriverX.g_modelInfo.sErr_msg, "HI-POT") == true) || (ResultCheck(SDriver.SDriverX.g_modelInfo.sErr_msg, "ACCY") == true) || (ResultCheck(SDriver.SDriverX.g_modelInfo.sErr_msg, "PACKING") == true) || (ResultCheck(SDriver.SDriverX.g_modelInfo.sErr_msg, "ReSet") == true) || (ResultCheck(SDriver.SDriverX.g_modelInfo.sErr_msg, "T/S") == true) || (ResultCheck(SDriver.SDriverX.g_modelInfo.sErr_msg, "省电") == true))
                        {
                            SetMsg(SDriver.SDriverX.g_modelInfo.sErr_msg ?? "非当站信息报警，程式自动站放行", UDF.COLOR.FAIL);
                            IO_Card_Output("1", 300);
                        }
                    }
                    SetMsg(SDriver.SDriverX.g_modelInfo.sErr_msg, UDF.COLOR.FAIL);
                    return false;
                }
            }
            else if (g_runMode == UDF.RunMode.FUD)
            {
                //SDriver.SDriverX.g_modelInfo = new UDF.ModelInfo
                //{
                //    sSn = sn,
                //    sModelName = "ARRAN/BARRA"
                //};
                if (CheckTRID_ForNeatframeModel(sn) == false) return false;
            }
            else
            {
                SDriver.SDriverX.g_modelInfo = new UDF.ModelInfo
                {
                    sSn = sn,
                    sModelName = "DEFAULT"
                };
            }

            return true;
        }
        bool Cycle
        {
            get
            {
                return timerCycle.Enabled;
            }

            set
            {
                if (!value)
                {
                    g_bWorkFlag = false;
                    g_sCmdRtnStrText = string.Empty;
                    g_iRcvPortLogNum = 0;

                    g_iTimerCycle = 0; //重置计时
                    textBoxSn.Enabled = true;   //解锁 SN 框
                    //buttonSetting.Enabled = true;   //解锁 设置按钮
                    buttonExit.Enabled = true;  //解锁 退出 按钮
                    //buttonGdmSend.Enabled = true;   //解锁 GDMSend 按钮
                    buttonAutoScan.Enabled = true; //解锁 自动扫描 按钮
                    buttonManScan.Enabled = true; //解锁 手动扫描 按钮
                    buttonSignal.Enabled = true;    //解锁 到位信号 按钮
                    comboBoxCmdDelay.Enabled = true;    //解锁 延时 列表框
                    //checkBoxAutoRF.Enabled = true;  //解锁 自动RF
                    timerCycle.Enabled = value; //停止 Timer 计时
                    return;
                }
                g_bWorkFlag = true;
                textBoxSn.Enabled = false;  //锁定 SN 框
                //buttonSetting.Enabled = false;  //锁定 设置 按钮
                //buttonExit.Enabled = false; //锁定 退出 按钮
                //buttonGdmSend.Enabled = false;   //锁定 GDMSend 按钮
                buttonAutoScan.Enabled = false; //锁定 自动扫描 按钮
                buttonManScan.Enabled = false; //锁定 手动扫描 按钮
                buttonSignal.Enabled = false;    //锁定 到位信号 按钮
                comboBoxCmdDelay.Enabled = false;   //锁定 延时 列表框
                //checkBoxAutoRF.Enabled = false;     //锁定 自动 RF
                timerCycle.Enabled = value; //激活 Timer 计时
            }

        }
        /// <summary>
        /// 初始化界面显示
        /// </summary>
        void InitUI()
        {
            //if ((g_bAutoScan == true))
            //{
            //    //Delay(1000);
            //    timertest.Enabled = true;
            //}
            //else
            //{
            //    timertest.Enabled = false;
            //}
            Cycle = true;   // 开始计时
            ClearMsg(); //清空步骤列表框
            this.textBoxCycle.Text = "0";   //重置界面计时为 0
            this.textBoxFW.Text = "";
            this.textResult.Text = "";
        }
        /// <summary>
        /// 重置界面显示
        /// </summary>
        void ResetUI()
        {
            Cycle = false;  //停止计时
            //this.TopMost = true;
            //重置焦点输入
            //FalseReset();
            timertest.Enabled = false;
            timerCycle.Enabled = true;
            textBoxSn.Enabled =true;
            this.textBoxSn.Focus();
            this.textBoxSn.SelectAll();
            return;
        }

        void FalseReset()
        {
            g_bXM_RZ3L = false;
            g_bXM_RZ3L = false;
            g_bXM_RZ4L = false;
            g_bXM_RZ5L = false;
            g_bXM_RZ6L = false;
            g_bXM_RZ7L = false;
            g_bXM_RZ8L = false;
            g_bXM_RZ9L = false;
            g_bXM_RZAL = false;
            g_bXM_RZBL = false;
            g_bXM_RZCL = false;
            g_bXM_DZ3L = false;
            g_bXM_DZ4L = false;
            g_bXM_DZ5L = false;
            g_bXM_DZJL = false;
            g_bXM_DZ7L = false;
            g_bXM_DZ8L = false;
            g_bXM_DZ9L = false;
            g_bXM_DZCL = false;
            g_bXM_DZDL = false;
            g_bXM_DZEL = false;
            g_bXM_DZWL = false;
            g_bXM_DZXL = false;
            g_bXM_DZFL = false;
            g_bXM_DZYL = false;
            g_bXM_DZZL = false;
            g_bXM_DZGL = false;
            g_bXM_DZHL = false;
            g_bXM_DZIL = false;
            g_bXM_DZVL = false;

            g_bXM_DZLL = false;
            g_bXM_DZKL = false;
            g_bXM_DZNL = false;
            g_bXM_DZML = false;
            g_bXM_DZQL = false;
            g_bXM_DZUL = false;
            g_bXM_DZPL = false;
            g_bXM_RZFL = false;
            g_bXM_RZGL = false;

            g_bXM_DZTL = false;
            g_bXM_DZOL = false;
            g_bXM_RZEL = false;

            g_bXM_WZ2L = false;
            g_bXM_WZ3L = false;
            g_bXM_WZ4L = false;
            g_bXM_WZ5L = false;
            g_bXM_WZ6L = false;
            g_bXM_WZ7L = false;
        }
        /// <summary>
        /// DataGridView 初始化
        /// Vizio Soundbar Style
        /// </summary>
        void VizioSoundbarDataStyleInit()
        {
            int iDataGridWidth = new int();

            dataGridViewTestData.RowHeadersVisible = false;
            dataGridViewTestData.Rows.Clear();
            dataGridViewTestData.Columns.Clear();

            iDataGridWidth = this.dataGridViewTestData.Width;
            dataGridViewTestData.Columns.Add("Col1", "序号");
            dataGridViewTestData.Columns["Col1"].Width = Convert.ToInt32(iDataGridWidth * 0.15f);
            dataGridViewTestData.Columns.Add("Col2", "机台 SN");
            dataGridViewTestData.Columns["Col2"].Width = Convert.ToInt32(iDataGridWidth * 0.25f);
            dataGridViewTestData.Columns.Add("Col3", "C-T");
            dataGridViewTestData.Columns["Col3"].Width = Convert.ToInt32(iDataGridWidth * 0.15f);
            dataGridViewTestData.Columns.Add("Col4", "测试时间");
            dataGridViewTestData.Columns["Col4"].Width = Convert.ToInt32(iDataGridWidth * 0.45f);

            g_complexConSetting.sDataGradView = this.dataGridViewTestData.RowHeadersWidth + ",";
            for (int i = 0; i < dataGridViewTestData.ColumnCount; i++)
            {
                g_complexConSetting.sDataGradView += (this.dataGridViewTestData.Columns[i].Width / g_fWidthScaling) + ",";
            }
        }
        /// <summary>
        /// 添加测试数据显示
        /// Vizio Soundbar Style
        /// </summary>
        /// <param name="sn">机台 SN</param>
        /// <param name="ct">测试耗时</param>
        /// 
        void AddDataVizioSoundbar(string sn, int ct)
        {
            int index = new int();

            if (this.dataGridViewTestData.RowCount > 200)
            {
                this.dataGridViewTestData.Rows.Clear();
            }
            index = this.dataGridViewTestData.Rows.Add();
            this.dataGridViewTestData.Rows[index].Cells[0].Value = dataGridViewTestData.RowCount - 1;
            this.dataGridViewTestData.Rows[index].Cells[1].Value = sn;
            this.dataGridViewTestData.Rows[index].Cells[2].Value = ct;
            this.dataGridViewTestData.Rows[index].Cells[3].Value = System.DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss");
            this.dataGridViewTestData.FirstDisplayedScrollingRowIndex = this.dataGridViewTestData.Rows[index].Index;
            this.dataGridViewTestData.Rows[index].Selected = true;
        }
        /// <summary>
        /// 查询程序工作状态
        /// </summary>
        bool IsWorking
        {
            get
            {
                return g_bCmdWorkFlag;
            }
        }
        void ShowTvPortMsg_Internal(string msg)
        {
            textBoxAck.AppendText(msg);
        }
        bool WriteRs232CommandS12(bool resetRtnFlag, string cmd, int cycleDelay)
        {
            if (g_bCmdWorkFlag)
            {
                return false;
            }
            g_bCmdWorkFlag = true;

            uint retryCount = new uint();
            g_bPortErr = false;


            //重置
            if (resetRtnFlag)
            {
                g_sCmdRtnStrText = String.Empty;
            }
            //尝试打开端口
            try
            {
                if (!serialPortTV.IsOpen)
                {
                    serialPortTV.Open();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                g_bPortErr = true;
                g_bCmdWorkFlag = false;
                return false;
            }
            //初始化串口
            serialPortTV.DiscardInBuffer();
            serialPortTV.DiscardOutBuffer();

            serialPortTV.WriteLine(cmd);    //发送命令

            Delay(40);

            //等待命令回传
            try
            {
                do
                {
                    retryCount++;
                    if (retryCount > 25 + cycleDelay)
                    {
                        g_bCmdWorkFlag = false;
                        return false;
                    }
                    System.Windows.Forms.Application.DoEvents(); //处理消息队列
                    Thread.Sleep(200);
                    System.Windows.Forms.Application.DoEvents();
                } while (Regex.Match(g_sCmdRtnStrText, @"root\@\(none\):/#").Success == false); //root\@\(none\):/#|MSTC_R_SystemInitDone|root\@mico:/#
            }
            catch (Exception ex)
            {
                g_bCmdWorkFlag = false;
                MessageBox.Show(null, "等待命令回传失败\n" + ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            g_bCmdWorkFlag = false;
            return true;
        }
        bool ExitFactMode_S12(bool resetRtnFlag, string cmd, int cycleDelay)
        {
            if (g_bCmdWorkFlag)
            {
                return false;
            }
            g_bCmdWorkFlag = true;

            uint retryCount = new uint();
            g_bPortErr = false;


            //重置
            if (resetRtnFlag)
            {
                g_sCmdRtnStrText = String.Empty;
            }
            //尝试打开端口
            try
            {
                if (!serialPortTV.IsOpen)
                {
                    serialPortTV.Open();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                g_bPortErr = true;
                g_bCmdWorkFlag = false;
                return false;
            }
            //初始化串口
            serialPortTV.DiscardInBuffer();
            serialPortTV.DiscardOutBuffer();

            serialPortTV.WriteLine(cmd);    //发送命令

            Delay(40);

            //等待命令回传
            try
            {
                do
                {
                    retryCount++;
                    if (retryCount > 25 + cycleDelay)
                    {
                        g_bCmdWorkFlag = false;
                        return false;
                    }
                    System.Windows.Forms.Application.DoEvents(); //处理消息队列
                    Thread.Sleep(200);
                    System.Windows.Forms.Application.DoEvents();
                } while (Regex.Match(g_sCmdRtnStrText, @"name: mac_bt, size 17").Success == false);
            }
            catch (Exception ex)
            {
                g_bCmdWorkFlag = false;
                MessageBox.Show(null, "等待命令回传失败\n" + ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            g_bCmdWorkFlag = false;
            return true;
        }
        bool EnterSleepModeS12()
        {
            if (g_bCmdWorkFlag)
            {
                return false;
            }
            g_bCmdWorkFlag = true;

            uint retryCount = new uint();
            g_bPortErr = false;


            //重置
            if (true)
            {
                g_sCmdRtnStrText = String.Empty;
            }
            g_bPortErr = false;
            //尝试打开端口
            try
            {
                if (!serialPortTV.IsOpen)
                {
                    serialPortTV.Open();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                g_bPortErr = true;
                g_bCmdWorkFlag = false;
                return false;
            }
            //初始化串口
            serialPortTV.DiscardInBuffer();
            serialPortTV.DiscardOutBuffer();

            serialPortTV.WriteLine("MSTC_SLP");    //发送命令

            Delay(40);

            //等待命令回传
            try
            {
                do
                {
                    retryCount++;
                    if (retryCount > 25)
                    {
                        g_bCmdWorkFlag = false;
                        return false;
                    }
                    System.Windows.Forms.Application.DoEvents(); //处理消息队列
                    Thread.Sleep(200);
                    System.Windows.Forms.Application.DoEvents();
                } while (Regex.Match(g_sCmdRtnStrText, @"enter suspend").Success == false);
            }
            catch (Exception ex)
            {
                g_bCmdWorkFlag = false;
                MessageBox.Show(null, "等待命令回传失败\n" + ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            g_bCmdWorkFlag = false;
            return true;
        }
        void ResetCmdRtnStrText()
        {
            g_sCmdRtnStrText = String.Empty;
        }
        bool ResultCheck(string pattern)
        {
            return Regex.Match(g_sCmdRtnStrText, pattern).Success;
        }
        bool ResultCheck(string strSrouce, string pattern)
        {
            return Regex.Match(strSrouce, pattern).Success;
        }
        bool ResultPick(string strSrouce, string pattern, out string target)
        {
            target = string.Empty;
            Match match = Regex.Match(strSrouce, pattern);
            if (match.Success)
                target = match.Value.ToString();
            else
                return false;

            return true;
        }
        bool WriteIOCard(string cmdStr, int delay)
        {
            if (g_bCmdWorkFlag) return false;
            g_bCmdWorkFlag = true;

            //定义变量
            String strBuf = cmdStr.Trim().Replace(" ", "");
            Byte[] byCmdBuf = new Byte[6];
            int i = 0, j = 0;

            if (strBuf.Length < 10)
            {
                //不合法的指令长度
                g_bCmdWorkFlag = false;
                return false;
            }

            j = 0;
            for (i = 0; i < 5; i++)
            {
                byCmdBuf[i] = Convert.ToByte("0x" + strBuf.Substring(i * 2, 2), 16);
                j += byCmdBuf[i];
            }
            byCmdBuf[5] = (Byte)(j & 0xff);

            g_bPortErr = false;
            //尝试打开串口
            try
            {
                if (!serialPortIOCard.IsOpen)
                {
                    serialPortIOCard.Open();
                }
                serialPortIOCard.DiscardInBuffer();
                serialPortIOCard.DiscardOutBuffer();
                serialPortIOCard.ReadTimeout = 5000;
                serialPortIOCard.WriteTimeout = 5000;
            }
            catch (Exception ex)
            {
                g_bPortErr = true;
                g_bCmdWorkFlag = false;
                // MessageBox.Show(null, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error, MessageBoxDefaultButton.Button1);
                SetMsg("提示" + ex.Message, UDF.COLOR.FAIL);
                return false;
            }

            serialPortIOCard.Write(byCmdBuf, 0, 6);

            if (delay != 0) Delay(delay);
            g_bCmdWorkFlag = false;
            return true;
        }
        bool GetCp310Power(out float power)
        {
            power = 0.0f;
            if (g_bCmdWorkFlag) return false;
            g_bCmdWorkFlag = true;

            //定义变量
            Byte[] byCmdBuf = new Byte[4] { 0x3F, 0x57, 0x3B, 0x0D };
            Byte[] byRtnBuf = new byte[16];
            String strBuf = string.Empty;
            int retryTime = new int();
            Match match;

            g_bPortErr = false;
            //尝试打开串口
            try
            {
                if (!serialPortSick.IsOpen)
                {
                    serialPortSick.Open();
                }
                serialPortSick.DiscardInBuffer();
                serialPortSick.DiscardOutBuffer();
                serialPortSick.ReadTimeout = 5000;
                serialPortSick.WriteTimeout = 5000;
            }
            catch (Exception ex)
            {
                g_bCmdWorkFlag = false;
                g_bPortErr = true;
                MessageBox.Show(null, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error, MessageBoxDefaultButton.Button1);
                return false;
            }

            serialPortSick.Write(byCmdBuf, 0, 4);

            do
            {
                if (retryTime > 20)
                {
                    g_bCmdWorkFlag = false;
                    return false;
                }
                retryTime++;
                Delay(200);
            } while (serialPortSick.BytesToRead < 6);

            serialPortSick.Read(byRtnBuf, 0, 16);
            strBuf = Encoding.Default.GetString(byRtnBuf);
            strBuf = strBuf.TrimEnd('\0').Replace("00.", "0.");
            match = Regex.Match(strBuf, @"\d{1,}\.\d{1,}");
            if (match.Success)
            {
                power = Convert.ToSingle(match.Value);
            }

            g_bCmdWorkFlag = false;
            return true;
        }
        bool WriteCommandToGdm(bool resetRtnFlag, string cmd, int cycleDelay)
        {
            if (g_bCmdWorkFlag) return false;
            g_bCmdWorkFlag = true;

            //定义变量
            //Byte[] byCmdBuf = new Byte[cmd.Length/2];
            Byte[] byRtnBuf = new byte[32];
            string strRtn = string.Empty;
            String strBuf = string.Empty;
            int retryTime = new int();

            g_bPortErr = false;
            //尝试打开串口
            try
            {
                if (!serialPortGDM.IsOpen)
                {
                    serialPortGDM.Open();
                }
                serialPortGDM.DiscardInBuffer();
                serialPortGDM.DiscardOutBuffer();
                serialPortGDM.ReadTimeout = 5000;
                serialPortGDM.WriteTimeout = 5000;
            }
            catch (Exception ex)
            {
                g_bPortErr = true;
                g_bCmdWorkFlag = false;
                MessageBox.Show(null, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error, MessageBoxDefaultButton.Button1);
                return false;
            }

            if (resetRtnFlag) g_sGdmRtnText = String.Empty;

            serialPortGDM.WriteLine(cmd);
            do
            {
                if (retryTime > 20 + cycleDelay)
                {
                    g_bCmdWorkFlag = false;
                    return false;
                }
                retryTime++;
                System.Windows.Forms.Application.DoEvents();
                Thread.Sleep(200);
                System.Windows.Forms.Application.DoEvents();
            } while (!Regex.Match(g_sGdmRtnText, @">\x0D\x0A").Success);

            g_bCmdWorkFlag = false;
            return true;
        }   //WriteCommandToGdm end
        bool OpenDoor()
        {
            if (g_bCmdWorkFlag) return false;
            g_bCmdWorkFlag = true;

            g_bPortErr = false;
            //尝试打开串口
            try
            {
                if (!serialPortDoor.IsOpen) serialPortDoor.Open();
                serialPortDoor.DiscardInBuffer();
                serialPortDoor.DiscardOutBuffer();
                serialPortDoor.ReadTimeout = 5000;
                serialPortDoor.WriteTimeout = 5000;
            }
            catch (Exception ex)
            {
                g_bPortErr = true;
                g_bCmdWorkFlag = false;
                MessageBox.Show(null, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error, MessageBoxDefaultButton.Button1);
                return false;
            }

            serialPortDoor.Write("OPEN\r\n");

            g_bCmdWorkFlag = false;
            return true;
        }
        void Insert_ORALCEdatabase(string str)
        {
            strOKNG = "OK";
            if (Oracle.UpdateServer("insert into rknmgr.progdata (trid,line_code,prog_info,prog_sta,okng) values ('" + textBoxSn.Text + "','" + GlobalConfig.sMesEid.Substring(5, 5) + "','"+ str + "','" + GlobalConfig.sMesEid.Substring(2, 3) + "', '"+ strOKNG +"')") == false)
            {
                SetMsg("上传测试记录失败", UDF.COLOR.FAIL);
            }
        }
        void Insert_ORALCEdatabaseNG(string str)
        {
            strOKNG = "NG";
            if (Oracle.UpdateServer("insert into rknmgr.progdata (trid,line_code,prog_info,prog_sta,okng) values ('" + textBoxSn.Text + "','" + GlobalConfig.sMesEid.Substring(5, 5) + "','" + str + "','" + GlobalConfig.sMesEid.Substring(2, 3) + "', '" + strOKNG + "')") == false)
            {
                SetMsg("上传测试记录失败", UDF.COLOR.FAIL);
            }
        }
        void Insert_BITIME()
        {
            //DateTime dt1 = DateTime.Now;

            string sql = string.Empty;
            string strmac = string.Empty;
            bool bErr = new bool();
            string db = string.Empty;

            GetOracletime();
            OleDbDataReader reader;
            sql = string.Format("select * from rknmgr.insp_bi_time t where t.trid='" + SDriverX.g_modelInfo.sSn + "'");
            bErr = Oracle.ServerExecute(sql, out reader);
            if (bErr)
            {
                reader.Read();
                if (reader.HasRows)
                {
                    //已有数据
                    if (Oracle.UpdateServer("update rknmgr.insp_bi_time set BI_TIME=to_date('" + g_dOracle_time + "', 'yyyy-mm-dd hh24:mi:ss') where trid='" + SDriverX.g_modelInfo.sSn + "'") == false)
                    {
                        SetMsg("上传BI_TIME记录失败", UDF.COLOR.FAIL);
                    }
                }
                else
                {
                    //没有数据
                    if (Oracle.UpdateServer("insert into rknmgr.insp_bi_time (trid,bi_time) values ('" + SDriverX.g_modelInfo.sSn + "',sysdate)") == false)
                    {
                        SetMsg("上传BI_TIME记录失败", UDF.COLOR.FAIL);
                    }
                }
                reader.Close();
            }
        }


        bool CloseDoor()
        {
            if (g_bCmdWorkFlag) return false;
            g_bCmdWorkFlag = true;

            int retryCount = new int();
            byte[] tmp = new byte[8];

            Array.Clear(tmp, 0, 8);
            g_bPortErr = false;
            //尝试打开串口
            try
            {
                if (!serialPortDoor.IsOpen) serialPortDoor.Open();
                serialPortDoor.DiscardInBuffer();
                serialPortDoor.DiscardOutBuffer();
                serialPortDoor.ReadTimeout = 5000;
                serialPortDoor.WriteTimeout = 5000;
            }
            catch (Exception ex)
            {
                g_bPortErr = true;
                g_bCmdWorkFlag = false;
                MessageBox.Show(null, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error, MessageBoxDefaultButton.Button1);
                return false;
            }

            serialPortDoor.Write("CLOSE\r\n");

            try
            {
                do
                {
                    retryCount += 1;
                    if (retryCount > 100)
                    {
                        g_bCmdWorkFlag = false;
                        return false;
                    }
                    System.Windows.Forms.Application.DoEvents(); //处理消息队列
                    Thread.Sleep(50);
                    if (g_iCmdDelay != 0)
                    {
                        System.Windows.Forms.Application.DoEvents();
                        Thread.Sleep(g_iCmdDelay);
                        g_iCmdDelay = 0;
                    }
                } while (serialPortDoor.BytesToRead < 5);
                serialPortDoor.Read(tmp, 0, 5);  //get ack
            }
            catch (Exception e)
            {
                g_bCmdWorkFlag = false;
                MessageBox.Show(null, "Get ACK Fail\n" + e.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            if (Encoding.Default.GetString(tmp).TrimEnd('\0') != "READY")
            {
                g_bCmdWorkFlag = false;
                return false;
            }

            g_bCmdWorkFlag = false;
            return true;
        }
        bool UpdataSpecFromServer()
        {
            String sStrBuf = string.Empty;

            //FW
            sStrBuf = GlobalConfig.ReadIniFile("TEST", "FW", @"\\192.168.158.25\te\setup\FTTEST\spec\config.ini");
            if (sStrBuf.Length == 0)
            {
                SetMsg(@"\\192.168.158.25\te\setup\FTTEST\spec\config.ini 未找到 FW 规格，请向 TE 报告此问题", UDF.COLOR.FAIL);
                return false;
            }
            else
            {
                GlobalConfig.sFw = sStrBuf.ToUpper().Replace(" ", "");
            }

            //FW2
            sStrBuf = GlobalConfig.ReadIniFile("TEST", "FW2", @"\\192.168.158.25\te\setup\FTTEST\spec\config.ini");
            if (sStrBuf.Length == 0)
            {
                SetMsg(@"\\192.168.158.25\te\setup\FTTEST\spec\config.ini 上未找到 FW2 规格，请向 TE 报告此问题", UDF.COLOR.FAIL);
                return false;
            }
            else
            {
                GlobalConfig.sFw2 = sStrBuf.ToUpper().Replace(" ", "");
            }

            g_iPtInitFlag |= INIT_GETTESTITEM;
            return true;
        }
        void InitGridFormatA()
        {
            int iDataGridWidth = new int();

            dataGridViewTestData.RowHeadersVisible = false;
            dataGridViewTestData.Rows.Clear();
            dataGridViewTestData.Columns.Clear();

            iDataGridWidth = this.dataGridViewTestData.Width;
            dataGridViewTestData.Columns.Add("Col1", "序号");
            dataGridViewTestData.Columns["Col1"].Width = Convert.ToInt32(iDataGridWidth * 0.10f);
            dataGridViewTestData.Columns.Add("Col2", "机台 SN");
            dataGridViewTestData.Columns["Col2"].Width = Convert.ToInt32(iDataGridWidth * 0.25f);
            dataGridViewTestData.Columns.Add("Col3", "项目");
            dataGridViewTestData.Columns["Col3"].Width = Convert.ToInt32(iDataGridWidth * 0.20f);
            dataGridViewTestData.Columns.Add("Col4", "OK/NG");
            dataGridViewTestData.Columns["Col4"].Width = Convert.ToInt32(iDataGridWidth * 0.10f);
            dataGridViewTestData.Columns.Add("Col5", "测试时间");
            dataGridViewTestData.Columns["Col5"].Width = Convert.ToInt32(iDataGridWidth * 0.40f);

            g_complexConSetting.sDataGradView = this.dataGridViewTestData.RowHeadersWidth + ",";
            for (int i = 0; i < dataGridViewTestData.ColumnCount; i++)
            {
                g_complexConSetting.sDataGradView += (this.dataGridViewTestData.Columns[i].Width / g_fWidthScaling) + ",";
            }
        }
        void AddDataA(string sn, string item, string flag)
        {
            int index = new int();

            if (this.dataGridViewTestData.RowCount > 200)
            {
                this.dataGridViewTestData.Rows.Clear();
            }
            index = this.dataGridViewTestData.Rows.Add();
            this.dataGridViewTestData.Rows[index].Cells[0].Value = dataGridViewTestData.RowCount - 1;
            this.dataGridViewTestData.Rows[index].Cells[1].Value = sn;
            this.dataGridViewTestData.Rows[index].Cells[2].Value = item;
            this.dataGridViewTestData.Rows[index].Cells[3].Value = flag;
            this.dataGridViewTestData.Rows[index].Cells[4].Value = System.DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss");
            this.dataGridViewTestData.FirstDisplayedScrollingRowIndex = this.dataGridViewTestData.Rows[index].Index;
            this.dataGridViewTestData.Rows[index].Selected = true;
        }
        void InitGridFormatB()
        {
            int iDataGridWidth = new int();

            dataGridViewTestData.RowHeadersVisible = false;
            dataGridViewTestData.Rows.Clear();
            dataGridViewTestData.Columns.Clear();

            iDataGridWidth = this.dataGridViewTestData.Width;
            dataGridViewTestData.Columns.Add("Col1", "序号");
            dataGridViewTestData.Columns["Col1"].Width = Convert.ToInt32(iDataGridWidth * 0.15f);
            dataGridViewTestData.Columns.Add("Col2", "机台 SN");
            dataGridViewTestData.Columns["Col2"].Width = Convert.ToInt32(iDataGridWidth * 0.25f);
            dataGridViewTestData.Columns.Add("Col3", "C-T");
            dataGridViewTestData.Columns["Col3"].Width = Convert.ToInt32(iDataGridWidth * 0.15f);
            dataGridViewTestData.Columns.Add("Col4", "测试时间");
            dataGridViewTestData.Columns["Col4"].Width = Convert.ToInt32(iDataGridWidth * 0.45f);

            g_complexConSetting.sDataGradView = this.dataGridViewTestData.RowHeadersWidth + ",";
            for (int i = 0; i < dataGridViewTestData.ColumnCount; i++)
            {
                g_complexConSetting.sDataGradView += (this.dataGridViewTestData.Columns[i].Width / g_fWidthScaling) + ",";
            }
        }
        void AddDataB(string sn, int ct)
        {
            int index = new int();

            //if (this.dataGridViewTestData.RowCount > 200)
            //{
            //    this.dataGridViewTestData.Rows.Clear();
            //}
            index = this.dataGridViewTestData.Rows.Add();
            this.dataGridViewTestData.Rows[index].Cells[0].Value = dataGridViewTestData.RowCount - 1;
            this.dataGridViewTestData.Rows[index].Cells[1].Value = sn;
            this.dataGridViewTestData.Rows[index].Cells[2].Value = ct;
            this.dataGridViewTestData.Rows[index].Cells[3].Value = System.DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss");
            this.dataGridViewTestData.FirstDisplayedScrollingRowIndex = this.dataGridViewTestData.Rows[index].Index;
            this.dataGridViewTestData.Rows[index].Selected = true;
        }
        bool RunAdbCmd(string cmd, out string ack, int skipOption = 0)
        {
            ack = string.Empty;

            try
            {
                textBoxAck.AppendText("CMD:\r\n" + cmd + "\r\n"); //cmd

                Process process = new Process();
                process.StartInfo.FileName = "cmd";
                process.StartInfo.Arguments = " /c " + cmd; // " /c adb shell cat /sdcard/Download/command_ack.txt"
                process.StartInfo.UseShellExecute = false;
                 process.StartInfo.WindowStyle = ProcessWindowStyle.Hidden;
                process.StartInfo.CreateNoWindow = true;
                process.StartInfo.RedirectStandardOutput = true;
                process.Start();
                System.Windows.Forms.Application.DoEvents();
                process.WaitForExit();
                if ((skipOption & 0x01) == 0)
                {
                    ack = process.StandardOutput.ReadToEnd();
                    textBoxAck.AppendText("ACK:\r\n" + ack + "\r\n");
                }
            }
            catch (Exception e)
            {
                SetMsg(e.Message, UDF.COLOR.FAIL);
                return false;
            }

            return true;
        }
        bool RunAdbCmd(string cmd, string query_ack, out string ack, int skipOption = 0)
        {
            ack = string.Empty;

            //CMD
            try
            {
                textBoxAck.AppendText("CMD:\r\n" + cmd + "\r\n"); //cmd

                Process process = new Process();
                process.StartInfo.FileName = "cmd";
                process.StartInfo.Arguments = " /c " + cmd; // " /c adb shell cat /sdcard/Download/command_ack.txt"
                process.StartInfo.UseShellExecute = false;
                process.StartInfo.WindowStyle = ProcessWindowStyle.Hidden;
                process.StartInfo.CreateNoWindow = true;
                process.StartInfo.RedirectStandardOutput = true;
                process.Start();
                System.Windows.Forms.Application.DoEvents();
                process.WaitForExit();
                if ((skipOption & 0x01) == 0)
                {
                    ack = process.StandardOutput.ReadToEnd();
                    textBoxAck.AppendText("ACK:\r\n" + ack + "\r\n");
                }
            }
            catch (Exception e)
            {
                SetMsg(e.Message, UDF.COLOR.FAIL);
                return false;
            }

            Delay(700);

            //QUERY ACK
            try
            {
                textBoxAck.AppendText("CMD:\r\n" + query_ack + "\r\n"); //cmd

                Process process = new Process();
                process.StartInfo.FileName = "cmd";
                process.StartInfo.Arguments = " /c " + query_ack; // " /c adb shell cat /sdcard/Download/command_ack.txt"
                process.StartInfo.UseShellExecute = false;
                process.StartInfo.WindowStyle = ProcessWindowStyle.Hidden;
                process.StartInfo.CreateNoWindow = true;
                process.StartInfo.RedirectStandardOutput = true;
                process.Start();
                System.Windows.Forms.Application.DoEvents();
                process.WaitForExit();
                if ((skipOption & 0x02) == 0)
                {
                    ack = process.StandardOutput.ReadToEnd();
                    textBoxAck.AppendText("ACK:\r\n" + ack + "\r\n");
                }
            }
            catch (Exception e)
            {
                SetMsg(e.Message, UDF.COLOR.FAIL);
                return false;
            }


            return true;
        }
        bool IO_Card_Output(string strPort,int idelay)
        {
            timerIO_CARD.Enabled = false;
            switch (strPort)
            {
                case "1":
                    Write_IOCARD_OUT("AA BB 01 01 01 68", 6, 20, 6);
                    Delay(idelay);
                    Write_IOCARD_OUT("AA BB 01 01 00 67", 6, 20, 6);
                    break;
                case "2":
                    Write_IOCARD_OUT("AA BB 01 02 01 69", 6, 20, 6);
                    Delay(idelay);
                    Write_IOCARD_OUT("AA BB 01 02 00 68", 6, 20, 6);
                    break;
                case "3":
                    Write_IOCARD_OUT("AA BB 01 03 01 6A", 6, 20, 6);
                    Delay(idelay);
                    Write_IOCARD_OUT("AA BB 01 03 00 69", 6, 20, 6);
                    break;
                case "4":
                    Write_IOCARD_OUT("AA BB 01 04 01 6B", 6, 20, 6);
                    Delay(idelay);
                    Write_IOCARD_OUT("AA BB 01 04 00 6A", 6, 20, 6);
                    break;
                default:
                    break;
            }
            return true;
        }

        bool IO_Card_Intput(string strPort, int idelay)
        {
            switch (strPort)
            {
                case "1":
                    Write_IOCARD_OUT("AA BB 01 01 01 68", 6, 20, 6);
                    Delay(idelay);
                    Write_IOCARD_OUT("AA BB 01 01 00 67", 6, 20, 6);
                    break;
                case "2":
                    Write_IOCARD_OUT("AA BB 01 02 01 69", 6, 20, 6);
                    Delay(idelay);
                    Write_IOCARD_OUT("AA BB 01 02 00 68", 6, 20, 6);
                    break;
                case "3":
                    Write_IOCARD_OUT("AA BB 01 03 01 6A", 6, 20, 6);
                    Delay(idelay);
                    Write_IOCARD_OUT("AA BB 01 03 00 69", 6, 20, 6);
                    break;
                case "4":
                    Write_IOCARD_OUT("AA BB 01 04 01 6B", 6, 20, 6);
                    Delay(idelay);
                    Write_IOCARD_OUT("AA BB 01 04 00 6A", 6, 20, 6);
                    break;
                default:
                    break;
            }
            return true;
        }
        void  IO_Card_Reset()
        {
            //AA BB 01 1C 01 83   关闭全部继电器 AA BB 01 DE 01 45   清除保存的继电器状态，上电默认全关
            Write_IOCARD_OUT("AA BB 01 1C 01 83", 6, 20, 6);
            Delay(50);
            Write_IOCARD_OUT("AA BB 01 DE 01 45", 6, 20, 6);
        }

        bool Sick_scan()
        {
            int i = 0;
            int nTry = 0;
            ReRead:
            textBoxSn.Text = "";
            string strbuf = string.Empty;
            byte[] byteTmp = new byte [30];
            do
            {
                try
                {
                    serialPortSick.DiscardInBuffer();
                    serialPortSick.DiscardOutBuffer();
                    if (checkBoxJES.Checked ==false)
                    {
                        serialPortSick.Write("K"); //write cmd
                    }
                    else
                    {
                        serialPortSick.Write("K"+"\r\n"); //write cmd
                    }
                    Thread.Sleep(100);
                    int n = serialPortSick.BytesToRead;
                    if (n == 0)
                    {
                        Delay(50);
                        nTry++;
                        if (nTry < 50) goto ReRead;
                        return false;
                    }
                    serialPortSick.Read(byteTmp, 0, n);  // serialPortTV.Read(tmp, 0, rtnLen);  //get ack
                    for (i = 0; i < n; i++)
                    {
                        strbuf = strbuf + Convert.ToChar(byteTmp[i]);
                    }
                }
                catch (Exception e)
                {
                    //MessageBox.Show(null, e.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    Delay(50);
                    nTry++;
                    if (nTry < 50) goto ReRead;
                    return false;
                }
                nTry++;
                if (nTry > 30)
                {
                    return false;
                }
            }
            while (strbuf.Length <10);

            if  ((strbuf.Length) < 10 || (strbuf.Length) > 20 )
            {
                nTry++;
                Thread.Sleep(50);
                if (nTry< 50 ) goto ReRead;
                return false;
            }
            if (checkBoxJES.Checked == false)
            {
                textBoxSn.Text = Convert.ToString(strbuf).Trim();
            }
            else
            {
                //strbuf = Mid(strbuf, 1, Len(strbuf) - 1)    '去除尾字符
                textBoxSn.Text = strbuf.Trim().Substring(0, strbuf.Length - 1);
            }
            return true;
        }

        private Boolean Sick_scan_again(out string strsn2)
        {
            int i = 0;
            int nTry = 0;
            //string strsn2 = string.Empty;  
            strsn2 = "";
            ReRead:
            string strbuf = string.Empty;
            byte[] byteTmp = new byte[30];
            do
            {
                try
                {
                    serialPortSick.DiscardInBuffer();
                    serialPortSick.DiscardOutBuffer();
                    if (checkBoxJES.Checked == false)
                    {
                        serialPortSick.Write("K"); //write cmd
                    }
                    else
                    {
                        serialPortSick.Write("K" + "\r\n"); //write cmd
                    }
                    Thread.Sleep(100);
                    int n = serialPortSick.BytesToRead;
                    if (n == 0)
                    {
                        Delay(50);
                        nTry++;
                        if (nTry < 50) goto ReRead;
                        return false;
                    }
                    serialPortSick.Read(byteTmp, 0, n);  // serialPortTV.Read(tmp, 0, rtnLen);  //get ack
                    for (i = 0; i < n; i++)
                    {
                        strbuf = strbuf + Convert.ToChar(byteTmp[i]);
                    }
                }
                catch (Exception e)
                {
                    //MessageBox.Show(null, e.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    Delay(50);
                    nTry++;
                    if (nTry < 50) goto ReRead;
                    return false;
                }
                nTry++;
                if (nTry > 30)
                {
                    return false;
                }
            }while (strbuf.Length < 12);

            try
            {
                if ((strbuf.Length) < 12 || (strbuf.Length) > 20)
                {
                    nTry++;
                    Thread.Sleep(50);
                    if (nTry < 50) goto ReRead;
                    return false;
                }

                if (checkBoxJES.Checked == false)
                {
                    strsn2 = Convert.ToString(strbuf).Trim();
                }
                else
                {
                    //strbuf = Mid(strbuf, 1, Len(strbuf) - 1)    '去除尾字符
                    strsn2 = strbuf.Trim().Substring(0, strbuf.Length - 1);
                }
            }
            catch (Exception e)
            {
                goto ReRead;
            }
            return true;
        }
        void savelogs(string log)
        {
            //string path = "D:\\Users\\Confidence\\Testing\\";
            string strFile = "";

            // if (!string.IsNullOrWhiteSpace(SDriverX.g_modelInfo.sSn))

            if (logFlag == true)
            {
                logFlag = false;
                //string date = DateTime.Now.ToString("yyyyMMdd") + ".txt";   //日志文件后缀名，例 *20171101.txt
                strLogFileName = DateTime.Now.ToString("yyyyMMddHHmmss");   //日志文件后缀名，例 *20171101
                if (!string.IsNullOrWhiteSpace(SDriverX.g_modelInfo.sSn))
                {
                    strLogFileName = strLogFileName + "_" + SDriverX.g_modelInfo.sSn;
                }
            }
         

            // }
            //else
            //{
            //  return;
            //}

            strLogFileName = strLogFileName.Replace("/", "");

            // DateTime tDate = DateTime.Now;
            // DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");

            if (!Directory.Exists(@"C:\\logs\Edradour\"))
            {
                Directory.CreateDirectory(@"C:\\logs\Edradour\");
            }




            log = "[" + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "]" + log;

            System.IO.File.AppendAllText(@"C:\\logs\Edradour\" + strLogFileName + ".txt", "\r\n" + log);



        }
        void savelogsSpecial(string log)//no use
        {
            //string path = "D:\\Users\\Confidence\\Testing\\";
            string strFile = "test";
            /*
            if (!string.IsNullOrWhiteSpace(SDriverX.g_modelInfo.sSn))
            {
                //strFile = textBoxSn.Text;
                strFile = SDriverX.g_modelInfo.sSn;
            }
            else
            {
                return;
            }*/

            strFile = strFile.Replace("/", "");
            /*
            if (!Directory.Exists("C:\\" + "Logs"))
            {
                Directory.CreateDirectory("C:\\" + "Logs");
            }
            System.IO.File.AppendAllText("C:\\logs\\" + strFile + ".txt", "\r\n" + log);
            */
            DateTime tDate = DateTime.Now;
            // DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");

            if (!Directory.Exists("D:\\" + "Logs"))
            {
                Directory.CreateDirectory("D:\\" + "Logs");
            }
            string strTxt = ".txt";
            if (A1T5station_flag.Equals("A1"))//A1
            {
                //A1_log_name = "D:\\logs\\" + "AV1-19IBOHVK-00002" + "_A1-MIC";

                //int cnt = 0;

                //避免SN是空白字串
                if (SDriverX.g_modelInfo.sSn.Length == 0 || string.IsNullOrEmpty(SDriverX.g_modelInfo.sSn))
                {
                    //if (cnt >= 2)
                    return;

                    //  cnt++;

                    //SDriverX.g_modelInfo.sSn = textBoxSn.Text.Trim().ToUpper();
                    // Thread.Sleep(1000);

                }


                A1_log_name = "D:\\logs\\" + SDriverX.g_modelInfo.sSn + "_A1-MIC";
                /*
                if (initail_log_bool == true)
                {
                    System.IO.File.Copy("D:\\logs\\" + "initial_log" + ".txt", A1_log_name + strTxt, true);
                    initail_log_bool = false;
                }*/
                System.IO.File.AppendAllText(A1_log_name + strTxt, "\r\n" + log);

            }
            else if (A1T5station_flag.Equals("T5"))//T5
            {
                //T5_log_name = "D:\\logs\\" + "2438AP0CHAJ8" + "_T5-AUT";

                T5_log_name = "D:\\logs\\" + SDriverX.g_modelInfo.sSn + "_T5-AUT";
                /*
                if (initail_log_bool == true)
                {
                    System.IO.File.Copy("D:\\logs\\" + "initial_log" + ".txt", T5_log_name + strTxt, true);
                    initail_log_bool = false;
                }*/
                System.IO.File.AppendAllText(T5_log_name + strTxt, "\r\n" + log);

            }
            else
            {
                System.IO.File.AppendAllText("D:\\logs\\" + strFile + ".txt", "\r\n" + log);
            }




        }
        public static void GetOracletime()
        {
            string strOracle = string.Empty;
            OleDbDataReader reader;

            //sql = string.Format("select * from rknmgr.insp_bi_time t where t.trid='" + SDriverX.g_modelInfo.sSn + "'");
            //bErr = Oracle.ServerExecute(sql, out reader);
            if (Oracle.ServerExecute("select sysdate from dual", out reader) == true)
            { 
                reader.Read();
                g_dOracle_time = Convert.ToDateTime(reader[0]);
                reader.Close();
            }
        }

        public static void GetSqltime()
        {
            string strOracle = string.Empty;
            SqlDataReader reader = null;

            //sql = string.Format("select * from rknmgr.insp_bi_time t where t.trid='" + SDriverX.g_modelInfo.sSn + "'");
            //bErr = Oracle.ServerExecute(sql, out reader);
            Sql.DefaultDatabase = Sql.DatabaseOpt.RAKEN_SFIS;
            if (Sql.ServerExecute("select getdate() as date", out reader) == true)
            {
                try
                {
                    reader.Read();
                    g_dSql_time = Convert.ToDateTime(reader[0]);
                    reader.Close();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(null, ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
        }
        private void Process_Exited(object sender, EventArgs e)
        {
            if (!g_bAdbProcessExited) g_bAdbProcessExited = true;
        }
    }
}
