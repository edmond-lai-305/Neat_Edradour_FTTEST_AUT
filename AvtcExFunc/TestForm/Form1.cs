using AvtcExFunc;
using CommonDefine;
using System;
using System.ComponentModel;
using System.Data;
using System.Linq;
using System.Windows.Forms;


namespace TestForm
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            object iniContent = "";
            object test = "";
            //FileUtility.ReadIniFile(@"D:\Logi_Tool\lab_exe_v0.3\output\lab_output.ini", "", "", "", "", "RESULT", "lab", ref iniContent);


            //FileUtility.ReadIniFile(@"D:\Debug\data_command_ack.txt", "", "", "", "", "RESULT", "lab", ref iniContent);
            // FileUtility.ReadFile(ref iniContent, @"D:\command_ack_m5g.txt", "", "", "", "");
            //string[] art = iniContent.ToString().Split('\r');
            //string tt = "";
            //string[] art = new string[10];
            //StringUtility.String2Array(ref art, ',', iniContent.ToString());
            //StringUtility.StringGetValue(ref tt, iniContent.ToString(), "=");
            //ArrayStringGetValueByKeyandcompare(ref test, "-30", "16", art, "RSSI-A", "[", "]", '=');
            //LogiUtility.RSSIValueCheck(iniContent.ToString(), DixielRSSICheckTypeEnum.RSSIA, '=', 1, 30, 5);
            //MessageWindowsUtility f = new MessageWindowsUtility();
            //f.ShowWindows(true, "show test", "test \r\nshow", System.Drawing.KnownColor.Red, false,10);
            //f.ShowDialog("show test", "test \r\nshow", System.Drawing.KnownColor.Red);
            // f.ShowWindows(true);
            //VideoPlayUtility frm = new VideoPlayUtility();
            //frm.ShowWindows(true, @"D:\故宫美食片段12_(AVC_H@L5.1_3840x2160_50M.AAC_317_48K_2ch).mp4");
            //frm.ShowWindows(true, "show test", "test \r\nshow", System.Drawing.KnownColor.Red, false, 10);
            //frm.ShowVideoWindows(@"D:\故宫美食片段12_(AVC_H@L5.1_3840x2160_50M.AAC_317_48K_2ch).mp4", "testtitile", "show message", System.Drawing.KnownColor.Red, true, false);
            //VideoPlayUtility.ShowVideoWindows(@"D:\故宫美食片段12_(AVC_H@L5.1_3840x2160_50M.AAC_317_48K_2ch).mp4","testtitile","show message",System.Drawing.KnownColor.Red, true,false);
            // f.ShowDialog("dsa", "as",System.Drawing.KnownColor.Red);
            //CommandUtility cmu = new CommandUtility();
            //cmu.CommandThenPullJpgContent();

            string ack = "";
            DllResult result = CommandUtility.CommandLine(ref ack, "adb shell am startservice -n com.amtran.factory/.FactoryService --es Action TakePicture --ei displayTime 1 --ei captureDelay 3 --ez cameraRotate 0", false, false, 1000);
            if (result.State == TestStatus.OK) {
                MessageBox.Show(result.State.ToString(), "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                bool sizeConsistent = true;
                string previousSize = null;

                for (int i = 0; i < 5; i++) {
                    DllResult result2 = CommandUtility.CommandLine(ref ack, "adb shell su root sh -c 'stat -c%s /sdcard/Download/camera_test.jpg'", false, false, 1000);
                    MessageBox.Show(result2.ToString(), "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (result2.State != TestStatus.OK) {
                        sizeConsistent = false;
                        break;
                    }

                    string currentSize = result2.ToString();
                    if (previousSize == null) {
                        previousSize = currentSize;
                    } else if (previousSize != currentSize) {
                        sizeConsistent = false;
                        break;
                    }
                }
            }

        }

        private void button2_Click(object sender, EventArgs e)
        {
            //VideoPlayUtility.ShowVideoWindows(@"D:\故宫美食片段12_(AVC_H@L5.1_3840x2160_50M.AAC_317_48K_2ch).mp4", "testtitile22", "show message22", System.Drawing.KnownColor.Red, true, true);
            //VideoPlayUtility frm = new VideoPlayUtility();
            //frm.ShowVideoComfirm(false,"show test", "test show", System.Drawing.KnownColor.Red, true, 10);
        }
    }
}
