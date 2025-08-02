namespace NEAT_HARRIS_AUDIO
{
    partial class FormMain
    {
        /// <summary>
        /// 必需的设计器变量。
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// 清理所有正在使用的资源。
        /// </summary>
        /// <param name="disposing">如果应释放托管资源，为 true；否则为 false。</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows 窗体设计器生成的代码

        /// <summary>
        /// 设计器支持所需的方法 - 不要修改
        /// 使用代码编辑器修改此方法的内容。
        /// </summary>
        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FormMain));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            this.buttonExit = new System.Windows.Forms.Button();
            this.buttonSetting = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.checkBoxJES = new System.Windows.Forms.CheckBox();
            this.textBoxFW = new System.Windows.Forms.TextBox();
            this.buttonAutoScan = new System.Windows.Forms.Button();
            this.buttonManScan = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.textBoxRC_SN = new System.Windows.Forms.TextBox();
            this.labelProgMode = new System.Windows.Forms.Label();
            this.textBoxCycle = new System.Windows.Forms.TextBox();
            this.textBoxMeseid = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.label7 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.buttonSignal = new System.Windows.Forms.Button();
            this.textResult = new System.Windows.Forms.TextBox();
            this.textBoxPn = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.textBoxModel = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.comboBoxCmdDelay = new System.Windows.Forms.ComboBox();
            this.groupBox5 = new System.Windows.Forms.GroupBox();
            this.progressBar1 = new System.Windows.Forms.ProgressBar();
            this.listBoxSetup = new System.Windows.Forms.ListBox();
            this.dataGridViewTestData = new System.Windows.Forms.DataGridView();
            this.textBoxAck = new System.Windows.Forms.TextBox();
            this.textBoxSn = new System.Windows.Forms.TextBox();
            this.labelMsgtip = new System.Windows.Forms.Label();
            this.serialPortTV = new System.IO.Ports.SerialPort(this.components);
            this.serialPortGDM = new System.IO.Ports.SerialPort(this.components);
            this.serialPortIOCard = new System.IO.Ports.SerialPort(this.components);
            this.serialPortSick = new System.IO.Ports.SerialPort(this.components);
            this.serialPortMHL = new System.IO.Ports.SerialPort(this.components);
            this.timerCycle = new System.Windows.Forms.Timer(this.components);
            this.serialPortDoor = new System.IO.Ports.SerialPort(this.components);
            this.button1 = new System.Windows.Forms.Button();
            this.button2 = new System.Windows.Forms.Button();
            this.button3 = new System.Windows.Forms.Button();
            this.button4 = new System.Windows.Forms.Button();
            this.serialPort = new System.IO.Ports.SerialPort(this.components);
            this.timerIO_CARD = new System.Windows.Forms.Timer(this.components);
            this.timertest = new System.Windows.Forms.Timer(this.components);
            this.progressBar2 = new System.Windows.Forms.ProgressBar();
            this.pictureBoxLogo = new System.Windows.Forms.PictureBox();
            this.label4 = new System.Windows.Forms.Label();
            this.button5 = new System.Windows.Forms.Button();
            this.ApOutputFormatBtn = new System.Windows.Forms.Button();
            this.CkOutputFormatBtn = new System.Windows.Forms.Button();
            this.menuStrip1 = new System.Windows.Forms.MenuStrip();
            this.groupBox1.SuspendLayout();
            this.groupBox5.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewTestData)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBoxLogo)).BeginInit();
            this.SuspendLayout();
            // 
            // buttonExit
            // 
            this.buttonExit.Image = ((System.Drawing.Image)(resources.GetObject("buttonExit.Image")));
            this.buttonExit.Location = new System.Drawing.Point(993, 21);
            this.buttonExit.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.buttonExit.Name = "buttonExit";
            this.buttonExit.Size = new System.Drawing.Size(123, 105);
            this.buttonExit.TabIndex = 2;
            this.buttonExit.TabStop = false;
            this.buttonExit.TextAlign = System.Drawing.ContentAlignment.BottomCenter;
            this.buttonExit.UseVisualStyleBackColor = true;
            this.buttonExit.Click += new System.EventHandler(this.buttonExit_Click);
            // 
            // buttonSetting
            // 
            this.buttonSetting.Image = ((System.Drawing.Image)(resources.GetObject("buttonSetting.Image")));
            this.buttonSetting.Location = new System.Drawing.Point(861, 21);
            this.buttonSetting.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.buttonSetting.Name = "buttonSetting";
            this.buttonSetting.Size = new System.Drawing.Size(123, 105);
            this.buttonSetting.TabIndex = 1;
            this.buttonSetting.TabStop = false;
            this.buttonSetting.Text = "设置(&S)";
            this.buttonSetting.TextAlign = System.Drawing.ContentAlignment.BottomCenter;
            this.buttonSetting.UseVisualStyleBackColor = true;
            this.buttonSetting.Click += new System.EventHandler(this.buttonSetting_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.buttonExit);
            this.groupBox1.Controls.Add(this.checkBoxJES);
            this.groupBox1.Controls.Add(this.buttonSetting);
            this.groupBox1.Controls.Add(this.textBoxFW);
            this.groupBox1.Controls.Add(this.buttonAutoScan);
            this.groupBox1.Controls.Add(this.buttonManScan);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.textBoxRC_SN);
            this.groupBox1.Controls.Add(this.labelProgMode);
            this.groupBox1.Controls.Add(this.textBoxCycle);
            this.groupBox1.Controls.Add(this.textBoxMeseid);
            this.groupBox1.Controls.Add(this.label8);
            this.groupBox1.Controls.Add(this.label7);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Font = new System.Drawing.Font("宋体", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            this.groupBox1.ForeColor = System.Drawing.Color.MidnightBlue;
            this.groupBox1.Location = new System.Drawing.Point(14, 168);
            this.groupBox1.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Padding = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.groupBox1.Size = new System.Drawing.Size(1120, 141);
            this.groupBox1.TabIndex = 16;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "本站信息";
            // 
            // checkBoxJES
            // 
            this.checkBoxJES.AutoSize = true;
            this.checkBoxJES.Enabled = false;
            this.checkBoxJES.Location = new System.Drawing.Point(624, 6);
            this.checkBoxJES.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.checkBoxJES.Name = "checkBoxJES";
            this.checkBoxJES.Size = new System.Drawing.Size(91, 22);
            this.checkBoxJES.TabIndex = 42;
            this.checkBoxJES.Text = "基恩士";
            this.checkBoxJES.UseVisualStyleBackColor = true;
            // 
            // textBoxFW
            // 
            this.textBoxFW.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.textBoxFW.Location = new System.Drawing.Point(74, 84);
            this.textBoxFW.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.textBoxFW.Name = "textBoxFW";
            this.textBoxFW.ReadOnly = true;
            this.textBoxFW.Size = new System.Drawing.Size(259, 28);
            this.textBoxFW.TabIndex = 41;
            this.textBoxFW.TabStop = false;
            // 
            // buttonAutoScan
            // 
            this.buttonAutoScan.Location = new System.Drawing.Point(724, 26);
            this.buttonAutoScan.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.buttonAutoScan.Name = "buttonAutoScan";
            this.buttonAutoScan.Size = new System.Drawing.Size(128, 32);
            this.buttonAutoScan.TabIndex = 40;
            this.buttonAutoScan.Text = "自动扫描";
            this.buttonAutoScan.UseVisualStyleBackColor = true;
            this.buttonAutoScan.Click += new System.EventHandler(this.buttonAutoScan_Click);
            // 
            // buttonManScan
            // 
            this.buttonManScan.Location = new System.Drawing.Point(724, 58);
            this.buttonManScan.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.buttonManScan.Name = "buttonManScan";
            this.buttonManScan.Size = new System.Drawing.Size(128, 32);
            this.buttonManScan.TabIndex = 38;
            this.buttonManScan.Text = "手动扫描";
            this.buttonManScan.UseVisualStyleBackColor = true;
            this.buttonManScan.Click += new System.EventHandler(this.buttonManScan_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(9, 89);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(68, 18);
            this.label1.TabIndex = 11;
            this.label1.Text = "Model:";
            // 
            // textBoxRC_SN
            // 
            this.textBoxRC_SN.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.textBoxRC_SN.Location = new System.Drawing.Point(627, 30);
            this.textBoxRC_SN.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.textBoxRC_SN.Name = "textBoxRC_SN";
            this.textBoxRC_SN.ReadOnly = true;
            this.textBoxRC_SN.Size = new System.Drawing.Size(90, 28);
            this.textBoxRC_SN.TabIndex = 9;
            this.textBoxRC_SN.TabStop = false;
            // 
            // labelProgMode
            // 
            this.labelProgMode.BackColor = System.Drawing.Color.Transparent;
            this.labelProgMode.Font = new System.Drawing.Font("Microsoft Sans Serif", 48F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.labelProgMode.ForeColor = System.Drawing.Color.BlueViolet;
            this.labelProgMode.Location = new System.Drawing.Point(645, 1);
            this.labelProgMode.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.labelProgMode.Name = "labelProgMode";
            this.labelProgMode.Size = new System.Drawing.Size(408, 15);
            this.labelProgMode.TabIndex = 30;
            this.labelProgMode.Text = "FTTEST";
            this.labelProgMode.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // textBoxCycle
            // 
            this.textBoxCycle.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.textBoxCycle.Location = new System.Drawing.Point(627, 89);
            this.textBoxCycle.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.textBoxCycle.Name = "textBoxCycle";
            this.textBoxCycle.ReadOnly = true;
            this.textBoxCycle.Size = new System.Drawing.Size(90, 28);
            this.textBoxCycle.TabIndex = 7;
            this.textBoxCycle.TabStop = false;
            this.textBoxCycle.Text = "0";
            // 
            // textBoxMeseid
            // 
            this.textBoxMeseid.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.textBoxMeseid.Location = new System.Drawing.Point(420, 30);
            this.textBoxMeseid.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.textBoxMeseid.Name = "textBoxMeseid";
            this.textBoxMeseid.ReadOnly = true;
            this.textBoxMeseid.Size = new System.Drawing.Size(116, 28);
            this.textBoxMeseid.TabIndex = 5;
            this.textBoxMeseid.TabStop = false;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Location = new System.Drawing.Point(338, 89);
            this.label8.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(78, 18);
            this.label8.TabIndex = 6;
            this.label8.Text = "Result:";
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Location = new System.Drawing.Point(548, 35);
            this.label7.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(78, 18);
            this.label7.TabIndex = 5;
            this.label7.Text = "PROGID:";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(548, 90);
            this.label5.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(68, 18);
            this.label5.TabIndex = 3;
            this.label5.Text = "Cycle:";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(338, 36);
            this.label3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(78, 18);
            this.label3.TabIndex = 1;
            this.label3.Text = "MESEID:";
            // 
            // buttonSignal
            // 
            this.buttonSignal.BackColor = System.Drawing.Color.LawnGreen;
            this.buttonSignal.Font = new System.Drawing.Font("微软雅黑", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            this.buttonSignal.Location = new System.Drawing.Point(400, 109);
            this.buttonSignal.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.buttonSignal.Name = "buttonSignal";
            this.buttonSignal.Size = new System.Drawing.Size(110, 36);
            this.buttonSignal.TabIndex = 39;
            this.buttonSignal.Text = "STOP";
            this.buttonSignal.UseVisualStyleBackColor = false;
            this.buttonSignal.Click += new System.EventHandler(this.buttonSignal_Click);
            // 
            // textResult
            // 
            this.textResult.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.textResult.Location = new System.Drawing.Point(273, 111);
            this.textResult.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.textResult.Name = "textResult";
            this.textResult.ReadOnly = true;
            this.textResult.Size = new System.Drawing.Size(116, 29);
            this.textResult.TabIndex = 10;
            this.textResult.TabStop = false;
            this.textResult.TextChanged += new System.EventHandler(this.textResult_TextChanged);
            // 
            // textBoxPn
            // 
            this.textBoxPn.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.textBoxPn.Location = new System.Drawing.Point(33, 112);
            this.textBoxPn.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.textBoxPn.Name = "textBoxPn";
            this.textBoxPn.ReadOnly = true;
            this.textBoxPn.Size = new System.Drawing.Size(169, 29);
            this.textBoxPn.TabIndex = 8;
            this.textBoxPn.TabStop = false;
            this.textBoxPn.TextChanged += new System.EventHandler(this.textBoxPn_TextChanged);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("微软雅黑", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            this.label6.Location = new System.Drawing.Point(-4, 116);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(39, 25);
            this.label6.TabIndex = 4;
            this.label6.Text = "PN";
            this.label6.Click += new System.EventHandler(this.label6_Click);
            // 
            // textBoxModel
            // 
            this.textBoxModel.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.textBoxModel.Location = new System.Drawing.Point(1624, 447);
            this.textBoxModel.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.textBoxModel.Name = "textBoxModel";
            this.textBoxModel.ReadOnly = true;
            this.textBoxModel.Size = new System.Drawing.Size(253, 29);
            this.textBoxModel.TabIndex = 4;
            this.textBoxModel.TabStop = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(1725, 507);
            this.label2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(49, 18);
            this.label2.TabIndex = 0;
            this.label2.Text = "机种:";
            // 
            // comboBoxCmdDelay
            // 
            this.comboBoxCmdDelay.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.comboBoxCmdDelay.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.comboBoxCmdDelay.Items.AddRange(new object[] {
            "0",
            "50",
            "500",
            "1000"});
            this.comboBoxCmdDelay.Location = new System.Drawing.Point(1538, 958);
            this.comboBoxCmdDelay.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.comboBoxCmdDelay.Name = "comboBoxCmdDelay";
            this.comboBoxCmdDelay.Size = new System.Drawing.Size(98, 26);
            this.comboBoxCmdDelay.TabIndex = 3;
            this.comboBoxCmdDelay.TabStop = false;
            // 
            // groupBox5
            // 
            this.groupBox5.Controls.Add(this.progressBar1);
            this.groupBox5.Controls.Add(this.listBoxSetup);
            this.groupBox5.Location = new System.Drawing.Point(21, 318);
            this.groupBox5.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.groupBox5.Name = "groupBox5";
            this.groupBox5.Padding = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.groupBox5.Size = new System.Drawing.Size(309, 649);
            this.groupBox5.TabIndex = 25;
            this.groupBox5.TabStop = false;
            this.groupBox5.Text = "流程信息";
            // 
            // progressBar1
            // 
            this.progressBar1.Location = new System.Drawing.Point(6, 648);
            this.progressBar1.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.progressBar1.Name = "progressBar1";
            this.progressBar1.Size = new System.Drawing.Size(1456, 22);
            this.progressBar1.TabIndex = 1;
            // 
            // listBoxSetup
            // 
            this.listBoxSetup.Font = new System.Drawing.Font("微软雅黑", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            this.listBoxSetup.FormattingEnabled = true;
            this.listBoxSetup.ItemHeight = 27;
            this.listBoxSetup.Location = new System.Drawing.Point(9, 30);
            this.listBoxSetup.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.listBoxSetup.Name = "listBoxSetup";
            this.listBoxSetup.Size = new System.Drawing.Size(289, 571);
            this.listBoxSetup.TabIndex = 0;
            this.listBoxSetup.TabStop = false;
            this.listBoxSetup.DoubleClick += new System.EventHandler(this.listBoxSetup_DoubleClick);
            // 
            // dataGridViewTestData
            // 
            this.dataGridViewTestData.AllowUserToResizeColumns = false;
            this.dataGridViewTestData.AllowUserToResizeRows = false;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("宋体", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTestData.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.dataGridViewTestData.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Window;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("宋体", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.ControlText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.dataGridViewTestData.DefaultCellStyle = dataGridViewCellStyle2;
            this.dataGridViewTestData.Location = new System.Drawing.Point(344, 721);
            this.dataGridViewTestData.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.dataGridViewTestData.MinimumSize = new System.Drawing.Size(798, 246);
            this.dataGridViewTestData.MultiSelect = false;
            this.dataGridViewTestData.Name = "dataGridViewTestData";
            this.dataGridViewTestData.ReadOnly = true;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle3.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle3.Font = new System.Drawing.Font("宋体", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            dataGridViewCellStyle3.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle3.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle3.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle3.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridViewTestData.RowHeadersDefaultCellStyle = dataGridViewCellStyle3;
            this.dataGridViewTestData.RowHeadersWidth = 30;
            this.dataGridViewTestData.RowTemplate.Height = 23;
            this.dataGridViewTestData.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.dataGridViewTestData.Size = new System.Drawing.Size(798, 246);
            this.dataGridViewTestData.TabIndex = 28;
            this.dataGridViewTestData.TabStop = false;
            // 
            // textBoxAck
            // 
            this.textBoxAck.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(64)))), ((int)(((byte)(64)))), ((int)(((byte)(64)))));
            this.textBoxAck.ForeColor = System.Drawing.Color.Lime;
            this.textBoxAck.Location = new System.Drawing.Point(346, 465);
            this.textBoxAck.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.textBoxAck.Multiline = true;
            this.textBoxAck.Name = "textBoxAck";
            this.textBoxAck.ReadOnly = true;
            this.textBoxAck.ScrollBars = System.Windows.Forms.ScrollBars.Vertical;
            this.textBoxAck.Size = new System.Drawing.Size(793, 246);
            this.textBoxAck.TabIndex = 29;
            this.textBoxAck.TabStop = false;
            // 
            // textBoxSn
            // 
            this.textBoxSn.Font = new System.Drawing.Font("微软雅黑", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            this.textBoxSn.Location = new System.Drawing.Point(18, 60);
            this.textBoxSn.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.textBoxSn.Name = "textBoxSn";
            this.textBoxSn.Size = new System.Drawing.Size(470, 39);
            this.textBoxSn.TabIndex = 0;
            this.textBoxSn.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            this.textBoxSn.TextChanged += new System.EventHandler(this.textBoxPn_TextChanged);
            this.textBoxSn.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBoxSn_KeyPress);
            // 
            // labelMsgtip
            // 
            this.labelMsgtip.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(255)))), ((int)(((byte)(192)))));
            this.labelMsgtip.Font = new System.Drawing.Font("微软雅黑", 14.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            this.labelMsgtip.Location = new System.Drawing.Point(-4, -8);
            this.labelMsgtip.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.labelMsgtip.Name = "labelMsgtip";
            this.labelMsgtip.Size = new System.Drawing.Size(514, 114);
            this.labelMsgtip.TabIndex = 27;
            this.labelMsgtip.Text = "Please input sn";
            this.labelMsgtip.TextAlign = System.Drawing.ContentAlignment.TopCenter;
            this.labelMsgtip.Click += new System.EventHandler(this.labelMsgtip_Click);
            // 
            // serialPortIOCard
            // 
            this.serialPortIOCard.DataReceived += new System.IO.Ports.SerialDataReceivedEventHandler(this.serialPortIOCard_DataReceived);
            // 
            // timerCycle
            // 
            this.timerCycle.Interval = 1000;
            this.timerCycle.Tick += new System.EventHandler(this.timerCycle_Tick);
            // 
            // button1
            // 
            this.button1.Location = new System.Drawing.Point(1282, 372);
            this.button1.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(118, 36);
            this.button1.TabIndex = 31;
            this.button1.Text = "button1";
            this.button1.UseVisualStyleBackColor = true;
            this.button1.Visible = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // button2
            // 
            this.button2.Location = new System.Drawing.Point(1365, 252);
            this.button2.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(118, 36);
            this.button2.TabIndex = 32;
            this.button2.Text = "button2";
            this.button2.UseVisualStyleBackColor = true;
            this.button2.Visible = false;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // button3
            // 
            this.button3.Location = new System.Drawing.Point(1404, 174);
            this.button3.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.button3.Name = "button3";
            this.button3.Size = new System.Drawing.Size(118, 36);
            this.button3.TabIndex = 33;
            this.button3.Text = "button3";
            this.button3.UseVisualStyleBackColor = true;
            this.button3.Visible = false;
            this.button3.Click += new System.EventHandler(this.button3_Click);
            // 
            // button4
            // 
            this.button4.Location = new System.Drawing.Point(1365, 125);
            this.button4.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.button4.Name = "button4";
            this.button4.Size = new System.Drawing.Size(118, 36);
            this.button4.TabIndex = 34;
            this.button4.Text = "button4";
            this.button4.UseVisualStyleBackColor = true;
            this.button4.Visible = false;
            this.button4.Click += new System.EventHandler(this.button4_Click);
            // 
            // timerIO_CARD
            // 
            this.timerIO_CARD.Interval = 500;
            this.timerIO_CARD.Tick += new System.EventHandler(this.timerIO_CARD_Tick);
            // 
            // timertest
            // 
            this.timertest.Interval = 500;
            this.timertest.Tick += new System.EventHandler(this.timertest_Tick);
            // 
            // progressBar2
            // 
            this.progressBar2.Location = new System.Drawing.Point(21, 962);
            this.progressBar2.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.progressBar2.Name = "progressBar2";
            this.progressBar2.Size = new System.Drawing.Size(1116, 28);
            this.progressBar2.TabIndex = 35;
            // 
            // pictureBoxLogo
            // 
            this.pictureBoxLogo.Image = ((System.Drawing.Image)(resources.GetObject("pictureBoxLogo.Image")));
            this.pictureBoxLogo.Location = new System.Drawing.Point(1020, 487);
            this.pictureBoxLogo.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.pictureBoxLogo.Name = "pictureBoxLogo";
            this.pictureBoxLogo.Size = new System.Drawing.Size(1132, 163);
            this.pictureBoxLogo.SizeMode = System.Windows.Forms.PictureBoxSizeMode.StretchImage;
            this.pictureBoxLogo.TabIndex = 12;
            this.pictureBoxLogo.TabStop = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("微软雅黑", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            this.label4.Location = new System.Drawing.Point(204, 116);
            this.label4.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(68, 25);
            this.label4.TabIndex = 36;
            this.label4.Text = "Result";
            this.label4.Click += new System.EventHandler(this.label4_Click);
            // 
            // button5
            // 
            this.button5.Location = new System.Drawing.Point(519, 18);
            this.button5.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.button5.Name = "button5";
            this.button5.Size = new System.Drawing.Size(84, 39);
            this.button5.TabIndex = 40;
            this.button5.Text = "button5";
            this.button5.UseVisualStyleBackColor = true;
            this.button5.Click += new System.EventHandler(this.button5_Click);
            // 
            // ApOutputFormatBtn
            // 
            this.ApOutputFormatBtn.Location = new System.Drawing.Point(26, 30);
            this.ApOutputFormatBtn.Name = "ApOutputFormatBtn";
            this.ApOutputFormatBtn.Size = new System.Drawing.Size(75, 24);
            this.ApOutputFormatBtn.TabIndex = 41;
            this.ApOutputFormatBtn.Text = "ApOutputFormatBtn";
            this.ApOutputFormatBtn.UseVisualStyleBackColor = true;
            this.ApOutputFormatBtn.Visible = false;
            this.ApOutputFormatBtn.Click += new System.EventHandler(this.ApOutputFormatBtn_Click);
            // 
            // CkOutputFormatBtn
            // 
            this.CkOutputFormatBtn.Location = new System.Drawing.Point(128, 30);
            this.CkOutputFormatBtn.Name = "CkOutputFormatBtn";
            this.CkOutputFormatBtn.Size = new System.Drawing.Size(75, 24);
            this.CkOutputFormatBtn.TabIndex = 42;
            this.CkOutputFormatBtn.Text = "CkOutputFormatBtn";
            this.CkOutputFormatBtn.UseVisualStyleBackColor = true;
            this.CkOutputFormatBtn.Visible = false;
            this.CkOutputFormatBtn.Click += new System.EventHandler(this.CkOutputFormatBtn_Click);
            // 
            // menuStrip1
            // 
            this.menuStrip1.GripMargin = new System.Windows.Forms.Padding(2, 2, 0, 2);
            this.menuStrip1.ImageScalingSize = new System.Drawing.Size(24, 24);
            this.menuStrip1.Location = new System.Drawing.Point(0, 0);
            this.menuStrip1.Name = "menuStrip1";
            this.menuStrip1.Padding = new System.Windows.Forms.Padding(6, 1, 0, 1);
            this.menuStrip1.Size = new System.Drawing.Size(516, 24);
            this.menuStrip1.TabIndex = 43;
            this.menuStrip1.Text = "menuStrip1";
            // 
            // FormMain
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(9F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.White;
            this.ClientSize = new System.Drawing.Size(516, 150);
            this.Controls.Add(this.CkOutputFormatBtn);
            this.Controls.Add(this.ApOutputFormatBtn);
            this.Controls.Add(this.button5);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.progressBar2);
            this.Controls.Add(this.button4);
            this.Controls.Add(this.button3);
            this.Controls.Add(this.button2);
            this.Controls.Add(this.buttonSignal);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.comboBoxCmdDelay);
            this.Controls.Add(this.dataGridViewTestData);
            this.Controls.Add(this.textResult);
            this.Controls.Add(this.textBoxAck);
            this.Controls.Add(this.textBoxSn);
            this.Controls.Add(this.labelMsgtip);
            this.Controls.Add(this.groupBox5);
            this.Controls.Add(this.textBoxPn);
            this.Controls.Add(this.textBoxModel);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.pictureBoxLogo);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.menuStrip1);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MainMenuStrip = this.menuStrip1;
            this.Margin = new System.Windows.Forms.Padding(4, 4, 4, 4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FormMain";
            this.Opacity = 0.5D;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "DIXIE_TEST";
            this.TopMost = true;
            this.FormClosed += new System.Windows.Forms.FormClosedEventHandler(this.FormMain_FormClosed);
            this.Load += new System.EventHandler(this.FormMain_Load);
            this.Shown += new System.EventHandler(this.FormMain_Shown);
            this.Resize += new System.EventHandler(this.FormMain_Resize);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox5.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.dataGridViewTestData)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBoxLogo)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.PictureBox pictureBoxLogo;
        private System.Windows.Forms.Button buttonExit;
        private System.Windows.Forms.Button buttonSetting;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox comboBoxCmdDelay;
        private System.Windows.Forms.TextBox textResult;
        private System.Windows.Forms.TextBox textBoxRC_SN;
        private System.Windows.Forms.TextBox textBoxPn;
        private System.Windows.Forms.TextBox textBoxCycle;
        private System.Windows.Forms.TextBox textBoxMeseid;
        private System.Windows.Forms.TextBox textBoxModel;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.GroupBox groupBox5;
        private System.Windows.Forms.ListBox listBoxSetup;
        private System.Windows.Forms.DataGridView dataGridViewTestData;
        private System.Windows.Forms.TextBox textBoxAck;
        private System.Windows.Forms.TextBox textBoxSn;
        private System.Windows.Forms.Label labelMsgtip;
        private System.Windows.Forms.Label labelProgMode;
        private System.IO.Ports.SerialPort serialPortTV;
        private System.IO.Ports.SerialPort serialPortGDM;
        private System.IO.Ports.SerialPort serialPortIOCard;
        private System.IO.Ports.SerialPort serialPortSick;
        private System.IO.Ports.SerialPort serialPortMHL;
        private System.Windows.Forms.Timer timerCycle;
        private System.IO.Ports.SerialPort serialPortDoor;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.Button button3;
        private System.Windows.Forms.Button button4;
        private System.IO.Ports.SerialPort serialPort;
        private System.Windows.Forms.Button buttonAutoScan;
        private System.Windows.Forms.Button buttonSignal;
        private System.Windows.Forms.Button buttonManScan;
        private System.Windows.Forms.Timer timerIO_CARD;
        private System.Windows.Forms.Timer timertest;
        private System.Windows.Forms.TextBox textBoxFW;
        private System.Windows.Forms.CheckBox checkBoxJES;
        private System.Windows.Forms.ProgressBar progressBar1;
        private System.Windows.Forms.ProgressBar progressBar2;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Button button5;
        private System.Windows.Forms.Button ApOutputFormatBtn;
        private System.Windows.Forms.Button CkOutputFormatBtn;
        private System.Windows.Forms.MenuStrip menuStrip1;
    }
}

