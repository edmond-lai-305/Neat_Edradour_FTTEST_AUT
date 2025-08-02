using CommonUtility;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CommonDefine
{
    public enum AmtranErrDef
    {
        [AmtranErrAttribute("", "", "")]
        None = 0,
        [AmtranErrAttribute("Unknow", "NG", "NG")]
        Unknow =1,
        //ERROR CODE
        [AmtranErrAttribute("L27", "亮点、暗点、异物 Inspec", "Điểm sáng,điểm tối,dị vật")]
        L27_BRIGHT_DARK_POREIGN_NG,
        [AmtranErrAttribute("L28", "漏光 Inspec", "Rò rỉ ánh sáng")]
        l28_LIGHT_LEAKAGE,
        [AmtranErrAttribute("M04", "mura Inspec", "Mura Inspec")]
        M04_MURA,
        //[AmtranErrAttribute("B04", "白画面不均 Inspec", "Màn hình trắng không đều")]
        //B04_WHITE_SCREEN_UNEVEN,
        [AmtranErrAttribute("3", "3D功能不良", "sự cố 3D")]
        _3_3D_FUNCITON_DEFECT,

        //A 开头
        [AmtranErrAttribute("A01", "ADC flag不良", "ADC flag lỗi")]
        A01_DEFECTIVE_ADC,
        [AmtranErrAttribute("A02", "AV无画面", "Không có màn hình AV")]
        A02_NO_AV_SCREEN,
        [AmtranErrAttribute("A03", "AV无声音输出", "Không có đầu ra âm thanh AV")]
        A03_NO_AV_SOUND_OUTPUT,
        [AmtranErrAttribute("A04", "AV左声道无声音输出", "Không có đầu ra âm thanh kênh trái AV")]
        A04_NO_AV_SOUND_LEFT_OUTPUT,
        [AmtranErrAttribute("A05", "AV右声道无声音输出", "Không có đầu ra âm thanh kênh phải AV")]
        A05_NO_AV_SOUND_RIGHT_OUTPUT,
        [AmtranErrAttribute("A06", "ATV 无画面", "không có màn hình ATV")]
        A06_NO_ATV_SCREEN,
        [AmtranErrAttribute("A07", "AV out 左声道声音输出异常", "Bất thường đầu ra âm thanh kênh trái AV out")]
        A07_AV_HEADPHONE_JACK_LEFT_OUT_ABNORMAL,
        [AmtranErrAttribute("A08", "AV out 右声道声音输出异常", "Bất thường đầu ra âm thanh kênh phải AV out")]
        A08_AV_HEADPHONE_JACK_RIGHT_OUT_ABNORMAL,
        [AmtranErrAttribute("A09", "AV out 画面输出异常", "Bất thường đầu ra màn hình AV out")]
        A09_AV_SCREEN_OUT_ABNORMAL,
        [AmtranErrAttribute("A10", "AV画面异常", "Bất thường màn hình AV")]
        A10_SCREEN_ABNORMAL,
        [AmtranErrAttribute("A11", "AUDIO 耳机孔插座不良", "Giắc cắm tai nghe AUDIO bị lỗi")]
        A11_HEADPHONE_JACK_DEFECT,
        [AmtranErrAttribute("A12", "按键无功能", "Phím ấn không có chức năng")]
        A12_BUTTON_NO_ACTION,
        [AmtranErrAttribute("A13", "按键刮伤", "Phím ấn bị xước")]
        A13_BUTTON_SCRATCHES,
        [AmtranErrAttribute("A14", "按键脏污", "Phím ấn bụi bẩn")]
        A14_BUTTON_DIRTY,
        [AmtranErrAttribute("A15", "按键印刷不良", "Phím in bị lỗi")]
        A15_PRINT_BUTTON_DEFECT,
        [AmtranErrAttribute("A16", "按键变形", "Phím ấn biến dạng")]
        A16_BUTTON_DEFROM,
        [AmtranErrAttribute("A17", "adb remount连接不上", "adb remoun không liên kết được")]
        A17_DISCONNECT_ADB_REMOUNT,
        [AmtranErrAttribute("A18", "adb push FW FAIL", "adb push FW FAIL")]
        A18_ADB_PUSH_FW_FAIL,
        [AmtranErrAttribute("A19", "按键手感不佳", "Độ đàn hồi của nút không tốt")]
        A19_BUTTON_FEEL_BAD,
        [AmtranErrAttribute("A20", "A1站AUDIO 测试不过", "A1 stage AUDIO test không qua ")]
        A20_AUDIO_TEST_FAIL,
        [AmtranErrAttribute("A21", "T5站AUDIO 测试不过", "T5 stage AUDIO test không qua ")]
        A21_AUDIO_TEST_FAIL,
        [AmtranErrAttribute("A22", "A4 Burn-in room 测试不过" ,"A4 Burn-in room fail ")]
        A22_BURNIN_ROOM_TEST_FAIL,



        //B 开头
        [AmtranErrAttribute("B01", "Backlight作用不良或无作用", "Tác dụng Backlight không tốt hoặc không có tác dụng")]
        B01_BACKLIGHT_FUNC_DEFECT_OR_NO_ACTION,
        [AmtranErrAttribute("B02", "Brightness无作用", "Brightness không có tác dụng")]
        B02_BRIGHTNESS_NO_ACTION,
        [AmtranErrAttribute("B03", "标签不良", "Tem lỗi")]
        B03_LABLE_DEFECT,
        [AmtranErrAttribute("B04", "白画面不均 Inspec", "Màn hình trắng không đồng đều Inspec")]
        B04_WHITE_SCREEN_UNEVEN,
        [AmtranErrAttribute("B05", "BT无法配对", "BT không thể ghép đôi")]
        B05_BT_NO_CONNECT,
        [AmtranErrAttribute("B06", "BT无声音", "BT không có âm thanh")]
        B06_BT_NO_SOUND,
        [AmtranErrAttribute("B07", "Battery Function/Charging异常", "Battery Function/Charging bất thường")]
        B07_BATTERY_OR_CHARGING_FUNC_ABNORMAL,
        //[AmtranErrAttribute("B08", "", "")]
        //B08_NO_USE_,
        [AmtranErrAttribute("B09", "脖子旋转运动异常", "Cổ xoay chuyển có bất thường")]
        B09_ROTATION_ABNORMOL,
        [AmtranErrAttribute("B10", "标签未列印出", "Tem chưa in ra")]
        B10_LABLE_PRINT_OUT_DEFECT,
        [AmtranErrAttribute("B11", "边框间隙", "Khe hở cạnh khung")]
        B11_BORDER_GAP,

        //C 开头
        [AmtranErrAttribute("C01", "CEC功能不良", "Lỗi công năng của CEC")]
        C01_CEC_FUNC_DEFECT,
        [AmtranErrAttribute("C02", "Component无画面", "Component không có hình ảnh")]
        C02_COMPONENT_NO_SCREEN,
        [AmtranErrAttribute("C03", "Component画面异常", "Component hình ảnh bất thường")]
        C03_COMPONENT_SCREEN_ABNORMAL,
        [AmtranErrAttribute("C04", "CC 功能异常", "Công năng CC bất thường")]
        C04_CC_FUNC_ABNORMAL,
        [AmtranErrAttribute("C05", "Component左声道无声音输出", "Đường âm thanh trái của Component không có âm thanh truyền ra ")]
        C05_LEFT_SOUND_COMPONENT_NO_SOUND,
        [AmtranErrAttribute("C06", "Component右声道无声音输出", "Đường âm thanh phải của Component không có âm thanh truyền ra ")]
        C06_RIGHT_SOUND_COMPONENT_NO_SOUN,
        [AmtranErrAttribute("C07", "CC 画面异常", "BHình ảnh CC bất thường")]
        C07_CC_SCREEN_ABNORMAL,
        [AmtranErrAttribute("C08", "CC 画面缺色", "Hình ảnh CC thiếu màu")]
        C08_CC_SCREEN_COLOR_LOSS,
        [AmtranErrAttribute("C09", "Cross-talk不良", "Lỗi Cross-talk")]
        C09_CROSS_TALK_DEFECT,
        [AmtranErrAttribute("C10", "插入耳机后喇叭仍有声音", "Cắm tai nghe loa vẫn có âm thanh")]
        C10_SPEAKER_STILL_SOUND_AFTER_PLUGGING_IN_HEADPHONES,
        [AmtranErrAttribute("C11", "Contranst 作用不良或无作用", "Tác dụng Contranst lỗi hoặc không có tác dụng")]
        C11_CONTRANST_FUNC_DEFECT_OR_NO_ACTION,
        [AmtranErrAttribute("C12", "侧盖板黑点", "Tấm nắp bên có chấm đen")]
        C12_BACK_POINT_ON_SIDE_COVER,
        [AmtranErrAttribute("C13", "侧盖板缩水", "Tấm nắp bên bị co lại")]
        C13_SIDE_COVER_SHRINKAGE,
        [AmtranErrAttribute("C14", "侧盖板刮伤", "Tấm nắp bên bị xước")]
        C14_SIDE_COVER_SCRATCHES,
        [AmtranErrAttribute("C15", "侧盖板色差", "Tấm nắp trên khác màu")]
        C15_SIDE_COVER_COLOR_DIFFERENCE,
        [AmtranErrAttribute("C16", "侧盖板脏污", "Tấm nắp bên có vết bẩn")]
        C16_SIDE_COVER_DIRTY,
        [AmtranErrAttribute("C17", "侧盖板印刷不良,漏印", "Tấm nắp bên lỗi in, sót chưa in")]
        C17_SIDE_COVER_PRINT_DEFECT_OR_MISSING_PRINT,
        [AmtranErrAttribute("C18", "侧盖板阻立不良", "Tấm nắp bên bị lỗi không thể lắp ráp")]
        C18_SIDE_COVER_DEFECT,
        [AmtranErrAttribute("C19", "侧盖板闲隙", "Khe hở của tấm nắp bên bị lỗi")]
        C19_SIDE_COVER_CLEARANCE,
        [AmtranErrAttribute("C20", "错件", "Sai linh kiện")]
        C20_SUB_PART_WRONG,
        [AmtranErrAttribute("C21", "CLN漏刷", "CLN chưa quét")]
        C21_CLN_MISSING_SCAN,
        [AmtranErrAttribute("C22", "Center无声", "Center không có âm thanh")]
        C22_CENTER_NO_SOUND,
        [AmtranErrAttribute("C23", "触屏无作用", "Màn hình cảm ứng không có tác dụng")]
        C23_TOUCH_SCREEN_NO_ACTION,
        [AmtranErrAttribute("C24", "触摸功能异常", "Công năng tiếp xúc bất thường")]
        C24_TOUCH_FUNC_ABNORMAL,
        [AmtranErrAttribute("C25", "触屏sensor test不良", "Lỗi màn hình cảm ứng sensor test")]
        C25_TOUCH_SENCOR_DEFECT,
        [AmtranErrAttribute("C26", "触屏Draw测试不良", "Lỗi màn hình cảm ứng Draw kiểm tra")]
        C26_TOUCH_DRAW_DEFECT,
        [AmtranErrAttribute("C27", "触屏划线断开", "Đường vẽ trên màn hình cảm ứng bị đút đoạn")]
        C27_TOUCH_DRAW_LINE_DISCONNECT,
        [AmtranErrAttribute("C28", "camnet test fail", "camnet test fail")]
        C27_CAMNET_DEFECT,
        //[AmtranErrAttribute("C29", "", "")]
        //C29_,
        [AmtranErrAttribute("C30", "mic THD测试不良", "Lỗi kiểm tra mic THD")]
        C30_THD_MIC_DEFECT,
        [AmtranErrAttribute("C31", "CAMERA 画面异常", "CAMERA màn hình bất thường")]
        C31_CAMERA_SCREEN_DEFECT,
        [AmtranErrAttribute("C32", "CAMERA 有异物", "CAMERA có dị vật")]
        C32_CAMERA_FOREIGN,
        [AmtranErrAttribute("C33", "CAMERA 不良", "CAMERA lỗi")]
        C33_CAMERA_DEFECT,
        [AmtranErrAttribute("C34", "CAMERA 刮伤", "CAMERA xước")]
        C34_CAMERA_SCRATCHES,
        [AmtranErrAttribute("C35", "CAMERA ToF 不良", "CAMERA ToF Lỗi")]
        C35_CAMERA_TOF_DEFECT,
        [AmtranErrAttribute("C36", "CAMERA ToF 脏污", " CAMERA ToF Bẩn ")]
        C36_CAMERA_TOF_DIRTY,
        [AmtranErrAttribute("C37", "CAMERA ToF 内异物", " CAMERA ToF trong có dị vật")]
        C37_CAMERA_TOF_FOREIGN,
        [AmtranErrAttribute("C38", "TOF 主板不良", "ToF bản mạch lỗi ")]
        C38_TOF_PCB_DEFECT,
        [AmtranErrAttribute("C39", "C1测不过站（CC)", "Test không qua trạm C1")]
        C39_C1_TEST_FAIL,   
        [AmtranErrAttribute("C40", "C2测不过站（TOFCV）", "Test không qua trạm C2")]
        C40_C2_TEST_FAIL,
        [AmtranErrAttribute("C41", "C3测不过站（DOFIE)", "Test không qua trạm C3")]
        C41_C3_TEST_FAIL,
        [AmtranErrAttribute("C42", "C4测不过站（4CR)", "Test không qua trạm C4")]
        C42_C4_TEST_FAIL,
        [AmtranErrAttribute("C43", "C5测不过站（TOFIE)", "Test không qua trạm C5")]
        C43_C5_TEST_FAIL,
        [AmtranErrAttribute("C44", "盘玻片脏污", "Nắp kính bị bẩn")]
        C44_PLATE_SLIDE_DIRTY,
        [AmtranErrAttribute("C45", "盘玻片刮伤", "Nắp kính bị xước")]
        C45_PLATE_SLIDE_SCRATCHES,
        [AmtranErrAttribute("C46", "盘玻片偏宜", "Nắp kính bị lệch")]
        C46_PLATE_SLIDE_DEVIATE,
        [AmtranErrAttribute("C47", "ESD盘不良", "Nắp ESD lỗi")]
        C47_ESD_TRAY_DEFECT,
        [AmtranErrAttribute("C48", "CAMERA 不能转动", "CAMERA   không thể chuyển động ")]
        C48_CAMERA_CANNOT_ROTATE,




        //D 开头
        [AmtranErrAttribute("D01", "底衬干扰", "Nền bị nhiễu")]
        D01_BASE_DISTURB,
        [AmtranErrAttribute("D02", "打振不良", "Lỗi dao động")]
        D02_VIBRATION_DEFECT,
        [AmtranErrAttribute("D03", "DTV 无画面", "DTV không lên nguồn")]
        D03_DTV_NO_SCREEN,
        [AmtranErrAttribute("D04", "DTV 无电源", "DTV không lên nguồn")]
        D04_DTV_NO_POWER,
        [AmtranErrAttribute("D05", "DTV 画面异常", "Hình ảnh DTV bất thường")]
        D05_DTV_SCREEN_ABNORMAL,
        [AmtranErrAttribute("D06", "DTV 画面抖动", "Hình ảnh DTV bị giật")]
        D06_DTV_SCREEN_JITTER,
        [AmtranErrAttribute("D07", "DTV 画面干扰", "Hình ảnh DTV bị nhiễu")]
        D07_DTV_SCREEN_DISTURB,
        [AmtranErrAttribute("D08", "DTV 当机", "Sự cố DTV")]
        D08_DTV_CRASH,
        [AmtranErrAttribute("D09", "底座气泡", "Đế có bọt khí")]
        D09_BASE_BUBBLE,
        [AmtranErrAttribute("D10", "底座黑点", "Đế có điểm đen")]
        D10_BLACK_POINT_ON_BASE,
        [AmtranErrAttribute("D11", "底座流纹", "Đế có dòng vân")]
        D11_BASE_FLOW_PATTERN,
        [AmtranErrAttribute("D12", "底座刮伤", "Đế bị xước")]
        D12_BASE_SCRATCHES,
        [AmtranErrAttribute("D13", "底座变形", "Đế biến dạng")]
        D13_BASE_DEFORM,
        [AmtranErrAttribute("D14", "底座脏污", "Đế có vết bẩn")]
        D14_BASE_DIRTY,
        [AmtranErrAttribute("D15", "底座残胶", "Đến có vết keo")]
        D15_BASE_RESIDUE,
        [AmtranErrAttribute("D16", "底座滑牙", "Đế bị trơn")]
        D16_BASE_SLIPPERY,
        [AmtranErrAttribute("D17", "底座异音", "Đế có âm thanh lạ ")]
        D17_BASE_HAVE_ABNORMAL_SOUND,
        //[AmtranErrAttribute("D18", "", "")]
        //D18_HDMI2_DISTURB,
        [AmtranErrAttribute("D19", "底座漏件", "Đế thiếu linh kiện")]
        D19_BASE_MISSING_PARTS,
        [AmtranErrAttribute("D20", "底座脚垫刮伤", "Đệm chân ở đế bị xước")]
        D20_BASE_PADS_SCRATCHES,
        [AmtranErrAttribute("D21", "底座色差", "Đế khác màu")]
        D21_BASE_COLOR_DIFFERENCE,
        [AmtranErrAttribute("D22", "灯罩凹/凸", "Vỏ đèn lồi/lõm")]
        D22_LAMP_CONCAVE_OR_CONVEX,
        [AmtranErrAttribute("D23", "灯罩缺", "Thiếu vỏ đèn")]
        D23_MISSING_LAMP_COVER,
        [AmtranErrAttribute("D24", "灯罩刮伤/气泡/污点", "Vỏ đèn bị xước/có bọt khí/vết bẩn")]
        D24_LAMP_SCRATCHES_BUBBKES_STAINS,
        [AmtranErrAttribute("D25", "短路", "Đường dây hàn trên ling kiện bị ngắn")]
        D25_SHORT_CIRCUIT,
        [AmtranErrAttribute("D26", "多件", "Đường dây hàn trên ling kiện bị ngắn")]
        D26_SHORT_PARTS,
        [AmtranErrAttribute("D27", "DDC未做", "DDC chưa làm")]
        D27_DCC_NOT_DONE,
        [AmtranErrAttribute("D28", "档机", "Sập nguồn")]
        D28_DEVICE_LAG,
        [AmtranErrAttribute("D29", "底座不良", "Lỗi đế")]
        D29_BASE_DEFECT,
        [AmtranErrAttribute("D30", "底座外观不良", "Lỗi ngoại quan đế")]
        D30_BASE_VISION_DEFECT,
        [AmtranErrAttribute("D31", "电池充电不良", "Lỗi sạc pin")]
        D31_BATTERY_CHARGING_DEFECT,
        [AmtranErrAttribute("D32", "DVI画面异常", "Hình ảnh DVI bất thường")]
        D32_DVI_SCREEN_ABNORMAL,
        [AmtranErrAttribute("D33", "DVI无画面", "DVI không có hình ảnh")]
        D33_DVI_NO_SCREEN,
        [AmtranErrAttribute("D34", "DP画面异常", "Hình ảnh DP bất thường")]
        D34_DP_SCREEN_ABNORMAL,
        [AmtranErrAttribute("D35", "DP无画面", "DP không có hình ảnh")]
        D35_DP_NO_SCREEN,
        [AmtranErrAttribute("D36", "导光板脏污", "Tấm dẫn quang có vết bẩn")]
        D36_LIGHT_PLATE_DIRTY,
        [AmtranErrAttribute("D37", "导光板刮伤", "Tấm dẫn ánh sáng bị xước")]
        D37_LIGHT_PLATE_SCRATCHES,
        [AmtranErrAttribute("D38", "导光板刮伤", "Tấm dẫn ánh sáng bị xước")]
        D38_LIGHT_PLATE_SCRATCHES,
        [AmtranErrAttribute("D39", "导光板漏光", "Tấm dẫn ánh sáng bị lọt ánh sáng")]
        D39_LIGHT_PLATE_LEAKAGE,
        [AmtranErrAttribute("D40", "底盘前右红外传感器功能异常", "Chức năng cảm biến hồng ngoại phía trước bên phải của đế bất thường")]
        D40_CHASSIS_FRONT_RIGHT_INFRARED_SENSOR_ABNORMAL,
        [AmtranErrAttribute("D41", "底盘前左红外传感器功能异常", "Chức năng cảm biến hồng ngoại phía trước bên trái của đế bất thường")]
        D41_CHASSIS_FRONT_LEFT_INFRANRED_SENSOR_ABNORMAL,
        [AmtranErrAttribute("D42", "底盘后红外传感器功能异常", "Chức năng cảm biến hồng ngoại phía sau của đế bất thường")]
        D42_CHASSIS_INFRARED_SENSOR_BEHIND_ABNORMAL,
        [AmtranErrAttribute("D43", "底盘碰撞传感器功能异常", "Chức năng cảm biến va chạm với đế bất thường")]
        D43_CHASSIS_COLLISION_SENSOR_ABNORMAL,
        [AmtranErrAttribute("D44", "底盘左超声波传感器功能异常", "Chức năng cảm biến siêu âm bên trái của đế bất thường")]
        D44_CHASSIS_LEFT_ULTRASONIC_SENSOR_ABNORMAL,
        [AmtranErrAttribute("D45", "底盘右超声波传感器功能异常", "Chức năng cảm biến siêu âm bên phải của đế bất thường")]
        D45_CHASSIS_RIGHT_ULTRASONIC_SENSOR_ABNORMAL,
        //[AmtranErrAttribute("D46", "", "")]
        //D46_ARC_NG,
        [AmtranErrAttribute("D47", "电池电量fail", "Lượng điện của pin Fail")]
        D47_BATTERY_POWER_FAIL,
        [AmtranErrAttribute("D48", "DDC测不过", "DDC kiểm tra ko qua")]
        D48_DCC_TEST_FAIL,


        //E 开头
        [AmtranErrAttribute("E01", "耳机无声", "tai nghe không có âm thanh")]
        E01_HEADPHONE_NO_SOUND,
        [AmtranErrAttribute("E02", "耳机右无声", "Tai nghe bên phải không có âm thanh")]
        E02_RIGHT_HEADPHONE_NO_SOUND,
        [AmtranErrAttribute("E03", "耳机左无声", "Tai nghe bên trái không có âm thanh")]
        E03_LEFT_HEADPHONE_NO_SOUND,
        [AmtranErrAttribute("E04", "耳机左右声道相反", "Đường âm thanh trái phải của tai nghe tương phản")]
        E04_LEFT_RIGHT_HEADPHONE_IS_OPPOSITE,
        [AmtranErrAttribute("E05", "耳机左右声道无法分离", "Đường âm thanh trái phải của tai nghe không thể phân li")]
        E05_LEFT_RIGHT_HEADPHONE_CANNOT_SEPARATE,


        //F 开头
        [AmtranErrAttribute("F02", "FR无声", "FR không có âm thanh")]
        F02_FR_NO_SOUND,
        [AmtranErrAttribute("F03", "FL无声", "FL không có âm thanh")]
        F03_FL_NO_SOUND,
        [AmtranErrAttribute("F04", "FW版本错误", "Phiên bản FW bị sai")]
        F04_FW_VERSION_ERR,
        [AmtranErrAttribute("F05", "反射纸脏污", "Giấy phản xạ có vết bẩn")]
        F05_REFLECTIVE_PAPER_DIRTY,
        [AmtranErrAttribute("F06", "刷附件站卡站异常", "Trạm quét phụ kiện có bất thường")]
        F06_SCAN_ATTACHMENT_PROCESS_SYS_ABNORMALSSS,


        //G 开头
        [AmtranErrAttribute("G01", "光纤插孔灯不亮", "Đèn ở lỗ cắm dây cáp quang không sáng")]
        G01_FIBER_OPTIC_JACK_LIGHT_DOES_NOT_LIGHT_UP,
        [AmtranErrAttribute("G02", "光纤插孔撞件", "Lỗ cắm dây cáp quang có linh kiện")]
        G02_FIBER_OPTIC_JACK_STRIKER,
        [AmtranErrAttribute("G03", "光纤无声音", "cáp quang không có âm thanh")]
        G03_FIBER_OPTIC_NO_SOUND,
        [AmtranErrAttribute("G04", "G-sensor 无法校验", "G-sensor không thể kiểm tra")]
        G04_G_SENSOR_UNABLE_TO_VERIFY,
        [AmtranErrAttribute("G05", "G-sensor fai", "G-sensor fai")]
        G05_G_SENSOR_FAIL,



        //H 开头
        [AmtranErrAttribute("H01", "HDMI ARC功能不良", "HDMI lỗi chức năng ARC")]
        H01_HDMI_ARC,
        [AmtranErrAttribute("H02", "HDCP烧录不良", "Lỗi Burn HDCP")]
        H02_HDCP_BURN,
        [AmtranErrAttribute("H03", "HDCP无法烧录", "HDCP không thể burn")]
        H03_HDCP_CANNOT_BURN,
        [AmtranErrAttribute("H04", "HDMI EDID不良(数据遗失）", "HDMI lỗi EDID (mất số liệu)")]
        H04_HDMI_EDID_NODATA,
        [AmtranErrAttribute("H05", "HDMI EDID无法烧录", "HDMI EDID không thể sao chép")]
        H05_HDMI_EDID_CANNOT_BURN,
        [AmtranErrAttribute("H06", "HDMI无画面", "HDMI không có hình ảnh")]
        H06_HDMI_NO_SCREEN,
        [AmtranErrAttribute("H07", "HDMI1无画面", "HDMI1 không có hình ảnh")]
        H07_HDMI1_NO_SCREEN,
        [AmtranErrAttribute("H08", "HDMI1无声音", "HDMI1 không có âm thanh")]
        H08_HDMI1_NO_SOUND,
        [AmtranErrAttribute("H09", "HDMI1声音杂音", "HDMI1 âm thanh có tạp âm")]
        H09_HDMI1_SOUND_NOISE,
        [AmtranErrAttribute("H10", "HDMI1抖动", "HDMI1 bị giật")]
        H10_HDMI1_JITTER,
        [AmtranErrAttribute("H11", "HDMI1干扰", "HDMI1 bị nhiễu")]
        H11_HDMI1_DISTURB,
        [AmtranErrAttribute("H12", "HDMI1画面异常", "Hình ảnh HDMI1 có bất thường")]
        H12_HDMI1_SCREEN_ABNORNAL,
        [AmtranErrAttribute("H13", "HDMI1无法烧录", "HDMI1 không thể sao chép")]
        H13_HDMI1_CANNOT_BURN,
        [AmtranErrAttribute("H14", "HDMI2无画面", "HDMI2 không có hình ảnh")]
        H14_HDMI2_NO_SCREEN,
        [AmtranErrAttribute("H15", "HDMI2无声音", "HDMI2 không có âm thanh")]
        H15_HDMI2_NO_SOUND,
        [AmtranErrAttribute("H16", "HDMI2声音杂音", "HDMI 2 âm thanh có tạp âm")]
        H16_HDMI2_SOUND_NOISE,
        [AmtranErrAttribute("H17", "HDMI2抖动", "HDMI2 bị giật")]
        H17_HDMI2_JITTER,
        [AmtranErrAttribute("H18", "HDMI2干扰", "HDMI 2 bị nhiễu")]
        H18_HDMI2_DISTURB,
        [AmtranErrAttribute("H19", "HDMI2画面异常", "Hình ảnh HDMI2 có bất thường")]
        H19_HDMI2_SCREEN_ABNORNA,
        [AmtranErrAttribute("H20", "HDMI2无法烧录", "HDMI2 không thể BURN")]
        H20_HDMI2_CANNOT_BURN,
        [AmtranErrAttribute("H21", "HDMI3无画面", "HDMI3 không có hình ảnh")]
        H21_HDMI3_NO_SCREEN,
        [AmtranErrAttribute("H22", "HDMI3无声音", "HDMI lỗi chức năng ARC")]
        H22_HDMI_NO_SOUND,
        [AmtranErrAttribute("H23", "HDMI3声音杂音", "HDMI3 âm thanh có tạp âm")]
        H23_HDMI3_SOUND_NOISE,
        [AmtranErrAttribute("H24", "HDMI3 抖动", "HDMI3 bị giật")]
        H24_HDMI3_SCREEN_JITTER,
        [AmtranErrAttribute("H25", "HDMI3 干扰", "HDMI3 bị nhiễu")]
        H25_HDMI3_SCREEN_INTERFERENCE,
        [AmtranErrAttribute("H26", "HDMI3 画面异常", "Hình ảnh HDMI3 có bất thường")]
        H26_HDMI3_SCREEN_ABNORMAL,
        [AmtranErrAttribute("H27", "HDMI3无法烧录", "HDMI3 không thể sao chép")]
        H27_HDMI3_CANNOT_BURN,
        [AmtranErrAttribute("H28", "HDMI4 无画面", "HDMI4  không có hình ảnh")]
        H28_HDMI4_NO_SCREEN,
        [AmtranErrAttribute("H29", "HDMI4  无声音", "HDMI4 không có âm thanh")]
        H29_HDMI4_NO_SOUND,
        [AmtranErrAttribute("H30", "HDMI4 声音杂音", "HDMI4 âm thanh có tạp âm")]
        H30_HDMI4_SOUND_NOISE,
        [AmtranErrAttribute("H31", "HDMI4 抖动", "HDMI4 bị giật")]
        H31_HDMI4_SCREEN_JITTER,
        [AmtranErrAttribute("H32", "HDMI4 干扰", "HDMI4 干扰")]
        H32_HDMI4_SCREEN_INTERFERENCE,
        [AmtranErrAttribute("H33", "HDMI4 画面异常", "Hình ảnh HDMI4 có bất thường")]
        H33_HDMI4_SCREEN_ABNORMAL,
        [AmtranErrAttribute("H34", "HDMI4无法烧录", "HDMI4 không thể sao chép")]
        H34_HDMI4_CANNOT_BURN,
        [AmtranErrAttribute("H35", "HDMI SIDE 无画面", "HDMI SIDE không có hình ảnh")]
        H35_HDMI_SIDE_NO_SCREEN,
        [AmtranErrAttribute("H36", "HDMI SIDE 无声音", "HDMI SIDE không có âm thanh")]
        H36_HDMI_SIDE_NO_SOUND,
        [AmtranErrAttribute("H37", "HDMI SIDE 声音杂音", "HDMI SIDE âm thanh có tạp âm")]
        H37_HDMI_SIDE_SOUND_NOISE,
        [AmtranErrAttribute("H38", "HDMI SIDE 抖动", "HDMI SIDE bị giật")]
        H38_HDMI_SIDE_SCREEN_JITTER,
        [AmtranErrAttribute("H39", "HDMI SIDE 干扰", "HDMI SIDE  bị nhiễu")]
        H39_HDMI_SIDE_SCREEN_INTERFERENCE,
        [AmtranErrAttribute("H40", "HDMI SIDE 画面异常", "Hình ảnh HDMI SIDE có bất thường")]
        H40_HDMI_SIDE_SCREEN_ABNORMAL,
        [AmtranErrAttribute("H41", "HDMI SIDE无法烧录", "HDMI SIDE không thể sao chép")]
        H41_HDMI_SIDE_CANNOT_BURN,
        [AmtranErrAttribute("H42", "后壳气泡", "Vỏ sau có bọt khí")]
        H42_BUBBLE_ON_BACK_CASE,
        [AmtranErrAttribute("H43", "后壳黑点", "Vỏ sau có chấm đen")]
        H43_BLACK_POINT_ON_BACK_CASE,
        [AmtranErrAttribute("H44", "后壳流纹", "Vỏ sau có dòng vân")]
        H44_FLOW_PATTERN_ON_BACK_CASE,
        [AmtranErrAttribute("H45", "后壳脏污", "Vỏ sau có vết bẩn")]
        H45_DIRTY_ON_BACK_CASE,
        [AmtranErrAttribute("H46", "后壳残胶", "Vỏ sau có vết keo")]
        H46_RESIDUE_ON_BACK_CASE,
        [AmtranErrAttribute("H47", "后壳异物", "Vỏ sau có dị vật")]
        H47_FOREIGN_BODY_ON_BACK_CASE,
        [AmtranErrAttribute("H48", "后壳印刷不良,漏印", "Vỏ sau in bị lỗi, sót chưa in")]
        H48_BACK_CASE_PRINT_DEFECT_OR_MISSING,
        [AmtranErrAttribute("H49", "后壳滑牙,断裂", "Vỏ sau bị trơn, nứt")]
        H49_TOOTH_SLIPPAGE_OR_FRACTURE_ON_BACK_CASE,
        [AmtranErrAttribute("H50", "后壳间隙不良", "Lỗi khe hở ở vỏ sau")]
        H50_GAP_ON_BACK_CASE_DEFECT,
        [AmtranErrAttribute("H51", "后壳色差不良", "Lỗi màu ở vỏ sau")]
        H51_BACK_CASE_COLOR_DIFFERENCE,
        //[AmtranErrAttribute("H52", "$HDMI ARC功能不良\r", "HDMI lỗi chức năng ARC")]
        //H52,
        [AmtranErrAttribute("H53", "后壳变形", "Vỏ sau bị biến dạng")]
        H53_BACK_CASE_DEFORMATION,
        [AmtranErrAttribute("H54", "后壳塑胶按键不良", "Lỗi phím ấn trên vỏ sau")]
        H54_BACK_CASE_BUTTON_DEFECT,
        [AmtranErrAttribute("H55", "后壳撞伤", "Vỏ sau bị va xước")]
        H55_BRUISED_ON_BACK_CASE,
        [AmtranErrAttribute("H56", "画面纵线(实线)", "Hình ảnh có đường sọc(đường liền nét)")]
        H56_SCREEN_VERTICAL_LINE_SOLID_LINE,
        [AmtranErrAttribute("H57", "画面横线", "Hình ảnh có đường ngang")]
        H57_SCREEN_HORIZONTAL_LINE,
        [AmtranErrAttribute("H58", "H-size 作用不良或无作用", "Tác dụng của H-size lỗi hoặc không có tác dụng")]
        H58_H_SIZE_DEFECT_OR_NO_ACTION,
        [AmtranErrAttribute("H59", "H-pos 作用不良或无作用", "Tác dụng của H-pos lỗi hoặc không có tác dụng")]
        H59_H_POS_DEFECT_OR_NO_ACTION,
        [AmtranErrAttribute("H60", "HDMI 插座不良", "Lỗi ổ cắm của HDMI")]
        H60_HDMI_SOCKET_DEFECT,
        [AmtranErrAttribute("H61", "画面闪烁", "Hình ảnh nhấp nháy")]
        H61_SCREEN_FLASHING,
        [AmtranErrAttribute("H62", "画面反折", "Hình ảnh bị đảo ngược")]
        H62_SCREEN_RELECTION,
        [AmtranErrAttribute("H63", "画面异常", "Hình ảnh có bất thường")]
        H63_SCREEN_ABNORMAL,
        [AmtranErrAttribute("H64", "画面抖动、跳动或扭动", "Hình ảnh bị giật, nhảy hoặc quay")]
        H64_SCREEN_JITTER_OR_JUMPING_OR_TWISTING,
        [AmtranErrAttribute("H65", "画面水纹波", "Hình ảnh có gợn sóng")]
        H65_SCREEN_WATER_RIPPLE,
        [AmtranErrAttribute("H66", "画面干扰", "Hình ảnh bị nhiễu")]
        H66_SCREEN_INTERFERENCE,
        [AmtranErrAttribute("H67", "画面偏移", "Hình ảnh chuyển động nghiêng")]
        H67_SCREEN_OFFSET,
        [AmtranErrAttribute("H68", "画面调整不满框", "Hình ảnh điều chỉnh không đầy màn hình")]
        H68_SCREEN_ADJUST_DISSATISFACTION_BOX,
        [AmtranErrAttribute("H69", "画面切换异常", "Hình ảnh cắt bất thường")]
        H69_SCREEN_SWITCH_ABNORMAL,
        [AmtranErrAttribute("H70", "灰阶不良", "Lỗi thanh màu xám")]
        H70_GRAYSCALE_DEFECT,
        [AmtranErrAttribute("H71", "Hi-pot高压测试不良", "Lỗi kiểm tra cao áp Hi-pot")]
        H71_HI_POT_HIGH_PRESSURE_TEST_DEFECT,
        [AmtranErrAttribute("H72", "Hi-pot绝缘测试不良", "Lỗi kiểm tra cách điện Hi-pot")]
        H72_HI_POT_INSULATION_TEST_DEFECT,
        [AmtranErrAttribute("H73", "后壳不良", "Lỗi vỏ sau")]
        H73_BACK_CASE_DEFECT,
        //[AmtranErrAttribute("H74", "$HDMI ARC功能不良\r", "HDMI lỗi chức năng ARC")]
        //H74,
        [AmtranErrAttribute("H75", "后壳外观不良", "Lỗi ngoại quan của vỏ sau")]
        H75_BACK_CASE_VISION_INSPECTION_DEFECT,
        [AmtranErrAttribute("H76", "画面纵线(虚线)", "Hình ảnh có đường sọc(đường đứt nét)")]
        H76_SCREEN_VERTICAL_LINE_DASHED_LINE,
        [AmtranErrAttribute("H77", "画面渐变线(虚线)", "Hình ảnh có đường biến đổi(đường đứt nét)")]
        H77_SCREEN_GRADIENTLINE_DASHED_LINE,
        [AmtranErrAttribute("H78", "黑屏", "Màn hình đen")]
        H78_BLACK_SCREEN,
        [AmtranErrAttribute("H79", "画面偏色", "Hình ảnh lệch màu")]
        H79_SCREEN_COLOR_CAST,

        //[AmtranErrAttribute("H80", "", "")]
        //H80_,
        [AmtranErrAttribute("H81", "HDMI IN 无画面", "HDMI IN không có hình ảnh")]
        H81_HDMI_IN_NO_SCREEN,
        [AmtranErrAttribute("H82", "HDMI IN 无声音", "HDMI IN không có âm thanh")]
        H82_HDMI_IN_NO_SOUND,
        [AmtranErrAttribute("H83", "HDMI IN 不良", "HDMI IN lỗi")]
        H83_HDMI_IN_DEFECT,
        [AmtranErrAttribute("H84", "HDMI OUT 1 无画面", "HDMI OUT 1 không có hình ảnh")]
        H84_HDMI_OUT1_NO_SCREEN,      
        [AmtranErrAttribute("H85", "HDMI OUT 1 画面异常", "HDMI OUT 1 hình ảnh bất thường")]
        H85_HDMI_OUT1_SCREEN_ABNORMAL,
        [AmtranErrAttribute("H86", "HDMI OUT 2 无画面", "HDMI OUT 2 không có hình ảnh")]
        H86_HDMI_OUT2_NO_SCREEN,
        [AmtranErrAttribute("H87", "HDMI OUT 2 画面异常", "HDMI OUT 2 hình ảnh bất thường")]
        H87_HDMI_OUT2_SCREEN_ABNORMAL,
        [AmtranErrAttribute("H88", "画面异常 （油污）", "Hình ảnh bất thường (dẩu bẩn)")]
        H88_SCREEN_ABNORMAL,
        [AmtranErrAttribute("H89", "Cocoon外殼刮傷", "Cocooc xước")]
        H89_COCOON_SHELL_SCRATCHED,
        [AmtranErrAttribute("H90", "Cocoon外殼不良", "Cocooc bị lỗi")]
        H90_COCOON_SHELL_DEFECT,
        [AmtranErrAttribute("H91", "hall sensor  测试不过", "hall sensor test không qua")]
        H91_HALL_SENSOR_TEST_FAIL,



        //I 开头
        [AmtranErrAttribute("I01", "Information 无序号或不正确", "Information không có số thứ tự hoặc không chính xác")]
        I01_SN__NO_INFORMATION_OR_INCORRECT,
        [AmtranErrAttribute("I02", "I-Perf fail", "I-Perf fail")]
        I02_I_PERF_FAIL,
        //J 开头
        [AmtranErrAttribute("J01", "机台内有异物", "Trong máy có dị vật")]
        J01_MECHINE_INSIDE_DEFECT,
        [AmtranErrAttribute("J02", "极性反向", "Đảo hướng phân cực")]
        J02_REVERSE_POLARITY,
        [AmtranErrAttribute("J03", "键盘功能不良", "Chức năng của bàn phím bị lỗi")]
        J03_BUTTON_FUNC_DEFECT,
        [AmtranErrAttribute("J04", "结工单机台", "Tổng kết mã lệnh của máy")]
        J04_FINISHED_WORKORDER_MACHINE_DEFECT,
        [AmtranErrAttribute("J05", "机台内部cable连接失败", "Liên kết cable trong máy thất bại")]
        J05_MECHINE_INSIDE_CABLE_DISCONNECT,
        [AmtranErrAttribute("J06", "接口损坏", "Cổng nối bị hỏng")]
        J06_INTERFACE_DAMAGED,



        //K 开头
        [AmtranErrAttribute("K01", "空焊", "Không hàn")]
        K01_AIR_WELDING,
        [AmtranErrAttribute("K02", "扩散板脏污", "Tấm tản nhiệt có vết bản")]
        K02_DIFFUSER_PLATE_IS_DIRTY,
        [AmtranErrAttribute("K03", "扩散板刮伤", "Tấm tản nhiệt bị xước")]
        K03_DIFFUSER_PLATE_SCRATCHED,
        [AmtranErrAttribute("K04", "扩散板白点", "Tấm tản nhiệt có chấm trắng")]
        K04_DIFFUSION_PLATE_WHITE_SPOT,
        [AmtranErrAttribute("K05", "开机功率fail", "Công suất khởi động máy fail")]
        K05_BOOT_POWER_FAIL,



        //L 开头
        [AmtranErrAttribute("L01", "Light sensor测不过", "Light sensor kiểm tra không qua")]
        L01_LIGHT_SENSOR_TEST_FAIL,
        [AmtranErrAttribute("L02", "亮度测不过", "Độ sáng kiểm tra không qua")]
        L02_BRIGHTNESS_TEST_FAIL,
        [AmtranErrAttribute("L03", "蓝牙(BT)测不过", "BT kiểm tra không qua")]
        L03_BT_TEST_FIAL,
        [AmtranErrAttribute("L04", "喇叭共振", "Cộng hưởng loa")]
        L04_SPEAKER_RESONANCE,
        [AmtranErrAttribute("L05", "喇叭无声音", "Loa không có âm thanh")]
        L05_SPEAKER_NO_SOUND,
        [AmtranErrAttribute("L06", "喇叭左右声道反", "Ngược đường âm thanh trái phải của loa")]
        L06_LEFT_AND_RIGHT_CHANNELS_OF_SPEAKER_ARE_REVERSED,
        [AmtranErrAttribute("L07", "LED偏移", "LED di chuyển lệch")]
        L07_LED_OFFSET,
        [AmtranErrAttribute("L08", "LED凹/凸", "LED lồi/lõm")]
        L08_LED_CONCAVE_OR_CONVEX,
        [AmtranErrAttribute("L09", "LED污点/气泡", "LED có vết bẩn/bọt khí")]
        L09_LED_STAINS_OR_BUBBLES,
        [AmtranErrAttribute("L10", "LED刮伤", "LED bị xước")]
        L10_LED_SCRATCH,
        [AmtranErrAttribute("L11", "LED亮橙灯", "Đèn LED màu cam sáng")]
        L11_LED_BRIGHT_ORANGE_LIGHT,
        [AmtranErrAttribute("L12", "LED橙灯不亮", "Đèn LED mau cam không sáng")]
        L12_LED_ORANGE_LIGHT_NO_LIGHT,
        [AmtranErrAttribute("L13", "LED暗", "LED tối")]
        L13_LED_DARK,
        [AmtranErrAttribute("L14", "LED不亮", "LED không sáng")]
        L14_LED_NO_LIGHT,
        [AmtranErrAttribute("L15", "LED灯一直亮", "Đèn LED sáng liên tục")]
        L15_LED_ALWAYS_LIGHT,
        [AmtranErrAttribute("L16", "Logo 灯不亮", "Đèn Logo không sáng")]
        L16_LOGO_LED_NO_LIGHT,
        [AmtranErrAttribute("L17", "Logo 灯偏暗", "Đèn Logo hơi tối")]
        L17_LOGO_LED_DARK,
        [AmtranErrAttribute("L18", "Logo 灯均匀度不良", "Đèn Logo sáng không đều")]
        L18_LOGO_LED_BRIGHTNESS_ABNORMAL,
        [AmtranErrAttribute("L19", "Logo 灯异物", "Đèn Logo có dị vật")]
        L19_LOGO_LED_FOREIGN_BODY,
        [AmtranErrAttribute("L20", "LED漏光", "LED bị lọt áng sáng")]
        L20_LED_LIGHT_LEAK,
        [AmtranErrAttribute("L21", "Light Sensor 不良", "Lỗi Light Sensor")]
        L21_LIGHT_SENSOR_DEFECT,
        [AmtranErrAttribute("L22", "螺丝错误,缺件", "Sai vít, thiếu linh kiện")]
        L22_WRONG_SCREWS_OR_MISSING_PARTS,
        [AmtranErrAttribute("L23", "LOGO未贴或不良", "Logo chưa dán hoặc lỗi")]
        L23_LOGO_NOT_POSTED_OR_DEFECT,
        [AmtranErrAttribute("L24", "立碑", "Hàn dựng")]
        L24_ERECT_A_MONUMENT,
        [AmtranErrAttribute("L25", "冷焊", "Hàn lạnh")]
        L25_COLD_WELDING,
        [AmtranErrAttribute("L26", "零件不良", "Linh kiện bị lỗi")]
        L26_PARTS_DEFECT,
        [AmtranErrAttribute("L27", "亮点、暗点、异物 Inspec", "Điểm sáng,điểm tối, dị vậtInspec")]
        L27_BRIGHT_SPOTS_DARK_SPOTS_FOREIGN_MATTER_INSPEC,
        [AmtranErrAttribute("L28", "漏光 Inspe", "Lọt ánh sáng Inspec")]
        L28_LIGHT_LEAK,
        //[AmtranErrAttribute("L29", "", "")]
        //L29,
        //[AmtranErrAttribute("L30", "", "")]
        //L30,     
        //[AmtranErrAttribute("L31", "", "")]
        //L31,
        [AmtranErrAttribute("L32", "Label不良", "Lỗi Label")]
        L32_LABLE_DEFECT,
        [AmtranErrAttribute("L33", "棱镜片脏污", "Tấm lăng kính bị bẩn")]
        L33_PRISM_SHEET_IS_DIRTY,
        [AmtranErrAttribute("L34", "棱镜片刮伤", "Tấm lăng kính bị xước")]
        L34_PRISM_SHEET_SCRATCHED,
        [AmtranErrAttribute("L35", "离线时间异常机台回流", "Thời gian máy rời khỏi chuyền")]
        L35_ABNORMAL_MACHINE_REFLOW_DURING_OFFLINE_TIME,
        [AmtranErrAttribute("L36", "漏光", "Lọt ánh sáng")]
        L36_LIGHT_LEAK,
        //[AmtranErrAttribute("L37", "", "")]
        //L37,
        //[AmtranErrAttribute("L38", "", "")]
        //L38,
        [AmtranErrAttribute("L39", "螺丝孔错位", "Lỗ vít sai vị trí")]
        L39_MISALIGNED_SCREW_HOLES,
        [AmtranErrAttribute("L40", "LOGO 偏移", "LOGO lệch")]
        L39_LOGO_OFFSET,


        //M 开头
        [AmtranErrAttribute("M01", "冒烟、烧机有异味", "Bốc khói, cháy máy có mùi lạ")]
        M01_SMOKE_BURNT_OUT_SMELL,
        [AmtranErrAttribute("M02", "Mute 作用不良或无作用", "Lỗi tác dụng của Mute hoặc không có tác dụng")]
        M02_MUTE_FUNC_DEFECT_OR_NO_ACTION,
        [AmtranErrAttribute("M03", "默认值错误", "Sai giá trị mặc định")]
        M03_WRONG_DEFAULT_VALUE,
        [AmtranErrAttribute("M04", "mura Inspec", "mura Inspec")]
        M04_MURA_INSPEC,
        [AmtranErrAttribute("M05", "麦克风无作用", "Micro không có tác dụng")]
        M05_MICROPHONE_NO_ACTION,
        [AmtranErrAttribute("M06", "麦克风接口不良", "Cổng nối Micro bị lỗi")]
        M06_MIC_INTERFACE_DEFECT,
        [AmtranErrAttribute("M07", "MHL无画面", "MHL không có hình ảnh")]
        M07_MHL_NO_SCREEN,
        [AmtranErrAttribute("M08", "MHL画面异常", "Bất thường hình ảnh MHL")]
        M08_MHL_SCREEN_ABNORMAL,
        [AmtranErrAttribute("M09", "MHL电压偏低", "Điện áp MHL thấp")]
        M09_MHL_VOLTAGE_LOW,
        [AmtranErrAttribute("M10", "mura", "mura")]
        M10_MURA,
        [AmtranErrAttribute("M11", "MIC异常", "Bất thường MIC")]
        M11_MIC_DEFECT,
        [AmtranErrAttribute("M12", "mic柱子高或低", "Cột mic cao hoặc thấp")]
        M12_MIC_PILLARS_HIGH_OR_LOW,
        [AmtranErrAttribute("M13", "MIC的气密不良", "Độ kín khí của MIC kém")]
        M13_MIC_AIRTIGHTNESS_DEFECT,

        //N 开头
        [AmtranErrAttribute("N01", "NFC无法连接", "NFC không thể kết nối")]
        N01_MFC_UNABLE_TO_CONNECT,
        [AmtranErrAttribute("N02", "NFC Mac address未烧录", "NFC Mac address chưa sao lưu")]
        N02_NFC_MAC_ADDRESS_NOT_BURN,



        //P 开头
        [AmtranErrAttribute("P01", "PIP ON/OFF 功能无作用", "Chức năng PIP ON/OFF không có tác dụng")]
        P01_PID_ON_OFF_FUNC_NO_ACT,
        [AmtranErrAttribute("P02", "PIP SOURCE 切换无作用", "Chuyển đổi PIP SOURCE không có tác dụng")]
        P02_PIP_SOURCE_SWITCH_NO_ACT,
        [AmtranErrAttribute("P03", "PANEL破裂", "Vỡ PANEL")]
        P03_PANEL_RUPTURE,
        [AmtranErrAttribute("P04", "PANEL刮伤", "PANEL bị xước")]
        P04_PANEL_SCRATCH,
        [AmtranErrAttribute("P05", "PANEL污点", "PANEL có vết bẩn ")]
        P05_PANEL_STAIN,
        //[AmtranErrAttribute("P06", "", "")]
        //P06,
        [AmtranErrAttribute("P07", "PANEL气泡", "PANEL có bọt khí")]
        P07_PANEL_BUBBLE,
        [AmtranErrAttribute("P08", "PANEL MURA", "PANEL MURA")]
        P08_PANEL_MURA,
        [AmtranErrAttribute("P09", "PANEL暗点", "PANEL có điểm tối")]
        P09_DARK_SPOT_ON_PANEL,
        [AmtranErrAttribute("P10", "PANEL残影", "PANEL bị trùng hình ảnh")]
        P10_PANEL_AFTERIMAGE,
        [AmtranErrAttribute("P11", "PANEL水纹波", "PANEL có gợn sóng")]
        P11_PANEL_WATER_RIPPLE,
        [AmtranErrAttribute("P12", "PANEL漏光", "PANEL bị lọt ánh sáng")]
        P12_PANEL_LIGHT_LEAK,
        [AmtranErrAttribute("P13", "PANEL点距不良", "Lỗi điểm cách của PANEL")]
        P13_PANEL_POINT_DISTANCE_DEFECT,
        [AmtranErrAttribute("P14", "PANEL机构外观不良", "Lỗi ngoại quan cơ cấu PANEL")]
        P14_PANEL_MECHANISM_VISION_INSPECTION_DEFECT,
        [AmtranErrAttribute("P15", "PANEL白点", "Điểm trắng ở PANEL")]
        P15_WHITE_SPOT_ON_PANEL,
        [AmtranErrAttribute("P16", "PANEL白画面泛黄", "Hình ảnh trắng của PANEL nổi vàng")]
        P16_PANEL_WHITE_SCREEN_YELLOWING,
        [AmtranErrAttribute("P17", "PANEL亮点(2D)", "Điểm sáng PANEL (2D)")]
        P17_PANEL_HIGHLIGHT_2D,
        [AmtranErrAttribute("P18", "PANEL亮点(3D)", "Điểm sáng PANEL (3D)")]
        P18_PANEL_HIGHLIGHT_3D,
        [AmtranErrAttribute("P19", "PANEL变形", "PANEL biến dạng")]
        P19_PANEL_DEFORMATION,
        [AmtranErrAttribute("P20", "Panel 内刮伤", "Trong PANEL bị xước")]
        P20_PANEL_INSIDE_SCRATCH,
        [AmtranErrAttribute("P21", "Pin过长", "Pin quá dài")]
        P21_PIN_TOO_LONG,
        [AmtranErrAttribute("P22", "PCBA断裂", "PCBA bị đứt")]
        P22_PCBA_FRACTURE,
        [AmtranErrAttribute("P23", "Pin歪斜", "Pin bị nghiêng")]
        P23_PIN_SKEW,
        [AmtranErrAttribute("P24", "配对后无声音", "Sau khi liên kết không có âm thanh")]
        P24_NO_SOUND_AFTER_PAIRING,
        [AmtranErrAttribute("P25", "POH电压测试不过", "Kiểm tra điện áp POH không qua")]
        P25_POH_VOLTAGE_TEST_FAIL,
        [AmtranErrAttribute("P26", "panel 白斑", "PANEL có chấm trắng")]
        P26_WHITE_SPOTS_ON_PANEL,
        [AmtranErrAttribute("P27", "Panel黄斑", "PANEL có chấm vàng")]
        P27_YELLOW_SPOT_ON_PANEL,
        [AmtranErrAttribute("P28", "PC无收到", "không nhận PC ")]
        P28_PC_NO_RECEIPT,
        [AmtranErrAttribute("P29", "panel 白斑", "PANEL có chấm trắng")]
        P29_PANEL_WHITE_SPOTS,
        [AmtranErrAttribute("P30", "PC声音异常", "âm thanh PC bất thường ")]
        P30_PC_SOUND_ABNORMAL,


        //Q 开头
        [AmtranErrAttribute("Q01", "前框刮伤", "Khung trước bị xước")]
        Q01_FRONT_FRAME_SCRATCH,
        [AmtranErrAttribute("Q02", "前框色差", "Khung trước khác màu")]
        Q02_FRONT_FRAME_COLOR_DIFFERENCE,
        [AmtranErrAttribute("Q03", "前框脏污", "Khung trước bị bẩn")]
        Q03_FRONT_FRAME_DIRTY,
        [AmtranErrAttribute("Q04", "前框裂", "Khung trước bị nứt")]
        Q04_FRONT_FRAME_CRACK,
        [AmtranErrAttribute("Q05", "前框残胶", "Khung trước có vết keo")]
        Q05_FRONT_FRAME_RESIDUE,
        [AmtranErrAttribute("Q06", "前框异物", "Khung trước có dị vật")]
        Q06_FRONT_FRAME_FOREIGN_BODY,
        [AmtranErrAttribute("Q07", "前框标志污染", "Kí hiệu trên khung trước có vết bẩn")]
        Q07_FRONT_FRAME_SIGN_POLLUTION,
        [AmtranErrAttribute("Q08", "前框间隙", "Khe hở của khung trước")]
        Q08_FRONT_FRMANE_GAP,
        [AmtranErrAttribute("Q09", "前框LGOG缺件", "Logo khung trước thiếu linh kiện")]
        Q09_FRONT_FRAME_LOGE_MISSING_PARTS,
        [AmtranErrAttribute("Q10", "前框撞伤", "Khung trước bị va xước")]
        Q10_FRONT_FRAME_BRUISED,
        [AmtranErrAttribute("Q11", "全白亮度不均匀或有黑影", "Tất cả màu trắng sáng không đồng đều hoặc có bóng đen")]
        Q11_FULL_WHITE_BRIGHTNESS_IS_UNEVEN_OR_HAS_DARK_SHADOWS,
        [AmtranErrAttribute("Q12", "缺蓝色", "Thiếu màu xanh da trời")]
        Q12_LACK_OF_BLUE_COLOR,
        [AmtranErrAttribute("Q13", "缺绿色", "Thiếu màu xanh lá cây")]
        Q13_LACK_OF_GREEN_COLOR,
        [AmtranErrAttribute("Q14", "缺红色", "Thiếu màu đỏ")]
        Q14_LACK_OF_RED_COLOR,
        [AmtranErrAttribute("Q15", "翘脚", "Vênh chân")]
        Q15_CROSS_YOUR_FEET,
        [AmtranErrAttribute("Q16", "缺件", "Thiếu linh kiện")]
        Q16_LACK_OF_PARTS,
        [AmtranErrAttribute("Q17", "前框不良", "Lỗi khung trước")]
        Q17_FRONT_FRAME_DEFECT,
        [AmtranErrAttribute("Q18", "前框保护膜脱落", "Màng bảo vệ khung trước bị rơi ra")]
        Q18_FRONT_FRAME_PROTECTIVE_FILM_PEELS_OFF,
        [AmtranErrAttribute("Q19", "缺附件", "Thiếu phụ kiện")]
        Q19_LACK_OF_ATTACHMENT,



        //R 开头
        [AmtranErrAttribute("R01", "RF接头损坏", "Đầu nối RF bị hỏng")]
        R01_RF_CONNECTOR_NG,
        [AmtranErrAttribute("R02", "Reset 作用不良或无作用", "Tác dụng của Reset bị lỗi hoặc không có tác dụng")]
        R02_RESET_DEFECT_OR_NO_ACTION,
        [AmtranErrAttribute("R03", "RCA插座颜色错误", "Sai màu sắc của ổ cắm RCA")]
        R03_RCA_SOCKET_COLOR_DIFFERENCE,
        [AmtranErrAttribute("R04", "Run-in fail", "Run-in fail")]
        R04_RUN_IN_FAIL,
        [AmtranErrAttribute("R05", "Reset测不过", "Reset kiểm tra không qua")]
        R05_RESET_TEST_FAIL,
        [AmtranErrAttribute("R06", "RADA不良", "RADA lỗi")]
        R05_RADA_DEFECT,


        //S 开头
        [AmtranErrAttribute("S01", "色温测不过", "Đo nhiệt độ màu không qua")]
        S01_COLOR_TEMPERATURE_TEST_FAIL,
        [AmtranErrAttribute("S02", "色温无法储存", "Nhiệt độ màu không thể lưu trữ")]
        S02_COLOR_TEMPERATURE_CANOT_SAVE,
        [AmtranErrAttribute("S03", "S-VIDEO无画面", "S-VIDEO không có hình ảnh")]
        S03_S_VIDEO_NO_SCREEN,
        [AmtranErrAttribute("S04", "SOURCE 切换无作用", "Chuyển đổi SOURCE không có tác dụng")]
        S04_SOURCE_switch_NO_ACTION,
        [AmtranErrAttribute("S05", "SWAP 功能异常", "Chức năng SWAP bất thường")]
        S05_SWAP_FUNC_ABNORMAL,
        [AmtranErrAttribute("S06", "SCART1(CVBS) 画面异常", "Hình ảnh SCART1(CVBS) có bất thường")]
        S06_SCART1_CVBC_SCREEN_ABNORMAL,
        [AmtranErrAttribute("S07", "SCART2(CVBS) 画面异常", "Hình ảnh SCART2(CVBS) có bất thường")]
        S07_SCART2_CVBS_SCREEN_ABNORMAL,
        [AmtranErrAttribute("S08", "SCART1(RGB) 画面异常", "Hình ảnh SCART1(RGB) có bất thường")]
        S08_SCART1_RGB_SCREEN_ABNORMAL,
        [AmtranErrAttribute("S09", "SCART2(RGB) 画面异常", "Hình ảnh SCART2(RGB) có bất thường")]
        S09_SCART2_RGB_SCREEN_ABNORMAL,
        [AmtranErrAttribute("S10", "SCART1左声道声音输出异常", "Đường âm thanh bên trái của SCART1 truyền ra có bất thường")]
        S10_SCART1_LEFT_CHANNEL_SOUND_OUTPUT_ABNORMAL,
        [AmtranErrAttribute("S11", "SCART1右声道声音输出异常", "Đường âm thanh bên phải của SCART1 truyền ra có bất thường")]
        S11_SCART1_RIGHT_CHANNEL_SOUND_OUTPUT_ABNORMAL,
        [AmtranErrAttribute("S12", "SCART2左声道声音输出异常", "Đường âm thanh bên trái của SCART2 truyền ra có bất thường")]
        S12_SCART2_LEFT_CHANNEL_SOUND_OUTPUT_ABNORMAL,
        [AmtranErrAttribute("S13", "SCART2右声道声音输出异常", "Đường âm thanh bên phải của SCART2 truyền ra có bất thường")]
        S13_SCART1_RIGHT_CHANNEL_SOUND_OUTPUT_ABNORMAL,
        [AmtranErrAttribute("S14", "SCART1 out 画面输出异常", "Hình ảnh SCART1 out truyền ra có bất thường ")]
        S14_SCART1_SCREEN_OUT_ABNORMAL,
        [AmtranErrAttribute("S15", "SCART2 out 画面输出异常", "Hình ảnh SCART2  out truyền ra có bất thường")]
        S15_SCART2_SCREEN_OUT_ABNORMAL,
        [AmtranErrAttribute("S16", "SCART1 Audio out 输出异常", "SCART1 Audio out truyền ra có bất thường")]
        S16_SCART1_AUDIO_OUT_ABNORMAL,
        [AmtranErrAttribute("S17", "SCART2 Audui out 输出异常", "SCART2 Audui out truyền ra có bất thường")]
        S17_SCART2_AUDIO_OUT_ABNORMAL,
        [AmtranErrAttribute("S18", "色温切换异常(Cool)", "Chuyển đổi nhiệt độ màu có bất thường (Cool)")]
        S18_COLOR_TEMPERATURE_SWITCH_ABNORMAL_TYPE_COOL,
        [AmtranErrAttribute("S19", "色温切换异常(Normal)", "Chuyển đổi  nhiệt độ màu có bất thường (Normal)")]
        S19_S18_COLOR_TEMPERATURE_SWITCH_ABNORMAL_TYPE_NORMAL,
        [AmtranErrAttribute("S20", "色温切换异常(Warm)", "Chuyển đổi nhiệt độ màu có bất thường (Warm)")]
        S20_S18_COLOR_TEMPERATURE_SWITCH_ABNORMAL_TYPE_WARM,
        [AmtranErrAttribute("S21", "SPDIF 无声音", "SPDIF không có âm thanh")]
        S21_SPDIF_NO_SOUND,
        [AmtranErrAttribute("S22", "SPDIF 声音异常", "SPDIF âm thanh bất thường")]
        S22_SPDIF_SOUND_ABNORMAL,
        [AmtranErrAttribute("S23", "SPDIF 接头损坏", "Đầu nối SPDIF bị hỏng")]
        S23_SPDIF_DAMAGED_CONNECTOR,
        [AmtranErrAttribute("S24", "S VIDEO画面异常", "Hình ảnh S VIDEO có bất thường")]
        S24_S_VIDEO_SCREEN_ABNORMAL,
        [AmtranErrAttribute("S25", "Scart1 AVL 不良", "Lỗi Scart1 AVL")]
        S25_SCART1_AVL_DEFECT,
        [AmtranErrAttribute("S26", "Scart2 AVL 不良", "Lỗi Scart2 AVL")]
        S26_SCART2_AVL_DEFECT,
        [AmtranErrAttribute("S27", "上灯管不亮", "Ống đèn trên không sáng")]
        S27_LAMP_UP_PIPE_NO_LIGHT,
        [AmtranErrAttribute("S28", "下灯管不亮", "Ống đèn dưới không sáng")]
        S28_LAMP_DOWN_PIPE_NO_LIGHT,
        [AmtranErrAttribute("S29", "Speaker OFF 无作用", "Speaker OFF không có tác dụng")]
        S29_SPEAKER_OFF_NO_ACTION,
        [AmtranErrAttribute("S30", "SRS on/off 作用不良或无作用", "Tác dụng của SRS on/off bị lỗi hoặc không có tác dụng")]
        S30_SRS_ON_OFF_DEFECT_OR_NO_ACTION,
        [AmtranErrAttribute("S31", "S-VIDEO 插座不良", "Ổ cắm S-VIDEO bị lỗi")]
        S31S_VIDEO_SOCKET_DEFECT,
        [AmtranErrAttribute("S32", "损件", "Linh kiện hỏng")]
        S32_DAMAGED_PARTS,
        [AmtranErrAttribute("S33", "色点干扰", "Điểm màu bị nhiễu")]
        S33_COLOR_POINT_INTERFERENCE,
        [AmtranErrAttribute("S34", "省电功能不良", "Chức năng tiết kiệm điện bị lỗi")]
        S34_POWER_SAVING_FUNC_DEFECT,
        [AmtranErrAttribute("S35", "摄像头无作用", "Đầu máy ảnh không cóc tác dụng")]
        S35_CAMERA_NO_ACTION,
        [AmtranErrAttribute("S36", "SB频响不良", "Âm tần SB lỗi")]
        S36_SB_FREQUENCY_RESPONSE_DEFECT,
        [AmtranErrAttribute("S37", "SB极性不良", "Phân cực SB lỗi")]
        S37_SB_POLARITY_DEFECT,
        [AmtranErrAttribute("S38", "SW频响不良", "Âm tần SW lỗi")]
        S38_SW_FREQUENCY_RESPONSE_DEFECT,
        [AmtranErrAttribute("S39", "SW极性不良", "Phân cực SW lỗi")]
        S39_SW_POLARITY_DEFECT,
        [AmtranErrAttribute("S40", "SAT频响不良", "Âm tần SAT lỗi")]
        S40_SAT_FREQUENCY_RESPONSE_DEFECT,
        [AmtranErrAttribute("S41", "SAT极性不良", "Lỗi phân cực SAT")]
        S41_SAT_POLARITY_DEFECT,
        [AmtranErrAttribute("S42", "SB杂音", "SB có tạp âm")]
        S42_SB_SOUD_NOISE,
        [AmtranErrAttribute("S43", "SB共振", "SB cộng hưởng")]
        S43_SB_RESONANCE,
        [AmtranErrAttribute("S44", "SW杂音", "SW có tạp âm")]
        S44_SW_SOUND_NOISE,
        [AmtranErrAttribute("S45", "SW共振", "SW cộng hưởng")]
        S45_SW_RESONANCE,
        [AmtranErrAttribute("S46", "SAT杂音", "SAT có tạp âm")]
        S46_SAT_SOUND_NOISE,
        [AmtranErrAttribute("S47", "SAT共振", "SAT cộng hưởng")]
        S47_SAT_RESONANCE,
        [AmtranErrAttribute("S48", "SB与SW无法配对", "SB với SW không thể kết nối")]
        S48_SB_AND_SW_UNABLE_TO_PAIR,
        [AmtranErrAttribute("S49", "SW无声", "SW không có âm thanh")]
        S49_SW_NO_SOUND,
        [AmtranErrAttribute("S50", "SAT无声", "SAT không có âm thanh")]
        S50_SAT_NO_SOUND,
        [AmtranErrAttribute("S51", "SN无法烧入", "SN không thể sao nhập")]
        S51_SN_CANNOT_BURN,
        [AmtranErrAttribute("S52", "SW 木箱外观不良", "Lỗi ngoại quan hộp loa SW")]
        S52_SW_SPEAKER_BOX_VISION_INSPECTION_NG,
        [AmtranErrAttribute("S53", "SW I/O Cover与木箱段差不良", "SW I/O Cover và hộp loa")]
        S53_SW_IO_COVER_AND_SPEAKER_BOX_SEGMENT_DIFFERENCE_DEFECT,
        [AmtranErrAttribute("S54", "SW I/O Cover与木箱间隙不良", "Lỗi khe hở của hộp loa với SW I/O Cover")]
        S54_SW_IO_COVER_AND_SPEAKER_BOX_GAP_DEFECT,
        [AmtranErrAttribute("S55", "SW 网与Deco 间隙不良", "Lỗi khe hở giữa lưới SW với Deco")]
        S55_SW_NET_AND_DECO_GAP_DEFECT,
        [AmtranErrAttribute("S56", "SW 网与Deco 段差不良", "SW 网与Deco 段差不良")]
        S56_SW_NET_AND_DECO_SEGMENT_DIFFERENCE_DEFECT,
        [AmtranErrAttribute("S57", "SW 网与木箱段差不良", "Lưới SW với hộp loa ")]
        S57_SW_NET_AND_SPEAKER_BOX_SEGMENT_DIFFERENCE_DEFECT,
        [AmtranErrAttribute("S58", "SW 网与木箱间隙不良", "Lỗi khe hở của hộp loa với lưới SW")]
        S58_SW_NET_AND_SPEAKER_BOX_GAP_DEFECT,
        [AmtranErrAttribute("S59", "SW 喇叭出气筒与木箱间隙不良", "Lỗi khe hở của ống thoát khí loa SW với hộp loa")]
        S59_SW_SPEAKER_AIR_OUT_PIPE_AND_SPEAKER_BOX_GAP_DEFECT,
        [AmtranErrAttribute("S60", "SW 喇叭出气筒与木箱段差不良", "SW ống thoát khí loa và hộp loa đứt đoạn")]
        S60_SW_SPEAKER_AIR_OUT_PIPE_AND_SPEAKER_BOX_SEGMENT_DEFERENCE_DEFECT,
        [AmtranErrAttribute("S61", "SW AC接口 & AC开关与I/O Cover 间隙不良", "Lỗi khe hở I / O Cover với cổng nối SW AC và công tắc AC ")]
        S61_SW_AC_INTERFACE_AND_AC_ON_OFF_AND_IO_COVER_GAP_DEFECT,
        [AmtranErrAttribute("S62", "SW 螺丝滑牙", "Vít SW trơn")]
        S62_SW_SCREW_THREAD,
        [AmtranErrAttribute("S63", "SW PCB Frame不良", "Lỗi SW PCB Frame")]
        S63_SW_PCB_FRAME_DEFECT,
        [AmtranErrAttribute("S64", "SW I/O Cover不良", "Lỗi SW I/O Cover")]
        S64_SW_IO_COVER_DEFECT,
        [AmtranErrAttribute("S65", "SW 喇叭网不良", "Lỗi lưới loa SW")]
        S65_SW_SPEAKER_NET_DEFECT,
        [AmtranErrAttribute("S66", "SW Deco不良", "Lỗi SW Deco")]
        S66_SW_DECO_DEFECT,
        [AmtranErrAttribute("S67", "SW Button Cover不良", "Lỗi SW Button Cover")]
        S67_SW_BUTTON_COVER_DEFECT,
        [AmtranErrAttribute("S68", "SB 后壳不良", "Lỗi vỏ sau SB")]
        S68_SB_BACK_SHELL_DEFECT,
        [AmtranErrAttribute("S69", "SB 喇叭网不良", "Lỗi lưới loa SB")]
        S69_SB_SPEAKER_NET_DEFECT,
        [AmtranErrAttribute("S70", "SB Deco不良", "Lỗi SB Deco")]
        S70_SB_DECO_DEFECT,
        [AmtranErrAttribute("S71", "SB 网与后壳间隙不良", "Lỗi khe hở giữa lưới SB với vỏ sau")]
        S71_SB_NET_AND_BACK_SHELL_GAP_DEFECT,
        [AmtranErrAttribute("S72", "SB 网与后壳段差不良", "SB 网与后壳段差不良")]
        S72_SB_NET_AND_BACK_SHELL_SEGMENT_DIFFERENCE_DEFECT,
        [AmtranErrAttribute("S73", "SB Deco与后壳间隙不良", "Lỗi khe hở giữa vỏ sau với SB Deco")]
        S73_SB_DECO_AND_BACK_SHELL_GAP_DEFECT,
        [AmtranErrAttribute("S74", "SB Deco与后壳段差不良", "SB Deco与后壳段差不良")]
        S74_SB_DECO_AND_BACK_SHELL_SEGMENT_DIFFERENCE_DEFECT,
        [AmtranErrAttribute("S75", "SB Deco与网间隙不良", "Lỗi khe hở giữa lưới với SB Deco")]
        S75_SB_DECO_AND_NET_GAP_DEFECT,
        [AmtranErrAttribute("S76", "鼠标功能不良", "Lỗi chức năng của chuột")]
        S76_MOUSE_FUNC_DEFECT,
        [AmtranErrAttribute("S77", "Special Circumstance", "Special Circumstance")]
        S77_SPECIAL_CIRCUMSTANCE,
        [AmtranErrAttribute("S78", "上扩脏污", "Khuếch tán trên bị bẩn")]
        S78_EXPANDED_DIRT,
        [AmtranErrAttribute("S79", "上扩白点", "Khuếch tán trên có chấm trắng")]
        S79_WHITE_SPOT_ON_EXPANDED,
        [AmtranErrAttribute("S80", "上扩刮伤", "Khuếch tán trên bị xước")]
        S80_EXPANDED_SCRATCH,
        [AmtranErrAttribute("S81", "闪屏", "Màn hình nhấp nháy")]
        S81_SCREEN_FLASHING,
        [AmtranErrAttribute("S82", "摄像头显示异常", "Đầu máy quay hiển thị có bất thường")]
        S82_CAMERA_SCREEN_ABNORMAL,
        [AmtranErrAttribute("S83", "speaker声音异常", "Âm thanh speaker bất thường")]
        S83_SPEAKER_SOUND_ABNORMAL,
        [AmtranErrAttribute("S84", "声音辨位异常", "Vị trí phân giải âm thanh bất thường")]
        S84_SOUND_POSITIONING_ABNORMAL,
        [AmtranErrAttribute("S85", "Shutter 翻转向不对", "Shutter quay Ko đúng hướng")]
        S85_SHUTTER_ORIENTATE_INCORRECT,
        [AmtranErrAttribute("S86", "Shutter 接口破损", "Shutter  hỏng cổng kết nối")]
        S86_SHUTTER_PORT_DAMAG,
        [AmtranErrAttribute("S87", "Shutter 不良", "Shutter lỗi")]
        S87_SHUTTER_DEFECT,


        //T 开头
        [AmtranErrAttribute("T01", "TV无法更新F/W", "TV không thể thay mới F/W")]
        T01_TV_CANNOT_UPDATE_FW,
        [AmtranErrAttribute("T02", "TV无法搜寻频道", "TV không thể tìm thấy kênh")]
        T02_TV_CANNOT_SEARCH_CHANNEL,
        [AmtranErrAttribute("T03", "TV 无声音", "TV không có âm thanh")]
        T03_TV_NO_SOUND,
        [AmtranErrAttribute("T04", "TV 声音异常", "Âm thanh của TV bất thường")]
        T04_TV_SOUND_ABNORMAL,
        [AmtranErrAttribute("T05", "TV左声道无声音输出", "Đường âm thanh bên trái của TV không có âm thanh truyền ra")]
        T05_TV_LEFT_CHANNEL_NO_SOUND_OUTPUT,
        [AmtranErrAttribute("T06", "TV右声道无声音输出", "Đường âm thanh bên phải của TV không có âm thanh truyền ra")]
        T06_TV_RIGHT_CHANNEL_NO_SOUND_OUTPUT,
        [AmtranErrAttribute("T07", "TV CHANNEL 无法切换", "TV CHANNEL không thể chuyển đổi")]
        T07_TV_CHANEL_UNABLE_TO_SWITCH,
        [AmtranErrAttribute("T08", "TV 画面异常", "Hình ảnh TV bất thường")]
        T08_TV_SCREEN_ABNORMAL,
        [AmtranErrAttribute("T09", "TV 雪花干扰", "TV bị nhiễu hoa tuyết")]
        T09_TV_SNOWFLAKE_INTERFERENCE,
        [AmtranErrAttribute("T10", "TV 斜纹干扰", "TV bị nhiễu giao thoa")]
        T10_TV_DIAGONAL_INTERFERENCE,
        [AmtranErrAttribute("T11", "TV COLOR BAR 色渗", "TV COLOR BAR bị thấm màu")]
        T11_TV_COLOR_BAC_BLEEDING,
        [AmtranErrAttribute("T12", "TV 狮头画面显示异常", "Hình ảnh hiển thị đầu sư tử của TV có bất thường ")]
        T12_TV_LION_HEAD_SCREEN_ABNORMAL,
        [AmtranErrAttribute("T13", "TV 动态画面显示异常", "Hình ảnh động hiển thị của TV có bất thường")]
        T13_TV_DYNAMIC_SCREEN_ABNORMAL,
        [AmtranErrAttribute("T14", "TV 左声道声音输出异常", "Đường âm thanh bên trái truyền ra của TV ")]
        T14_TV_LEFT_CHANEL_SOUND_ABNORMAL,
        [AmtranErrAttribute("T15", "TV 右声道声音输出异常", "Đường âm thanh bên phải truyền ra của TV ")]
        T15_TV_RIGHT_CHANEL_SOUND_ABNORMAL,
        [AmtranErrAttribute("T16", "铁框外漏", "铁框外漏")]
        T16_IRON_FRAME_LEAKS,
        [AmtranErrAttribute("T17", "Text mode 作用不良或无作用", "Tác dụng của Text mode bị lỗi hoặc không có tác dụng")]
        T17_TEXT_MODE_FUNC_DEFECT_OR_NO_ACTION,
        [AmtranErrAttribute("T18", "铜箔损伤", "Lá đồng bị hỏng")]
        T18_COPPER_FOIL_DAMAGE,
        [AmtranErrAttribute("T19", "拖影", "Bóng ma")]
        T19_SMEAR,
        [AmtranErrAttribute("T20", "通讯不良", "Lỗi truyền tin")]
        T20_COMMUNICATION_DEFECT,
        [AmtranErrAttribute("T21", "同轴无声音", "Đồng trục không có âm thanh")]
        T21_COAXIAL_NO_SOUND,
        [AmtranErrAttribute("T22", "Touch pad功能不良", "ỗi chức năng Touch pad")]
        T22_TOUCH_PAD_FUNC_DEFECT,
        [AmtranErrAttribute("T23", "Tablet Remote NG", "Tablet Remote NG")]
        T23_TABLET_REMOTE_NG,
        [AmtranErrAttribute("T24", "铁背板变形", "Tấm sắt sau bị biến dạng")]
        T24_IRON_BACK_PLATE_DEFORMATION,
        [AmtranErrAttribute("T25", "铁背板刮伤", "Tấm sắt sau bị xước")]
        T25_SCRATCHED_IRON_BACK_PLATE,
        [AmtranErrAttribute("T26", "铁背板脏污", "Tấm sắt sau bị bẩn")]
        T26_DIRTY_IRON_BACK_PLATE,
        [AmtranErrAttribute("T27", "铁背板掉漆", "Tấm sắt sau bị mất sơn")]
        T27_IRON_BACK_PLATE_PEELING_PAINT,
        [AmtranErrAttribute("T28", "Type-C 不通讯", "Type-C không nhận tín hiệu")]
        T28_TYPE_C_NO_COMMUNICATION,
        [AmtranErrAttribute("T29", "Type-C 无画面", "Type-C không có hình ảnh")]
        T29_TYOE_C_NO_SCREEN,
        [AmtranErrAttribute("T30", "Type-C 不良", "Type-C lỗi")]
        T30_TYPE_C_DEFECT,


        //U 开头
        [AmtranErrAttribute("U01", "USB盖漏装", "Nắp USB chưa lắp")]
        U01_USB_cover_missing,
        [AmtranErrAttribute("U02", "USB功能不良", "Lỗi chức năng USB")]
        U02_USB_FUNC_DEFECT,
        [AmtranErrAttribute("U03", "USB无声音", "USB không có âm thanh ")]
        U03_USB_NO_SOUND,
        [AmtranErrAttribute("U04", "USB输出电压异常", "Điện áp USB truyền ra có bất thường")]
        U04_USB_OUTPUT_VOLTAGE_ABNORMAL,
        [AmtranErrAttribute("U05", "USB输出电流异常", "Điện lưu USB truyền ra có bất thường")]
        U05_USB_OUTPUT_CURRENT_ABNORMAL,
        [AmtranErrAttribute("U06", "usb 3.0无法识别", "Không thể nhận biết usb 3.0")]
        U06_USB_30_CANNOT_IDENTIFY,
        [AmtranErrAttribute("U07", "ULPK HOULD机台", "Máy ULPK HOULD")]
        U07_ULPK_HOULD,
        [AmtranErrAttribute("U08", "USB接口组装不良", "lắp lệch cổng USB")]
        U08_USB_INTERFACE_ASSEMBLE_DEFECT,
        [AmtranErrAttribute("U09", "UPDATE FW 失败", "UPDATE FW thất bại")]
        U09_UPDATE_FW_FAIL,



        //V 开头
        [AmtranErrAttribute("V01", "V-COM测不过", "V-COM kiểm tra không qua")]
        V01_VCOM_TEST_FAIL,
        [AmtranErrAttribute("V02", "V-Chip 功能异常", "Lỗi chức năng V-Chip")]
        V02_VCHIP_FUNC_ABNORMAL,
        [AmtranErrAttribute("V03", "VGA 无画面", "VGA không có hình ảnh")]
        V03_VGA_NO_SCREEN,
        [AmtranErrAttribute("V04", "VGA  无声音", "VGA không có âm thanh")]
        V04_VGA_NO_SOUND,
        [AmtranErrAttribute("V05", "VGA  抖动", "VGA bị giật")]
        V05_VGA_JITTER,
        [AmtranErrAttribute("V06", "VGA  干扰", "VGA bị nhiễu")]
        V06_VGA_INTERFERENCE,
        [AmtranErrAttribute("V07", "VGA画面异常", "Hình ảnh VGA bất thường")]
        V07_VGA_SCREEN_ABNORMAL,
        [AmtranErrAttribute("V08", "V-pos 作用不良或无作用", "Tác dụng của V-pos bị lỗi hoặc không có tác dụng")]
        V08_VPOS_FUNC_DEFECT_OR_NO_ACTION,
        [AmtranErrAttribute("V09", "Volume 作用不良或无作用", "Tác dụng của Volume bị lỗi hoặc không có tác dụng")]
        V09_VOLUME_FUNC_DEFECT_OR_NO_ACTION,
        [AmtranErrAttribute("V10", "VGA DDC功能不良(数据遗失)", "Lỗi chức năng của VGA DDC (mất dữ liệu)")]
        V10_VGA_DCC_FUNC_DEFECT_DATA_LOSS,
        [AmtranErrAttribute("V11", "VGA DDC无法写入", "Không thể nhập VGA DDC")]
        V11_VGA_DCC_UNABLE_TO_WRITE,
        [AmtranErrAttribute("V12", "VGA SSCON2 无法写入", "Không thể nhập VGA DDC")]
        V12_VGA_SSCON2_UNABLE_WRITE,



        //W 开头
        [AmtranErrAttribute("W01", "无画面", "Không có hình ảnh")]
        W01_NO_SCREEN,
        [AmtranErrAttribute("W02", "无电源", "Không có điện nguồn")]
        W02_NO_POWER,
        [AmtranErrAttribute("W03", "白平衡未做", "Cân bằng trắng chưa làm")]
        W03_White_balance_not_done,
        [AmtranErrAttribute("W04", "WIFI(无线网)测不过", "WIFI(mạng không dây) kiểm tra không qua")]
        W04_WIFI_TEST_FAIL,
        [AmtranErrAttribute("W05", "网络接口灯不亮", "Đèn ở cổng nối mạng không sáng")]
        W05_THE_NETWORK_INTERFACE_LIGHT_NO_LIGHT,
        [AmtranErrAttribute("W06", "无TV SN", "Không có TV SN")]
        W06_NO_TV_SN,
        [AmtranErrAttribute("W07", "无UID", "Không có UID")]
        W07_NO_UID,
        [AmtranErrAttribute("W08", "无Mac address", "Không có Mac address")]
        W08_NO_MAC_ADDRESS,
        [AmtranErrAttribute("W09", "无法进入Burn-in mode", "Không thể vào Burn-in mode")]
        W09_CANNOT_INPUT_BURN_IN_MODE,
        [AmtranErrAttribute("W10", "未按规定理线", "Chỉnh dây chưa theo quy định")]
        W10_FAILURE_TO_MANAGE_CABLES_AS_REQUIRED,
        [AmtranErrAttribute("W11", "无法关机", "Không thể tắt máy")]
        W11_UNABLE_TO_SHUT_DOWN,
        [AmtranErrAttribute("W12", "无背光", "Không có đèn nền")]
        W12_NO_BACKLIGHT,
        [AmtranErrAttribute("W13", "无法开机", "Không thể bật máy")]
        W13_CANNOT_START,
        [AmtranErrAttribute("W14", "无法充电", "Không thể sạc điện")]
        W14_CANNOT_CHARGE,
        [AmtranErrAttribute("W15", "无法整机原点定位", "Không thể chỉnh máy về vị trí định vị ban đầu")]
        W15_UNABLE_TO_LOCATE_THE_ORIGIN_OF_THE_WHOLE_MACHINE,
        [AmtranErrAttribute("W16", "无法连接WiFi", "Không thể kết nối WiFi")]
        W16_UNABLE_CONNECT_TO_WIFI,
        [AmtranErrAttribute("W17", "WiFi iperf NG", "WiFi iperf NG")]
        W17_WIFI_IPERF_NG,
        [AmtranErrAttribute("W18", "Wifi Rssi fail", "Wifi Rssi fail")]
        W18_WIFI_RSSI_FAIL,
        [AmtranErrAttribute("W19", "无法烧录Mac", "Không thể sao lưu Mac")]
        W19_UNABLE_BURN_MAC,



        //X 开头
        [AmtranErrAttribute("X01", "线材破损或断裂", "Dây bị hỏng hoặc đứt")]
        X01_WIRE_IS_DAMAGED_OR_BROKEN,
        [AmtranErrAttribute("X02", "线材使用错误", "Dây sử dụng sai")]
        X02_WRONG_USE_OF_WIRE,
        [AmtranErrAttribute("X03", "锡珠", "Hạt thiếc")]
        X03_TIN_BEADS,
        [AmtranErrAttribute("X04", "锡裂", "Thiếc bị nứt")]
        X04_TIN_CRACK,
        [AmtranErrAttribute("X05", "锡洞", "Thiếc bị thủng")]
        X05_TIN_CAVE,
        [AmtranErrAttribute("X06", "下扩脏污", "Khuếch tán dưới bị bẩn")]
        X06_DIRTY_UNDER_EXPANSION,
        [AmtranErrAttribute("X07", "下扩白点", "Khuếch tán dưới có chấm trắng")]
        X07_EXPAND_THE_WHITE_POINT_DOWNWARD,
        [AmtranErrAttribute("X08", "下扩刮伤", "Khuếch tán dưới bị xước")]
        X08_EXPANDED_DOWNWARD_SCRATCH,



        //Y 开头
        [AmtranErrAttribute("Y01", "有线网络测不过", "Mạng có dây kiểm tra không qua")]
        Y01_ETHER_NET_TEST_FAIL,
        [AmtranErrAttribute("Y02", "遥控器无作用", "Điều khiển không có tác dụng")]
        Y02_REMOTE_NO_ACTION,
        [AmtranErrAttribute("Y03", "异物", "Dị vật")]
        Y03_FOREIGN_BODY,
        [AmtranErrAttribute("Y04", "右喇叭无声", "Loa bên phải không có âm thanh")]
        Y04_RIGHT_SPEAKER_NO_SOUND,
        [AmtranErrAttribute("Y05", "右喇叭杂音", "Loa bên phải có tạp âm")]
        Y05_RIGHT_SPEAKER_SOUND_NOISE,
        [AmtranErrAttribute("Y06", "右耳机杂音", "Tai nghe bên phải có tạp âm")]
        Y06_RIGHT_HEADPHONE_SOUND_NOISE,
        [AmtranErrAttribute("Y07", "右喇叭漏气", "Loa bên phải lọt khí")]
        Y07_RIGHT_SPEAKER_AIR_LEAKAGE,
        [AmtranErrAttribute("Y08", "印刷不良", "Lỗi in")]
        Y08_PRINT_DEFECT,
        [AmtranErrAttribute("Y09", "异音", "Âm thanh lạ")]
        Y09_DIFFERENT_SOUND,
        //[AmtranErrAttribute("Y10", "", "")]
        //Y10,
        //[AmtranErrAttribute("Y11", "", "")]
        //Y11,
        //[AmtranErrAttribute("Y12", "", "")]
        //Y12,
        //[AmtranErrAttribute("Y13", "", "")]
        //Y13,
        //[AmtranErrAttribute("Y14", "", "")]
        //Y14,
        [AmtranErrAttribute("Y15", "眼睛显示异常", "Mắt hiển thị bất thường")]
        Y15_EYE_SCREEN_ABNORMAL,
        [AmtranErrAttribute("Y16", "右眉毛显示异常", "Lông mày phải hiển thị bất thường")]
        Y16_RIGHT_EYEBROW_SCREEN_ABNORMAL,
        [AmtranErrAttribute("Y17", "右轮运动异常", "Bánh phải chuyển động bất thường")]
        Y17_RIGHT_WHEEL_MOVEMENT_ABNORMAL,
        [AmtranErrAttribute("Y18", "腰部前超声波传感器功能异常", "腰部前超声波传感器功能异常")]
        Y18_FRONT_WAIST_ULTRASONIC_SENSOR_FUNC_ABNORMAL,
        [AmtranErrAttribute("Y19", "腰部后超声波传感器功能异常", "腰部后超声波传感器功能异常")]
        Y19_REAR_LUMBAR_ULTRASONIC_SENSOR_FUCN_ABNORMAL,
        [AmtranErrAttribute("Y20", "一边喇叭声音偏小", "1 bên loa âm thanh nhỏ")]
        Y20_ASIDE_SPEAKER_SOUND_SMALL,
        [AmtranErrAttribute("Y21", "液晶外露", "Màn hình LCD lộ ra ngoài")]
        Y21_LCD_EXPOSED,
        [AmtranErrAttribute("Y22", "有背光无画面", "Có đèn nền không có hình ảnh")]
        Y22_WITH_BACKLIGHT_NO_SCREEN,



        //Z 开头
        [AmtranErrAttribute("Z01", "周转底座治具不良", "Lỗi đồ gá quay đế")]
        Z01_DEFECTIVE_TURNOVER_BASE_FIXTURE,
        [AmtranErrAttribute("Z02", "周转侧板治具不良", "Lỗi đồ gá quay mặt bên")]
        Z02_DEFECTIVE_TURNOVER_SIDE_PLATE_FIXTURE,
        [AmtranErrAttribute("Z03", "中间灯管不亮", "Ống đèn giữa không sáng")]
        Z03_THE_MIDDLE_LIGHT_TUBE_DOES_NOT_LIGHT,
        [AmtranErrAttribute("Z04", "左喇叭无声", "Loa trái không có âm thanh")]
        Z04_LEFT_SPEAKER_SILENT,
        [AmtranErrAttribute("Z05", "左喇叭杂音", "Loa trái có tạp âm")]
        Z05_LEFT_SPEAKER_NOISE,
        [AmtranErrAttribute("Z06", "左耳机杂音", "Tai nghe trái có tạp âm")]
        Z06_NOISE_IN_LEFT_EARPHONE,
        [AmtranErrAttribute("Z07", "Zoom 作用不良或无作用", "Tác dụng của Zoom lỗi hoặc không có tác dụng")]
        Z07_ZOOM_IS_WORKING_DEFECT_OR_NOT_WORKING,
        [AmtranErrAttribute("Z08", "左喇叭漏气", "Loa trái bị lọt khí")]
        Z08_LEFT_SPEAKER_LEAKING,
        [AmtranErrAttribute("Z09", "褶皱不良(左侧)", "Lỗi gấp nếp( mặt trái)")]
        Z09_WRINKLES_DEFECT_LEFT_SIDE,
        [AmtranErrAttribute("Z10", "褶皱不良(右侧)", "Lỗi gấp nếp( mặt phải)")]
        Z10_WRINKLES_DEFECT_RIGHT_SIDE,
        [AmtranErrAttribute("Z11", "褶皱不良(天侧)", "Lỗi gấp nếp( mặt trên)")]
        Z11_WRINKLES_SKY_DEFECT_SKY_SIDE,
        [AmtranErrAttribute("Z12", "褶皱不良(地侧)", "Lỗi gấp nếp( mặt dưới)")]
        Z12_WRINKLES_DEFECT_LANDSIDE,
        [AmtranErrAttribute("Z13", "左腕关节运动异常", "左腕关节运动异常")]
        Z13_LEFT_WRIST_JOINT_MOVEMENT_ABNORMAL,
        [AmtranErrAttribute("Z14", "左肘关节运动异常", "左肘关节运动异常")]
        Z14_LEFT_ELBOW_JOINT_MOVEMENT_ABNORMAL,
        [AmtranErrAttribute("Z15", "左手臂旋转关节运动异常", "左手臂旋转关节运动异常")]
        Z15_LEFT_ARM_ROTATION_JOINT_MOVEMENT_ABNORMAL,
        [AmtranErrAttribute("Z16", "左臂肩关节摆动（左右）运动异常", "左臂肩关节摆动（左右）运动异常")]
        Z16_LEFT_ARM_SHOULDER_JOINT_SWING_ABOUT_MOVEMENT_ABNORMAL,
        [AmtranErrAttribute("Z17", "左臂肩关节旋转（前后）运动异常", "左臂肩关节旋转（前后）运动异常")]
        Z17_LEFT_ARM_SHOULDER_JOINT_ROTATION_BEFORE_AND_AFTER_MOVEMENT_ABNORMAL,
        [AmtranErrAttribute("Z18", "左眉毛显示异常", "Lông mày trái hiển thị bất thường")]
        Z18_LEFT_EYEBROW_SCREEN_ABNORMAL,
        [AmtranErrAttribute("Z19", "左轮运动异常", "Bánh trái chuyển động bất thường")]
        Z19_LEFT_WHEEL_MOVEMENT_ABNORMAL,
        [AmtranErrAttribute("Z20", "嘴巴显示异常", "嘴巴显示异常")]
        Z20_MOUTH_SCREEN_ABNORMAL,
        [AmtranErrAttribute("Z21", "低音喇叭无声音", "Không có âm trầm")]
        Z21_NO_SOUND_SUBWOOFER,
    }

    public static class AmtranErrDefExtensions
    {
        public static string ErrCode(this AmtranErrDef p)
        {
            var attr = p.GetAttribute<AmtranErrAttribute>();
            return attr.ErrCode;
        }
        public static string CNDecs(this AmtranErrDef p)
        {
            var attr = p.GetAttribute<AmtranErrAttribute>();
            return attr.CNDecs;
        }
        public static string VNDesc(this AmtranErrDef p)
        {
            var attr = p.GetAttribute<AmtranErrAttribute>();
            return attr.VNDesc;
        }
    }

    public class AmtranErrAttribute : Attribute
    {
        public string ErrCode { get; }
        public string CNDecs { get; }
        public string VNDesc { get; }
        public AmtranErrAttribute(string errCode, string cnDecs, string vnDesc)
        {

            ErrCode = errCode;
            CNDecs = cnDecs;
            VNDesc = vnDesc;
        }
    }
}
