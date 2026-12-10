import os
import re
from functools import lru_cache
from openpyxl import load_workbook

# ========= 配置 =========
INPUT_PATH = "原文件/Test-match.xlsx"      # 文件 或 文件夹
OUTPUT_DIR = "输出结果"
OUTPUT_SUFFIX = "-ggbao"
COLUMN_NAME = "专业备注"
MAJOR_LABEL_COLUMN_NAME = "专业标签"

# 输出字段：所有提取结果统一写入 match_word；不再输出/区分“专业方向”“关键词”
MATCH_WORD_COLUMN = "match_word"
MATCH_WORD_SEPARATOR = ";"
TEACHER_TRAINING_LABEL_KEYWORDS = ("公费师范", "优师")
TEACHER_TRAINING_MATCH_WORD = "师范类"

# True = 删除旧脚本残留的旧输出列，避免旧结果干扰
DELETE_OLD_OUTPUT_COLUMNS = True
OLD_OUTPUT_COLUMNS_TO_DELETE = ["专业方向", "关键词"]

# ========= 全局排除 =========
EXCLUDE_KEYWORDS_EXACT = {
    "中外合作", "中外合作办学","(詹天佑试点班智能类)(特殊培养方案","毕业后派遣到指定的定向县(市、区)",
    "国家专项", "地方专项", "高校专项", "地方农村专项","校本部(语种:英语)",
    "优师专项", "国家优师专项", "地方优师专项","招生章程","校本部(语种:不限)",
    "综合评价", "该专业对应学校测试人围","只招收普通高中应届毕业生","免费医学定向生",
    "定向就业", "定向医学生", "定向培养军士生", "定向培养班","对空(枪炮、导弹)",
    "国家公费师范生", "地方公费师范生", "省属公费师范生","报考以下专业的考生须按照相关公告(通知)",
    "公费师范生", "公费农科生", "省属公费农科生", "复合型公费师范","定向培养军士",
    "国家免费医学生","毕业达到要求","教学司(2003)","斜视","弱视考生",
    "地方专项计划","北京市","军检院校(含公安)","肇庆市","东莞市","省级一流本科",
    "预科班", "少数民族预科班", "民族班", "订单班", "藏文班","以下(类)",
    "边防军人子女预科班","湖南省长沙市","北京市昌平区","广州市","弱视","考生须与定向县(市、区)",
    "独立学院","校本部","一年后专业分流","前卫南区","以下各","起在所属学院",
    "民办", "公办","苏州","第一学年江苏省南京市","非军检院校","湖北省武汉市","湖南省湘潭市",
    "国家专项计划","按相关公告(通知)","在人文学院","根据学生意愿在全校范围内(艺术类等专业除外)",
    "职业教育本科","工作性质特殊","按高考文化成绩择优录取","非英语语种考生慎报",
    "2.高考成绩达到特殊类型资格考生最低录取控制参考线","不含加分","定向","具体","高职本科贯通人才培养",
    "考生本人及其父母或法定监护人具有我市连续3年以上","重庆市乡村户籍的高中毕业生(考生本人及其父母或法定监护人具有我市连续3年以上户籍)",
    "重庆市乡村","江西省市","公安(武警)类","具体要求请查看学校招生章程(校本部)",
}

ALLOWED_SPECIAL_LABELS = {
    "院士创新班", "卓越班", "三位一体", "元培","陆军","闽台合作","国际课程项目",
    "国关", "经济", "光华", "基地","消防救援","森林消防","空军","火箭军","海军","武警部队",
}

CITY_BLACKLIST = {"珠海", "深圳", "威海", "广州"}

DIRECTION_EXCLUDE_TOKENS = [
    "专项", "项目", "校区", "办学地点", "合作", "公费", "中外",
    "干部教育", "学院培养", "适合男", "适合女",
    "民办", "公办", "外语课教学", "英语教学", "多数专业",
    "学费", "住宿费", "收费", "标准", "审核中", "口语好", "语种",
    "只招英语", "只招日语", "只招俄语", "元/年", "年)",
    "大类中专业任选", "国际交流", "国家一流本科专业", "共同培养", "毕业获",
    "学生交换项目", "联合培养", "联合学位", "双学位", "协议共建",
    "只招男生", "只招女生", "送培单位", "详询院校", "校本部就读",
    "政审", "体检", "面试", "背景调查", "资格审查", "履约任教范围",
    "师范兼非师范", "定向到", "定向至", "就业", "备注", "成绩要求", "外语语种",
    "大学", "学院", "医院", "学校", "公司", "集团", "户籍","专业类别",
]

NOISE_PHRASES = [
    "入学后", "按照学校", "培养实验班", "建设管理办法", "依托专业", "选拔培养",
    "选拔工作", "开展", "办法", "要求", "标准", "收费", "学费", "住宿费",
    "办学地点", "校区", "国家级一流本科专业建设点", "国家级一流",
    "完成学业后", "颁发毕业证书", "学位证书", "证书专业信息",
    "不招色盲", "不招色弱", "色盲", "色弱", "单色识别不全", "无色盲", "无色弱",
    "无复视", "裸视力", "矫正视力", "身高", "体检要求", "体能测评",
    "非外国语言文学类", "公共外语教学语种", "谨慎填报",
    "多数专业的外语课教学为英语", "外语课教学为英语", "英语教学为主",
    "学费标准审核中", "最终以物价部门审定", "各专业学费标准", "收费详情请查看",
    "住宿费每生每学年", "外语类专业要求外语口语好", "学费如有调整执行",
    "公布去年学费标准供参考", "住宿费正在审批过程中", "各专业学生入校后公共外语教学为英语",
    "重点分数线", "本科一批线上择优", "本科二批线上择优", "高考实考", "英语成绩须达",
    "英语单科成绩", "高收费项目", "课教学", "语种考生", "只招英语语种考生",
    "只招英语、俄语语种考生", "只招收使用汉语答卷的非朝鲜族考生",
    "不招单色识别不全者", "全英文教学",
    "大类中专业任选", "国家一流本科专业", "国际交流", "学生交换项目", "交换项目",
    "共同培养", "毕业获", "专项奖学金资助", "全球治理与国际组织高端人才培养项目",
    "成绩优异者", "第五学期前往交换学习", "实行淘汰制管理", "授联合学士学位",
    "须具备一定美术基础", "具体参见学校章程", "其他要求参照", "不适宜女生报考",
    "学校不予调整专业", "录取分数不低于", "录取分数", "分数线", "特殊类型招生录取控制分数线",
    "按照综合评价招生模式", "自主选择专业",
    "采取“2+2”分段培养模式", "第一、二学年在", "第三、四学年须赴",
    "出国费用另计", "录取后不允许转专业", "详见", "面向地方公安机关入警就业",
    "政治考察", "考生须知", "显示器上识别红", "不予录取", "详询院校", "校本部就读",
    "在校本部就读", "在校本部学习", "在校本部",
    "政审", "体检", "面试", "背景调查", "资格审查", "履约任教范围",
    "通过资格审查", "惯用左手", "宜", "师范兼非师范",
    "入校选拔", "选拔进入", "可选拔进入", "可进入",
    "具体专业分流情况请查看学校网站", "请查看学校网站", "具体培养模式和学习费用请查看学校网站",
    "入学后自由选择", "专业按大类招生", "原则上在第一学年第二学期开始前完成专业确认",
    "因用人单位可能对考生身体素质有要求", "慎重报考",
]

SPECIAL_LABEL_EXCLUDE_PREFIX = [
    "特色培养项目", "可参与选拔项目", "国际交流", "交流项目", "交换项目",
    "可选拔进入", "可进入", "入校选拔", "选拔进入"
]

SPECIAL_LABEL_INCLUDE_TOKENS = [
    "实验班", "试验班", "基地", "计划", "单列专业",
    "干部教育", "学制", "书院", "班", "三位一体", "类", "5+3一体化",
    "5+X一体化", "元培", "国际班", "微专业"
]

STOP_TOKENS = [
    "大类中专业任选", "国际交流", "国家一流本科专业", "办学地点", "建议无色盲",
    "只招", "共同培养", "毕业获", "学生交换项目", "该专业录取有体检要求",
    "分流专业均为", "本专业类内分流任选", "专业分流时在上述专业内任选",
    "入校后可选拔进入", "入校选拔", "选拔进入", "国家级特色专业",
    "其他要求参照", "不适宜女生报考",
    "学校不予调整专业", "录取分数不低于", "录取分数", "分数线", "特殊类型招生录取控制分数线",
    "按照综合评价招生模式", "自主选择专业",
    "采取“2+2”分段培养模式", "第一、二学年在", "第三、四学年须赴",
    "出国费用另计", "录取后不允许转专业", "详见", "成绩优异者可于",
    "面向地方公安机关入警就业", "须参加", "具体要求详见", "不予录取",
    "详询院校", "校本部就读", "在校本部就读", "在校本部学习",
    "政审", "体检", "面试", "背景调查", "资格审查", "履约任教范围",
    "只招英语、俄语语种考生", "本专业大类内专业任选", "宜英语语种考生就读",
    "备注", "学制", "学费", "住宿费", "成绩要求", "外语语种", "特征要求",
    "特殊招生", "具体专业分流情况请查看学校网站", "请查看学校网站",
    "具体培养模式和学习费用请查看学校网站", "因用人单位可能对考生身体素质有要求",
    "英语教学为主", "全英教学", "原则上在第一学年第二学期开始前完成专业确认",
    "入学后自由选择", "专业按大类招生"
]
# match_word 候选词开头需要去掉的前缀
MATCH_WORD_REMOVE_PREFIXES = [
    "只招收",
    "只招",
    "仅招收",
    "仅招",
    "限招",
    "培养",
    "包含专业",
    "包含",
    "面向",
]

# match_word 候选词结尾需要去掉的后缀
MATCH_WORD_REMOVE_SUFFIXES = [
    "方向",
    "生源",
    "2个",
    "招生",
    "学院",
]

# ========= 预编译 =========
TAIL_PUNCT_RE = re.compile(r"[。；;，,、\s]+$")
COMMA_SPLIT_RE = re.compile(r"[，,]")
LEADING_SENDPEI_RE = re.compile(r"^送培单位(?:为)?")
LEADING_HAN_RE = re.compile(r"^含")
LEADING_SHE_RE = re.compile(r"^设")
LEADING_YU_RE = re.compile(r"^与")
LEADING_NOTE_RE = re.compile(r"^(?:注|备注|说明)\s*[:：]\s*")
TRAIL_COURSE_MODULE_RE = re.compile(r"课程模块$")
TRAIL_MODULE_RE = re.compile(r"模块$")
TRAIL_DENG_RE = re.compile(r"等$")
TARGET_EMPLOY_RE = re.compile(r"定向(?:到|至)?(.+?)(?:就业|$)")
FULL_LOC_RE = re.compile(r"[\u4e00-\u9fa5]+市[\u4e00-\u9fa5]+(?:县|区)")
LOC_RE = re.compile(r"[\u4e00-\u9fa5]+?(?:县|区|市)")
NOISE_PUNCT_RE = re.compile(r"\d+元/年")
LONG_TEXT_PUNCT_RE = re.compile(r"[：:。；;，,]")
PREFIX_MAJOR_LIST_RE = re.compile(r"^(包含专业|包含|含专业|含|内设)\s*[:：；]?\s*(.*)$")
INLINE_MAJOR_LIST_RE = re.compile(
    r"(?:包含专业|含专业)\s*[:：]\s*([^()（）;；。]+)"
)
INNER_SET_RE = re.compile(r"(.+?)\d+个专业")
TRAIL_DIRECTION_RE = re.compile(r"(两个|三个|四个|五个)?(专业方向|特色方向)$")
QUOTED_PROGRAM_RE = re.compile(r"[“\"]([^”\"]+)[”\"]\s*([\u4e00-\u9fa5A-Za-z0-9+Xx（）()]+)")
# 支持：
# 5+3一体化，儿科学
# “5+3”一体化，儿科学
# "5 +3"一体化，儿科学
# 5＋3一体化，儿科学
PROGRAM_53_RE = re.compile(
    r'^\s*[“"]?\s*(5\s*[+＋]\s*[3Xx])\s*[”"]?\s*一体化\s*[，,、;；]\s*([\u4e00-\u9fa5A-Za-z0-9+Xx（）()]+)\s*$'
)
TEACHING_DIRECTION_RE = re.compile(r"教学方向为([^\s；;，,。]+)")
TRAIN_BY_RE = re.compile(r"按[“\"]([^”\"]+)[”\"]培养")
INLINE_PARENS_RE = re.compile(r"([\u4e00-\u9fa5A-Za-z0-9+Xx]+)\s*\(([^()]{1,40})\)")
YEAR_RE = re.compile(r"^\d+年$")
ENGINEER_RE = re.compile(r"^全国.+?工程师$")
OFFICER_RE = re.compile(r".+?初级技术军官$")
SPECIAL_INTEGRATED_RE = re.compile(r'^[“"]?\s*(5\s*[+＋]\s*[3Xx])\s*[”"]?\s*一体化$')
SPECIAL_BARE_5_RE = re.compile(r'^[“"]?\s*(5\s*[+＋]\s*[3Xx])\s*[”"]?$')
# 扫描任意括号组/括号外文本中的 5+3一体化 / 5+X一体化，以及后面紧跟的专业名
FIVE_THREE_ITEM_RE = re.compile(
    r'[“"]?\s*(5\s*[+＋]\s*[3Xx])\s*[”"]?\s*一体化(?:\s*[，,、;；]\s*([\u4e00-\u9fa5A-Za-z0-9]+))?'
)
# 提取“面向xxx就业 / 面向xxx入警就业”中的 xxx，支持去掉开头“生源地”
ORIENTED_EMPLOY_RE = re.compile(
    r"面向\s*([^()（）;；，,。]*?)(?:入警就业|就业)"
)

# 单独括号里的地区名：
# 支持：离石区、交城县、临县、柳林县、中阳县、云州区、宁波市奉化区、靖州苗族侗族自治县等
STANDALONE_REGION_GROUP_RE = re.compile(
    r"^[\u4e00-\u9fa5]{1,10}(?:自治县|自治州|地区|新区|县|区|市|州|盟|旗)$"
)

SOURCE_ENROLL_REGION_RE = re.compile(
    r"面向(?P<region>[^,，。；;:：()（）【】\[\]<>《》、/\\|+\-\s]{1,20})生源招生"
)

# 地区提取时需要排除的明显非户籍/地域信息
REGION_GROUP_EXCLUDE_TOKENS = (
    "校区", "园区", "社区",
    "办学地点", "学费", "收费", "住宿费",
    "专项", "计划", "师范", "专业", "类别", "方向",
    "男生", "女生", "色盲", "色弱",
    "英语", "外语", "不限",
)

# 提取军种 / 军兵种信息
# 支持：
# 陆军、空军、海军、火箭军、武警部队、军事航天部队
# 以及：海军水兵方向、陆军水兵方向、武警水兵方向
MILITARY_BRANCH_RE = re.compile(
    r"((?:军事航天部队|武警部队|火箭军|陆军|空军|海军|武警)(?:水兵方向)?)"
)

DIRECTIONAL_CULTIVATION_ITEM_RE = re.compile(
    r"^为(?P<region>[^,，。；;:：()（）【】\[\]<>《》、/\\|+\-\s]{1,20})定向培养$"
)

# 提取“为xxx定向培养”中的 xxx
# 示例：
# 为扬州市仪征市定向培养 -> 扬州市仪征市
# 为宿迁市沭阳县定向培养 -> 宿迁市沭阳县
# 为泰州市泰州医药高新区(高港区)定向培养 -> 泰州市泰州医药高新区(高港区)
DIRECTIONAL_CULTIVATION_REGION_RE = re.compile(
    r"为(?P<region>[^,，。；;:：【】\[\]<>《》、/\\|+\-\s]{1,50}?)(?=定向培养)"
)
# 提取“面向xxx内 / 面向xxx外”，xxx 不跨越符号；面向后只允许一个可选冒号
MIANXIANG_IN_OUT_RE = re.compile(
    r"面向[:：]?(?P<region>[^,，。；;:：()（）【】\[\]<>《》、/\\|+\-\s]{1,30}?[内外])(?=[,，。；;()（）【】\[\]<>《》、/\\|+\-\s]|$)"
)

# ========= 户籍地址提取：从打标签脚本移植到 match_word =========
# 说明：这些规则只负责把户籍/面向区域作为 match_word 候选词，不新增户籍列。
_HUKOU_SUFFIXES_TO_STRIP = ("少数民族", "定向", "全省")
_HUKOU_TRIM_CHARS = ",;:()[]，；：（）【】"

HUKOU_GARBAGE_SNIPPETS = (
    "户籍考生免学费",
    "面向就业",
    "入警就业",
    "机关就业",
    "部门就业",
    "英语语种",
    "语考生",
    "科目考生",
    "测试入围",
    "边防军人子女",
    "资格审核",
    "民语类",
    "综合评价",
    "信息学学科领域具有突出才能和表现的",
)

HUKOU_GARBAGE_REGEXES = [
    re.compile(r"只招(?:收)?[^(),，。；;:：]*?语种考生"),
    re.compile(r"只招(?:收)?[^(),，。；;:：]*?语考生"),
    re.compile(r"只招(?:收)?[^(),，。；;:：]*?科目考生"),
    re.compile(r"只招(?:收)?[^(),，。；;:：]*?志愿的考生"),
    re.compile(r"只招(?:收)?[^(),，。；;:：]*?族考生"),
    re.compile(r"只招(?:收)?[^(),，。；;:：]*?文考生"),
    re.compile(r"只招(?:收)?[^(),，。；;:：]*?为主考生"),
    re.compile(r"只招(?:收)?[^(),，。；;:：]*?语的考生"),
    re.compile(r"只招(?:收)?[^(),，。；;:：]*?格的考生"),
    re.compile(r"只招(?:收)?[^(),，。；;:：]*?件的考生"),
    re.compile(r"只招(?:收)?[^(),，。；;:：]*?格考生"),
    re.compile(r"只招(?:收)?[^(),，。；;:：]*?线的考生"),
]

HUKOU_PATTERNS = [
    # 新增：面向：深圳市内 / 面向深圳市外；“面向”后只允许一个可选冒号，区域不跨越符号
    MIANXIANG_IN_OUT_RE,
    # 常规户籍区域表达
    re.compile(r"\(面向[:：]?(?P<region>[^()]*?市(?:内|外)?)\)"),
    re.compile(r"只录取有专业志愿的(?P<region>.+?)户籍"),
    re.compile(r"只招收户籍和学籍均在(?P<region>.+?)考生"),
    re.compile(r"考生本人及监护人须具有(?P<region>.+?)户籍"),
    re.compile(r"招收符合我市普通高考报名条件的(?P<region>.+?)户籍"),
    re.compile(r"招(?P<region>.+?)户籍应届高中毕业生"),
    re.compile(r"面向(?P<region>[^(),，。；;:：]*?)(?=,?招[^()，。；;:：]*?语种考生)"),
    re.compile(r"面向(?P<region>.+?)定向招生"),
    re.compile(r"面向(?P<region>[^(),，。；;:：]*?)户籍"),
    re.compile(r"只招收(?P<region>[^(),，。；;:：]*?)考生"),
    re.compile(r"(?<![不非])招收(?P<region>[^(),，。；;:：]*?)考生"),
    re.compile(r"只录取有专业志愿的(?P<region>[^(),，。；;:：]*?)户籍"),
    re.compile(r"只招收具有(?P<region>[^(),，。；;:：]*?)的考生"),
    re.compile(r"要求(?P<region>[^(),.;:]*?常住户口)(?=[,;:()]|$)"),
    re.compile(r"只招(?!收户籍和学籍均在)(?P<region>[^(),，。；;:：]*?)户籍"),
    re.compile(r"限(?P<region>[^(),，。；;:：]*?)户籍"),
    re.compile(r"面向(?P<region>[^(),，。；;:：]*?)(?:男生|女生)"),
    re.compile(r"面向(?P<region>[^,，。；;:：]*?)(?:生源)"),
    re.compile(r"面向(?P<region>[^(),，。；;:：]*?)(?:招生)"),
    re.compile(r"(?P<region>[^(),，。；;:：]*?)走读"),
    re.compile(r"只招收户籍为(?P<region>[^(),，。；;:：]*?)的考生"),
    re.compile(r"生源范围:(?P<region>[^();]*?)(?=;在|;|\)|$)"),
]

HUKOU_FALLBACK_PATTERNS = [
    re.compile(r"只招收户籍等符合报考条件"),
    re.compile(r"本人具有当地连续3年以上户籍"),
    re.compile(r"招全省农村考生"),
    re.compile(r"具有连续3年以上农村户籍"),
    re.compile(r"具有定向培养市县户籍"),
    re.compile(r"三区三州深度贫困脱贫县"),
]
JOINT_GROUP_RE = re.compile(r"^与(.+?)(中外合作办学项目|合作办学项目|联合培养项目|联合培养|学分互认项目|学分互认|联合学位|双学位|协议共建|合作)")
SENDPEI_GROUP_RE = re.compile(r"^送培单位(?:为)?(.+)$")
INST_RE = re.compile(r"[\u4e00-\u9fa5A-Za-z0-9·()（）-]+?(?:大学|学院|医院|公司|集团)")
SCHOOL_PATTERNS = [
    re.compile(r"合作方[:：]?\s*([^;；)]+)"),
    re.compile(r"联办[:：]?\s*([^;；)]+)"),
    re.compile(r"联合培养[:：]?\s*([^;；)]+)"),
    re.compile(r"送培单位(?:为)?([^;；)]+)"),
    re.compile(r"与([^，；;()]+?(?:大学|学院|医院|公司|集团))(?:中外合作办学项目|合作办学项目|联合培养项目|联合培养|学分互认项目|学分互认|合作)"),
    re.compile(r"仅注册([^，；;()]+?(?:大学|学院))学籍"),
]
SCHOOL_MATCH_RE = re.compile(r"([^，；;()]+?(?:大学|学院|医院|公司|集团|专业进修学院))")
# 肯定性别限制：只招/只招收/仅招/限招/仅限/限 + 男/女
GENDER_MALE_RE = re.compile(
    r"(只招收|只招|仅招|限招|仅限|限)(男生|男性|男)(?=$|[^一-龥A-Za-z0-9])"
)

GENDER_FEMALE_RE = re.compile(
    r"(只招收|只招|仅招|限招|仅限|限)(女生|女性|女)(?=$|[^一-龥A-Za-z0-9])"
)

# 性别不限，不提取
GENDER_NEUTRAL_RE = re.compile(
    r"(男女不限|男、女不限|男，女不限|男,女不限|不限男女|不限性别|男女均可|男女生均可|男生女生均可)"
)

# 非肯定语，不提取
GENDER_SOFT_RE = re.compile(
    r"(适合|建议|宜|不宜|不适宜)[^,，。；;()（）]{0,8}(男|女|男生|女生|男性|女性)"
)
FULLMATCH_REGION_RE = re.compile(r".+?(?:县|区|市)")
BODY_CONDITION_RE = re.compile(r"(色盲|色弱|屈光不正|近视眼|远视眼|单色识别不全|听力|矫正到4\.8|镜片度数)")
OUTSIDE_PARENS_SPECIAL_RE = re.compile(
    r"(国际班|梁希实验班|ACCA班|双语特色班|ACCA审计双语班|注册会计师双语班|.+?(?:实验班|试验班|创新班|拔尖班|基地班|书院|元培|国际班|微专业|特色班|双语班|计划|一体化))"
)
TRAIN_TALENT_RE = re.compile(r"培养([\u4e00-\u9fa5A-Za-z0-9]+?)人才")
ACADEMIC_STAGE_SCHOOL_RE = re.compile(r"(?:第[一二三四五六七八九十]+学年)?([\u4e00-\u9fa5A-Za-z0-9·]+?(?:大学|学院|职业技术学院|专业进修学院))")
SCHOOL_SUFFIX_CAMPUS_RE = re.compile(r"^[\u4e00-\u9fa5]+市大学路校区$|^[\u4e00-\u9fa5]+市东盟校区$")

GARBAGE_TOKENS = (
    "国际交流", "学生交换项目", "交换项目", "共同培养", "毕业获", "国家一流本科专业",
    "国家级一流本科专业建设点", "该专业录取有体检要求", "具体参见学校章程",
    "依托", "平台", "实验室", "满足要求", "课程全英授课", "本科毕业证", "学士学位证",
    "一生一导师", "一生一科研项目", "优先开放", "开展科研训练",
    "出国交流", "录取有体检要求", "专业分流时在上述专业内任选", "本专业类内分流任选",
    "分流专业均为", "大类中专业任选", "新增专业", "适应", "开设", "在读期间可",
    "低年级进实验室", "轮转", "专项奖学金资助", "全球治理与国际组织高端人才培养项目",
    "成绩优异者", "第五学期前往交换学习", "实行淘汰制管理", "授联合学士学位",
    "须具备一定美术基础", "不予录取", "具体要求详见", "考生须知",
    "政治考察", "体检和体能测评", "显示器上识别红", "不适宜女生报考",
    "学校不予调整专业", "录取分数不低于", "录取分数", "分数线", "特殊类型招生录取控制分数线",
    "按照综合评价招生模式", "自主选择专业", "采取“2+2”分段培养模式",
    "第一、二学年在", "第三、四学年须赴", "出国费用另计", "录取后不允许转专业",
    "详见", "色盲", "色弱", "裸视力", "矫正视力", "身高", "无复视",
    "单色识别不全", "校本部就读", "在校本部", "仅招收使用汉语答卷的非朝鲜族考生",
    "不招单色识别不全者", "全英文教学", "政审", "体检", "面试", "背景调查",
    "资格审查", "履约任教范围", "只招英语、俄语语种考生", "本专业大类内专业任选",
    "师范兼非师范", "须口试合格", "通过资格审查", "惯用左手",
    "入校选拔", "选拔进入", "可选拔进入", "可进入",
    "具体专业分流情况请查看学校网站", "请查看学校网站",
    "具体培养模式和学习费用请查看学校网站", "因用人单位可能对考生身体素质有要求",
    "慎重报考", "英语教学为主", "外语语种", "特征要求", "成绩要求", "特殊招生",
    "住宿费", "学制", "学费", "办学地点", "备注"
)

# ========= 基础工具 =========

@lru_cache(maxsize=300000)
def clean_text(text):
    if text is None:
        return ""
    s = str(text).strip()
    s = s.replace("：", ":").replace("；", ";")
    s = s.replace("\u3000", " ")
    s = s.replace("（", "(").replace("）", ")")
    return s

@lru_cache(maxsize=300000)
def strip_tail_punct(s):
    return TAIL_PUNCT_RE.sub("", str(s).strip())

def remove_direction_suffix(s):
    s = strip_tail_punct(s)
    if s.endswith("方向"):
        s = s[:-2]
    return strip_tail_punct(s)

@lru_cache(maxsize=300000)
def strip_after_comma(s):
    s = clean_text(s)
    s = COMMA_SPLIT_RE.split(s, 1)[0]
    return strip_tail_punct(s)

def is_balanced_parentheses(s):
    depth = 0
    for ch in s:
        if ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
            if depth < 0:
                return False
    return depth == 0

def strip_outer_parens_once(s):
    s = s.strip()
    if s.startswith("(") and s.endswith(")") and is_balanced_parentheses(s[1:-1]):
        return s[1:-1].strip(), True
    return s, False

@lru_cache(maxsize=300000)
def strip_outer_parens_repeat(s):
    s = s.strip()
    while True:
        s2, changed = strip_outer_parens_once(s)
        if not changed:
            return s
        s = s2

@lru_cache(maxsize=300000)
def normalize_keyword_token(s):
    s = clean_text(s).strip()
    s = strip_outer_parens_repeat(s)
    s = strip_after_comma(s)
    # 去掉开头说明性前缀：
    # 注：智能装备与先进制造 -> 智能装备与先进制造
    # 备注：xxx -> xxx
    # 说明：xxx -> xxx
    s = LEADING_NOTE_RE.sub("", s).strip()

    s = LEADING_SENDPEI_RE.sub("", s).strip()
    s = LEADING_HAN_RE.sub("", s).strip()
    s = LEADING_SHE_RE.sub("", s).strip()
    s = LEADING_YU_RE.sub("", s).strip()
    s = TRAIL_COURSE_MODULE_RE.sub("", s).strip()
    s = TRAIL_MODULE_RE.sub("", s).strip()
    s = TRAIL_DENG_RE.sub("", s).strip()

    if s.startswith("定向至"):
        s = s[3:].strip()
    elif s.startswith("定向到"):
        s = s[3:].strip()

    m = TARGET_EMPLOY_RE.search(s)
    if m and ("定向" in s):
        body = m.group(1)
        m_full = FULL_LOC_RE.search(body)
        if m_full:
            return strip_tail_punct(m_full.group(0))
        locs = [mm.group(0) for mm in LOC_RE.finditer(body)]
        if locs:
            return strip_tail_punct(locs[-1])

    if s.endswith("联合培养") and len(s) <= 40:
        s = s[:-4]

    if s.endswith("专业") and len(s) <= 40:
        s = s[:-2]

    return strip_tail_punct(s)

def normalize_53_core(core):
    """
    统一 5+3 / 5 +3 / 5＋3 / 5+x 这类写法。
    """
    s = clean_text(core)
    s = s.replace("＋", "+")
    s = s.replace("“", "").replace("”", "").replace('"', "")
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"5\+([3Xx])", lambda m: "5+" + m.group(1).upper(), s)
    return s


def normalize_special_label(label):
    label = clean_text(label).replace("＋", "+")
    label = label.replace("“", "").replace("”", "").replace('"', "").strip()
    label = re.sub(r"5\s*\+\s*([3Xx])", lambda m: "5+" + m.group(1).upper(), label)

    m = SPECIAL_INTEGRATED_RE.fullmatch(label)
    if m:
        core = normalize_53_core(m.group(1))
        return f"{core}一体化"

    m2 = SPECIAL_BARE_5_RE.fullmatch(label)
    if m2:
        return normalize_53_core(m2.group(1))

    return label

def top_level_groups(text):
    groups = []
    depth = 0
    start = None
    for i, ch in enumerate(text):
        if ch == "(":
            if depth == 0:
                start = i
            depth += 1
        elif ch == ")":
            if depth > 0:
                depth -= 1
                if depth == 0 and start is not None:
                    raw = text[start:i + 1]
                    groups.append(strip_outer_parens_repeat(raw))
                    start = None
    return groups

def flatten_groups(groups):
    out = []
    for g in groups:
        g = g.strip()
        if g.startswith("(") and ")" in g:
            inner = top_level_groups(g)
            if inner:
                out.extend(flatten_groups(inner))
            else:
                out.append(g)
        else:
            out.append(g)
    return out

def extract_inner_groups_from_text(text):
    text = clean_text(text)
    groups = top_level_groups(text)
    return [strip_outer_parens_repeat(g) for g in groups if strip_outer_parens_repeat(g)]

def split_outside_parentheses(s, seps=None):
    if seps is None:
        seps = {",", "、", ";"}
    parts, buf = [], []
    depth = 0
    for ch in s:
        if ch == "(":
            depth += 1
            buf.append(ch)
        elif ch == ")":
            depth = max(0, depth - 1)
            buf.append(ch)
        elif ch in seps and depth == 0:
            item = "".join(buf).strip()
            if item:
                parts.append(item)
            buf = []
        else:
            buf.append(ch)
    item = "".join(buf).strip()
    if item:
        parts.append(item)
    return parts

def split_top_level_semicolons(s):
    parts, buf = [], []
    depth = 0
    for ch in s:
        if ch == "(":
            depth += 1
            buf.append(ch)
        elif ch == ")":
            depth = max(0, depth - 1)
            buf.append(ch)
        elif ch == ";" and depth == 0:
            item = "".join(buf).strip()
            if item:
                parts.append(item)
            buf = []
        else:
            buf.append(ch)
    item = "".join(buf).strip()
    if item:
        parts.append(item)
    return parts

def get_text_outside_parentheses(text):
    text = clean_text(text)
    buf = []
    depth = 0
    for ch in text:
        if ch == "(":
            depth += 1
            continue
        if ch == ")":
            if depth > 0:
                depth -= 1
            continue
        if depth == 0:
            buf.append(ch)
    return "".join(buf).strip()

@lru_cache(maxsize=300000)
def looks_like_sentence(s):
    s = strip_tail_punct(clean_text(s))
    if not s:
        return False
    if any(p in s for p in NOISE_PHRASES):
        return True
    if NOISE_PUNCT_RE.search(s):
        return True
    if len(s) > 18 and LONG_TEXT_PUNCT_RE.search(s):
        return True
    return False

@lru_cache(maxsize=300000)
def is_garbage_text(s):
    s = strip_tail_punct(clean_text(s))
    if not s:
        return True
    if BODY_CONDITION_RE.search(s):
        return True
    if SCHOOL_SUFFIX_CAMPUS_RE.fullmatch(s):
        return True
    if any(tok in s for tok in GARBAGE_TOKENS):
        return True
    if NOISE_PUNCT_RE.search(s):
        return True
    if len(s) > 22 and LONG_TEXT_PUNCT_RE.search(s):
        return True
    return False

def cut_at_stop(content):
    idx = len(content)
    for tok in STOP_TOKENS:
        pos = content.find(tok)
        if pos != -1 and pos < idx:
            idx = pos
    return content[:idx]

# ========= 判断 =========

def is_major_item(item):
    item = strip_tail_punct(item)
    if not item:
        return False
    if is_garbage_text(item):
        return False
    if any(x in item for x in ["办学地点", "校区", "合作方", "国际交流", "备注", "学费", "学制", "住宿费", "成绩要求", "外语语种"]):
        return False
    if YEAR_RE.fullmatch(item):
        return False
    if len(item) > 50:
        return False
    return True

def is_exact_school_name(group):
    g = strip_tail_punct(group)
    if not g:
        return False
    if any(x in g for x in ["办学地点", "合作方", "联办", "联合培养", "国际交流", "与", "校区", "原"]):
        return False
    return ("大学" in g or "学院" in g or "医院" in g or "公司" in g or "集团" in g)

def is_joint_training_group(g):
    g = strip_tail_punct(g)
    return g.startswith("与") and any(tok in g for tok in [
        "联合培养", "联合学位", "双学位", "协议共建", "合作",
        "中外合作办学项目", "合作办学项目", "中外合作办学", "学分互认项目", "学分互认"
    ])

def looks_like_explanatory_direction(g):
    g = strip_tail_punct(g)
    return (
        not g or
        g.startswith("包含") or
        g.startswith("含") or
        g.startswith("设") or
        any(x in g for x in DIRECTION_EXCLUDE_TOKENS) or
        looks_like_sentence(g) or
        is_joint_training_group(g) or
        YEAR_RE.fullmatch(g) is not None or
        g in {"只招男生", "只招女生"}
    )

# ========= 特殊拆分 =========

def extract_quoted_program_and_major(groups):
    if not groups:
        return "", []

    first = clean_text(groups[0])

    m = QUOTED_PROGRAM_RE.search(first)
    if m:
        program = normalize_special_label(strip_tail_punct(m.group(1)))
        major = normalize_keyword_token(m.group(2))
        if not is_garbage_text(program):
            return major, [program]

    m2 = PROGRAM_53_RE.match(first)
    if m2:
        return remove_direction_suffix(normalize_keyword_token(m2.group(2))), [normalize_special_label(m2.group(1))]

    return "", []

def extract_nested_pair_keywords(groups):
    res = []

    if len(groups) == 2:
        g0 = normalize_keyword_token(groups[0])
        g1 = normalize_keyword_token(groups[1])
        if g0 and g1 and not is_garbage_text(g0) and not is_garbage_text(g1):
            if "双学士学位" in g1 or "复合型人才培养项目" in g1:
                res.extend([g0, g1])

    for g in groups:
        inner = extract_inner_groups_from_text(g)
        if len(inner) >= 2:
            for i in range(len(inner) - 1):
                a = normalize_keyword_token(inner[i])
                b = normalize_keyword_token(inner[i + 1])
                if not a or not b:
                    continue
                if is_garbage_text(a) or is_garbage_text(b):
                    continue
                if "双学士学位" in b or "复合型人才培养项目" in b:
                    res.extend([a, b])

    return dedup_keywords(res)

# ========= 提取方向 =========

def extract_text_level_direction(text):
    t = clean_text(text)

    m = TRAIN_TALENT_RE.search(t)
    if m:
        val = normalize_keyword_token(m.group(1))
        val = re.sub(r"人才$", "", val).strip()
        if val:
            return val

    m = re.search(r"([\u4e00-\u9fa5A-Za-z0-9、]+初级技术军官)", t)
    if m:
        return normalize_keyword_token(m.group(1))

    m = re.search(r"(全国[\u4e00-\u9fa5A-Za-z0-9及与和、]+工程师)", t)
    if m:
        return normalize_keyword_token(m.group(1))

    return ""

@lru_cache(maxsize=300000)
def clean_direction(direction):
    direction = remove_direction_suffix(normalize_keyword_token(direction))
    if not direction:
        return ""
    if is_garbage_text(direction):
        return ""
    if YEAR_RE.fullmatch(direction):
        return ""
    if len(direction) > 40:
        return ""
    if any(ch in direction for ch in "：:；;。，,"):
        return ""
    if any(tok in direction for tok in DIRECTION_EXCLUDE_TOKENS):
        return ""
    if is_joint_training_group(direction):
        return ""
    if direction in {"只招男生", "只招女生"}:
        return ""
    if direction in CITY_BLACKLIST:
        return ""
    return direction

def extract_direction(groups, text=""):
    txt_dir = extract_text_level_direction(text)
    if txt_dir:
        return clean_direction(txt_dir)

    q_dir, _ = extract_quoted_program_and_major(groups)
    if q_dir and "5+3" not in q_dir and "5+X" not in q_dir and "一体化" not in q_dir:
        return clean_direction(q_dir)

    if len(groups) >= 2:
        g0 = normalize_keyword_token(groups[0])
        g1_segs = split_top_level_semicolons(groups[1])
        g1_first = normalize_keyword_token(g1_segs[0]) if g1_segs else ""
        if g0.endswith("专业") and g1_first and (g1_first.endswith("类") or g1_first.endswith("方向")):
            if g1_first.endswith("方向"):
                return clean_direction(g1_first[:-2])
            return clean_direction(g1_first)

    for g in groups:
        gg = normalize_keyword_token(g)
        if gg == "师范":
            return "师范"
        if gg == "师范类":
            return "师范类"

    for g in groups:
        txt = clean_text(g)
        m1 = TEACHING_DIRECTION_RE.search(txt)
        if m1:
            return clean_direction(m1.group(1))
        m2 = TRAIN_BY_RE.search(txt)
        if m2:
            return clean_direction(m2.group(1))

    for g in groups:
        for seg in split_top_level_semicolons(g):
            seg = normalize_keyword_token(re.split(r"[。.!！]", seg)[0].strip())
            if looks_like_explanatory_direction(seg):
                continue
            if YEAR_RE.fullmatch(seg):
                continue
            if "5+3" in seg or "5+X" in seg or "一体化" in seg:
                continue
            if seg.endswith("方向"):
                return clean_direction(seg[:-2])
            if seg.endswith("类"):
                return clean_direction(seg)

    if groups:
        g0 = normalize_keyword_token(groups[0])
        if (
            g0
            and not looks_like_explanatory_direction(g0)
            and g0 not in EXCLUDE_KEYWORDS_EXACT
            and not any(tok in g0 for tok in ["班", "基地", "计划", "项目", "书院", "单列专业", "学制", "专业", "5+3", "5+X", "一体化", "微专业"])
            and not is_exact_school_name(g0)
        ):
            return clean_direction(g0)

    return ""

# ========= 特殊关键词 =========

def extract_type_like_keyword_from_first_group(groups):
    if not groups:
        return []
    g0_raw = normalize_special_label(normalize_keyword_token(groups[0]))
    if not g0_raw or is_garbage_text(g0_raw):
        return []
    if g0_raw in {"只招男生", "只招女生"}:
        return []
    if YEAR_RE.fullmatch(g0_raw):
        return [g0_raw]
    if re.fullmatch(r"5\+[3Xx]一体化", g0_raw):
        return [g0_raw]
    if re.fullmatch(r"5\+[3Xx]", g0_raw):
        return []
    if g0_raw.endswith(("类", "班", "计划", "基地", "书院", "微专业")) or g0_raw in ALLOWED_SPECIAL_LABELS:
        return [g0_raw]
    raw0 = normalize_keyword_token(groups[0])
    if raw0.endswith("专业") and len(raw0) <= 12:
        return [raw0[:-2]]
    if raw0.endswith("联合培养") and len(raw0) <= 20:
        return [raw0[:-4]]
    return []


def extract_outside_semicolon_special_labels(text):
    """
    提取括号外、分号后的特殊标签。

    只处理：
    办学地点:龙山校区;卓越计划班
    办学地点:玉泉校区;基地
    办学地点:赛罕校区;拔尖学生培养基地

    不处理：
    (中阳县)(师范类)
    (娄烦县)(地方优师专项)(师范类)
    """
    t = clean_text(text)
    if not t:
        return []

    # 只看括号外文本
    outside = get_text_outside_parentheses(t)

    # 关键修正：
    # 如果没有括号外文本，说明原文基本都是 (xxx)(yyy) 结构，
    # 不能再把整段 t 拿来处理，否则会把 (中阳县)(师范类) 整体误提出来。
    if not outside:
        return []

    # 这个函数只服务于 “办学地点xxx;有效标签” 这种结构，
    # 没有分号就不处理。
    if ";" not in outside and "；" not in outside:
        return []

    res = []
    parts = re.split(r"[;；]", outside)

    for part in parts:
        item = normalize_keyword_token(part)
        item = strip_tail_punct(item)

        if not item:
            continue

        # 防止整段括号结构误入
        if "(" in item or ")" in item:
            continue

        # 跳过明显地点/费用/身体条件说明
        if any(tok in item for tok in [
            "办学地点", "校区", "学费", "收费", "住宿费",
            "色盲", "色弱", "单色识别不全", "不能准确识别",
            "外语语种", "语种考生", "宜英语"
        ]):
            continue

        if item in EXCLUDE_KEYWORDS_EXACT:
            continue

        if is_garbage_text(item):
            continue

        # 只保留明确像特殊标签的内容
        if (
            item in ALLOWED_SPECIAL_LABELS
            or any(tok in item for tok in SPECIAL_LABEL_INCLUDE_TOKENS)
            or re.search(r"(医院|医学院|临床医学院)$", item)
        ):
            res.append(item)

    return dedup_keywords(res)

def extract_leading_special_label(text):
    """
    提取括号外开头的特殊短标签。
    例如：
    基地(特征要求:不招色盲色弱)(办学地点:玉泉校区) -> 基地
    元培(学费:5300元/学年)含xxx -> 元培
    """
    t = clean_text(text)
    if not t:
        return []

    # 只取第一个括号前面的内容
    first = re.split(r"[\(（]", t, 1)[0].strip()
    first = strip_tail_punct(first)
    first = normalize_keyword_token(first)

    if first in ALLOWED_SPECIAL_LABELS:
        return [first]

    return []




def extract_53_integrated_keywords(groups, text=""):
    """
    专门提取 5+3一体化 / 5+X一体化 及其后面的专业。
    支持：
    (“5+3”一体化)(5年...)
    (“5+3”一体化，儿科学)(5年...)
    (5年)(不招色盲)(校本部)(“5+3”一体化，儿科学)

    注意：这里不负责提取 5年；5年仍由原 YEAR_RE 逻辑保留。
    """
    res = []

    candidates = list(groups)
    outside = get_text_outside_parentheses(text)
    if outside:
        candidates.append(outside)

    for raw in candidates:
        s = clean_text(raw)
        if not s:
            continue

        s = s.replace("＋", "+")
        s = s.replace("“", '"').replace("”", '"')

        for m in FIVE_THREE_ITEM_RE.finditer(s):
            core = normalize_53_core(m.group(1))
            res.append(f"{core}一体化")

            major = m.group(2)
            if major:
                major = normalize_keyword_token(major)
                major = strip_tail_punct(major)

                # 逗号后如果真的是专业名，比如 儿科学，则保留；
                # 如果是 5年 这种学制，不在这里当成专业名加，原 YEAR_RE 会单独保留。
                if major and not YEAR_RE.fullmatch(major) and not is_garbage_text(major):
                    res.append(major)

    return dedup_keywords(res)


def extract_oriented_employment_keywords(groups, text=""):
    """
    提取“面向xxx就业 / 面向xxx入警就业”中的 xxx，并去掉开头“生源地”。

    例如：
    面向生源地铁路公安机关入警就业 -> 铁路公安机关
    面向生源地海关缉私部门入警就业 -> 海关缉私部门
    面向移民机构入警就业 -> 移民机构
    """
    res = []

    candidates = list(groups)
    full_text = clean_text(text)
    if full_text:
        candidates.append(full_text)

    for raw in candidates:
        s = clean_text(raw)
        if not s:
            continue

        for m in ORIENTED_EMPLOY_RE.finditer(s):
            val = normalize_keyword_token(m.group(1))
            val = strip_tail_punct(val)

            # 用户要求：xxx 不要以“生源地”三个字开头
            if val.startswith("生源地"):
                val = val[len("生源地"):].strip()

            val = strip_tail_punct(val)

            if not val:
                continue
            if val in EXCLUDE_KEYWORDS_EXACT:
                continue
            if is_garbage_text(val):
                continue

            res.append(val)

    return dedup_keywords(res)



# ========= 户籍地址提取到 match_word =========
_hukou_symbol_map = {
    "（": "(", "）": ")",
    "【": "[", "】": "]",
    "，": ",", "、": ",",
    "；": ";", "：": ":",
    "－": "-", "—": "-", "–": "-",
    "＋": "+", "／": "/", "．": ".",
    "\u200b": "", "\xa0": "", "\u3000": "",
    "“": "", "”": "", "‘": "", "’": "",
    "　": " ", "\t": " ",
}
_hukou_symbol_re = re.compile("|".join(map(re.escape, _hukou_symbol_map.keys())))
_hukou_space_re = re.compile(r"\s+")


def _hukou_unify_symbols(s: str) -> str:
    if not s:
        return ""
    return _hukou_symbol_re.sub(lambda m: _hukou_symbol_map[m.group(0)], str(s))


def _hukou_remove_all_spaces(s: str) -> str:
    if not s:
        return ""
    s = str(s).replace("\u200b", "").replace("\xa0", "").replace("\u3000", "")
    return _hukou_space_re.sub("", s)


def _hukou_norm_text_for_match(s: str) -> str:
    return _hukou_remove_all_spaces(_hukou_unify_symbols(s))


def clean_hukou_region(region: str) -> str:
    """清洗户籍/面向区域：去掉户籍、以下、尾部无效后缀和首尾符号。"""
    s = _hukou_norm_text_for_match(region)
    if not s:
        return ""

    if s.startswith("收"):
        s = s[1:]

    if s.endswith("户籍"):
        s = s[:-2]

    changed = True
    while changed and s:
        changed = False
        for suffix in _HUKOU_SUFFIXES_TO_STRIP:
            if s.endswith(suffix):
                s = s[:-len(suffix)]
                changed = True

    s = s.replace("以下", "")
    return s.strip(_HUKOU_TRIM_CHARS)


def extract_hukou_shortest(text: str):
    """
    从文本中提取户籍/面向区域；多个命中时取长度最短，长度相同取最先出现。
    同时排除就业、语种、志愿、身体条件等干扰语境。
    """
    if not text:
        return None

    best = None
    best_len = None
    best_pos = None

    for pattern in HUKOU_PATTERNS:
        for m in pattern.finditer(text):
            full_hit = m.group(0)

            if any(bad in full_hit for bad in HUKOU_GARBAGE_SNIPPETS):
                continue
            if any(rgx.search(full_hit) for rgx in HUKOU_GARBAGE_REGEXES):
                continue
            if full_hit.startswith("面向") and "就业" in full_hit:
                continue
            if (
                "语种考生" in full_hit or "语考生" in full_hit or "科目考生" in full_hit
                or "族考生" in full_hit or "文考生" in full_hit or "为主考生" in full_hit
                or "语的考生" in full_hit or "件的考生" in full_hit or "格的考生" in full_hit
                or "格考生" in full_hit or "线的考生" in full_hit
            ):
                continue

            region = clean_hukou_region(m.group("region"))
            if not region:
                continue
            if "走读" in region:
                continue
            if "就业" in region:
                continue
            if "语种" in region or "语考生" in full_hit:
                continue
            if "科目" in region or "科目考生" in full_hit:
                continue
            if "志愿" in region:
                continue

            cur_len = len(region)
            cur_pos = m.start()
            if best is None or cur_len < best_len or (cur_len == best_len and cur_pos < best_pos):
                best = region
                best_len = cur_len
                best_pos = cur_pos

    return best


def extract_mianxiang_in_out_keywords(text):
    """
    单独提取“面向xxx内 / 面向xxx外”。
    规则：面向后只允许一个可选冒号；xxx 不跨越符号；输出不带冒号。
    """
    t = clean_text(text)
    if not t:
        return []

    res = []
    for m in MIANXIANG_IN_OUT_RE.finditer(t):
        region = clean_hukou_region(m.group("region"))
        if region and region.endswith(("内", "外")):
            res.append(region)
    return dedup_keywords(res)

def extract_standalone_region_group_keywords(groups):
    """
    提取单独括号里的地区名。

    例如：
    (离石区)(师范类) -> 离石区
    (交城县)(师范类) -> 交城县
    (娄烦县)(地方优师专项)(师范类) -> 娄烦县

    不提取：
    (玉泉校区)
    (办学地点:校本部)
    (地方优师专项)
    (师范类)
    """
    res = []

    for g in groups:
        item = normalize_keyword_token(g)
        item = strip_tail_punct(item)

        if not item:
            continue

        if item in EXCLUDE_KEYWORDS_EXACT:
            continue

        if any(tok in item for tok in REGION_GROUP_EXCLUDE_TOKENS):
            continue

        if is_garbage_text(item):
            continue

        if STANDALONE_REGION_GROUP_RE.fullmatch(item):
            res.append(item)

    return dedup_keywords(res)

def extract_directional_cultivation_region_keywords(text):
    """
    提取“为xxx定向培养”里的 xxx。

    例如：
    (师范)(为扬州市仪征市定向培养)(乡村教师) -> 扬州市仪征市
    (师范)(为宿迁市沭阳县定向培养)(乡村教师) -> 宿迁市沭阳县
    (师范)(为连云港市东海县定向培养) -> 连云港市东海县
    """
    t = clean_text(text)
    if not t:
        return []

    res = []

    for m in DIRECTIONAL_CULTIVATION_REGION_RE.finditer(t):
        region = m.group("region")
        region = normalize_keyword_token(region)
        region = strip_tail_punct(region)

        if not region:
            continue

        # 必须像地区，避免把普通说明误提
        if not re.search(r"(市|县|区|州|旗|盟|自治县|自治州)", region):
            continue

        if region in EXCLUDE_KEYWORDS_EXACT:
            continue

        if is_garbage_text(region):
            continue

        res.append(region)

    return dedup_keywords(res)

def extract_source_enroll_region_keywords(text):
    """
    提取：
    公安类专业面向福州生源招生 -> 福州
    公安类专业面向龙岩生源招生 -> 龙岩
    """
    t = clean_text(text)
    if not t:
        return []

    res = []

    for m in SOURCE_ENROLL_REGION_RE.finditer(t):
        region = normalize_keyword_token(m.group("region"))
        region = strip_tail_punct(region)

        if not region:
            continue

        if is_garbage_text(region):
            continue

        res.append(region)

    return dedup_keywords(res)

def extract_hukou_match_word_keywords(text):
    """把户籍地址信息提取为 match_word 候选词。"""
    raw_text = clean_text(text)
    norm_text = _hukou_norm_text_for_match(raw_text)
    res = []

    # 用户新增口径：面向xxx内/外，xxx 不跨符号，且不带开头冒号。
    res.extend(extract_mianxiang_in_out_keywords(raw_text))

    hukou = extract_hukou_shortest(norm_text)
    if hukou:
        res.append(hukou)

    # 兜底：明确有户籍条件但没有具体区域时，写入“有户籍要求”。
    if not res and any(p.search(norm_text) for p in HUKOU_FALLBACK_PATTERNS):
        res.append("有户籍要求")

    return dedup_keywords(res)

def dedup_military_keywords(items):
    """
    军种去重：
    如果同时提到“海军水兵方向”和“海军”，优先保留更具体的“海军水兵方向”。
    """
    clean_items = []
    seen = set()

    for item in items:
        item = normalize_keyword_token(item)
        item = strip_tail_punct(item)

        if item == "武警部队":
            item = "武警部队"

        if not item:
            continue

        if item in seen:
            continue

        seen.add(item)
        clean_items.append(item)

    out = []
    for item in clean_items:
        # 如果当前词被另一个更长词包含，则跳过
        # 例如：有“海军水兵方向”时，不再保留单独“海军”
        if any(item != other and item in other for other in clean_items):
            continue
        out.append(item)

    return out


def extract_military_branch_keywords(groups, text=""):
    """
    提取军种信息：
    陆军 / 空军 / 海军 / 火箭军 / 武警部队 / 军事航天部队
    以及 海军水兵方向 / 陆军水兵方向 / 武警水兵方向。
    """
    res = []

    candidates = list(groups)
    full_text = clean_text(text)
    if full_text:
        candidates.append(full_text)

    for raw in candidates:
        s = clean_text(raw)
        if not s:
            continue

        for m in MILITARY_BRANCH_RE.finditer(s):
            val = normalize_keyword_token(m.group(1))
            val = strip_tail_punct(val)

            if val == "武警部队":
                val = "武警部队"

            if not val:
                continue
            if val in EXCLUDE_KEYWORDS_EXACT:
                continue
            if is_garbage_text(val):
                continue

            res.append(val)

    return dedup_military_keywords(res)


def extract_special_keywords(groups, text=""):
    res = []

    def maybe_add_label(label):
        label = normalize_special_label(label)
        label_norm = normalize_keyword_token(label)

        if not label_norm:
            return

        if label_norm == "项目":
            return

        # 裸 5+3 / 5+X 不能单独提
        if re.fullmatch(r"5\+[3Xx]", label_norm):
            return

        if label_norm in EXCLUDE_KEYWORDS_EXACT and label_norm not in ALLOWED_SPECIAL_LABELS:
            return
        if label_norm in {"师范", "只招男生", "只招女生"}:
            return
        if any(label_norm.startswith(p) for p in SPECIAL_LABEL_EXCLUDE_PREFIX):
            return
        if looks_like_sentence(label_norm) or is_garbage_text(label_norm):
            return
        if label_norm in CITY_BLACKLIST:
            return

        if YEAR_RE.fullmatch(label_norm):
            res.append(label_norm)
            return

        if re.fullmatch(r"5\+[3Xx]一体化", label_norm):
            res.append(label_norm.upper().replace("X", "X"))
            return

        if label_norm in ALLOWED_SPECIAL_LABELS or any(x in label_norm for x in SPECIAL_LABEL_INCLUDE_TOKENS):
            res.append(label_norm)

    _, extra_programs = extract_quoted_program_and_major(groups)
    res.extend(extra_programs)
    res.extend(extract_nested_pair_keywords(groups))

    for g in groups:
        g = clean_text(g)
        if not g:
            continue

        g_norm = normalize_special_label(g)
        g_norm2 = normalize_keyword_token(g_norm)

        if YEAR_RE.fullmatch(g_norm2):
            maybe_add_label(g_norm2)
        elif re.fullmatch(r"5\+[3Xx]一体化", g_norm2):
            maybe_add_label(g_norm2)
        elif g_norm2.endswith(("类", "班", "计划", "基地", "书院", "微专业")) or g_norm2 in ALLOWED_SPECIAL_LABELS:
            maybe_add_label(g_norm2)

        for seg in split_top_level_semicolons(g):
            seg = clean_text(seg)
            if not seg:
                continue
            if "可选拔进入" in seg or "可进入" in seg:
                continue
            if not PREFIX_MAJOR_LIST_RE.match(seg):
                maybe_add_label(seg)
            if seg.startswith("含") and not seg.startswith(("含专业", "包含", "包含专业")):
                content = seg[1:].lstrip(":：").strip()
                for item in split_outside_parentheses(content, seps={",", "、", ";"}):
                    if "可选拔进入" in item or "可进入" in item:
                        continue
                    maybe_add_label(item)

    outside = get_text_outside_parentheses(text)
    if outside:
        outside = cut_at_stop(outside)
        for m in OUTSIDE_PARENS_SPECIAL_RE.finditer(outside):
            label = clean_text(m.group(1))
            if label and "可选拔进入" not in label and "可进入" not in label:
                maybe_add_label(label)

    final_res = []
    seen = set()
    for x in res:
        xx = normalize_special_label(x)
        xx_norm = normalize_keyword_token(xx)

        if re.fullmatch(r"5\+[3Xx]", xx_norm):
            continue

        if xx_norm not in seen:
            seen.add(xx_norm)
            final_res.append(xx)

    return final_res

# ========= 提取专业 =========

def looks_like_pure_major_list_group(g):
    g = strip_tail_punct(g)
    if not g or looks_like_sentence(g):
        return False
    if any(x in g for x in ["办学地点", "校区", "合作方", "国际交流", "专项", "元/年", "学费", "住宿费", "备注", "成绩要求", "外语语种"]):
        return False
    if "、" in g or "," in g or ";" in g:
        items = split_outside_parentheses(g, seps={",", "、", ";"})
        valid = [x for x in items if is_major_item(x)]
        return len(valid) >= 2
    return False

def extract_inline_major_list_keywords(groups, text="", direction=""):
    """
    提取说明句中间的“包含专业:xxx / 含专业:xxx”。
    例如：
    色盲色弱受限。包含专业:资源勘查工程 -> 资源勘查工程
    收费标准5850元/年。包含专业:地质工程 -> 地质工程
    """
    majors = []

    candidates = list(groups)
    full_text = clean_text(text)
    if full_text:
        candidates.append(full_text)

    for raw in candidates:
        s = clean_text(raw)
        if not s:
            continue

        for m in INLINE_MAJOR_LIST_RE.finditer(s):
            content = m.group(1).strip()
            content = cut_at_stop(content)
            content = strip_tail_punct(content)

            if not content:
                continue

            items = split_outside_parentheses(content, seps={",", "、", ";"})
            for item in items:
                item = normalize_keyword_token(item)
                item = TRAIL_DIRECTION_RE.sub("", item).strip()

                if item and is_major_item(item) and item != direction:
                    majors.append(item)

    return dedup_keywords(majors)

def extract_structured_majors(groups, direction=""):
    majors = []

    for g in groups:
        s = g.strip()
        content = None
        segs = split_top_level_semicolons(s)

        if s.startswith("设"):
            content = normalize_keyword_token(s)
            content = LEADING_SHE_RE.sub("", content).strip()
            content = TRAIL_COURSE_MODULE_RE.sub("", content).strip()
            items = split_outside_parentheses(content, seps={",", "、", ";"})
            for item in items:
                item = normalize_keyword_token(item)
                if is_major_item(item) and item != direction:
                    majors.append(item)
            continue

        for i, seg in enumerate(segs):
            seg = seg.strip()
            m = PREFIX_MAJOR_LIST_RE.match(seg)
            if m:
                key = m.group(1)
                tail = m.group(2).strip()

                if key == "内设":
                    m2 = INNER_SET_RE.match(tail)
                    if m2:
                        content = m2.group(1).strip()
                        break
                elif tail:
                    content = tail
                    break
                elif i + 1 < len(segs):
                    nxt = segs[i + 1].strip()
                    if nxt and not looks_like_sentence(nxt):
                        content = nxt
                        break

        if content is None and looks_like_pure_major_list_group(s):
            if normalize_keyword_token(s) != direction and not s.startswith(("设", "只招")):
                content = s.strip()

        if content is None:
            continue

        content = cut_at_stop(content)
        content = normalize_keyword_token(content)
        content = TRAIL_DIRECTION_RE.sub("", content).strip()

        items = split_outside_parentheses(content, seps={",", "、", ";"})
        for item in items:
            item = normalize_keyword_token(item)
            item = TRAIL_DIRECTION_RE.sub("", item).strip()
            if is_major_item(item) and item != direction:
                majors.append(item)

    return majors

def extract_plain_text_majors(text, direction=""):
    s = get_text_outside_parentheses(text)
    if not s:
        return []

    s = cut_at_stop(s)
    s = strip_tail_punct(s)

    candidates = []

    m = re.search(r"(?:包含专业|包含|含专业|含)\s*[:：]?\s*(.+)$", s)
    if m:
        candidates.append(m.group(1).strip())

    if "、" in s and "专业" in s:
        candidates.append(s)

    if "、" in s and not any(x in s for x in ["办学地点", "学费", "住宿费", "备注", "校区", "成绩要求", "外语语种", "特殊招生"]):
        candidates.append(s)

    majors = []
    for content in candidates:
        content = cut_at_stop(content)
        content = re.sub(r"^(包含专业|包含|含专业|含)\s*[:：]?", "", content).strip()
        content = strip_tail_punct(content)
        if content.endswith("专业"):
            content = content[:-2].strip()

        items = split_outside_parentheses(content, seps={",", "、", ";"})
        for item in items:
            item = normalize_keyword_token(item)
            item = TRAIL_DIRECTION_RE.sub("", item).strip()
            if is_major_item(item) and item != direction:
                majors.append(item)

    return dedup_keywords(majors)

def extract_inline_parenthetical_major_items(text):
    text = clean_text(text)
    res = []

    if "、" not in text and "," not in text:
        return res

    for m in INLINE_PARENS_RE.finditer(text):
        outer = normalize_keyword_token(m.group(1))
        inner = normalize_keyword_token(m.group(2))

        if not outer or not inner:
            continue
        if not is_major_item(outer):
            continue
        if is_garbage_text(inner):
            continue
        if any(x in inner for x in ["办学地点", "校区", "学费", "住宿费", "备注", "中外合作", "元/年", "成绩要求", "外语语种"]):
            continue

        combined = f"{outer}({inner})"
        res.append(combined)

    return dedup_keywords(res)

# ========= 地址 / 性别 / 学校 =========

def extract_target_locations(groups, text=""):
    res = []

    for g in groups:
        text_g = clean_text(g)

        if text_g.startswith("定向至") or text_g.startswith("定向到"):
            body = text_g[3:].strip()
            m_full = FULL_LOC_RE.search(body)
            if m_full:
                res.append(normalize_keyword_token(m_full.group(0)))
            else:
                locs = [mm.group(0) for mm in LOC_RE.finditer(body)]
                if locs:
                    res.append(normalize_keyword_token(locs[-1]))

        m = TARGET_EMPLOY_RE.search(text_g)
        if m and "定向" in text_g:
            body = m.group(1)
            m_full = FULL_LOC_RE.search(body)
            if m_full:
                res.append(normalize_keyword_token(m_full.group(0)))
            else:
                locs = [mm.group(0) for mm in LOC_RE.finditer(body)]
                if locs:
                    res.append(normalize_keyword_token(locs[-1]))

    full = clean_text(text)
    for m in re.finditer(r"定向(?:至|到)([\u4e00-\u9fa5]+市[\u4e00-\u9fa5]+(?:县|区))", full):
        res.append(normalize_keyword_token(m.group(1)))
    for m in re.finditer(r"定向(?:至|到)([\u4e00-\u9fa5]+?(?:县|区|市))", full):
        val = normalize_keyword_token(m.group(1))
        if val:
            res.append(val)

    return res

def extract_gender(text):
    """
    提取确定性单一性别限制。

    支持：
    1. 只招男生 / 只招女生
    2. 只招男性 / 只招女性
    3. 限男 / 限女
    4. 括号或分隔符里的单独“男 / 女”
       例如：(男,医疗卫生岗位合格) -> 男生
            (女,医疗卫生岗位合格) -> 女生
            (陆军,只招女生) -> 女生

    不提取：
    1. 适合男生 / 建议女生 / 宜男生 / 不适宜女生
    2. 男女不限 / 不限性别 / 男女均可
    """
    t = clean_text(text)
    if not t:
        return []

    genders = []
    seen = set()

    def add_gender(value):
        value = clean_text(value)
        if value in {"男", "男性", "男生"}:
            final = "男生"
        elif value in {"女", "女性", "女生"}:
            final = "女生"
        else:
            return

        if final not in seen:
            seen.add(final)
            genders.append(final)

    # 1. 明确肯定语优先提取
    if GENDER_MALE_RE.search(t):
        add_gender("男生")
    if GENDER_FEMALE_RE.search(t):
        add_gender("女生")

    # 2. 如果已经通过“只招/仅招/限招”提取到，就直接返回
    if genders:
        return genders

    # 3. 性别不限，不提取
    if GENDER_NEUTRAL_RE.search(t):
        return []

    # 4. 适合/建议/宜/不宜/不适宜，不属于确定性限制，不提取
    if GENDER_SOFT_RE.search(t):
        return []

    # 5. 提取括号组或分隔符中的单独 男/女
    # 不按冒号切分，避免“适合：男生”被误提
    candidates = [t]

    try:
        candidates.extend(flatten_groups(top_level_groups(t)))
    except Exception:
        pass

    split_re = re.compile(r"[,，、;；()（）\s]+")

    for raw in candidates:
        raw = clean_text(raw)
        if not raw:
            continue

        # 支持：男:xxx / 女:xxx
        m = re.match(r"^\s*(男生|女生|男性|女性|男|女)\s*[:：]", raw)
        if m:
            add_gender(m.group(1))

        for seg in split_re.split(raw):
            seg = clean_text(seg)
            if not seg:
                continue

            # 只允许单独 token，不允许“适合男生”“建议女生”“男女不限”
            if seg in {"男", "女", "男生", "女生", "男性", "女性"}:
                add_gender(seg)

    return genders

def clean_school_name(s):
    s = clean_text(s)
    s = LEADING_YU_RE.sub("", s).strip()
    s = s.replace("(UB)", "").replace("（UB）", "").strip()
    s = re.sub(r"第[一二三四五六七八九十]+学年", "", s).strip()
    s = re.sub(r"第二、三学年", "", s).strip()
    s = re.sub(r"第二至四学年", "", s).strip()
    s = re.sub(r"前\d+年在国内学习", "", s).strip()
    s = re.sub(r"在国内学习\d+年", "", s).strip()
    s = re.sub(r"联合培养项目$", "", s).strip()
    s = re.sub(r"学分互认项目$", "", s).strip()
    s = re.sub(r"项目$", "", s).strip()
    return strip_tail_punct(s)

def extract_joint_school_keywords(groups, text):
    schools = []

    for g in groups:
        gg = clean_school_name(normalize_keyword_token(g))

        m = JOINT_GROUP_RE.match(clean_text(g))
        if m:
            raw = clean_school_name(m.group(1))
            raw = re.split(r"(葡语专业|法语专业|专业)", raw)[0].strip()
            if raw and ("大学" in raw or "学院" in raw or "医院" in raw):
                schools.append(raw)

        m2 = SENDPEI_GROUP_RE.match(gg)
        if m2:
            raw = clean_school_name(m2.group(1))
            if raw:
                schools.append(raw)

        for inst in INST_RE.findall(gg):
            inst = clean_school_name(inst)
            if inst and not is_garbage_text(inst):
                schools.append(inst)

        if "办学地点" in g:
            for m3 in ACADEMIC_STAGE_SCHOOL_RE.finditer(g):
                sch = clean_school_name(m3.group(1))
                if sch and ("大学" in sch or "学院" in sch or "职业技术学院" in sch or "专业进修学院" in sch):
                    schools.append(sch)

    s = text
    if "国际交流" in s:
        s = s.split("国际交流")[0]

    for pat in SCHOOL_PATTERNS:
        for m in pat.finditer(s):
            chunk = clean_school_name(m.group(1))
            school_matches = SCHOOL_MATCH_RE.findall(chunk)
            if school_matches:
                for sm in school_matches:
                    sm = clean_school_name(sm)
                    if sm:
                        schools.append(sm)
            else:
                if chunk and not is_garbage_text(chunk):
                    schools.append(chunk)

    for m in re.finditer(r"与([^，；;()]+?(?:大学|学院|医院|专业进修学院))(?:“?\d\+\d”?|“?3\+1”?|“?2\+2”?|“?5\+X”?|“?5\+3”?)?(?:联合培养|学分互认|中外合作办学|合作办学|合作)", s):
        schools.append(clean_school_name(m.group(1)))

    out, seen = [], set()
    for sch in schools:
        sch = clean_school_name(sch)
        if not sch:
            continue
        if sch.startswith("原") or sch.startswith("由"):
            continue
        if sch in CITY_BLACKLIST:
            continue
        if SCHOOL_SUFFIX_CAMPUS_RE.fullmatch(sch):
            continue
        if sch and sch not in seen:
            seen.add(sch)
            out.append(sch)
    return out

# ========= 去重与过滤 =========

def dedup_keywords(items):
    seen = set()
    out = []
    for item in items:
        key = normalize_keyword_token(item) if "(" not in str(item) else clean_text(item)
        key = normalize_special_label(key)
        if not key or key in seen:
            continue
        seen.add(key)
        out.append(item)
    return out

def is_same_as_direction(keyword, direction):
    k = normalize_keyword_token(keyword)
    d = normalize_keyword_token(direction)
    if not k or not d:
        return False
    return k == d or k == d + "专业" or k == d + "类" or k == d + "方向"

def filter_keywords_list(items, direction):
    out = []
    seen = set()

    for k in items:
        raw_k = normalize_special_label(clean_text(k))
        k_norm = normalize_keyword_token(raw_k) if "(" not in raw_k else raw_k

        if not k_norm:
            continue

        # 裸 5+3 / 5+X 不保留
        if re.fullmatch(r"5\+[3Xx]", k_norm):
            continue

        if "(" not in raw_k and is_same_as_direction(k_norm, direction):
            continue
        if k_norm in EXCLUDE_KEYWORDS_EXACT and k_norm not in ALLOWED_SPECIAL_LABELS:
            continue
        if k_norm == "项目":
            continue
        if "校区" in k_norm or "办学地点" in k_norm:
            continue
        if BODY_CONDITION_RE.search(k_norm):
            continue
        if SCHOOL_SUFFIX_CAMPUS_RE.fullmatch(k_norm):
            continue
        if YEAR_RE.fullmatch(k_norm):
            pass
        elif is_garbage_text(k_norm):
            continue
        if "，" in k_norm or "," in k_norm:
            continue
        if k_norm in CITY_BLACKLIST:
            continue
        if "可选拔进入" in k_norm or "可进入" in k_norm:
            continue

        allow = False
        if ("大学" in k_norm or "学院" in k_norm or "医院" in k_norm or "公司" in k_norm or "集团" in k_norm or "专业进修学院" in k_norm) and len(k_norm) <= 60:
            allow = True
        if FULLMATCH_REGION_RE.fullmatch(k_norm):
            allow = True
        if k_norm in {"男生", "女生"}:
            allow = True
        if YEAR_RE.fullmatch(k_norm):
            allow = True
        if re.fullmatch(r"5\+[3Xx]一体化", k_norm):
            allow = True
        if k_norm in ALLOWED_SPECIAL_LABELS or any(x in k_norm for x in SPECIAL_LABEL_INCLUDE_TOKENS):
            allow = True
        if k_norm.endswith(("类", "班", "计划", "基地", "书院", "微专业")) and not looks_like_sentence(k_norm):
            allow = True
        if "(" in raw_k and ")" in raw_k and not is_garbage_text(raw_k):
            allow = True
        if is_major_item(k_norm):
            allow = True

        if not allow:
            continue

        if k_norm not in seen:
            seen.add(k_norm)
            out.append(raw_k)

    return out

# ========= 统一 match_word 组装 =========

def _match_word_key(item):
    """match_word 去重 key：括号组合保留整体，其余走通用归一化。"""
    item_clean = normalize_special_label(clean_text(item))
    if not item_clean:
        return ""
    if "(" in item_clean and ")" in item_clean:
        return item_clean
    return normalize_special_label(normalize_keyword_token(item_clean))

def strip_match_word_prefixes(word):
    """
    去掉 match_word 候选词开头的无业务区分前缀。
    例如：
    培养计算机类 -> 计算机类
    只招仙居县 -> 仙居县
    只招收嘉兴市 -> 嘉兴市
    """
    s = clean_text(word).strip()
    if not s:
        return ""

    changed = True
    while changed:
        changed = False
        for prefix in MATCH_WORD_REMOVE_PREFIXES:
            if s.startswith(prefix) and len(s) > len(prefix):
                s = s[len(prefix):].strip()
                s = strip_tail_punct(s)
                changed = True
                break

    return s

def strip_match_word_suffixes(word):
    """
    去掉 match_word 候选词结尾的无业务区分后缀。
    例如：
    乳业方向 -> 乳业
    数字媒体技术方向 -> 数字媒体技术
    海军水兵方向 -> 海军水兵
    """
    s = clean_text(word).strip()
    if not s:
        return ""

    changed = True
    while changed:
        changed = False

        for suffix in MATCH_WORD_REMOVE_SUFFIXES:
            if s.endswith(suffix) and len(s) > len(suffix):
                s = s[:-len(suffix)].strip()
                s = strip_tail_punct(s)
                changed = True
                break

    return s

def normalize_directional_cultivation_item(word):
    """
    把最终候选词里的：
    为徐州市沛县定向培养 -> 徐州市沛县
    为南京市浦口区定向培养 -> 南京市浦口区
    """
    s = clean_text(word).strip()
    if not s:
        return ""

    m = DIRECTIONAL_CULTIVATION_ITEM_RE.fullmatch(s)
    if not m:
        return s

    region = normalize_keyword_token(m.group("region"))
    region = strip_tail_punct(region)

    if not region:
        return s

    return region


def compose_match_word_from_items(items):
    out = []
    seen = set()

    for item in items:
        item_clean = normalize_special_label(clean_text(item))

        # 去掉开头的 培养 / 只招 / 只招收 / 仅招 / 限招
        item_clean = strip_match_word_prefixes(item_clean)

        # 把 为xxx定向培养 清洗成 xxx
        item_clean = normalize_directional_cultivation_item(item_clean)

        item_clean = strip_match_word_suffixes(item_clean)

        if not item_clean:
            continue

        if item_clean in EXCLUDE_KEYWORDS_EXACT:
            continue

        key = _match_word_key(item_clean)
        if not key:
            continue

        if key in seen:
            continue

        seen.add(key)
        out.append(item_clean)

    return MATCH_WORD_SEPARATOR.join(out)


def major_label_needs_teacher_training_match_word(value) -> bool:
    """专业标签包含公费师范/优师时，match_word 需要补充“师范类”。"""
    text = clean_text(value)
    return bool(text and any(keyword in text for keyword in TEACHER_TRAINING_LABEL_KEYWORDS))


def append_match_word_item(match_word, item) -> str:
    """追加一个 match_word 词条，并避免重复。"""
    base = clean_text(match_word)
    item = clean_text(item)
    if not item:
        return base

    parts = [clean_text(part) for part in re.split(r"[;；,，、]+", base) if clean_text(part)]
    if item in parts:
        return base
    if not base:
        return item
    return f"{base}{MATCH_WORD_SEPARATOR}{item}"


def enrich_match_word_by_major_label(match_word, major_label) -> str:
    """根据专业标签补充 match_word。"""
    if major_label_needs_teacher_training_match_word(major_label):
        return append_match_word_item(match_word, TEACHER_TRAINING_MATCH_WORD)
    return clean_text(match_word)


def delete_columns_by_headers(ws, header_names):
    """按表头删除列；从右往左删，避免列号变化。"""
    targets = set(header_names or [])
    if not targets:
        return

    cols = []
    for idx, cell in enumerate(ws[1], start=1):
        if cell.value in targets:
            cols.append(idx)

    for col_idx in sorted(cols, reverse=True):
        ws.delete_cols(col_idx, 1)

# ========= 主处理 =========

@lru_cache(maxsize=100000)
def _process_text_cached(text):
    text = clean_text(text)
    raw_groups = top_level_groups(text)
    groups = flatten_groups(raw_groups)

    # 下面所有提取结果只作为 match_word 候选词，不再区分“专业方向”和“关键词”。
    match_items = []

    # 原“方向”提取器现在只提供一个候选词，后续不再作为单独字段、也不再用于压制其他词。
    direction_candidate = clean_direction(extract_direction(groups, text))
    if direction_candidate:
        match_items.append(direction_candidate)

    majors = extract_structured_majors(groups, direction="")
    majors.extend(extract_inline_major_list_keywords(groups, text, direction=""))
    majors.extend(extract_plain_text_majors(text, direction=""))

    specials = []
    specials.extend(extract_military_branch_keywords(groups, text))
    specials.extend(extract_hukou_match_word_keywords(text))
    specials.extend(extract_directional_cultivation_region_keywords(text))
    specials.extend(extract_source_enroll_region_keywords(text))
    specials.extend(extract_standalone_region_group_keywords(groups))
    specials.extend(extract_mianxiang_in_out_keywords(text))
    specials.extend(extract_oriented_employment_keywords(groups, text))
    specials.extend(extract_leading_special_label(text))
    specials.extend(extract_outside_semicolon_special_labels(text))
    specials.extend(extract_53_integrated_keywords(groups, text))
    specials.extend(extract_special_keywords(groups, text))
    specials.extend(extract_type_like_keyword_from_first_group(groups))

    cities = extract_target_locations(groups, text)
    schools = extract_joint_school_keywords(groups, text)
    genders = extract_gender(text)

    inline_major_items = extract_inline_parenthetical_major_items(text)
    if inline_major_items:
        majors.extend(inline_major_items)

    inline_outer_set = set()
    for item in inline_major_items:
        m = re.match(r"^(.+?)\((.+)\)$", clean_text(item))
        if m:
            inline_outer_set.add(normalize_keyword_token(m.group(1)))

    if inline_outer_set:
        new_majors = []
        for m in majors:
            if "(" in str(m):
                new_majors.append(m)
            else:
                nm = normalize_keyword_token(m)
                if nm not in inline_outer_set:
                    new_majors.append(m)
        majors = new_majors

    merged_specials = []
    for s in specials:
        s_clean = normalize_special_label(clean_text(s))
        if re.fullmatch(r"5\+[3Xx]", s_clean):
            continue
        merged_specials.append(s_clean)
    specials = merged_specials

    # 不再传入 direction 做排除，所有来源平级进入 match_word 候选池。
    specials = filter_keywords_list(dedup_keywords(specials), direction="")
    cities = filter_keywords_list(dedup_keywords(cities), direction="")
    majors = filter_keywords_list(dedup_keywords(majors), direction="")
    schools = filter_keywords_list(dedup_keywords(schools), direction="")
    genders = filter_keywords_list(dedup_keywords(genders), direction="")

    # 统一合并，不再保留“方向优先 / 关键词分组”的逻辑。
    match_items.extend(specials)
    match_items.extend(cities)
    match_items.extend(majors)
    match_items.extend(schools)
    match_items.extend(genders)

    return compose_match_word_from_items(match_items)

def process_text(text):
    return _process_text_cached(clean_text(text))

# ========= Excel 处理 =========

def process_file(filepath):
    print(f"处理: {filepath}")
    wb = load_workbook(filepath)
    ws = wb.active

    if DELETE_OLD_OUTPUT_COLUMNS:
        delete_columns_by_headers(ws, OLD_OUTPUT_COLUMNS_TO_DELETE)

    header_values = [cell.value for cell in ws[1]]
    header_map = {value: idx + 1 for idx, value in enumerate(header_values) if value is not None}

    if COLUMN_NAME not in header_map:
        print(f"❌ 未找到列: {COLUMN_NAME}")
        return

    src_col = header_map[COLUMN_NAME]
    major_label_col = header_map.get(MAJOR_LABEL_COLUMN_NAME)

    match_word_col = header_map.get(MATCH_WORD_COLUMN)
    if match_word_col is None:
        match_word_col = len(header_values) + 1
        ws.cell(row=1, column=match_word_col, value=MATCH_WORD_COLUMN)
        header_values.append(MATCH_WORD_COLUMN)

    cell = ws.cell
    proc = process_text
    max_row = ws.max_row

    for row_idx in range(2, max_row + 1):
        text = cell(row=row_idx, column=src_col).value
        major_label = cell(row=row_idx, column=major_label_col).value if major_label_col else ""
        match_word = enrich_match_word_by_major_label(proc(text), major_label)
        cell(row=row_idx, column=match_word_col, value=match_word)

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    filename = os.path.basename(filepath)
    base, ext = os.path.splitext(filename)
    outpath = os.path.join(OUTPUT_DIR, base + OUTPUT_SUFFIX + ext)
    wb.save(outpath)
    print(f"✅ 输出: {outpath}")

def main():
    if os.path.isfile(INPUT_PATH):
        process_file(INPUT_PATH)
    elif os.path.isdir(INPUT_PATH):
        for name in os.listdir(INPUT_PATH):
            if name.lower().endswith(".xlsx"):
                process_file(os.path.join(INPUT_PATH, name))
    else:
        print("❌ 输入路径不存在")

if __name__ == "__main__":
    main()
