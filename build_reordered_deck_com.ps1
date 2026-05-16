$ErrorActionPreference = "Stop"
trap { Write-Output ("FAILED near generated page " + $script:page); throw }

$out = "C:\Users\13071\Desktop\研学基地\研学教育基地建设方案_按PDF框架重排设计.pptx"

function RGB($hex) {
  $hex = $hex.Replace("#", "")
  $r = [Convert]::ToInt32($hex.Substring(0,2),16)
  $g = [Convert]::ToInt32($hex.Substring(2,2),16)
  $b = [Convert]::ToInt32($hex.Substring(4,2),16)
  return $r + ($g * 256) + ($b * 65536)
}

$C = @{
  Ink="15202B"; Muted="64748B"; Line="D9E2EA"; Bg="F7FAFC"; Panel="FFFFFF";
  Teal="0C8F8B"; Orange="F59E0B"; Blue="2563EB"; Green="16A34A"; Red="DC2626";
  Slate="334155"; Dark="0B1220"; Teal2="DFF5F1"; Blue2="E7F0FF"; Orange2="FFF2CC";
}

$script:page = 1
$script:ppt = New-Object -ComObject PowerPoint.Application
$script:ppt.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue
$script:pres = $script:ppt.Presentations.Add()
$script:pres.PageSetup.SlideWidth = 960
$script:pres.PageSetup.SlideHeight = 540

function SlideBlank {
  return $script:pres.Slides.Add($script:pres.Slides.Count + 1, 12)
}

function ShapeRect($s, $x, $y, $w, $h, $fill, $line) {
  $sh = $s.Shapes.AddShape(1, $x, $y, $w, $h)
  $sh.Fill.ForeColor.RGB = RGB $fill
  $sh.Line.ForeColor.RGB = RGB $line
  $sh.Line.Weight = 0.6
  return $sh
}

function ShapeRound($s, $x, $y, $w, $h, $fill, $line) {
  $sh = $s.Shapes.AddShape(5, $x, $y, $w, $h)
  $sh.Fill.ForeColor.RGB = RGB $fill
  $sh.Line.ForeColor.RGB = RGB $line
  $sh.Line.Weight = 0.8
  return $sh
}

function TextBox($s, $text, $x, $y, $w, $h, $size, $color, $bold=$false, $align=1) {
  $tb = $s.Shapes.AddTextbox(1, $x, $y, $w, $h)
  $tb.TextFrame.MarginLeft = 0
  $tb.TextFrame.MarginRight = 0
  $tb.TextFrame.MarginTop = 0
  $tb.TextFrame.MarginBottom = 0
  $tb.TextFrame.WordWrap = -1
  $tr = $tb.TextFrame.TextRange
  $tr.Text = $text
  $tr.Font.Name = "Microsoft YaHei"
  $tr.Font.Size = $size
  $tr.Font.Color.RGB = RGB $color
  if ($bold) { $tr.Font.Bold = -1 }
  $tr.ParagraphFormat.Alignment = $align
  return $tb
}

function Footer($s) {
  TextBox $s ("{0:D2}" -f $script:page) 895 505 35 14 7 $C.Muted $false 3 | Out-Null
  $line = $s.Shapes.AddLine(770, 512, 880, 512)
  $line.Line.ForeColor.RGB = RGB $C.Line
  $line.Line.Weight = 0.75
  $script:page += 1
}

function Base($s, $section) {
  ShapeRect $s 0 0 960 540 $C.Bg $C.Bg | Out-Null
  ShapeRect $s 0 0 12 540 $C.Teal $C.Teal | Out-Null
  TextBox $s $section 34 16 230 16 7 $C.Teal $true | Out-Null
}

function Title($s, $title, $subtitle="") {
  TextBox $s $title 36 38 690 34 20 $C.Ink $true | Out-Null
  if ($subtitle.Length -gt 0) { TextBox $s $subtitle 37 76 790 20 9 $C.Muted | Out-Null }
}

function Card($s, $x, $y, $w, $h, $head, $body, $accent) {
  ShapeRound $s $x $y $w $h $C.Panel $C.Line | Out-Null
  ShapeRect $s $x $y 6 $h $accent $accent | Out-Null
  TextBox $s $head ($x+16) ($y+13) ($w-26) 18 11 $C.Ink $true | Out-Null
  TextBox $s $body ($x+16) ($y+44) ($w-28) ($h-52) 8 $C.Slate | Out-Null
}

function Metric($s, $x, $y, $w, $label, $value, $note, $color) {
  ShapeRound $s $x $y $w 82 $C.Panel $C.Line | Out-Null
  TextBox $s $label ($x+12) ($y+11) ($w-24) 14 8 $C.Muted $true | Out-Null
  TextBox $s $value ($x+12) ($y+31) ($w-24) 24 17 $color $true | Out-Null
  TextBox $s $note ($x+12) ($y+61) ($w-24) 14 7 $C.Muted | Out-Null
}

function BulletList($s, $items, $x, $y, $w, $h, $size=10) {
  $text = ($items | ForEach-Object { "• " + $_ }) -join "`r"
  TextBox $s $text $x $y $w $h $size $C.Ink | Out-Null
}

function SectionSlide($num, $cn, $en, $items) {
  $s = SlideBlank
  ShapeRect $s 0 0 960 540 $C.Dark $C.Dark | Out-Null
  ShapeRect $s 0 0 960 12 $C.Orange $C.Orange | Out-Null
  TextBox $s $num 56 138 105 55 38 $C.Orange $true | Out-Null
  TextBox $s $cn 150 150 360 40 24 "FFFFFF" $true | Out-Null
  TextBox $s $en 152 194 420 18 8 "B7C7D8" | Out-Null
  for ($i=0; $i -lt $items.Count; $i++) {
    TextBox $s $items[$i] (150+$i*175) 305 125 24 12 "FFFFFF" $true 2 | Out-Null
    $ln = $s.Shapes.AddLine((170+$i*175), 350, (250+$i*175), 350)
    $ln.Line.ForeColor.RGB = RGB $(if ($i % 2 -eq 0) { $C.Orange } else { $C.Teal })
    $ln.Line.Weight = 2
  }
  Footer $s
}

function ContentSlide($section, $t, $sub, $cards) {
  $s = SlideBlank; Base $s $section; Title $s $t $sub
  $i = 0
  foreach ($cardItem in $cards) {
    $x = 55 + (($i % 3) * 290)
    $y = 125 + ([math]::Floor($i / 3) * 154)
    $w = if ($cards.Count -eq 4) { 390 } else { 250 }
    if ($cards.Count -eq 4) { $x = 65 + (($i % 2) * 430); $y = 128 + ([math]::Floor($i / 2) * 165) }
    $head = $cardItem[0]
    $body = $cardItem[1]
    $accent = $cardItem[2]
    Card $s $x $y $w 112 $head $body $accent
    $i += 1
  }
  Footer $s
}

# 01 Cover
$s = SlideBlank
ShapeRect $s 0 0 960 540 $C.Dark $C.Dark | Out-Null
ShapeRect $s 48 52 10 428 $C.Orange $C.Orange | Out-Null
TextBox $s "齐齐哈尔市" 80 78 280 24 14 "DDE7F3" $true | Out-Null
TextBox $s "人工智能+科技教育`r综合实训研学基地项目方案" 80 120 590 100 28 "FFFFFF" $true | Out-Null
TextBox $s "按PDF项目框架重排设计版 | Project Plan Reorganized" 82 226 460 20 9 "9DB4CA" | Out-Null
$coverTags = @("政策指引","规划设计","研学实践PBL","运营分析")
for ($i=0; $i -lt $coverTags.Count; $i++) {
  $tagFill = if ($i % 2 -eq 0) { "193228" } else { "123244" }
  $tagLine = if ($i % 2 -eq 0) { $C.Orange } else { $C.Teal }
  ShapeRound $s (82+$i*155) 410 120 32 $tagFill $tagLine | Out-Null
  TextBox $s $coverTags[$i] (82+$i*155) 419 120 12 8 "FFFFFF" $true 2 | Out-Null
}
Footer $s

# 02 Framework
$s = SlideBlank; Base $s "FRAMEWORK"; Title $s "目录重排：以PDF为主框架，PPT为内容来源" "将原PPT的政策、空间、课程、运营内容，重排至PDF的四大章节与项目逻辑。"
$fw = @(
  @("01 项目综述","关于我们 / 政策指引 / 市场需求 / 问题聚焦 / 项目定位 / 总体规划 / 实施意义 / 投建营模式",$C.Teal),
  @("02 规划设计","项目选址 / 建设内容 / 展示大纲 / 空间设想 / 核心展项 / 场地设计",$C.Blue),
  @("03 研学实践PBL","人工智能PBL / 基础科学PBL / XR课程资源 / 评价体系 / 智慧运营",$C.Green),
  @("04 运营分析","主营业务 / 营收测算 / 成本分析 / 财务指标 / 实施周期 / 可持续运营",$C.Orange)
)
for ($i=0; $i -lt 4; $i++) { Card $s (55+$i*220) 130 185 230 $fw[$i][0] $fw[$i][1] $fw[$i][2] }
TextBox $s "设计处理：删繁就简、补齐备注图中的新增内容，将展示型材料转为《项目论证 + 建设方案 + 课程服务 + 经营测算》的汇报结构。" 78 405 810 34 11 $C.Ink $true 2 | Out-Null
Footer $s

SectionSlide "01" "项目综述" "PROJECT OVERVIEW" @("关于我们","政策指引","市场需求","项目定位")

ContentSlide "01 PROJECT OVERVIEW" "项目基础：央企资源 + 高校平台 + 地方场景" "承接PDF《关于我们》与原PPT《顶层设计》，先交代合作基础，再进入地方需求。" @(
  @("中国教学仪器设备有限公司","教育部所属教学科研仪器设备综合性企业，具备教育装备、软件与整体解决方案经验。",$C.Teal),
  @("北京师范大学科技集团","依托北师大重点学科、创新人才与科技成果转化能力，支撑课程研发、师资培育与区域应用。",$C.Blue),
  @("齐齐哈尔市教育应用场景","以人工智能+科技教育综合实训基地为载体，服务中小学科技教育、研学实践、课后服务与文旅融合。",$C.Orange)
)

$s = SlideBlank; Base $s "01 POLICY"; Title $s "政策指引：科学教育、AI教育、劳动实践和研学资金同步加码" "按备注要求补入新政策文件，并把政策与基地建设任务直接挂钩。"
$pol = @(
  @("2021","《双减》意见","校外培训压减后，素质类、科技类、实践类教育需求进入学校和社会协同场景。"),
  @("2022","义务教育劳动课程标准","劳动课程独立设置，要求日常生活劳动、生产劳动、服务性劳动系统落地。"),
  @("2023","加强中小学科学教育意见","以《走出去》方式连接学校主阵地与社会大课堂，补齐课程、师资、场馆。"),
  @("2024","加强中小学人工智能教育通知","推动人工智能启蒙、体验、项目式学习和区域资源体系建设。"),
  @("2025","中小学科技教育工作指南","强调项目式STEAM活动、实践创新能力和科技教育过程评价。"),
  @("持续","中央专项彩票公益金","研学实践基地支持资金不超过150万元/个/年，形成政策资金申报抓手。")
)
for ($i=0; $i -lt $pol.Count; $i++) {
  $y = 118 + $i*52
  ShapeRect $s 62 ($y+5) 8 8 $(if ($i % 2 -eq 0) {$C.Orange} else {$C.Teal}) $(if ($i % 2 -eq 0) {$C.Orange} else {$C.Teal}) | Out-Null
  TextBox $s $pol[$i][0] 88 $y 55 16 8 $C.Teal $true | Out-Null
  TextBox $s $pol[$i][1] 150 $y 170 16 10 $C.Ink $true | Out-Null
  TextBox $s $pol[$i][2] 330 $y 550 22 8 $C.Slate | Out-Null
}
Footer $s

$s = SlideBlank; Base $s "01 DEMAND"; Title $s "市场需求：主城区刚需、县域扩容、课后服务与素质培训共同放大" "PDF中的市场测算与原PPT运营口径统一为三类需求来源。"
Metric $s 55 120 150 "主城区中小学生" "约10万人" "基地常态化服务核心客群" $C.Teal
Metric $s 225 120 150 "县域累计学生" "约30万人" "形成区域扩容空间" $C.Blue
Metric $s 395 120 150 "研学市场空间" "约1.39亿/年" "主城+县域合并估算" $C.Orange
Metric $s 565 120 150 "素质培训空间" "约3.25亿/年" "AI编程、体育、艺术等" $C.Green
Metric $s 735 120 145 "课后服务" "约1.4亿/年" "科技教育场景" $C.Red
BulletList $s @("教育资源不均衡：设备更新、均衡验收与数字化基础能力存在缺口。","课后服务单一：内容与实际需求脱节，师资与场地供给不足。","科技教育基础薄：课程资源、保障机制和实践指导不足。","存量资产待盘活：通过存量资产+项目公司+市场运营解决资金与转型问题。") 75 250 800 150 10
Footer $s

ContentSlide "01 POSITIONING" "项目定位：人工智能+科技教育综合实训基地" "目标是形成省内领先、具备国际视野、面向未来的综合教育新场景。" @(
  @("建设目标","构建系统化、特色化综合实践课程体系；打造区域领先AI科技创新与劳动实践基地。",$C.Teal),
  @("建设原则","五育并举、前沿科技、系统课程、学段衔接、协同育人、开放共享。",$C.Blue),
  @("基地特色","AI与科技创新、劳动与技能实践、国防与团队协作、分层课程体系。",$C.Orange)
)

ContentSlide "01 MODEL" "投建营一体化：以存量资产改造撬动教育服务与城市新业态" "整合地方国企、项目投资公司、运营公司与教育生态企业，形成建设和运营闭环。" @(
  @("地方国企/平台公司","提供资产与政策保障，支持存量资产盘活和项目落地。",$C.Teal),
  @("项目投资公司","负责投资建设、融资安排、设备与系统集成。",$C.Blue),
  @("项目运营公司","负责课程、师资、招生、服务、评价和日常运营。",$C.Orange),
  @("学校/家庭/主管部门","形成稳定需求、过程反馈、监管数据和质量评价闭环。",$C.Green)
)

SectionSlide "02" "规划设计" "PLANNING & DESIGN" @("项目选址","建设内容","展示大纲","核心展项")

$s = SlideBlank; Base $s "02 SITE"; Title $s "项目选址与建设规模：盘活既有场地，快速形成示范标杆" "以齐齐哈尔市职业教育中心现有基础设施为改造对象，不涉及新增土地指标。"
Card $s 60 125 250 120 "选址" "黑龙江省齐齐哈尔市龙沙区文化大街40号，齐齐哈尔市职业教育中心。" $C.Teal
Metric $s 345 130 150 "拟改建面积" "16000㎡" "不新增土地指标" $C.Blue
Metric $s 525 130 150 "总体投资" "1.5亿元" "改建+设备+系统" $C.Orange
Metric $s 705 130 150 "目标定位" "全国标杆" "AI+科技教育示范" $C.Green
BulletList $s @("建设周期具体化：建议6个月完成一期改造、设备进场、课程筹备与试运营准备。","空间组织从单一展陈转为《体验中心+实践中心+互联网学校+智慧体育+低空产业》的复合载体。","既服务本地中小学常态化科技教育，也承接研学、赛事、教师培训、亲子营等多元场景。") 85 300 780 100 10
Footer $s

$s = SlideBlank; Base $s "02 CONSTRUCTION"; Title $s "建设内容：五类中心构成《研学+实训+平台+体育+低空》组合" "将PDF建设内容与原PPT空间载体合并，突出可落地面积与功能。"
$centers = @(
  @("人工智能+科技研学体验中心","8000㎡","航空航天、自然科学、新兴产业、人工智能等主题体验区"),
  @("人工智能+科技教育实践中心","4000㎡","30间实践教室、教学具、师资与STEAM项目式活动"),
  @("人工智能+互联网学校","2000㎡","直播平台、教师教研、课程资源共享与远程培训"),
  @("人工智能+智慧体育中心","2000㎡","AI视觉运动算法、体测、教学、锻炼与评价闭环"),
  @("人工智能+低空产业科技中心","4000㎡","低空、研学、文旅、体验四大场景与无人机飞手训练")
)
for ($i=0; $i -lt $centers.Count; $i++) {
  $y=120+$i*55
  $centerName = $centers[$i][0]
  $centerArea = $centers[$i][1]
  $centerDesc = $centers[$i][2]
  ShapeRound $s 60 $y 830 42 $C.Panel $C.Line | Out-Null
  TextBox $s $centerName 78 ($y+10) 220 14 9 $C.Ink $true | Out-Null
  TextBox $s $centerArea 315 ($y+10) 70 14 9 $C.Teal $true 2 | Out-Null
  TextBox $s $centerDesc 405 ($y+10) 455 14 8 $C.Slate | Out-Null
}
TextBox $s "补充调整：室内新增AI体育类空间；新兴产业主题扩展为新材料、新制造、新能源、新国防与无人机低空经济。" 78 430 810 22 10 $C.Ink $true 2 | Out-Null
Footer $s

ContentSlide "02 MASTERPLAN" "总体布局：一核四基三区六中心" "用原PPT总体布局支撑PDF规划设计章节，明确功能分区。" @(
  @("一核","研学教育基地与智慧管理中心，统筹课程、空间、数据和运营。",$C.Teal),
  @("四基","教师培育、培优提创、国民科普、综合实践服务。",$C.Blue),
  @("三区","教学实践区、生活配套区、户外拓展区。",$C.Green),
  @("六中心","AI教育、科学探索、劳动教育、国防教育、文化传承、研学服务。",$C.Orange)
)

ContentSlide "02 THEMES" "展示大纲：四大主题承接体验中心内容" "根据PDF展示大纲，并按备注将部分《展厅型内容》转向课程与互动体验。" @(
  @("乾坤天行｜航空航天","问天五千年、北斗之路、星联万物、月宫探秘、火星移民。",$C.Orange),
  @("格物致知｜自然科学","数学之趣、光影之绚、电磁之奥、动力之源、科学之魅。",$C.Blue),
  @("日新月异｜新兴产业","新能源、新材料、新信息技术、新制造、低空经济、新国防。",$C.Green),
  @("长风破浪｜人工智能","具身智能、大模型、AI+体育、AI+科技、AI+安全、AI+职业发展。",$C.Teal)
)

ContentSlide "02 CORE DISPLAY" "核心展项：从《看展》升级为《沉浸体验+动手探究》" "航空航天、自然科学、新兴产业与人工智能展项统一纳入教学任务链。" @(
  @("航空航天","火箭森林、天和号核心舱、北斗之路、月宫探秘、火星移民。",$C.Orange),
  @("自然科学","数学、光影、电磁、动力、生命与地球宇宙，服务观察、实验、建模。",$C.Blue),
  @("新兴产业","新能源、新材料、新制造、智慧农业、低空经济、新国防。",$C.Green),
  @("人工智能","机器人、大模型、AI体育、AI安全/司法、AI心理、职业发展。",$C.Teal)
)

SectionSlide "03" "研学实践PBL" "STUDY TOUR & PBL" @("场地设计","人工智能PBL","基础科学PBL","XR资源")

ContentSlide "03 SITE DESIGN" "场地设计：从主题教室到综合实践场景" "把原PPT空间图片页转化为可汇报的功能清单。" @(
  @("AI教育中心","启智发明家、虚拟现实、人工智能教学、无人机、3D打印、少儿工程学院。",$C.Teal),
  @("科学探索中心","宇宙空间、八大行星称重、VR太空、航天工程、基础科学实验。",$C.Blue),
  @("劳动教育中心","标准种植、水培种植、烘焙、养殖、烹饪、茶艺与室外农事。",$C.Green),
  @("国防与户外拓展","射艺、攀岩、真人CS、队列训练、无人机飞手训练、低空安全。",$C.Orange),
  @("生活与办公配套","住宿、餐厅、创意办公、图书休闲、后勤保障。",$C.Slate)
)

ContentSlide "03 CURRICULUM" "课程编排原则：政策对标、学生主体、实践生成、科学评价" "对齐《综合实践活动课程指导纲要》和中小学科技教育政策要求。" @(
  @("遵循指导纲要","课程内容、目标和实施方式贴合国家课程精神。",$C.Teal),
  @("学生主体性","通过项目式学习、合作学习提升自主学习能力。",$C.Blue),
  @("主动实践","在做中学、学中做，鼓励开放生成与知识迁移。",$C.Orange),
  @("因材施教","按小学、初中、高中设计分层递进内容。",$C.Green),
  @("科学评价体系","过程性评价+结果评价，关注态度、能力、协作与成果。",$C.Red)
)

ContentSlide "03 AI PBL" "人工智能PBL：从启蒙体验到竞赛拔尖" "将PDF人工智能课程体系与原PPT AI中心内容合并为四级课程路径。" @(
  @("普及","AI生活应用、人类智能与人工智能、传感器认知。",$C.Teal),
  @("兴趣","机器人、无人机、虚拟现实、智能家居、智慧校园项目。",$C.Blue),
  @("提高","Python编程、机器学习、路径规划、AI视觉、语音识别。",$C.Orange),
  @("竞赛","WRC、优创未来、智造未来、白名单赛事衔接。",$C.Green)
)

ContentSlide "03 SCIENCE PBL" "基础科学PBL：现象、实验、工程与伦理递进" "将基础科学课程按学段和能力要求重排，便于学校排课与评价。" @(
  @("小学低中段","生命认知启蒙、自然现象观察、地球与宇宙；使用全息动态场景与3D生物模型。",$C.Teal),
  @("小学高段-初中","实验技能规范、物理化学原理、地球与生命系统；使用显微、电路、生态模型。",$C.Blue),
  @("高中阶段","量子与微观世界、材料合成、工程实践与伦理决策；衔接科学探究与社会责任。",$C.Orange),
  @("XR扩展","安全教育、德育、STEAM编程、虚拟实验；覆盖20类安全主题和L1-L9项目式编程。",$C.Green)
)

ContentSlide "03 SMART PLATFORM" "智慧运营与评价：把学习过程转化为可追踪、可反馈、可决策的数据" "原PPT智慧管理系统与备注图评价要求合并。" @(
  @("学生","课程参与、任务成果、能力表现、竞赛路径，形成综合素质档案。",$C.Teal),
  @("家长","活动通知、过程照片、评价报告、成长建议，实现过程性结果推送。",$C.Blue),
  @("学校","排期申请、车辆定位、班级评价、课程反馈，提升组织效率。",$C.Orange),
  @("主管与运营","客流、展项完好率、课程消耗、区域参与数据，支撑监管与决策。",$C.Green)
)

SectionSlide "04" "运营分析" "OPERATION & FINANCE" @("主营业务","营收测算","成本分析","财务指标")

ContentSlide "04 BUSINESS" "主营业务：以研学实训为基本盘，叠加平台、培训与衍生业务" "按PDF运营分析章节重新组织原PPT多元盈利模式。" @(
  @("人工智能+科技研学","保障主城区与县域学生基地实践，形成稳定基础客流。",$C.Teal),
  @("人工智能+科技实训","项目式STEAM、AI实验室、无人机、机器人、科学实验。",$C.Blue),
  @("人工智能+互联网学校","直播教研、教师培训、课程资源共享、线上会员服务。",$C.Orange),
  @("其他衍生业务","亲子营、冬夏令营、场地租赁、教具包、文创、政府项目资金。",$C.Green)
)

$s = SlideBlank; Base $s "04 REVENUE"; Title $s "营收测算：核心业务强支撑，多元业务做补充" "结合PDF财务口径与原PPT经营模型，呈现可持续收入结构。"
Metric $s 60 125 160 "核心业务年收入" "12700万" "一日研学、多日营、亲子营、冬夏令营" $C.Teal
Metric $s 240 125 160 "延伸教育服务" "4250万" "教师培训、课后服务、科普活动" $C.Blue
Metric $s 420 125 160 "产品与文创" "114万" "教具包、纪念品、出版教材" $C.Orange
Metric $s 600 125 160 "场地与租赁" "105万" "团建、会议、拍摄" $C.Green
Metric $s 780 125 110 "资助" "280万" "专项资金" $C.Red
BulletList $s @("PDF财务测算口径：运营期第2年起收入约8676万元/年，10年收入合计约8.34亿元。","PPT业务拓展口径：多元业务合计约1.76亿元/年，作为完整市场化经营上限情景。","建议汇报口径：以PDF审慎测算做财务底盘，以PPT多元业务说明增长空间。") 85 275 780 110 10
Footer $s

ContentSlide "04 INVESTMENT" "投资与成本：1.5亿元建设投入，运营成本以人力与直接服务为主" "把PDF投资测算、成本分析与原PPT利润预估统一为一页。" @(
  @("建设投入","15000万元：工程费用5000万、设备购置8000万、策划设计/系统集成等2000万。",$C.Orange),
  @("人员薪酬","约1035万元/年：教培老师、非学科老师、讲解员、管理支撑、运营与辅助人员。",$C.Blue),
  @("直接成本","约2141万元/年：交通、餐费、耗材、保险、销售招生等。",$C.Teal),
  @("运营维护","约432万元/年：场地维修、水电暖及日常杂费。",$C.Green)
)

ContentSlide "04 SCHEDULE" "实施计划：6个月改造建设 + 3个月试运营 + 常态化运营" "按备注要求将建设时间规划具体化，便于政府与学校排期。" @(
  @("第1月｜立项启动","资产交接、深化设计、招采清单、课程路线确认。",$C.Teal),
  @("第2-3月｜改造施工","主题教室、展项基础、住宿餐饮与后勤区域改造。",$C.Blue),
  @("第4月｜设备进场","AI、无人机、VR/XR、智慧体育、科学实验设备安装调试。",$C.Orange),
  @("第5-6月｜运营筹备","团队搭建、师资培训、课程研发、耗材筹备、系统上线。",$C.Green),
  @("第7-9月｜试运营","按50%负荷承接流量，收集评价数据并优化。",$C.Red),
  @("第10月起｜正式运营","满负荷承接，每周分批，滚动更新课程。",$C.Slate)
)

ContentSlide "04 SUSTAINABILITY" "可持续运营保障：课程、品牌、生态和客户关系四轮驱动" "从一次性建设转向长期经营。" @(
  @("课程持续更新","每学期更新20%课程内容，保持AI、科技、劳动与XR资源前沿性。",$C.Teal),
  @("品牌传播","打造基地IP，通过短视频、直播、教育展会、研学线路扩大影响力。",$C.Blue),
  @("合作网络","与高校、科协、文旅、出版社、企业共建课程、赛事和项目。",$C.Orange),
  @("CRM系统","建立学校、家庭、学生档案，精准推送服务并提升满意度。",$C.Green)
)

$s = SlideBlank
ShapeRect $s 0 0 960 540 $C.Dark $C.Dark | Out-Null
TextBox $s "汇报结束" 80 175 300 45 30 "FFFFFF" $true | Out-Null
TextBox $s "齐齐哈尔市人工智能+科技教育综合实训研学基地项目方案" 82 235 520 22 11 "B7C7D8" | Out-Null
TextBox $s "谢谢观看" 82 320 180 28 18 $C.Orange $true | Out-Null
Footer $s

if (Test-Path $out) { Remove-Item $out -Force }
$script:pres.SaveAs($out)
$count = $script:pres.Slides.Count
$script:pres.Close()
$script:ppt.Quit()
Write-Output "saved $count slides to $out"




