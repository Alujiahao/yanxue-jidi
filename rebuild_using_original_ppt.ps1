$ErrorActionPreference = "Stop"

$src = "C:\Users\13071\Desktop\研学基地\研学教育基地建设方案.pptx"
$out = "C:\Users\13071\Desktop\研学基地\研学教育基地建设方案_按PDF框架逻辑重排_保留原PPT模板配图.pptx"

function Add-TitleText($slide, $title, $subtitle) {
  $box = $slide.Shapes.AddTextbox(1, 70, 120, 640, 60)
  $box.TextFrame.TextRange.Text = $title
  $box.TextFrame.TextRange.Font.Name = "Microsoft YaHei"
  $box.TextFrame.TextRange.Font.Size = 30
  $box.TextFrame.TextRange.Font.Bold = -1
  $box.TextFrame.TextRange.Font.Color.RGB = 16777215
  $sub = $slide.Shapes.AddTextbox(1, 72, 190, 760, 40)
  $sub.TextFrame.TextRange.Text = $subtitle
  $sub.TextFrame.TextRange.Font.Name = "Microsoft YaHei"
  $sub.TextFrame.TextRange.Font.Size = 14
  $sub.TextFrame.TextRange.Font.Color.RGB = 14540253
}

function Clear-Text($slide) {
  for ($i = $slide.Shapes.Count; $i -ge 1; $i--) {
    $shape = $slide.Shapes.Item($i)
    try {
      if ($shape.HasTextFrame -and $shape.TextFrame.HasText) {
        $shape.TextFrame.TextRange.Text = ""
      }
    } catch {}
  }
}

function Replace-SlideText($slide, $title, $subtitle) {
  Clear-Text $slide
  Add-TitleText $slide $title $subtitle
}

function Set-Toc($slide) {
  Clear-Text $slide
  $title = $slide.Shapes.AddTextbox(1, 78, 72, 640, 48)
  $title.TextFrame.TextRange.Text = "目录"
  $title.TextFrame.TextRange.Font.Name = "Microsoft YaHei"
  $title.TextFrame.TextRange.Font.Size = 28
  $title.TextFrame.TextRange.Font.Bold = -1
  $title.TextFrame.TextRange.Font.Color.RGB = 16777215

  $items = @(
    @("01 项目综述", "政策指引 / 项目定位 / 设计逻辑 / 核心原则"),
    @("02 规划设计", "总体布局 / 功能分区 / 六大中心 / 智慧管理"),
    @("03 研学实践PBL", "课程原则 / 课程体系 / 科技劳动 / 人工智能"),
    @("04 运营分析", "实施计划 / 运营模式 / 收入测算 / 保障机制")
  )
  for ($i = 0; $i -lt $items.Count; $i++) {
    $y = 155 + $i * 70
    $num = $slide.Shapes.AddTextbox(1, 95, $y, 150, 26)
    $num.TextFrame.TextRange.Text = $items[$i][0]
    $num.TextFrame.TextRange.Font.Name = "Microsoft YaHei"
    $num.TextFrame.TextRange.Font.Size = 18
    $num.TextFrame.TextRange.Font.Bold = -1
    $num.TextFrame.TextRange.Font.Color.RGB = 10092543
    $desc = $slide.Shapes.AddTextbox(1, 260, $y + 4, 560, 24)
    $desc.TextFrame.TextRange.Text = $items[$i][1]
    $desc.TextFrame.TextRange.Font.Name = "Microsoft YaHei"
    $desc.TextFrame.TextRange.Font.Size = 13
    $desc.TextFrame.TextRange.Font.Color.RGB = 16777215
  }
}

Copy-Item -LiteralPath $src -Destination $out -Force
Set-ItemProperty -LiteralPath $out -Name IsReadOnly -Value $false

$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue
$pres = $ppt.Presentations.Open($out, $false, $false, $false)

# 使用原PPT全部页面，只按PDF逻辑重新排序。
# 原页：1封面，2目录，7/28/31/33为章节页；其余保持原内容、模板和配图。
$desired = @(
  1,2,7,3,4,5,6,
  28,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,24,25,26,27,
  31,29,30,
  33,32,34,35,36,37,38,39,40,41,42,43,44
)

$idByOriginal = @{}
for ($i = 1; $i -le $pres.Slides.Count; $i++) {
  $idByOriginal[$i] = $pres.Slides.Item($i).SlideID
}

for ($target = 1; $target -le $desired.Count; $target++) {
  $wantedId = $idByOriginal[$desired[$target - 1]]
  for ($j = 1; $j -le $pres.Slides.Count; $j++) {
    if ($pres.Slides.Item($j).SlideID -eq $wantedId) {
      $pres.Slides.Item($j).MoveTo($target)
      break
    }
  }
}

# 更新目录与四个章节页，但保留这些页原始背景/形状风格。
Set-Toc $pres.Slides.Item(2)
Replace-SlideText $pres.Slides.Item(3) "01 项目综述" "政策指引 / 项目定位 / 设计逻辑 / 核心原则"
Replace-SlideText $pres.Slides.Item(8) "02 规划设计" "总体布局 / 功能分区 / 六大中心 / 智慧管理"
Replace-SlideText $pres.Slides.Item(29) "03 研学实践PBL" "课程编排原则 / 课程体系 / 科技劳动 / 人工智能"
Replace-SlideText $pres.Slides.Item(32) "04 运营分析" "实施计划 / 运营模式 / 多元化盈利 / 可持续运营"

$pres.SaveAs($out)
$count = $pres.Slides.Count
$pres.Close()
$ppt.Quit()
Write-Output "saved $count slides to $out"
