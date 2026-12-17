# 案例：大师球（双色球体 + 赤道环 + M 字标 + 按钮），9 个实体
# 覆盖：SLICE 沿 XY/YZ 两次剖切、AddTorus、AddCylinder + Rotate3D、PostCommand 全流程
# 关键：全程用 PostCommand + (handent "句柄")，不用 SendCommand、不用 _L
# 运行：powershell.exe -NoProfile -ExecutionPolicy Bypass -File 大师球.ps1

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)

# 铁律1：点参数必须是 [double[]]，函数返回用一元逗号
function P([double]$x, [double]$y, [double]$z = 0) { return ,([double[]]@($x, $y, $z)) }

function Box($o) {
  try {
    $mn = [object]$null; $mx = [object]$null
    $o.GetBoundingBox([ref]$mn, [ref]$mx)
    return ((($mn | % { [math]::Round($_, 1) }) -join ",") + " ~ " + (($mx | % { [math]::Round($_, 1) }) -join ","))
  } catch { return "<gone>" }
}

$app = [Runtime.InteropServices.Marshal]::GetActiveObject("ZWCAD.Application")

# 新建文档并激活，绝不往用户正在编辑的图里画
$doc = $app.Documents.Add()
$doc.Activate()
Start-Sleep -Milliseconds 800
$doc = $app.ActiveDocument
$ms = $doc.ModelSpace
$doc.SetVariable("OSMODE", 0)
$doc.SetVariable("FILEDIA", 0)
"target: " + $doc.Name

# ---- SLICE 封装：PostCommand 异步投递 + 句柄定位 + 卡死自愈 ----
function Slice($handle, $plane, $pt, $normal) {
  $cmd = "(progn (command ""_.SLICE"" (handent """ + $handle + """) """" ""_" + $plane +
         """ """ + $pt + """ """ + $normal + """) (princ))" + [char]10
  $doc.PostCommand($cmd)
  Start-Sleep -Milliseconds 2200                     # SLICE 实测约需 2 秒
  $cn = $doc.GetVariable("CMDNAMES")
  if ($cn -ne "") {                                   # 非空 = 卡住了
    for ($i = 0; $i -lt 6; $i++) { $doc.SendCommand([string][char]27); Start-Sleep -Milliseconds 200 }
    "  [warn] 命令卡在 $cn，已用 ESC 退出"
  }
}

$R = 100.0
$n0 = $ms.Count

# ---- 1. 上半球（紫 #200）----
$top = $ms.AddSphere((P 0 0 0), $R)
$ht = $top.Handle
Slice $ht "XY" "0,0,0" "0,0,1"
$top = $doc.HandleToObject($ht)                       # 剖切后必须重新取
$top.Color = 200

# ---- 2. 下半球（白）----
$bot = $ms.AddSphere((P 0 0 0), $R)
$hb = $bot.Handle
Slice $hb "XY" "0,0,0" "0,0,-1"
$bot = $doc.HandleToObject($hb)
$bot.Color = 7

# ---- 3/4. 上半球再沿 YZ 切出左右两片（红 #1），组成 M 的底色 ----
foreach ($side in @(@("-1,0,0"), @("1,0,0"))) {
  $q = $ms.AddSphere((P 0 0 0), $R)
  $hq = $q.Handle
  Slice $hq "XY" "0,0,0" "0,0,1"
  Slice $hq "YZ" "0,0,0" $side[0]
  ($doc.HandleToObject($hq)).Color = 1
}

# ---- 5. 赤道黑环 ----
$band = $ms.AddTorus((P 0 0 0), $R, 5.0)
$band.Color = 250

# ---- 6/7. 按钮：外圈黑 + 白心（AddCylinder 的 Center 是几何中心，需 Rotate3D 立起）----
$ring = $ms.AddCylinder((P 0 0 0), $R * 0.34, 8.0)
$ring.Rotate3D((P 0 0 0), (P 1 0 0), [math]::PI / 2)   # 弧度；Rotate 只绕 Z 轴，转不动
$ring.Move((P 0 0 0), (P 0 (-$R) 0))
$ring.Color = 250

$core = $ms.AddCylinder((P 0 0 0), $R * 0.18, 14.0)
$core.Rotate3D((P 0 0 0), (P 1 0 0), [math]::PI / 2)
$core.Move((P 0 0 0), (P 0 (-$R) 0))
$core.Color = 7

# ---- 8/9. M 字标：两条斜线贴在上半球正面 ----
foreach ($seg in @(@(-40, -8, 0, 40), @(0, 40, 40, -8))) {
  $l = $ms.AddLine((P ($seg[0]) ($R + 1) ($seg[1])), (P ($seg[2]) ($R + 1) ($seg[3])))
  $l.Color = 200
}

# ---- 视角 ----
$doc.PostCommand("(progn (command ""_.VPOINT"" ""1,-1,1"") (princ))" + [char]10)
Start-Sleep -Milliseconds 700
$doc.PostCommand("(progn (command ""_.ZOOM"" ""_E"") (princ))" + [char]10)
Start-Sleep -Milliseconds 800

# ---- 验收 ----
if ($ms.Count -ne $n0 + 9) { throw "实体数不符: $($ms.Count) vs $($n0 + 9)" }
for ($i = 0; $i -lt $ms.Count; $i++) {
  $o = $ms.Item($i)
  if ($null -eq $doc.HandleToObject($o.Handle)) { throw "句柄失效: $($o.Handle)" }
  "  [" + $i + "] " + $o.ObjectName.PadRight(13) + " color=" + ([string]$o.Color).PadRight(4) + " " + (Box $o)
}

$out = Join-Path (Get-Location) "大师球.dwg"
$doc.SaveAs($out)
Start-Sleep -Seconds 2
"保存: $out  " + [math]::Round((Get-Item -LiteralPath $out).Length / 1KB, 1) + " KB"