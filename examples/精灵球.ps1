# 案例：用 COM 建一个精灵球（3D 实体，5 个 solid）
# 覆盖：AddSphere / AddTorus / AddCylinder、SLICE、Rotate3D、颜色、平移、包围盒验收
# 用 powershell.exe（5.1）运行：powershell.exe -NoProfile -ExecutionPolicy Bypass -File 精灵球.ps1

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)

# 铁律1：点参数必须是 [double[]]，函数返回用一元逗号阻止展开
function P([double]$x, [double]$y, [double]$z = 0) { return ,([double[]]@($x, $y, $z)) }

function Box($o) {
  $mn = [object]$null; $mx = [object]$null
  $o.GetBoundingBox([ref]$mn, [ref]$mx)
  return ((($mn | ForEach-Object { [math]::Round($_, 1) }) -join ",") + " ~ " + (($mx | ForEach-Object { [math]::Round($_, 1) }) -join ","))
}

$R = 100.0          # 球半径
$bandTube = 6.0     # 赤道黑环管径

$app = [Runtime.InteropServices.Marshal]::GetActiveObject("ZWCAD.Application")
"before active: " + $app.ActiveDocument.Name

# 新建文档，绝不往用户正在编辑的图里画
$doc = $app.Documents.Add()
$ms  = $doc.ModelSpace
"target: " + $doc.Name

$doc.SetVariable("OSMODE", 0)
$doc.SetVariable("FILEDIA", 0)   # 关掉文件对话框，否则命令会弹框把 COM 挂死
$doc.SetVariable("CMDECHO", 0)

$n0 = $ms.Count

# ---- 1. 上半球（红）：建球后用 SLICE 沿 XY 面切，保留 +Z 侧 ----
# COM 没有切分能力，走铁律 4 的 SendCommand + LISP
$top = $ms.AddSphere((P 0 0 0), $R)
$top.Color = 1
$doc.SendCommand('(progn (command "_.SLICE" "_L" "" "_XY" "0,0,0" "0,0,1") (princ))' + "`n")
Start-Sleep -Milliseconds 900

# ---- 2. 下半球（白）----
$bot = $ms.AddSphere((P 0 0 0), $R)
$bot.Color = 7
$doc.SendCommand('(progn (command "_.SLICE" "_L" "" "_XY" "0,0,0" "0,0,-1") (princ))' + "`n")
Start-Sleep -Milliseconds 900

# ---- 3. 赤道黑环：环半径 = 球半径，正好骑在接缝上 ----
$band = $ms.AddTorus((P 0 0 0), $R, $bandTube)
$band.Color = 250

# ---- 4. 按钮黑圈：AddCylinder 的 Center 是几何中心；Rotate3D 绕 X 轴立起，再平移到 -Y ----
$ring = $ms.AddCylinder((P 0 0 0), $R * 0.3, 6.0)
$ring.Rotate3D((P 0 0 0), (P 1 0 0), [math]::PI / 2)     # 角度是弧度；Rotate 只绕 UCS 的 Z 轴，转不动
$ring.Move((P 0 0 0), (P 0 ($R - 1) 0))
$ring.Color = 250

# ---- 5. 按钮白心 ----
$btn = $ms.AddCylinder((P 0 0 0), $R * 0.17, 10.0)
$btn.Rotate3D((P 0 0 0), (P 1 0 0), [math]::PI / 2)
$btn.Move((P 0 0 0), (P 0 (-$R) 0))
$btn.Color = 7

# ---- 视角与视觉样式（样式改不了也读不到，只能发命令）----
$doc.SendCommand('(progn (command "_.VPOINT" "1,-1,1") (princ))' + "`n")
Start-Sleep -Milliseconds 600
$doc.SendCommand('(progn (command "_.SHADEMODE" "_E") (princ))' + "`n")
Start-Sleep -Milliseconds 900
$doc.SendCommand('(progn (command "_.ZOOM" "_E") (princ))' + "`n")
Start-Sleep -Milliseconds 600

# ---- 验收：数量、句柄、包围盒 ----
if ($ms.Count -ne $n0 + 5) { throw "数量不符: $($ms.Count) vs $($n0 + 5)" }
for ($i = 0; $i -lt $ms.Count; $i++) {
  $o = $ms.Item($i)
  if ($null -eq $doc.HandleToObject($o.Handle)) { throw "句柄失效: $($o.Handle)" }
  "  [$i] " + $o.ObjectName + " color=" + $o.Color + " h=" + $o.Handle + "  bbox " + (Box $o)
}

$out = Join-Path (Get-Location) "精灵球.dwg"
$doc.SaveAs($out)
Start-Sleep -Seconds 2
"saved: $out  size=" + (Get-Item -LiteralPath $out).Length
