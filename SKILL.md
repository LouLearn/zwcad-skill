---
name: zwcad-powershell
metadata:
  version: "1.0.0"
  requires:
    os: windows
    bins: ["powershell"]
    apps: ["ZWCAD"]
description: 用 PowerShell 通过 COM 直接驱动中望CAD（ZWCAD）绘图，无需任何第三方库。适用于程序化建模、批量出图、读取图纸实体。含四条铁律、报错对照表、实体属性表、选路与验收清单，并指引查询本机 ZWCAD 自带的官方开发文档。
---

# 用 PowerShell 直接驱动中望CAD

PowerShell 自带 COM 绑定。

## 什么时候用

- 要「画模型 / 出图 / 批量生成图纸」，本机有 ZWCAD
- 要读取现有 DWG 的实体、图层、属性
- 要程序化改图、换算坐标、批量处理

**不用**：用户只是想了解 CAD 操作 → 直接回答。

---

## 开工前：三步自检

失败就停，不要硬试。

```powershell
$app = [Runtime.InteropServices.Marshal]::GetActiveObject("ZWCAD.Application")
"Version=" + $app.Version + " Docs=" + $app.Documents.Count
$doc = $app.ActiveDocument
$ms  = $doc.ModelSpace
"Doc=" + $doc.Name + " Entities=" + $ms.Count
```

> **必须用 Windows PowerShell 5.1（`powershell.exe -File xxx.ps1`）执行，不要用 PowerShell 7。**
> `Marshal.GetActiveObject` 在 .NET Core 里不存在，PS7 会报「不包含名为 GetActiveObject 的方法」。
> 一旦退回 `New-Object -ComObject ZWCAD.Application`，**每次调用都会新建一个隐藏的 ZWCAD 进程**
> （实测堆出 7 个实例、每个约 800 MB），而且图元画在不可见窗口里，用户什么都看不到。

| 现象 | 原因 | 动作 |
|---|---|---|
| `0x800401E3` 操作无法使用 | ROT 里没实例（CAD 未运行，或实例在别处） | 启动 ZWCAD 后重试 |
| COM class factory 失败 | 未安装/未注册 | 本机无 ZWCAD |
| `$doc` 为 null | 无打开文档 | `$app.Documents.Add()` |
| 提权终端连不上 | 完整性级别不一致 | 换普通权限 PowerShell |

### 多文档：改之前先确认改的是哪张图

实测 `Documents.Count` 可能 > 1，而 `ActiveDocument` 只有一个。**Agent 极易改错图。**

```powershell
for ($i=0; $i -lt $app.Documents.Count; $i++) {
  $d = $app.Documents.Item($i)
  "  [$i] " + $d.Name + " Entities=" + $d.ModelSpace.Count + " Active=" + $d.Active
}
$target = $app.Documents.Item(0)
$target.Activate()                      # 切换后 ActiveDocument 才变
$doc = $app.ActiveDocument             # 必须重新取，旧引用仍指向旧文档
```

**新建文档时建议显式 `Activate()`：**

```powershell
$doc = $app.Documents.Add()
$doc.Activate()                          # 让新图成为当前图，用户能直接看到
Start-Sleep -Milliseconds 800            # 给 CAD 时间完成切换
$doc = $app.ActiveDocument               # Activate 后重新取，保证引用与当前图一致
```

> **实测说明**：新建文档后**不** `Activate()`，`PostCommand` 其实**仍然会执行**（实体正常建出来）。
> 但新文档不是当前图，用户在屏幕上**看不到**，而且后续用 `$app.ActiveDocument` 会拿到旧文档——
> 「画了但没反应」「改错图」多半就是这么来的。所以仍建议显式激活 + 重新取引用。

> 规则：**任何写操作前，输出一次 `$doc.Name` 并核对**。拿不准就停下来问用户。

---

## 四条铁律

覆盖 90% 的失败。**遇到莫名 HRESULT，先按顺序核对。**

### 铁律 1：点参数必须是 `[double[]]`，函数返回要用一元逗号

```powershell
$ms.AddLine([double[]]@(0,0,0), [double[]]@(100,0,0))   # OK
$ms.AddLine(@(0,0,0), @(100,0,0))                       # FAIL
$ms.AddLine([double[]]@(0,0), [double[]]@(1,1))         # OK，二维也行

# 错误：数组被展开成 3 个独立元素
function P([double]$x,[double]$y,[double]$z=0) { return [double[]]@($x,$y,$z) }
# 正确：一元逗号阻止展开
function P([double]$x,[double]$y,[double]$z=0) { return ,([double[]]@($x,$y,$z)) }
```

验证：`(P 1 2 3).GetType().Name` 应为 `Double[]`。

**随手加 `$null =` 抑制返回值刷屏。** `AddLine()` 等返回的是完整 COM 对象，直接调用会把
Handle / ObjectName / Layer / 一大堆属性全打到控制台，几十行噪音淹没真正的输出：

```powershell
$null = $ms.AddLine((P 0 0), (P 100 50))      # 只建图元，不打印
$line = $ms.AddLine((P 0 0), (P 100 50))      # 需要句柄时正常接收
```

### 铁律 2：out 参数的 `[ref]` 必须指向 `[object]` 变量

`GetBoundingBox` / `GetPoint` / `GetSubEntity` 等。

```powershell
$p1 = [object]$null; $p2 = [object]$null
$box.GetBoundingBox([ref]$p1, [ref]$p2)     # OK -> min=-5,-5,-5 max=5,5,5

$mn = New-Object PSObject                    # FAIL: DISP_E_BADCALLEE
$box.GetBoundingBox([ref]$mn)
```

### 铁律 3：集合参数必须喂 SelectionSet

```powershell
$sel = $doc.SelectionSets.Add("_TMP")
$sel.Select(5)                                   # 5 = 全部
$doc.Export("$env:TEMP\out", "DXF", $sel)        # 不带扩展名
$sel.Delete()
```

`Export` 会自己补扩展名，传 `out.dxf` 会得到 `out.dxf.DXF`。

### 铁律 4：COM 没有的能力走 `PostCommand`（不是 `SendCommand`）

```powershell
$doc.SetVariable("OSMODE", 0)
$doc.PostCommand("(progn (command `"_.CIRCLE`" `"500,500`" `"25`") (princ))`n")
```

结尾的 `` `n `` 不能少，它是回车。

> **必须用 `PostCommand`（异步投递），不要用 `SendCommand`（同步等待）。**
> `SendCommand` 一旦命令中途要求输入（`SLICE` 选剖切面、`TEXT` 选对齐方式…），
> 会**永久阻塞脚本**，实测直接跑满 120 秒超时。`PostCommand` 投递后立即返回，不会卡。

**把目标对象显式传给命令，别用 `_L`。** `_L` 依赖「最后创建的对象」和当前选择状态，极易失效：

```powershell
# 好：句柄直接定位，不依赖任何隐式状态
$cmd = "(progn (command `"_.SLICE`" (handent `"$h`") `"`" `"_XY`" `"0,0,0`" `"0,0,1`") (princ))" + [char]10
$doc.PostCommand($cmd)
Start-Sleep -Milliseconds 2200          # 复杂命令要多等，实测 SLICE 约需 2 秒
```

**命令卡住时会留下痕迹**——`CMDNAMES` 非空就是卡住了，连发 ESC 可退出：

```powershell
if ($doc.GetVariable("CMDNAMES") -ne "") {
  for ($i=0; $i -lt 6; $i++) { $doc.SendCommand([string][char]27); Start-Sleep -Milliseconds 200 }
}
```

> 这条也很适合放进「开工后出问题先查什么」：**命令没反应时，第一件事看 `CMDNAMES`**。

---

## 报错 → 原因 对照表

完整表在 `reference/ERRORS.md`，按「参数类型 / 连接环境 / 对象属性 / 卡死 / 静默失效」分组。

高频三条，先记这个：

| 报错文本 | 真正原因 | 修法 |
|---|---|---|
| `Value does not fall within the expected range` | 点没用 `[double[]]` | 铁律 1 |
| `Cannot find an overload ... argument count` | 点被拆成多个标量，参数个数对不上 | `AddBox((P 0 0 0), L, W, H)` |
| `Cannot convert the "System.__ComObject"` | 集合参数传了 ModelSpace | 铁律 3 |

---

## 怎么读到命令行执行结果

`SendCommand` 返回值是空的，命令报错、变量取值全都看不见。实测两个通道，只有一个可靠：

| 通道 | 结果 |
|---|---|
| LISP `(open … "w")` + `write-line` 写文件 | ❌ 实测写出 4 KB 二进制垃圾，内容完全不可读 |
| LISP 建 TEXT 图元 → COM 读 `TextString` | ✅ 稳定可用 |

```powershell
function Get-Expr([string]$expr) {
  $n = $ms.Count
  # 注意 $ms/$doc 要在同一作用域可见
  $doc.SendCommand('(progn (command "_.TEXT" "0,0,5000" "20" "0" (vl-princ-to-string ' + $expr + ')) (princ))' + "`n")
  Start-Sleep -Milliseconds 1200
  if ($ms.Count -le $n) { return "<未产生图元：表达式大概率报错>" }
  $t = $ms.Item($ms.Count - 1)
  $v = $t.TextString
  $t.Delete()                     # 探针用完立刻删
  return $v
}

Get-Expr '(getvar "OSMODE")'
Get-Expr '(vl-princ-to-string (getvar "EXTMAX"))'
```

- 探针文字要落在**空白处**（示例给 `z=5000`），别盖住已有图元
- 拿到值后确认 `$ms.Count` 已复原
- 表达式写错时通常一张图元都建不出来，直接返回 `<未产生图元>`，比读垃圾文件强

---

## 开工前：选路

| 意图 | 做法 |
|---|---|
| 画 2D | `$ms.AddLine/AddCircle/AddArc/AddEllipse/AddLightWeightPolyline/AddText` |
| 画 3D | `$ms.AddBox/AddSphere/AddCylinder/AddCone/AddTorus/AddWedge` |
| 读全部实体 | `for ($i=0; $i -lt $ms.Count; $i++) { $ms.Item($i) }` |
| 按句柄取 | `$doc.HandleToObject("9A")` |
| 建图层 | `$doc.Layers.Add("name")` |
| 改实体 | 直接赋值属性，见 `reference/ENTITY-PROPS.md` |
| 变换 | `.Move($from,$to)` / `.Rotate($base,$弧度)` / `.ScaleEntity($base,$倍)` |
| 复制 | `.Copy()` 返回新对象 |
| 删除 | `$obj.Delete()` |
| 导图 | 见铁律 3 |
| 系统变量 | `$doc.GetVariable("OSMODE")` / `$doc.SetVariable("OSMODE", 0)` |
| 都没有 | `$doc.SendCommand("...`n")` |

---

## 实体属性

属性名没有规律，**改属性前查 `reference/ENTITY-PROPS.md`**（各实体关键属性、通用属性、几何查询、变换与复制、三个属性级陷阱）。

最常用的：`Layer`、`Color`、`Handle`、`ObjectName`；改文字用 `TextString`；验形状用 `GetBoundingBox([ref]$p1, [ref]$p2)`。

## 必须实测才能发现的坑

1. **`AddBox` 的 `Origin` 是几何中心**，不是角点
   实测：origin=(0,0,0) LWH=(10,10,10) → bbox `-5,-5,-5` ~ `5,5,5`
2. **`AddArc` 用弧度**，不是度
3. **`Circle.Radius` 写入会被当成 Diameter** —— 写 `Radius=25` 读回 `0.795`
   → 要半径 25，直接 `$c.Diameter = 50`，别写 `Radius`
4. **`AddCylinder` 的 `Center` 也是几何中心**，不是底面圆心
   实测：`AddCylinder((P 0 0 -3), 30, 6)` 期望 z `-3~3`，实际 bbox z `-6~0`，整体低半个高度。
   想让圆盘落在 z=0 面上，Center 的 z 要直接写 0。
5. **`Rotate` 只绕当前 UCS 的 Z 轴**，不是绕自己转
   把一个垂直于 Z 的圆盘 `Rotate` 90°，bbox 一点都不变（绕自身轴等于没转）。
   绕任意轴必须用 **`Rotate3D(Point1, Point2, 角度)`**：
   `$o.Rotate3D((P 0 0 0), (P 1 0 0), [math]::PI/2)` 才是绕 X 轴立起来。
   两个方法的角度都是**弧度**；传 `90` 只转 90 弧度，肉眼看不出来。
6. **视觉样式无法回读**：`GetVariable("SHADEMODE")` 报「值不在预期范围内」，
   LISP `(getvar "SHADEMODE")` 直接返回 `nil`。发 `SHADEMODE` 命令可以，但**验证不了**，
   验收清单里不要把它当已确认项。

---

## 细节查表

### 第一层：skill 自带索引（先查这个，够 90% 场景）

- `reference/API-INDEX.md` — 114 个对象、3727 个成员，含属性清单与方法签名
- `reference/index.json` — 结构化索引，每个成员带说明
- `reference/ERRORS.md` — 报错/卡死/静默失效 全量对照表，按症状分组
- `reference/ENTITY-PROPS.md` — 各实体属性、通用属性、包围盒查询、变换与复制
- `examples/精灵球.ps1` — 3D 实体完整案例：`AddSphere` + `SLICE` 切半球、`AddTorus`、`AddCylinder` + `Rotate3D` 定向、按面配色、包围盒验收

```powershell
Select-String -Path reference\API-INDEX.md -Pattern "Circle"
Select-String -Path reference\API-INDEX.md -Pattern "AddBox"
```

### 第二层：官方完整文档（本机 ZWCAD 自带）

索引不够时，去本机 ZWCAD 安装目录查官方原文。**该目录随 ZWCAD 安装，无需另外下载。**

```
%ProgramFiles%\ZWSOFT\ZWCAD\zh-CN\Help\ZWCADHelp.db
```

ZWCAD 2025 官方开发人员帮助的完整数据库（约 62 MB，SQLite），含：

| 内容 | 规模 |
|---|---|
| `VBA_Reference` | 4382 页 — 对象模型：方法/属性/事件/示例 |
| `LISP_Reference` | 453 页 — LISP 函数参考 |
| `LISP_Guide` / `VBA_Guide` | 62 / 61 页 — 开发指南 |
| `DCL` / `Customization_Guide` | 74 / 79 页 — 对话框与自定义 |

**关键：磁盘上没有独立的 `.htm` 文件，正文全在数据库里。**
字段 `HelpFileList.Body` 是纯文本正文，`Html` 是带表格的完整 HTML。

定位数据库（兼容非默认安装路径）：

```powershell
$db = "$env:ProgramFiles\ZWSOFT\ZWCAD\zh-CN\Help\ZWCADHelp.db"
if (-not (Test-Path $db)) {
  $db = (Get-ChildItem "$env:ProgramFiles\ZWSOFT" -Recurse -Filter ZWCADHelp.db -ErrorAction SilentlyContinue | Select-Object -First 1).FullName
}
if (-not $db) { throw "未找到 ZWCAD 帮助库" }
$db
```

查询正文（Python 3 标准库，无需装依赖）：

```powershell
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$env:PYTHONIOENCODING = "utf-8"

$q = @"
import sqlite3, sys
con = sqlite3.connect('file:' + sys.argv[1] + '?mode=ro', uri=True)
for t, b in con.execute("select Title, Body from HelpFileList where Title like ?", ('%' + sys.argv[2] + '%',)):
    print('###', t)
    print((b or '')[:800])
"@
$q | Out-File -Encoding utf8 $env:TEMP\q.py
python $env:TEMP\q.py $db "AddBox"
```

把 `AddBox` 换成任意方法/属性名即可。查参数表结构时用 `Html` 字段（含 `<table>`）。


---

## 已知不可用

| 方法 | 症状 | 替代 |
|---|---|---|
| `AddRegion` | 类型不支持 | LISP |
| `AddExtrudedSolid` / `AddRevolvedSolid` | 类型不匹配 | LISP |
| `AddPolyfaceMesh` / `AddDimRadialLarge` | 参数数目错 | `Add3DMesh` 或 LISP |
| `Document.Sections` 等 | `E_NOTIMPL` | 该版本未实现 |

---

## 本机出图能力（实测，别反复试）

| 目标 | 可行性 |
|---|---|
| DWG | ✅ `$doc.SaveAs("路径.dwg")` |
| DXF | ✅ `$doc.Export("路径不带扩展名", "DXF", $sel)`，**只支持 DXF 一类** |
| PDF / PNG | ❌ 本机 `C:\Program Files\ZWSOFT`、`%APPDATA%\ZWSOFT`、`%ProgramData%\ZWSOFT` 下**一个 `.pc3` 都没有**，`-PLOT` 无设备可选择 |
| `PNGOUT` | ❌ 弹模态框把 COM 调用挂死（不返回、不超时，只能强杀进程） |
| 窗口截图 | ⚠️ 无交互桌面时 `CopyFromScreen` 报「参数不正确」、`PrintWindow` 返回错误 87，都取不到画面 |

**结论：程序化交付以 DWG 为准。** 要 PDF/PNG 只有两条路：让用户在 ZWCAD 里手工打印，或先把图元渲染成位图另行绘制。不要在出图环节反复试探。

---

## 收工：验收

**不要只看有没有报错。静默失败很常见。**

### 通用检查函数

```powershell
function Check($obj) {
  if ($null -eq $obj) { throw "对象为 null" }
  $h = $obj.Handle
  $back = $doc.HandleToObject($h)
  if ($null -eq $back) { throw "句柄失效: $h" }
  if ($back.ObjectName -ne $obj.ObjectName) { throw "类型不符: $($back.ObjectName)" }
  return $back
}
```

每创建一个实体就 `Check` 一次，把验收分散到每一步。

### 收工清单

```powershell
$before = $n0
# ... 建模 ...
if ($ms.Count -ne $before + $expected) { throw "数量不符: $($ms.Count) vs $($before+$expected)" }
$made | ForEach-Object { Check $_ }
```

- [ ] `$ms.Count` 增量 == 预期
- [ ] 每个 handle 都能 `HandleToObject` 取回
- [ ] `ObjectName` 类型正确（`AcDb3dSolid` 不是 `AcDbLine`）
- [ ] 图层正确
- [ ] 出图时文件存在且 > 0 字节

---

## 完整模板

```powershell
$ErrorActionPreference = "Stop"

$app = [Runtime.InteropServices.Marshal]::GetActiveObject("ZWCAD.Application")
$doc = $app.ActiveDocument
$ms  = $doc.ModelSpace
"Target: " + $doc.Name          # 改之前先确认是哪张图
$n0  = $ms.Count

function P([double]$x,[double]$y,[double]$z=0) { return ,([double[]]@($x,$y,$z)) }

$made = @()
$made += $ms.AddBox((P 0 0), 100.0, 60.0, 10.0)
$made += $ms.AddCylinder((P -25 0 5), 10.0, 20.0)
$made += $ms.AddText("DEMO", (P 0 -50), 6.0)

$made | ForEach-Object { "  " + $_.ObjectName + " h=" + $_.Handle }

if ($ms.Count -ne $n0 + $made.Count) { throw "count mismatch" }
foreach ($o in $made) { $null = $doc.HandleToObject($o.Handle) }

$made | ForEach-Object { $_.Delete() }
"rollback: " + $ms.Count + " (expect $n0)"
```

---

## 脚本编码：唯一规则

**写 `.ps1` 文件一律存成 UTF-8 with BOM。**

```powershell
[System.IO.File]::WriteAllText($path, $content, [System.Text.UTF8Encoding]::new($true))
```

PowerShell 5.1 按 GBK 解码无 BOM 文件，脚本里一旦有**中文字符串**就报
「The string is missing the terminator」且**行号是错的**。加 BOM 可根治。
需要中文输出时，开头加 `[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)`。

---

## 安全

- 写操作前打印 `$doc.Name`，多文档时尤其重要
- 不要对用户图纸做不可逆操作（全选 Erase、PurgeAll）
- 测试图元用完 `Delete()`，复核 `Count` 复原
- `SendCommand` 会真实执行命令，不要拼接用户输入
- 修改前先 `$doc.Save()` 或提醒用户
