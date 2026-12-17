# 报错 → 原因 → 修法（中望CAD COM，实测）

拿着报错文本直接查，不用二次推理。前缀 `0x` 的为 HRESULT。

## 一、参数类型类（最高频）

| 报错文本 | 真正原因 | 修法 |
|---|---|---|
| `Value does not fall within the expected range` | 点参数没用 `[double[]]` | 见 SKILL「铁律 1」 |
| 同上，且发生在调用返回点的函数之后 | 函数返回的数组被展开成多个元素 | 返回时加一元逗号 `,([double[]]@(...))` |
| `Cannot find an overload ... argument count: "6"` | 把点拆成了 6 个标量，方法其实只要 4 个参数（Center + 尺寸） | `$ms.AddBox((P 0 0 0), L, W, H)` |
| `Cannot find an overload ... argument count: "0"` | out 参数没传 | 补两个 `[ref]` 参数 |
| `DISP_E_BADCALLEE (0x80020010)` | `[ref]` 指向的不是 `[object]` 变量 | `$p = [object]$null` 再 `[ref]$p` |
| `Cannot convert the "System.__ComObject"` | 集合参数传了 `ModelSpace` 之类的对象 | 必须喂 `SelectionSet`（铁律 3） |
| `类型不匹配` / `Type mismatch` | 数值传成字符串，或集合传错 | 用 `[double]` / `[int]` 强转 |
| `无效的参数数目` | 方法参数个数不对 | 查 `API-INDEX.md` 签名 |

## 二、连接与环境类

| 报错文本 | 真正原因 | 修法 |
|---|---|---|
| `0x800401E3` 操作无法使用 | ROT 里没有实例（CAD 未运行，或实例不在当前会话） | 先启动 ZWCAD 再连 |
| `COM class factory` 失败 | 未安装 / 未注册 | 本机没装 ZWCAD |
| `[Marshal] 不包含名为 GetActiveObject 的方法` | 用了 PowerShell 7（.NET Core 没有该方法） | 改用 `powershell.exe`（5.1） |
| 提权终端连不上 | 完整性级别不一致 | 换普通权限 PowerShell |
| `$doc` 为 `null` | 没有任何打开的文档 | `$app.Documents.Add()` |

## 三、对象与属性类

| 报错文本 | 真正原因 | 修法 |
|---|---|---|
| `0x80020009` | 方法在该对象上不存在 | 查对象类型，可能拿错对象 |
| `Name Xxx not found` | 属性名拼错，或该版本没有此属性 | 查 `API-INDEX.md` 属性清单 |
| `Value does not fall within the expected range`（发生在 `GetVariable`） | **该变量在此版本未注册**，不是写法问题 | 换命令方式，或放弃回读；`SHADEMODE` / `VSCURRENT` 实测都不可读 |
| LISP `(getvar "Xxx")` 返回 `nil` | 同上，变量不存在 | 同上 |

## 四、卡死类（不报错，但永远不返回）

| 现象 | 原因 | 处理 |
|---|---|---|
| `SendCommand` 之后脚本一直挂着 | ① 命令弹了**模态对话框**（`PNGOUT`、`FILEDIA=1` 时的 `SAVEAS`/`SCRIPT`）；② 命令在等后续输入（`SLICE`/`TEXT` 等交互式命令） | 对话框类：`SetVariable("FILEDIA",0)`、`SetVariable("CMDDIA",0)`；交互类：**改用 `PostCommand`**。已挂死的进程只能强杀 |
| 命令执行了但屏幕上没反应 | 画在**非当前文档**里了（`PostCommand` 对非活动文档同样生效） | `$doc.Activate()` 后**重新取** `$doc`，见 SKILL「多文档」 |
| 想确认命令是否卡住 | — | `$doc.GetVariable("CMDNAMES")`：**非空 = 卡在某命令里**；连发 ESC 可退出 |
| `$doc.SaveAs()` 卡住 | 同上，弹了另存为对话框 | 传完整路径带扩展名；先关 FILEDIA |
| 大量隐藏 ZWCAD 进程 | 用 `New-Object -ComObject` 连的，每次新建实例 | 只用 `GetActiveObject`（5.1）；已产生的按 `MainWindowHandle -eq 0` 清理 |

## 五、静默失效（不报错、也没做事）

| 现象 | 原因 | 验证方式 |
|---|---|---|
| `Rotate` 转了但位置没变 | 它只绕当前 UCS 的 **Z 轴**转，绕自身轴等于没转 | 比 bbox，或用 `Rotate3D` |
| 传 `90` 当角度没反应 | 角度单位是**弧度**，90 rad ≈ 14 圈多 | 用 `[math]::PI/2` |
| 图元建在看不见的地方 | 连到了隐藏实例 | 检查 `$app.Visible` 与 `$app.HWND` 是否等于可见窗口句柄 |
| `SLICE`/`CHPROP` 没效果 | 选择集为空（`_L` 指的不是目标对象） | `$ms.Count` 前后对比，或改用句柄 + `(ssadd (handent "6B"))` |
