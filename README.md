# zwcad-powershell

用 PowerShell 通过 COM 直接驱动 **中望CAD / ZWCAD** 绘图。

这是一个 **Agent Skill**（面向 AI 助手的操作指引），也可以**脱离 AI 直接当脚本库用**。

---

## 它能做什么

- 程序化建模：直线、圆、弧、多段线、文字、3D 实体
- 剖切、阵列、旋转、导出 DXF/DWG
- 读取现有图纸的实体、图层、属性
- 批量改图、坐标换算、批量出图

## 前置条件

| 项目 | 要求 |
|---|---|
| 操作系统 | **Windows**（COM 是 Windows 独有技术） |
| ZWCAD | 已安装并**正在运行**，且已打开图纸 |
| PowerShell | 系统自带 5.1 即可 |
| Python | 可选，仅查官方文档原文时需要 |

> ⚠️ **必须用 Windows PowerShell 5.1**（`powershell.exe`），不要用 PowerShell 7。
> `Marshal.GetActiveObject` 在 .NET Core 中不存在。

> ⚠️ **权限一致性**：执行 PowerShell 的进程与 ZWCAD 必须处于同一完整性级别。
> 不要用管理员终端连接普通权限启动的 CAD。

---

## 安装

### 方式一：交给 AI 助手用（推荐）

把整个目录放进你所用的 AI 助手的 **skills 目录**，具体路径取决于宿主：

| 宿主 | 放置位置 |
|---|---|
| DSH | `%USERPROFILE%\.dsh\skills\zwcad-powershell\` |
| Claude Code / 其他支持 Agent Skills 的工具 | 各自的 skills 目录（通常是 `~/.<tool>/skills/`） |
| 手工指定 | 任何目录均可，只要能让助手读到 `SKILL.md` |

```powershell
git clone <仓库地址> "$env:USERPROFILE\.dsh\skills\zwcad-powershell"
```

如果没有 skills 机制，直接告诉助手：

> 读一下 `<路径>\SKILL.md`，按它的规则帮我用中望CAD 画图

### 方式二：别人只想放着随时用

```powershell
git clone <仓库地址> D:\Tools\zwcad-powershell
```

然后读 `SKILL.md` 里对应章节，或直接跑 `examples\` 下的脚本。

> **不需要 pip install，不需要配置环境变量，不需要改系统设置。**

---

## 验证

打开一个普通权限的 PowerShell，执行：

```powershell
$app = [Runtime.InteropServices.Marshal]::GetActiveObject("ZWCAD.Application")
"ZWCAD " + $app.Version + " / " + $app.Documents.Count + " docs"
```

输出类似 `ZWCAD 2025 / 2 docs` → 通了。

报错对照：

| 报错 | 原因 |
|---|---|
| `0x800401E3 操作无法使用` | 打开 ZWCAD 后重试 |
| `[Marshal] 不包含名为 GetActiveObject 的方法` | 用的是 PowerShell 7，改用 `powershell.exe` |
| `COM class factory` 失败 | 未安装 ZWCAD |

---

## 快速上手

```powershell
$ErrorActionPreference = "Stop"

$app = [Runtime.InteropServices.Marshal]::GetActiveObject("ZWCAD.Application")
$doc = $app.ActiveDocument
$ms  = $doc.ModelSpace

"目标图纸: " + $doc.Name            # 改之前先确认是哪张图

# 点参数必须是 [double[]]，函数返回时用一元逗号阻止数组展开
function P([double]$x,[double]$y,[double]$z=0) { return ,([double[]]@($x,$y,$z)) }

$null = $ms.AddLine((P 0 0), (P 100 50))      # $null = 抑制返回值刷屏
$null = $ms.AddCircle((P 50 25), 20.0)
$null = $ms.AddText("HELLO", (P 0 80), 6.0)

# 验收：数量 + 句柄
"实体数: " + $ms.Count
```

**三条最容易踩的坑：**

| 坑 | 正确写法 |
|---|---|
| 点用了普通数组 | `[double[]]@(0,0,0)` |
| 函数返回数组被展开 | `return ,([double[]]@(...))` |
| 用 `SendCommand` 执行交互式命令 | 改用 `$doc.PostCommand(...)` |

完整规则见 `SKILL.md`。

---

## 目录结构

```
zwcad-powershell/
├── SKILL.md                  # 主文档：四条铁律 / 报错对照 / 属性表 / 选路 / 验收
├── README.md                 # 本文件
├── examples/
│   ├── 大师球.ps1            # 完整案例：9 个实体，剖切 + 3D + 着色
│   └── 精灵球.ps1            # 完整案例：5 个实体
└── reference/
    ├── API-INDEX.md          # 114 个对象 / 3727 个成员，含属性清单与签名
    ├── ENTITY-PROPS.md       # 实体属性速查表
    ├── ERRORS.md             # 报错 → 原因 → 修法
    └── index.json            # 结构化索引，每个成员带中文说明（727 KB）
```

---

## 官方文档在哪

**本项目不附带 ZWSOFT 官方文档**（版权归 ZWSOFT，且体积 41 MB）。

需要的原文直接从**本机 ZWCAD 安装目录**读取，随 CAD 一起装好：

```
%ProgramFiles%\ZWSOFT\ZWCAD\zh-CN\Help\ZWCADHelp.db
```

这是一个 SQLite 数据库（约 62 MB），含 5117 页官方开发文档：

| 内容 | 页数 |
|---|---|
| VBA 对象模型（方法 / 属性 / 事件 / 示例） | 4382 |
| LISP 函数参考 | 453 |
| LISP 开发指南 / VBA 开发指南 | 62 / 61 |
| DCL / 自定义手册 | 74 / 79 |

> 注意：磁盘上没有独立的 `.htm` 文件，文档正文全部存在数据库的 `HelpFileList` 表里。

`SKILL.md` 里有完整的定位与查询代码。

---

## 已知限制

| 限制 | 说明 |
|---|---|
| 仅 Windows | COM 技术限制 |
| 必须已运行 ZWCAD | 无法独立启动并附着的场景 |
| `AddRegion` 不可用 | comtypes 类型不支持 |
| `AddExtrudedSolid` / `AddRevolvedSolid` 不可用 | COM 编组缺陷，需走 LISP |
| `AddPolyfaceMesh` / `AddDimRadialLarge` 不可用 | 参数编组缺陷 |
| `Circle.Radius` 写入会被当 Diameter | 改用它 `Diameter` |
| 无 BOM 的 UTF-8 脚本含中文会崩 | 存成 UTF-8 with BOM |

---

## 许可

`SKILL.md`、`README.md`、`examples/`、`reference/API-INDEX.md`、`reference/index.json`
等均为本项目原创内容，可自由使用、修改与分发。

**不包括** ZWSOFT 官方文档——那部分版权归中望软件所有。
