# 实体属性表（实测）

创建只是第一步，改属性才是常态。**属性名没有规律，必须查表。**

## 通用属性（所有实体都有）

`Layer` `Color` `Linetype` `LinetypeScale` `Lineweight` `Visible` `Handle` `ObjectName`

- `Color` 用 ACI 索引：`1` 红、`3` 绿、`7` 白、`250` 深灰（接近黑）、`256` BYLAYER
- `Handle` 是十六进制字符串，配合 `$doc.HandleToObject("6B")` 可跨脚本再取回同一对象
- 遍历用 `for ($i=0; $i -lt $ms.Count; $i++) { $ms.Item($i) }`，不要用 `foreach` 直接管线

## 按实体查

| 实体 | 关键属性 |
|---|---|
| **Line** | `StartPoint` `EndPoint` `Length`(只读) `Angle`(只读) `Thickness` |
| **Circle** | `Center` `Radius` `Diameter` `Area` `Circumference` `Normal` |
| **Arc** | `Center` `Radius` `StartAngle` `EndAngle` `TotalAngle` `StartPoint` `EndPoint` |
| **Ellipse** | `Center` `MajorAxis`(向量) `MajorRadius` `MinorRadius` `RadiusRatio` `Angle` |
| **Polyline** | `Coordinates` `Closed` `Elevation` `Length` `Area` `Type` |
| **Text** | `TextString` `InsertionPoint` `Height` `Rotation` `StyleName` `Alignment` |
| **MText** | `TextString` `InsertionPoint` `Height` `Width` `Rotation` `AttachmentPoint` |
| **3DSolid** | `SolidType` `Volume` `Centroid` `PrincipalMoments` `Material` |
| **Hatch** | `PatternName` `PatternScale` `PatternAngle` `AssociativeHatch` `Area` |
| **BlockReference** | `Name` `InsertionPoint` `Rotation` `XScaleFactor` `YScaleFactor` |

## 几何查询（形状无关）

所有实体都有包围盒，是验收最省事的抓手：

```powershell
$mn = [object]$null; $mx = [object]$null
$o.GetBoundingBox([ref]$mn, [ref]$mx)     # 两个 [ref] 必须指向 [object]
"bbox " + (($mn -join ",")) + " ~ " + (($mx -join ","))
```

3DSolid 的实体级检查：`Volume`（0 或负数说明建模失败）、`SolidType`、`Centroid`。

## 三个属性级陷阱

1. **`Circle.Radius` 写入会被当成 Diameter**
   写 `Radius=25` 读回 `0.795`。要半径 25，直接 `$c.Diameter = 50`，别写 `Radius`。
2. **`AddBox` / `AddCylinder` 的定位点都是几何中心**
   `AddBox((P 0 0 0), 10, 10, 10)` → bbox `-5,-5,-5 ~ 5,5,5`；
   `AddCylinder((P 0 0 -3), 30, 6)` 期望 z `-3~3`，实际 `-6~0`。
3. **`Rotate` 只绕当前 UCS 的 Z 轴**
   绕任意轴要用 `Rotate3D(Point1, Point2, 弧度)`。两者角度都是弧度。

## 变换与复制

| 操作 | 调用 |
|---|---|
| 平移 | `$o.Move((P 0 0 0), (P 0 -99 0))` |
| 绕 Z 轴转 | `$o.Rotate((P 0 0 0), [math]::PI/2)` |
| 绕任意轴转 | `$o.Rotate3D((P 0 0 0), (P 1 0 0), [math]::PI/2)` |
| 缩放 | `$o.ScaleEntity((P 0 0 0), 2.0)` |
| 复制 | `$o.Copy()` 返回新对象 |
| 删除 | `$o.Delete()` |

`Move` / `Rotate` / `Rotate3D` 都是**原地修改**，不返回新对象；`Copy` 才返回副本。
