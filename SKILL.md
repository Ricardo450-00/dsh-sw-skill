---
name: solidworks-drawing-to-part
description: >-
  从单张机械工程图或截图还原可编辑的 SolidWorks 零件并保存到桌面。涵盖读图校准、车削回转体、斜置方形轴段、内孔与锥面、真螺旋扫切螺纹、COM 桌面自动化及实体校验。
whenToUse: >-
  当用户要求“用桌面上的 SolidWorks 按这张图建模”、把工程图还原成可编辑零件、命名为某编号并保存为 SLDPRT 时使用；也适用于需要在本机 SolidWorks 中通过 API 批量建模和验证的任务。
---

# 工程图 → SolidWorks 可编辑零件

目标不是画一张好看的渲染图，而是交付一个**单实体、可编辑、尺寸可核对、能重新打开的 `.SLDPRT`**。本技能来自一次完整实战：根据一张 686×387 的阶梯式内螺纹轴套剖视图，在 SOLIDWORKS Premium 2020 中建成 `零件7`。

## 1. 先读图，再动手

1. **保留原图并放大局部**：用 Pillow `LANCZOS` 放大到 3–4 倍，必要时再分别裁出左端、右端、内孔、剖面和辅助视图。原图中细灰线可能是指示线/尺寸线，粗黑线通常是几何轮廓；不要用灰度阈值一刀切，先放大确认交点。
2. **标定比例并交叉验证**：以最长总长标注为基准求 `px/mm`，同时用大直径标注复算。不同区域的像素误差应控制在约 0.5–1 mm；临界尺寸必须由标注或清晰的共线/同心关系确定，不能只凭像素猜。
3. **找基准**：把轴心线设为 X 轴，最左端中心为原点，向右为 +X。所有径向尺寸都是半径的一半；车削、孔、倒角、锥面都写到 `(x, r)` 半剖轮廓中。
4. **识别材料的边界**：剖面线覆盖的是实体材料；剖视图里的白色内孔/凹腔不是材料。轮廓若含内腔，建成完整的闭合多边形，让 API 一次生成带孔实体，不要误做成实心棒料。
5. **所有视图互相解释**：主剖视图给轴向/径向尺寸，辅助视图给截面形状。本例左下角带剖面线的菱形标 `32X32`，说明两段方形轮廓是同一方形轴段在侧视中的重叠投影，并非两个斜面。
6. **记录假设**：对螺纹啮合、圆角、倒角、粗糙度等制造细节，要在脑中区分“图上能量出的几何”与“为了可视化而做的近似”。不要声称近似等于生产级模型。

## 2. 本次图形的拆解方法（可迁移）

- **先主干后局部**：先根据外轮廓 + 内孔做出一个旋转体毛坯，再加/减局部特征。
- **回转体一次成型**：在 `前视基准面` 画 X–Y 半剖闭合多边形，绕穿过原点的水平中心线旋转 360°。关键线段包括：端面倒角、螺纹外径圆段、退刀槽、主轴外径、右端法兰、内孔、螺纹底孔、底部锥孔、右端 90° 锥形扩口。
- **遇到菱形截面的方形凸台**：
  - 辅助视图边长 32 → 外接圆半径 `R = 16√2 = 22.627417 mm`，即从轴心看是四个尖角位于坐标轴方向的菱形。
  - 在 `右视基准面`（法向 +X）画菱形并拉伸；从平面偏移 28 mm 开始，盲拉伸 22 mm，得到 x=28–50 的轴段，并选择与已有车削体合并。
  - 主视图里这个方形段的上下投影高度应是 `2R ≈ 45.25 mm`，而它比 φ48 圆柱的半径略小，所以夹在螺纹退刀槽与主轴之间时不会成为最大外形。
- **不要被轮廓粗细欺骗**：右端看似“封实”的粗竖线曾让人以为没有通孔；放大后追踪粗黑边界与剖面线，确认它是内腔轮廓。凡是关键拓扑（通/盲孔、台阶、是否有开口），都要沿同一条轮廓追踪到端点后再下结论。

## 3. 桌面 SolidWorks COM 实战

### 3.1 稳定连接

- 同一 Windows 桌面会话下，SolidWorks 通常由已安装的 `SLDWORKS.exe` 启动；请通过 `cua.findApps`、运行进程或快捷方式确认实际路径，不要把某台机器的安装目录硬编码到技能里。
- 若 `New-Object -ComObject SldWorks.Application` 或 `GetActiveObject` 失败，枚举 ROT 常能看到 `SolidWorks_PID_<pid>`；用
  `Marshal.BindToMoniker("SolidWorks_PID_" + pid)` 绑定到正在运行的实例，再加载安装目录里的 `SolidWorks.Interop.sldworks.dll` / `swconst.dll` 编译 C# 帮手类。
- **重要 RCW 坑**：把 COM 对象从 C# 返回到 PowerShell 会退化成 `__ComObject`，随后类型转换失败。让编译后的 C# 方法在内部完成全部调用，只向 PowerShell 返回 `string` 或简单数组。
- 需要从交互桌面启动脚本时，可用 CUA 找到一个终端窗口并输入一次性命令；临时脚本保持纯 ASCII（Windows PowerShell 5.1 会把无 BOM 的中文路径按 ANSI 读坏），日志写到 `$PSScriptRoot`。如果当前执行进程因会话或权限隔离无法枚举桌面 SolidWorks，可改用同一交互桌面中的 PowerShell 或辅助脚本。
- 每个 helper 方法都 `try/catch` 并把 `$_.Exception.ToString()` 写入日志；不要只依赖终端滚动输出。编译报错时检查每个重载签名（例如 `IFeature.GetBox(ref object)` 没有无参版本），不要猜 VBA 示例签名。

### 3.2 建模 API 片段（在 SW2020 实测有效）

所有坐标先按毫米设计，送入 API 前 `MM(v) => v/1000.0`；角度用弧度。新建/取得目标文档后先 `m.Activate()`、`m.ClearSelection2(true)`，并记录 `m.GetTitle()`。用已有文档时先确认标题/路径，别覆盖无关的未保存文档。

**旋转主干**（`前视基准面`，中心线水平）：

```csharp
m.SketchManager.InsertSketch(true);
m.SketchManager.AddToDB = true;
m.SketchManager.DisplayWhenAdded = false;
m.SketchManager.CreateCenterLine(MM(-10), 0, 0, MM(210), 0, 0);
// 按顺序 CreateLine(x1,y1,0,x2,y2,0) 画闭合半剖；最后一个点自动连回第一个点
m.SketchManager.AddToDB = false;
m.SketchManager.DisplayWhenAdded = true;
m.SketchManager.InsertSketch(true);
Feature sk = (Feature)m.FeatureByPositionReverse(0);
m.ClearSelection2(true);
sk.Select2(false, 0);
Feature rev = m.FeatureManager.FeatureRevolve2(
    true,true,false,false,false,false, 0,0,2.0*Math.PI,0,
    false,false,0,0,0,0,0, true,true,true);
rev.Name = "Main Revolve";
```

**菱形方轴段**（`右视基准面` 上画半径为 R 的菱形，四点 `(±R,0),(0,±R)`，或按实际轴坐标建立；以下实测得到 +X 方向）：

```csharp
Feature sk = (Feature)m.FeatureByPositionReverse(0); // 退出草图后的最后一个特征
sk.Select2(false, 0);
Feature boss = m.FeatureManager.FeatureExtrusion2(
    true,false,false, 0,0, MM(22),0,
    false,false,false,false, 0,0,
    false,false,false,false, true,true,true,
    (int)swStartConditions_e.swStartOffset, MM(28), false);
boss.Name = "Square Drive 32x32";
```

平面方向/法向在不同模板里可能相反。每次特征后用包围盒、顶点坐标或截图确认它出现在预期一侧；错了就 Undo 或删除该特征后反转参数，不要继续叠错。

**实体检查与命名**：

- `PartDoc.GetBodies2((int)swBodyType_e.swSolidBody,true)` 的数组长度必须是 1（合并后单实体）。
- `GetMassProperties2(ref status)`：`status==0` 时 `mp[3]` 是体积、`mp[4]` 是表面积；乘以 `1e9` 得 mm³、`1e6` 得 mm²。
- `GetPartBox`/`GetBodyBox` 的六个 double 按 `[xmin,ymin,zmin,xmax,ymax,zmax]` 理解，**不是**成对排列。带螺旋曲面的实体包围盒可能略超出名义车削长度，不等于多出了材料。
- 用 `Body.GetVertices()` 核对关键点。例：方轴段在 x=28、x=50 出现 `(x,±22.627,0)`、`(x,0,±22.627)`；盲孔锥底顶点在 `(86.434,0,0)`。
- 给关键特征设置英文 ASCII 名字（`Main Revolve`、`External Thread M24x3` 等），便于后续定位和隐藏。

## 4. 真螺旋扫切螺纹（可视化近似）

对需要“看得见的螺旋牙”的模型，用圆截面沿螺旋线扫切，而不是只画蓝色螺旋线：

1. **先做毛坯**：外螺纹保留外圆柱；内螺纹内孔先留到螺纹小径。草图圆放在垂直于轴的平面上。
2. **建螺旋线**：选圆草图 → `InsertHelix(false,false,false,false,2,MM(height),MM(pitch),0,0,0)`。实测参数 `2` 对应按“高度+螺距”定义；高度 23、螺距 3 得到正确 x=0–23 的右旋圆柱螺旋线。之后取 `FeatureByPositionReverse(0)` 并确认 `GetTypeName2()=="Helix"`。
3. **圆截面扫切**：在临时零件上先验证，然后对目标体选螺旋线 `hx.Select2(false,0)`，调用 `FeatureManager.InsertCutSwept5(...)`（完整 21 参调用见下）返回 `SweepCut`。关键是圆形截面直径而不是牙型三角高度。
4. **外螺纹 M24×3**：基准 `右视基准面` 画 r=12 圆；高度 23 mm，螺距 3 mm；圆形刀具直径 **2.96 mm**。先加 r=12 毛坯再扫切，切削向内。切除体积约 1746.85 mm³。
5. **内螺纹 M30×3.5**：先建离 `右视基准面` 94 mm 的平行基准面（法向仍沿 +X），在该面上画半径 **13.1055 mm** 的圆；高度 76 mm，螺距 3.5 mm；圆刀具直径 **3.44 mm**，向外扫切内壁。切除体积约 8038.60 mm³。若不建偏置面，螺旋线会从错误端开始。
6. 实测调用模板（版本/参数语义以当前互操作库为准，先在一次性文档试验）：

```csharp
m.ClearSelection2(true);
Feature sk = (Feature)m.FeatureByPositionReverse(0);
sk.Select2(false,0);
m.InsertHelix(false,false,false,false, 2, MM(height), MM(pitch), 0,0,0);
m.ClearSelection2(true);
Feature hx = (Feature)m.FeatureByPositionReverse(0);
// 外螺纹：先在右视基准面拉伸 r=12 圆柱，再选中 hx
m.ClearSelection2(true);
hx.Select2(false,0);
Feature cut = m.FeatureManager.InsertCutSwept5(
    true,false,0,true,false,0,0,false,0,0,0,0,true,true,0.0,
    false,true,true,false,true,MM(diameter),0);
cut.Name = "External Thread M24x3";
```

**边界与质量提醒**：圆形扫切会在螺旋两端多伸出约一个刀半径，因此主毛坯两端可预留退刀槽/倒角盖住它；如果切入配合肩部就缩短 `height` 或加大退刀槽。该方法得到的牙形是圆弧近似，**不是 ISO 公制螺纹精确牙型**；生产加工请改用原生异形孔/螺纹特征、精确牙型或工程图 Cosmetic Thread，并复核旋向、公差、牙底半径。对大直径内螺纹（如 M45）也不要把 M 螺纹当管螺纹；H/h 是公差带代号，不是尺寸。

## 5. 本例最终几何档案（复核/复现用）

坐标：x 为从左端面起轴向 mm，r 为半径 mm。主回转闭合轮廓（逆时针逻辑，最后连回起点）：

```text
(0,0) → (0,10) → (2,12) → (23,12) → (23,10) → (50,10) →
(50,23) → (51,24) → (174,24) → (174,28) → (194,28) →
(194,24.5) → (187.5,18) → (170,18) → (170,13.1055) →
(94,13.1055) → (86.434,0) → 闭合到 (0,0)
```

- 总长 194，最大外径 φ56；左端外螺纹 M24×3，方轴段 32×32（菱形，x=28–50），主轴 φ48h6；右端内部由 φ36 直孔/扩口区接到 M30×3.5 再到 φ26.211 底孔及锥底。
- 建模顺序：`Main Revolve` → `Square Drive 32x32` → `External Thread M24x3` → `Internal Thread M30x3.5`。最后隐藏所有构造草图、螺旋线和偏置基准面（`BlankRefGeom`），只留干净实体。
- 数值验收（密度默认 1 g/cm³）：主干旋转体 V=238457.456 mm³、A=40781.278 mm²；加方形段并外螺纹后 V=236710.602 mm³、A=41400.995 mm²；内螺纹后 **V=228672.002 mm³、A=45463.251 mm²、质心≈(103.429,-0.007,-0.002) mm**。最终 1 个实体、27 面、47 边。
- 旋切及内孔均属于依据图纸的几何重建；未给出的公差、倒角细节、材料和螺纹等级不做虚假的工程认证。

## 6. 交付前检查清单

- [ ] 关键尺寸逐项对照图纸：总长、最大/各级外径、各台阶轴向位置、孔径/深度/锥角、方截面尺寸与相位。
- [ ] 质量属性 `status==0` 且数值与解析估计同量级；增料使体积增加、切螺纹使体积合理减少。
- [ ] `GetBodies2` 只有一个 SolidBody，面/边数量合理，关键顶点位置正确；若不合并，检查拉伸的 Merge 参数或旋转轮廓是否自交。
- [ ] 前视 / 右视 / 等轴测截图检查：外螺纹可见，内螺纹从右视口可见，方形段无多余圆环毛刺，主圆柱光滑。
- [ ] 构造几何隐藏，活动文档标题正确，无星号；`SaveAs3` 返回 0；用文件系统确认目标桌面路径、大小和时间戳；必要时备份并重新打开核验。
- [ ] 最终答复只陈述已做的事实；若螺纹为圆弧近似，要明确标注“几何演示级近似，非生产牙型”，不要把未验证的公差/标准算作已完成。
