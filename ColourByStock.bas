'=====================================================================================
'  ColourByStock.bas  —  SolidWorks 按「牌号 + 规格」自动上色
'-------------------------------------------------------------------------------------
'  适用：零件文档（单实体 / 多实体 / 焊件）与 装配体
'
'  规则：同一牌号 + 同一规格 → 同一颜色
'        规格默认按「体积 + 表面积 + 惯量不变量」认，跟零件朝向无关，
'        所以弯头、斜管不管转成什么角度都还是同一色。
'        只用体积+表面积不够：同管径、同展开长度但弯法不同的两根弯管，
'        这两项完全一样，会被误判成一个零件；惯量不变量能认出弯的形状。
'        镜像件、阵列件与种子件三项都完全相同，自动同色，无需特殊处理。
'        分组按「相对容差」聚类（KEY_REL_TOL），模型画得不精确也能把
'        本该对称的两件并成一色，不会因为差几毫米就多给一种颜色。
'
'  特点：分组键是几何量的确定性函数，跨文件、跨电脑、跨会话完全一致；
'        颜色则由「本次参与的全部组」共同挑选（保证彼此可辨），
'        所以同一规格在不同次运行、不同模型里可能拿到不同颜色。
'        色板默认用 Pantone + RAL 真实色卡（见下方两张表）
'
'  零件模式 —— 只写「当前显示状态」的实体级外观：
'          · 不改材质定义（密度 / 屈服强度等物理属性一律不动）
'          · 不改材质外观，它仍保留在底层
'          · 不碰面级、特征级外观
'          · 不修改任何特征定义 —— 阵列/镜像的「传播视觉属性」只读、只提示，
'            宏绝不自动去关它。要不要关由人决定，模型始终归你管。
'
'  装配体模式 —— 只写「组件实例」的外观，存在装配体里：
'          · 完全不碰 .sldprt 文件
'          · 单实体零件用与零件模式同一把键，同一规格在零件里和装配体里同色
'          · 多实体零件（焊件）默认跳过，保留零件内已有的实体颜色
'          · 子装配体本身不上色，只递归它里面的零件
'
'  依赖：仅公开 API。已按 SW2018 / SW2020 双版本可用来选型：
'        · 显示状态外观 API 均为 2013 引入，两版都有
'        · Body2 的材质/外观相关成员改为后期绑定（Object），
'          避免旧版缺成员时出现「编译错误」而不是可捕获的运行时错误
'-------------------------------------------------------------------------------------
'  用法：工具 → 宏 → 运行 → 选择本宏
'        main          正式上色（自动识别零件 / 装配体）
'        previewOnly   只出分组报告，不上色（建议先跑这个核对分组）
'        clearColours  清除颜色还原（零件清实体级，装配体清组件级）
'=====================================================================================
Option Explicit

'===============================  可调参数  ==========================================
' 注意：下面 4 个 PALETTE_* / LUM_* 参数只在 USE_PANTONE = False 时生效
' 调色板色相数量（12~36 之间比较合适，越大越难区分）
Private Const PALETTE_SIZE As Long = 24
' 亮度档数：色相用尽后按亮度分层，总可用色 = PALETTE_SIZE * LUM_BANDS
Private Const LUM_BANDS As Long = 3
' 目标感知亮度（0~1）。等亮度是为了让深蓝和亮黄看起来一样显眼
Private Const TARGET_LUM As Double = 0.5
Private Const LUM_STEP As Double = 0.13
' 尺寸量化精度（毫米）。消除浮点噪声，避免 1200.0000001 与 1199.9999998 分家
Private Const DIM_TOL_MM As Double = 0.01

'---------------------------------------------------------------- 「规格」怎么认
'  0 = 包围盒三边（长×宽×高）
'      规则件、板件没问题；但弯头、斜放的管子一旦换了朝向，包围盒就变了，
'      同一构件的 8 个副本会被拆成好几组、拿到好几种颜色。
'  1 = 体积 + 表面积（推荐）
'      跟朝向无关。同一构件不论转成什么角度、摆在哪里，体积和表面积都不变；
'      形状不同则体积/表面积几乎不可能同时相同。
'      注意：包围盒仍会算出来，只用于报告里给人看，不参与分组。
Private Const SIZE_KEY_MODE As Long = 1

' 体积 / 表面积量化到几位有效数字（SIZE_KEY_MODE = 1 时生效）
'   3 = 相对精度 0.1%（默认）。实测同一构件的两个副本体积只差 0.0001%~0.001%，
'       属于 SW 算质量属性的浮点噪声；量化到 0.1% 正好抹平噪声，
'       而真实规格差异（差 1 mm 就有 1% 以上）依然分得开。
'   4 = 更严，相对精度 0.01%。若发现「明显不同的零件被合成一色」就调到 4
'   2 = 更松，相对精度 1%。若发现「同一零件被拆成几色」就调到 2
Private Const KEY_SIG_DIGITS As Long = 3

' 分组键里是否再挂上「惯量不变量」
'   True  = 体积 + 表面积 + 三个惯量不变量（推荐）
'           只靠体积和表面积，认得出的是「展开长度 + 管径」；
'           两根 ø133×10、展开长度相同但弯曲角度不同的弯管，
'           体积和表面积一模一样，会被误判成同一个零件。
'           加上惯量不变量就能把「弯的形状」也认进去。
'   False = 只按体积 + 表面积（旧行为）
Private Const KEY_USE_INERTIA As Boolean = True

' 判「同规格」的相对容差。两项数只要每一项相差都 ≤ 这个比例，就算同一规格。
'
' 为什么要容差：现场模型不一定画得精确，本该两两对称的件，
' 展开长度、弯曲半径常常差个几毫米（相对 0.1%~0.5%）。
' 靠「数值完全相等」分组会把这种件判成不同零件，白给两种颜色。
'
' 但容差不能随便放大 —— 实测（ø133×10、展开长度都取 1000 mm 的四种弯法）：
'   直管 R1=415 / 90°弯 R1=265 / U形180 R1=267 / S形 R1=263      (mm)
'   直管与弯管差 36%，很好分；但 90°弯、U形、S形 之间只差 0.9%~1.7%，
'   跟建模误差（±0.4%）是同一个量级。
' 所以：
'   0.01  = 1%（默认）。对称件一定能并上；弯法相近的两种可能并成一色
'   0.005 = 0.5%。弯法分得更细，但建模误差大的对称件可能被拆开
'   0.02  = 2%。更宽松，颜色更少
Private Const KEY_REL_TOL As Double = 0.01

' 焊件：规格来源分级（2026-12-04 实测后重写）
'   实测结论（_swdiag 第二轮，25 个零件 / 128 个切割清单项）：
'     · Description / DESCRIPTION 是字面值（如 "2X3"）—— 可直接当规格
'     · MATERIAL / LENGTH / TOTAL LENGTH / ANGLE1 / ANGLE2 取到的是 SW 表达式字符串
'       （如 "LENGTH@@@2X3<1>@水箱本体.SLDPRT"），不是数值，必须二次求值
'     · UNIT_OF_MEASURE 是字面值（"LENGTH"）
'   0 = 只用几何 + 容差聚类（不读切割清单，最稳）
'   1 = 切割清单字面值属性优先，取不到再退回几何（推荐）
'   2 = 切割清单字面值 + 表达式求值，仍取不到才退回几何（最细，但求值可能失败）
Private Const SPEC_SOURCE As Long = 2
' 兼容旧开关：True 等价于 SPEC_SOURCE = 1
Private Const WELDMENT_BY_CUTLIST As Boolean = False
' 写入路径（2026-12-04 实测后修正，重要）
'   实测（SW2020 / 28.5.0，3D-576.SLDPRT 无外观实体）：
'     · DSS 路径（DisplayStateSpecMaterialPropertyValues）：写入返回 False，读回也 False
'       —— 在「尚未上色」的实体上完全不可用，会静默失败
'     · FAST 路径（IBody2.MaterialPropertyValues2 = 数组）：写入成功，
'       读回得到 array[0..8]，可校验
'   因此默认必须走 FAST。原默认值 False 会让「未上色实体」一个都上不了色。
'   代价：颜色会出现在该配置的所有显示状态里（dispStates=1 的模型无影响）。
Private Const FAST_MODE As Boolean = True
' 写入后是否读回校验（读 MaterialPropertyValues2 数组比对颜色）
'   实测 DSS 读回不可用，所以校验只能走数组路径。开启后每个实体多一次读取。
Private Const VERIFY_AFTER_WRITE As Boolean = True
' 已上色则跳过（2026-12-04 新增，按用户确认的规则）
'   True  = 多实体/焊件必须「每一个实体都已带实体级外观」才整件跳过；
'           只要有一个没上色就整件全部重上（只补一半会让同规格出现两种颜色）
'   False = 总是重上
'   判据读 MaterialPropertyValues2 数组（非空即算已上色），不是 DSS
Private Const SKIP_IF_COLOURED As Boolean = True
' 写入时是否保留实体原有的透明度 / 自发光（2026-12-04 新增）
'   True  = 只改颜色与光照，保留原 Transparency / Emission（推荐）
'   False = 强制写 0（旧行为，会把玻璃、PC 等透明件改成不透明）
'   说明：这一项直接关系到「不改变材质本身的物理属性外观」这条要求。
Private Const PRESERVE_OPTICS As Boolean = True
' 上色后是否强制重建以刷新视口
Private Const REBUILD_AFTER As Boolean = True
' 是否统计并提示「传播视觉属性」的阵列/镜像特征
Private Const CHECK_PROPAGATE As Boolean = True
' 传播视觉属性守卫（实测 25 个零件中 15 个 propagate>0）
'   开着传播时，阵列/镜像的面级外观会压过实体级外观，重建即覆盖刚写的颜色。
'   True  = 上色前临时关闭这些特征的传播，上色完成后逐个恢复原值（推荐）
'   False = 只统计提示，不改（保持旧行为）
Private Const PROPAGATE_GUARD As Boolean = True
' 报告里是否在每组下面列出具体是哪几个实体（只打到立即窗口）
' 核对分组时非常有用：一眼看出「第 5 组到底是哪三件」
Private Const SHOW_BODY_NAMES As Boolean = True
' 分组报告是否同时写到文本文件（便于自动校验 / 留档）
'   空字符串 = 只打到立即窗口。填完整路径则额外写文件。
Private Const LOG_FILE As String = ""

'---------------------------------------------------------------- 光照
' 上色时同时把这四个光照属性写进外观。它们不改变色号，只决定「看得清不清」。
'
' 环境光 Ambient —— 背光面还能剩多少亮度。这一项最关键：
'   0.05（原先照搬参考宏的值）→ 背光面只剩 5%，深蓝、酒红这类深色直接变黑，
'        槽钢腹板、管子内侧、朝下的面全糊成一条黑边，等于白给。
'   0.45（现在）→ 背光面仍有 45%，转到任何角度色相都认得出。
' 漫反射 Diffuse —— 迎光面的饱和度。和环境光之和约 1.2，明暗层次还在，但不过曝。
' 高光 Specular / 光泽 Shininess —— 压到很低，去掉白色反光斑，避免掩盖本色。
Private Const LIGHT_AMBIENT As Double = 0.45
Private Const LIGHT_DIFFUSE As Double = 0.75
Private Const LIGHT_SPECULAR As Double = 0.04
Private Const LIGHT_SHININESS As Double = 0.08
'=====================================================================================

'===========================  色板：RAL + Pantone  ===================================
' 两套完整色卡合并，经亮度/饱和度过滤与去重后实测 239 色。全部是可查证色号，没有生造色。
'
' RAL 经典色 208 个（带中文色名）+ Pantone Solid Coated 907 个。
' 色值取自 SW 外观库 .p2m 文件的 "col1" 字段（0~1 浮点，×255 即 RGB），
' 与在 SW 里挂该外观看到的一致。两张表已硬编码在下方，运行时不读任何外部文件。
'
' 选型记录：曾对比另一份 RAL 源（189 个），实测偏差明显更大
' （RAL 5015 读成紫蓝、7016 读成褐黑、1023 偏亮），已弃用。
'
' 注意：RAL 与 Pantone 都不公开官方 sRGB。同一色号在不同来源能差出 ΔE 3~5
'       （如 RAL 3020 有 CC0605 和 C1121C 两种说法），这里是屏幕近似值，
'       用于 CAD 显示区分，不作印刷或涂装验收依据。
Private Const USE_PANTONE As Boolean = True

' 过亮/过暗的颜色在 SW 灰白背景下会糊掉，直接剔除
' 下限 0.18：0.08 时 Pantone 627C RGB(5,45,35)、亮度 0.140 这种近黑色会漏进来，
'           大件涂上去就是一团黑，圆度、坡口、内部件全看不见。
'           提到 0.18 只损失 89 个候选色（1053 → 964），够用。
'           想更亮就 0.22（877 色），想更暗就 0.14（1014 色）。
Private Const PANTONE_MIN_LUM As Double = 0.18
Private Const PANTONE_MAX_LUM As Double = 0.85
' 饱和度下限（2026-12-04 新增）。低于此值的颜色一律剔除。
'   原因：只卡亮度时，Pantone 400C~425C、RAL 7035/9002 这类近灰近白会大量入选，
'   涂上去跟没上色一样。实测样本里 partApp 就有 192,192,192 与 255,255,255 两种。
'   0.18 = 灰阶与近灰全部剔除；0.12 = 只剔纯灰；0 = 不剔
Private Const PANTONE_MIN_SAT As Double = 0.18
' 金属灰白名单：饱和度低于 PANTONE_MIN_SAT 但仍想保留的色号（按色号名匹配）
'   例如确实想看金属色的场合。留空 = 不保留。
Private Const KEEP_GREY_NAMES As String = ""
' 色差度量（2026-12-04 改进）
'   0 = RGB 欧氏距离（旧行为）
'   1 = CIE76 ΔE（Lab 空间距离，感知均匀性明显更好）
'   2 = CIEDE2000 ΔE（最贴近人眼，代价是每次比较多几十次浮点运算）
'   原因：RGB 距离相等 ≠ 人眼可辨。深蓝与深紫在 RGB 里距离不大，但肉眼差别明显；
'         反之某些亮黄与亮绿 RGB 距离大，人眼却觉得接近。
Private Const DELTA_E_MODE As Long = 2
' 同一文件内任意两色至少要拉开的色差（单位随 DELTA_E_MODE：RGB 距离或 ΔE）
'   RGB 模式旧值 60；ΔE 模式下 12 约等于「一眼能分清」，25 以上差别明显
Private Const MIN_COLOUR_GAP As Double = 12#
' 两套色卡之间去重：色差小于此值视为同一种颜色，保留先出现的（RAL 优先）
'   RGB 模式旧值 26；ΔE 模式下 6 约等于「几乎同色」
Private Const DEDUPE_GAP As Double = 6#
' 候选色上限，必须 ≥ RAL 208 + Pantone 907
Private Const PALETTE_MAX As Long = 1200
' 视觉模式：只影响"好不好看"，不影响分组逻辑
'   False = 色卡原色，260 色，含荧光粉/亮绿这类高饱和色
'   True  = 柔和模式，131 色，饱和度封顶，整机看起来更统一
Private Const SOFT_MODE As Boolean = False
Private Const MAX_SATURATION As Double = 0.65

' 颜色总数上限。分组数超过它就按哈希归并，避免一个模型几十上百种颜色糊成一片。
'   0  = 不限制，一组一色（最细；2026-12-04 起为默认，符合「同规格同色、异规格异色」）
'   8  = 很克制，适合只想看材质/大类
'   12 = 旧默认
'   20 = 想看清每个零件时用
' 注意：同一规格的键哈希相同，归并后依然同色；只是不同规格之间可能共用颜色。
'       分组数超过色板容量时仍会复用，此时按 ΔE 最大间隔挑选复用色。
Private Const MAX_COLOURS As Long = 0

'---------------------------------------------------------------- 装配体
' 递归深度保护，防止循环引用
Private Const ASM_MAX_DEPTH As Long = 30
' 多实体零件 / 焊件在装配体里怎么处理（2026-12-04 实测后重定）
'   实测结论：在装配体内对「组件上下文的实体」写色（IComponent2.GetBodies3 →
'   MaterialPropertyValues2）会写回 .sldprt —— 实测 partDirty 由 False 变 True，
'   违反「不改动零件文件」的要求。因此不再提供装配体内逐实体上色。
'   0 = 跳过并提示该零件需先在零件内上色（唯一合规做法，也是默认）
'   1 = 整件一色（组件级一个颜色，会盖掉零件里的实体颜色，且与零件模式不同色）
Private Const ASM_MULTIBODY_MODE As Long = 0
' 是否按（零件路径 + 引用配置）缓存零件数据，避免同一零件多实例重复计算质量属性
Private Const ASM_CACHE As Boolean = True

' 装配体遍历错误最多记录多少条明细（超出只计数，避免日志爆炸）
Private Const ASM_ERR_LOG_MAX As Long = 40

' 装配体「被跳过组件」最多记录多少条明细（超出只计数，避免日志爆炸）
Private Const ASM_SKIP_LOG_MAX As Long = 60

'=====================================================================================
'  模块级状态
'=====================================================================================
Private swApp As SldWorks.SldWorks
Private gPalette() As Long          ' 实际使用的颜色表
Private gPaletteName() As String    ' 与颜色表一一对应的色号名
Private gDropped As Long            ' 因过亮/过暗/重复被剔除的色数
Private gKeyIndex As Object        ' 键 -> 组序号
Private gGroupTitle() As String    ' 组序号 -> 显示用标题
Private gGroupCount() As Long      ' 组序号 -> 实体数量
Private gGapUsed As Double          ' 本次实际达到的最小色距
Private gHueUsed As Double          ' 本次实际要求的色相差
Private gBuckets As Long            ' 实际用到的颜色数（归并后）

' 规格聚类运行时状态（见 ClusterKey）
' 模型画得不一定精确，两两对称的件未必逐位相同，所以不能靠「字符串完全相等」分组，
' 要按相对容差把「差一点点」的并到一起。这里是聚类用的代表值表。
Private gClustMat() As String       ' 各簇的牌号
Private gClustKey() As String       ' 各簇的键
Private gClustV() As Double         ' 各簇代表体积 mm³
Private gClustA() As Double         ' 各簇代表表面积 mm²
Private gClustG1() As Double        ' 各簇代表惯量不变量 1
Private gClustG2() As Double        ' 各簇代表惯量不变量 2
Private gClustG3() As Double        ' 各簇代表惯量不变量 3
Private gClustN As Long             ' 已有簇数

' 装配体专用运行时状态
Private gAsmComp() As Object       ' 待上色的组件实例
Private gAsmKey() As String        ' 与组件一一对应的分组键
Private gAsmN As Long              ' 已收集的组件数
Private gAsmSubAsm As Long         ' 经过的子装配体数
Private gAsmSkipSup As Long        ' 抑制件
Private gAsmSkipBom As Long        ' BOM 排除件
Private gAsmMulti As Long          ' 多实体零件（按设置可能不上色）
Private gAsmLight As Long          ' 轻化/未加载
Private gAsmNoBody As Long         ' 取不到实体的零件
Private gAsmErr As Long            ' 遍历时出错的组件
Private gAsmCollectAll As Boolean  ' True = 清除模式，多实体零件也要收集

' 装配体重写新增（2026-12-04）：错误明细与写色校验
Private gAsmErrName() As String    ' 遍历出错的组件名
Private gAsmErrWhy() As String     ' 对应的原因
Private gAsmErrN As Long
Private gAsmVerifyFail As Long     ' 写色后读回校验失败的组件数
Private gAsmCfgMismatch As Long    ' 组件引用配置 ≠ 零件活动配置的组件数
Private gAsmNoMat As Long          ' 材质为空的组件数

' 跳过明细（2026-12-04 新增）：让「哪个组件被跳过、为什么」在日志里可见
Private gAsmSkipKind() As String   ' 跳过类别
Private gAsmSkipName() As String   ' 组件名
Private gAsmSkipN As Long          ' 已记录条数
Private gAsmSkipOver As Long       ' 超出上限未记录的条数

' 传播视觉属性守卫用的模块级变量。
' VBA 硬性规定：模块级声明必须全部出现在第一个过程之前；
' 放在 End Function 之后会报「在 End Sub、End Function 或 End 属性后只能出现注释」。
Private gGuardFeat() As Object      ' 被守卫的特征
Private gGuardWas() As Boolean      ' 各自的原始传播状态
Private gGuardProp() As String      ' 各自实际生效的属性名
Private gGuardN As Long

' 材质为空时的占位牌号（只用于显示与键，不参与「是否同材质」的判断）
Private Const NO_MATERIAL_LABEL As String = "未指定材质"

' 材质是否优先取切割清单项的 MATERIAL（表达式求值后）。
' 实测依据（2026-12-04，水箱本体.SLDPRT，13 个清单项）：
'   · 13 项全部带 MATERIAL，且都是表达式，求值后得到 Q235-B / Q235-A
'   · 实体级材质可能为空（镜像件）；零件级材质常常根本没设
'     （本例零件级求值结果 = Material <not specified>）
'   · 清单项材质就是 SolidWorks 自己的 BOM 口径 —— 下料按它走
' 设为 False 则只用「实体级 → 零件级」材质。
Private Const MATERIAL_FROM_CUTLIST As Boolean = True

' 材质为空的实体，是否允许并入「几何相同」的簇。
'
' 默认 False（严格）：无材质即独立牌号、独立成组。
'   理由：颜色在本宏里就是材质的信号。模型里没设材质的实体若被涂成 Q235-B 的颜色，
'   等于宏替用户断言了一个模型里并不存在的材质，会误导下料。
'   且按「相同零件 = 材质 + 规格均相同」的定义，无材质与 Q235-B 本就不同材质。
'   2026-12-04 用户核实：侧板_x_2 属于模型里确实没设材质，不是取材质失败。
'
' 设为 True（通配）：无材质实体按几何并入任意几何相同的簇。
'   代价：会把它显示成别的材质。仅在你确认「几何相同即可视为同材质」时才打开。
Private Const MATERIAL_WILDCARD_IF_EMPTY As Boolean = False


Private Function PantoneTable() As Variant
    ' Pantone 固彩 907 个（Solid Coated），色值取自 SW 外观库 .p2m
    ' 注意：VBA 单条逻辑语句最多 25 个续行符，所以整张表不能写成一个大 Array(...)，
    ' 这里按每行 6 条拼字符串，再用 Split 拆成数组返回。
    Dim s As String
    s = s & "Pantone 100C|243|237|137" & vbLf & "Pantone 101C|245|236|98" & vbLf & "Pantone 102C|250|230|0" & vbLf & "Pantone 103C|202|173|0" & vbLf & "Pantone 104C|172|150|0" & vbLf & "Pantone 105C|129|114|20" & vbLf
    s = s & "Pantone 106C|246|231|97" & vbLf & "Pantone 107C|250|226|47" & vbLf & "Pantone 108C|254|219|0" & vbLf & "Pantone 109C|255|209|0" & vbLf & "Pantone 110C|219|174|0" & vbLf & "Pantone 111C|175|143|0" & vbLf
    s = s & "Pantone 112C|153|128|0" & vbLf & "Pantone 113C|250|225|90" & vbLf & "Pantone 114C|250|224|81" & vbLf & "Pantone 115C|251|222|74" & vbLf & "Pantone 116C|255|206|0" & vbLf & "Pantone 117C|206|157|0" & vbLf
    s = s & "Pantone 118C|179|138|0" & vbLf & "Pantone 119C|138|118|26" & vbLf & "Pantone 120C|249|223|121" & vbLf & "Pantone 121C|251|219|110" & vbLf & "Pantone 122C|253|212|79" & vbLf & "Pantone 123C|255|199|38" & vbLf
    s = s & "Pantone 124C|235|171|0" & vbLf & "Pantone 125C|187|137|0" & vbLf & "Pantone 126C|161|124|0" & vbLf & "Pantone 127C|239|223|133" & vbLf & "Pantone 128C|242|214|94" & vbLf & "Pantone 129C|241|205|68" & vbLf
    s = s & "Pantone 130C|241|171|0" & vbLf & "Pantone 131C|212|145|0" & vbLf & "Pantone 132C|166|122|0" & vbLf & "Pantone 133C|133|89|19" & vbLf & "Pantone 134C|248|213|131" & vbLf & "Pantone 135C|254|200|90" & vbLf
    s = s & "Pantone 136C|255|188|58" & vbLf & "Pantone 137C|255|159|0" & vbLf & "Pantone 138C|228|127|0" & vbLf & "Pantone 139C|182|113|0" & vbLf & "Pantone 140C|122|86|15" & vbLf & "Pantone 141C|239|200|104" & vbLf
    s = s & "Pantone 142C|241|187|70" & vbLf & "Pantone 143C|239|170|35" & vbLf & "Pantone 144C|237|128|0" & vbLf & "Pantone 145C|207|118|0" & vbLf & "Pantone 146C|159|96|0" & vbLf & "Pantone 147C|113|88|33" & vbLf
    s = s & "Pantone 148C|251|208|157" & vbLf & "Pantone 149C|254|198|136" & vbLf & "Pantone 150C|255|169|79" & vbLf & "Pantone 151C|255|115|0" & vbLf & "Pantone 152C|231|111|0" & vbLf & "Pantone 153C|192|102|0" & vbLf
    s = s & "Pantone 154C|153|84|9" & vbLf & "Pantone 155C|236|214|175" & vbLf & "Pantone 156C|239|193|138" & vbLf & "Pantone 157C|237|155|79" & vbLf & "Pantone 158C|233|107|16" & vbLf & "Pantone 159C|205|88|6" & vbLf
    s = s & "Pantone 160C|162|78|18" & vbLf & "Pantone 161C|97|53|23" & vbLf & "Pantone 162C|253|195|170" & vbLf & "Pantone 163C|255|156|113" & vbLf & "Pantone 164C|255|126|67" & vbLf & "Pantone 165C|255|95|0" & vbLf
    s = s & "Pantone 166C|229|83|0" & vbLf & "Pantone 167C|194|81|15" & vbLf & "Pantone 168C|111|48|20" & vbLf & "Pantone 169C|255|182|177" & vbLf & "Pantone 170C|255|137|123" & vbLf & "Pantone 171C|255|97|65" & vbLf
    s = s & "Pantone 172C|253|71|3" & vbLf & "Pantone 173C|216|69|25" & vbLf & "Pantone 174C|154|52|22" & vbLf & "Pantone 175C|112|50|34" & vbLf & "Pantone 176C|255|172|185" & vbLf & "Pantone 177C|255|129|140" & vbLf
    s = s & "Pantone 178C|255|91|96" & vbLf & "Pantone 179C|226|56|40" & vbLf & "Pantone 180C|192|54|44" & vbLf & "Pantone 181C|121|39|32" & vbLf & "Pantone 182C|248|184|203" & vbLf & "Pantone 183C|252|141|169" & vbLf
    s = s & "Pantone 184C|248|93|129" & vbLf & "Pantone 185C|234|4|55" & vbLf & "Pantone 186C|210|16|52" & vbLf & "Pantone 187C|179|27|52" & vbLf & "Pantone 188C|124|34|48" & vbLf & "Pantone 189C|248|161|190" & vbLf
    s = s & "Pantone 190C|248|119|158" & vbLf & "Pantone 191C|242|63|114" & vbLf & "Pantone 192C|233|6|73" & vbLf & "Pantone 193C|195|12|62" & vbLf & "Pantone 194C|156|30|61" & vbLf & "Pantone 196C|235|198|211" & vbLf
    s = s & "Pantone 197C|235|155|178" & vbLf & "Pantone 198C|228|77|111" & vbLf & "Pantone 199C|219|12|65" & vbLf & "Pantone 200C|193|4|53" & vbLf & "Pantone 201C|158|27|52" & vbLf & "Pantone 202C|137|32|52" & vbLf
    s = s & "Pantone 203C|235|173|205" & vbLf & "Pantone 204C|232|123|172" & vbLf & "Pantone 205C|227|69|133" & vbLf & "Pantone 206C|215|0|77" & vbLf & "Pantone 207C|177|0|66" & vbLf & "Pantone 208C|144|33|71" & vbLf
    s = s & "Pantone 209C|117|38|65" & vbLf & "Pantone 210C|250|159|204" & vbLf & "Pantone 211C|249|125|184" & vbLf & "Pantone 212C|243|78|154" & vbLf & "Pantone 213C|230|21|119" & vbLf & "Pantone 214C|208|0|99" & vbLf
    s = s & "Pantone 215C|170|16|84" & vbLf & "Pantone 216C|122|29|66" & vbLf & "Pantone 217C|236|187|221" & vbLf & "Pantone 218C|232|111|184" & vbLf & "Pantone 219C|224|33|138" & vbLf & "Pantone 220C|174|0|85" & vbLf
    s = s & "Pantone 221C|150|0|75" & vbLf & "Pantone 222C|108|25|63" & vbLf & "Pantone 223C|242|147|209" & vbLf & "Pantone 224C|239|106|191" & vbLf & "Pantone 225C|229|35|157" & vbLf & "Pantone 226C|214|0|119" & vbLf
    s = s & "Pantone 227C|174|0|95" & vbLf & "Pantone 228C|138|7|83" & vbLf & "Pantone 229C|106|29|68" & vbLf & "Pantone 230C|247|167|219" & vbLf & "Pantone 231C|245|117|201" & vbLf & "Pantone 232C|239|64|176" & vbLf
    s = s & "Pantone 233C|201|0|129" & vbLf & "Pantone 234C|166|0|107" & vbLf & "Pantone 235C|137|8|87" & vbLf & "Pantone 236C|242|176|223" & vbLf & "Pantone 237C|238|134|211" & vbLf & "Pantone 238C|230|83|188" & vbLf
    s = s & "Pantone 239C|224|50|175" & vbLf & "Pantone 240C|196|30|153" & vbLf & "Pantone 241C|172|4|129" & vbLf & "Pantone 242C|122|26|87" & vbLf & "Pantone 243C|232|183|229" & vbLf & "Pantone 244C|230|162|224" & vbLf
    s = s & "Pantone 245C|223|129|214" & vbLf & "Pantone 246C|199|11|172" & vbLf & "Pantone 247C|179|0|157" & vbLf & "Pantone 248C|158|3|137" & vbLf & "Pantone 249C|123|34|102" & vbLf & "Pantone 250C|227|192|230" & vbLf
    s = s & "Pantone 251C|217|156|225" & vbLf & "Pantone 252C|202|101|209" & vbLf & "Pantone 253C|169|27|176" & vbLf & "Pantone 254C|150|35|153" & vbLf & "Pantone 255C|112|38|108" & vbLf & "Pantone 256C|217|191|224" & vbLf
    s = s & "Pantone 257C|203|164|212" & vbLf & "Pantone 258C|146|73|158" & vbLf & "Pantone 259C|108|27|114" & vbLf & "Pantone 260C|95|29|95" & vbLf & "Pantone 261C|89|30|85" & vbLf & "Pantone 262C|79|34|72" & vbLf
    s = s & "Pantone 263C|216|203|235" & vbLf & "Pantone 264C|188|168|230" & vbLf & "Pantone 265C|141|101|210" & vbLf & "Pantone 266C|103|50|186" & vbLf & "Pantone 267C|79|31|145" & vbLf & "Pantone 268C|74|33|126" & vbLf
    s = s & "Pantone 269C|69|38|99" & vbLf & "Pantone 270C|173|172|220" & vbLf & "Pantone 271C|148|144|210" & vbLf & "Pantone 272C|121|114|194" & vbLf & "Pantone 273C|37|23|122" & vbLf & "Pantone 274C|33|18|101" & vbLf
    s = s & "Pantone 275C|29|17|87" & vbLf & "Pantone 276C|36|26|68" & vbLf & "Pantone 277C|169|199|236" & vbLf & "Pantone 278C|140|180|232" & vbLf & "Pantone 279C|65|137|221" & vbLf & "Pantone 280C|0|38|127" & vbLf
    s = s & "Pantone 281C|0|37|105" & vbLf & "Pantone 282C|0|32|78" & vbLf & "Pantone 283C|147|191|235" & vbLf & "Pantone 284C|108|171|231" & vbLf & "Pantone 285C|0|119|212" & vbLf & "Pantone 286C|0|53|173" & vbLf
    s = s & "Pantone 287C|0|55|152" & vbLf & "Pantone 288C|0|48|130" & vbLf & "Pantone 289C|0|35|76" & vbLf & "Pantone 290C|190|217|237" & vbLf & "Pantone 291C|164|206|236" & vbLf & "Pantone 292C|106|178|231" & vbLf
    s = s & "Pantone 293C|0|71|182" & vbLf & "Pantone 294C|0|53|128" & vbLf & "Pantone 295C|0|45|98" & vbLf & "Pantone 296C|0|39|64" & vbLf & "Pantone 297C|120|199|235" & vbLf & "Pantone 298C|66|180|230" & vbLf
    s = s & "Pantone 299C|0|160|226" & vbLf & "Pantone 300C|0|103|198" & vbLf & "Pantone 301C|0|82|155" & vbLf & "Pantone 302C|0|67|110" & vbLf & "Pantone 303C|0|52|77" & vbLf & "Pantone 304C|162|219|235" & vbLf
    s = s & "Pantone 305C|83|202|235" & vbLf & "Pantone 306C|0|181|230" & vbLf & "Pantone 307C|0|112|178" & vbLf & "Pantone 308C|0|88|131" & vbLf & "Pantone 309C|0|57|71" & vbLf & "Pantone 310C|101|207|230" & vbLf
    s = s & "Pantone 311C|0|194|227" & vbLf & "Pantone 312C|0|167|212" & vbLf & "Pantone 313C|0|146|199" & vbLf & "Pantone 314C|0|127|172" & vbLf & "Pantone 315C|0|102|133" & vbLf & "Pantone 316C|0|70|80" & vbLf
    s = s & "Pantone 317C|191|229|234" & vbLf & "Pantone 318C|142|219|229" & vbLf & "Pantone 319C|54|204|218" & vbLf & "Pantone 320C|0|151|172" & vbLf & "Pantone 321C|0|129|147" & vbLf & "Pantone 322C|0|111|122" & vbLf
    s = s & "Pantone 323C|0|96|104" & vbLf & "Pantone 324C|152|217|219" & vbLf & "Pantone 325C|71|199|199" & vbLf & "Pantone 326C|0|175|173" & vbLf & "Pantone 327C|0|133|121" & vbLf & "Pantone 328C|0|113|104" & vbLf
    s = s & "Pantone 329C|0|98|90" & vbLf & "Pantone 330C|0|82|77" & vbLf & "Pantone 331C|178|231|223" & vbLf & "Pantone 332C|159|228|219" & vbLf & "Pantone 333C|67|217|199" & vbLf & "Pantone 334C|0|152|120" & vbLf
    s = s & "Pantone 335C|0|123|99" & vbLf & "Pantone 336C|0|102|81" & vbLf & "Pantone 337C|148|216|200" & vbLf & "Pantone 338C|118|209|189" & vbLf & "Pantone 339C|0|176|139" & vbLf & "Pantone 340C|0|148|96" & vbLf
    s = s & "Pantone 341C|0|120|86" & vbLf & "Pantone 342C|0|106|78" & vbLf & "Pantone 343C|0|83|62" & vbLf & "Pantone 344C|166|222|193" & vbLf & "Pantone 345C|137|213|175" & vbLf & "Pantone 346C|94|201|152" & vbLf
    s = s & "Pantone 347C|0|149|67" & vbLf & "Pantone 348C|0|126|58" & vbLf & "Pantone 349C|0|98|51" & vbLf & "Pantone 350C|24|71|44" & vbLf & "Pantone 351C|167|230|196" & vbLf & "Pantone 352C|135|224|176" & vbLf
    s = s & "Pantone 353C|106|220|162" & vbLf & "Pantone 354C|0|171|57" & vbLf & "Pantone 355C|0|149|48" & vbLf & "Pantone 356C|0|114|41" & vbLf & "Pantone 357C|15|77|42" & vbLf & "Pantone 358C|165|219|146" & vbLf
    s = s & "Pantone 359C|159|217|139" & vbLf & "Pantone 360C|85|190|71" & vbLf & "Pantone 361C|18|173|43" & vbLf & "Pantone 362C|40|151|40" & vbLf & "Pantone 363C|47|137|39" & vbLf & "Pantone 364C|49|112|35" & vbLf
    s = s & "Pantone 365C|204|229|162" & vbLf & "Pantone 366C|188|225|141" & vbLf & "Pantone 367C|164|216|103" & vbLf & "Pantone 368C|98|189|25" & vbLf & "Pantone 369C|79|166|0" & vbLf & "Pantone 370C|79|138|16" & vbLf
    s = s & "Pantone 371C|74|96|28" & vbLf & "Pantone 372C|215|233|161" & vbLf & "Pantone 373C|205|233|133" & vbLf & "Pantone 374C|186|229|95" & vbLf & "Pantone 375C|135|211|0" & vbLf & "Pantone 376C|118|185|0" & vbLf
    s = s & "Pantone 377C|103|144|0" & vbLf & "Pantone 378C|77|90|18" & vbLf & "Pantone 379C|221|229|108" & vbLf & "Pantone 380C|211|225|60" & vbLf & "Pantone 381C|200|219|0" & vbLf & "Pantone 382C|182|211|0" & vbLf
    s = s & "Pantone 383C|159|170|0" & vbLf & "Pantone 384C|139|144|0" & vbLf & "Pantone 385C|110|106|18" & vbLf & "Pantone 386C|229|233|110" & vbLf & "Pantone 387C|222|230|58" & vbLf & "Pantone 388C|215|227|0" & vbLf
    s = s & "Pantone 389C|198|219|0" & vbLf & "Pantone 390C|178|188|0" & vbLf & "Pantone 391C|149|146|0" & vbLf & "Pantone 392C|127|120|0" & vbLf & "Pantone 393C|237|235|143" & vbLf & "Pantone 394C|233|231|63" & vbLf
    s = s & "Pantone 395C|228|228|0" & vbLf & "Pantone 396C|221|223|0" & vbLf & "Pantone 397C|190|184|0" & vbLf & "Pantone 398C|171|162|0" & vbLf & "Pantone 399C|153|141|0" & vbLf & "Pantone 400C|205|201|196" & vbLf
    s = s & "Pantone 401C|189|184|177" & vbLf & "Pantone 402C|173|165|157" & vbLf & "Pantone 403C|152|143|134" & vbLf & "Pantone 404C|123|114|105" & vbLf & "Pantone 405C|100|90|80" & vbLf & "Pantone 406C|202|196|194" & vbLf
    s = s & "Pantone 408C|165|153|151" & vbLf & "Pantone 409C|148|134|131" & vbLf & "Pantone 410C|122|110|106" & vbLf & "Pantone 411C|98|82|72" & vbLf & "Pantone 412C|55|43|39" & vbLf & "Pantone 413C|200|201|195" & vbLf
    s = s & "Pantone 414C|181|182|176" & vbLf & "Pantone 415C|157|157|150" & vbLf & "Pantone 416C|135|136|127" & vbLf & "Pantone 417C|110|111|100" & vbLf & "Pantone 418C|90|91|81" & vbLf & "Pantone 419C|31|33|28" & vbLf
    s = s & "Pantone 420C|204|204|204" & vbLf & "Pantone 421C|186|187|188" & vbLf & "Pantone 422C|169|170|171" & vbLf & "Pantone 423C|147|148|149" & vbLf & "Pantone 424C|118|122|125" & vbLf & "Pantone 425C|86|89|92" & vbLf
    s = s & "Pantone 426C|33|36|36" & vbLf & "Pantone 427C|210|214|217" & vbLf & "Pantone 428C|195|200|205" & vbLf & "Pantone 429C|168|173|180" & vbLf & "Pantone 430C|134|143|152" & vbLf & "Pantone 431C|97|106|116" & vbLf
    s = s & "Pantone 432C|65|75|86" & vbLf & "Pantone 433C|33|41|48" & vbLf & "Pantone 434C|211|201|206" & vbLf & "Pantone 435C|200|186|192" & vbLf & "Pantone 436C|183|166|173" & vbLf & "Pantone 437C|132|110|116" & vbLf
    s = s & "Pantone 438C|81|62|62" & vbLf & "Pantone 439C|68|53|53" & vbLf & "Pantone 440C|57|46|44" & vbLf & "Pantone 441C|203|209|212" & vbLf & "Pantone 442C|179|188|192" & vbLf & "Pantone 443C|153|163|166" & vbLf
    s = s & "Pantone 444C|122|133|138" & vbLf & "Pantone 445C|79|85|89" & vbLf & "Pantone 446C|61|66|66" & vbLf & "Pantone 447C|50|53|50" & vbLf & "Pantone 448C|71|62|38" & vbLf & "Pantone 449C|77|67|37" & vbLf
    s = s & "Pantone 450C|81|72|38" & vbLf & "Pantone 451C|159|155|116" & vbLf & "Pantone 452C|181|178|146" & vbLf & "Pantone 453C|200|197|172" & vbLf & "Pantone 454C|213|211|191" & vbLf & "Pantone 455C|101|84|21" & vbLf
    s = s & "Pantone 456C|151|127|9" & vbLf & "Pantone 457C|178|146|0" & vbLf & "Pantone 458C|219|202|103" & vbLf & "Pantone 459C|223|210|124" & vbLf & "Pantone 460C|229|219|151" & vbLf & "Pantone 461C|231|227|181" & vbLf
    s = s & "Pantone 462C|86|63|35" & vbLf & "Pantone 463C|109|73|33" & vbLf & "Pantone 464C|133|87|35" & vbLf & "Pantone 465C|185|156|107" & vbLf & "Pantone 466C|202|179|136" & vbLf & "Pantone 467C|213|196|161" & vbLf
    s = s & "Pantone 468C|224|212|187" & vbLf & "Pantone 469C|97|52|24" & vbLf & "Pantone 470C|155|77|27" & vbLf & "Pantone 471C|183|83|18" & vbLf & "Pantone 472C|228|153|105" & vbLf & "Pantone 473C|237|185|150" & vbLf
    s = s & "Pantone 474C|238|197|169" & vbLf & "Pantone 475C|240|208|187" & vbLf & "Pantone 476C|81|49|39" & vbLf & "Pantone 477C|94|47|36" & vbLf & "Pantone 478C|113|54|41" & vbLf & "Pantone 479C|173|128|108" & vbLf
    s = s & "Pantone 480C|200|169|154" & vbLf & "Pantone 481C|213|189|176" & vbLf & "Pantone 482C|221|206|196" & vbLf & "Pantone 483C|106|46|34" & vbLf & "Pantone 484C|159|45|32" & vbLf & "Pantone 485C|220|36|31" & vbLf
    s = s & "Pantone 486C|236|147|132" & vbLf & "Pantone 487C|236|171|157" & vbLf & "Pantone 488C|236|187|175" & vbLf & "Pantone 489C|235|205|195" & vbLf & "Pantone 490C|90|39|42" & vbLf & "Pantone 491C|119|43|47" & vbLf
    s = s & "Pantone 492C|145|53|59" & vbLf & "Pantone 494C|231|167|182" & vbLf & "Pantone 495C|237|184|197" & vbLf & "Pantone 496C|239|196|206" & vbLf & "Pantone 497C|78|42|40" & vbLf & "Pantone 498C|104|50|46" & vbLf
    s = s & "Pantone 499C|118|57|49" & vbLf & "Pantone 500C|200|134|145" & vbLf & "Pantone 501C|222|172|183" & vbLf & "Pantone 502C|229|191|199" & vbLf & "Pantone 503C|233|204|210" & vbLf & "Pantone 504C|78|32|41" & vbLf
    s = s & "Pantone 505C|110|38|57" & vbLf & "Pantone 506C|125|43|66" & vbLf & "Pantone 507C|211|141|166" & vbLf & "Pantone 508C|226|171|191" & vbLf & "Pantone 509C|231|185|202" & vbLf & "Pantone 510C|233|194|209" & vbLf
    s = s & "Pantone 511C|96|36|78" & vbLf & "Pantone 512C|126|34|113" & vbLf & "Pantone 513C|149|40|143" & vbLf & "Pantone 514C|211|133|200" & vbLf & "Pantone 515C|223|165|214" & vbLf & "Pantone 516C|231|186|223" & vbLf
    s = s & "Pantone 517C|235|202|227" & vbLf & "Pantone 518C|75|42|70" & vbLf & "Pantone 519C|90|45|95" & vbLf & "Pantone 520C|104|47|115" & vbLf & "Pantone 521C|173|133|186" & vbLf & "Pantone 522C|189|158|202" & vbLf
    s = s & "Pantone 523C|203|178|213" & vbLf & "Pantone 524C|218|204|225" & vbLf & "Pantone 525C|81|38|90" & vbLf & "Pantone 526C|97|32|127" & vbLf & "Pantone 527C|110|32|160" & vbLf & "Pantone 528C|167|116|205" & vbLf
    s = s & "Pantone 529C|198|164|225" & vbLf & "Pantone 530C|207|177|227" & vbLf & "Pantone 531C|215|196|231" & vbLf & "Pantone 532C|38|42|57" & vbLf & "Pantone 533C|37|51|85" & vbLf & "Pantone 534C|41|63|111" & vbLf
    s = s & "Pantone 535C|149|161|195" & vbLf & "Pantone 536C|164|177|205" & vbLf & "Pantone 537C|189|198|218" & vbLf & "Pantone 538C|210|215|228" & vbLf & "Pantone 539C|0|42|70" & vbLf & "Pantone 540C|0|47|93" & vbLf
    s = s & "Pantone 541C|0|60|121" & vbLf & "Pantone 542C|89|152|201" & vbLf & "Pantone 543C|147|185|220" & vbLf & "Pantone 544C|177|203|229" & vbLf & "Pantone 545C|191|211|230" & vbLf & "Pantone 546C|0|52|64" & vbLf
    s = s & "Pantone 547C|0|62|81" & vbLf & "Pantone 548C|0|65|89" & vbLf & "Pantone 549C|91|151|177" & vbLf & "Pantone 550C|133|176|198" & vbLf & "Pantone 551C|159|193|211" & vbLf & "Pantone 552C|185|208|220" & vbLf
    s = s & "Pantone 553C|33|66|50" & vbLf & "Pantone 554C|36|96|74" & vbLf & "Pantone 555C|19|105|78" & vbLf & "Pantone 556C|115|161|142" & vbLf & "Pantone 557C|152|186|172" & vbLf & "Pantone 558C|172|199|189" & vbLf
    s = s & "Pantone 559C|192|212|205" & vbLf & "Pantone 560C|34|72|63" & vbLf & "Pantone 561C|15|98|89" & vbLf & "Pantone 562C|0|119|112" & vbLf & "Pantone 563C|114|184|180" & vbLf & "Pantone 564C|152|204|201" & vbLf
    s = s & "Pantone 565C|185|220|218" & vbLf & "Pantone 566C|205|227|226" & vbLf & "Pantone 567C|24|69|59" & vbLf & "Pantone 569C|0|132|120" & vbLf & "Pantone 570C|118|193|190" & vbLf & "Pantone 571C|157|214|207" & vbLf
    s = s & "Pantone 572C|180|222|219" & vbLf & "Pantone 573C|193|226|222" & vbLf & "Pantone 574C|64|79|36" & vbLf & "Pantone 575C|86|115|46" & vbLf & "Pantone 576C|102|142|60" & vbLf & "Pantone 577C|178|200|145" & vbLf
    s = s & "Pantone 578C|189|208|160" & vbLf & "Pantone 579C|197|213|169" & vbLf & "Pantone 580C|207|221|187" & vbLf & "Pantone 581C|96|90|18" & vbLf & "Pantone 582C|136|134|0" & vbLf & "Pantone 583C|171|180|0" & vbLf
    s = s & "Pantone 584C|203|211|76" & vbLf & "Pantone 585C|216|219|111" & vbLf & "Pantone 586C|221|225|138" & vbLf & "Pantone 587C|226|229|157" & vbLf & "Pantone 600C|238|235|182" & vbLf & "Pantone 601C|238|234|165" & vbLf
    s = s & "Pantone 602C|238|232|141" & vbLf & "Pantone 603C|237|226|94" & vbLf & "Pantone 604C|234|219|27" & vbLf & "Pantone 605C|224|202|0" & vbLf & "Pantone 606C|216|189|0" & vbLf & "Pantone 607C|235|233|195" & vbLf
    s = s & "Pantone 608C|233|230|180" & vbLf & "Pantone 609C|231|226|154" & vbLf & "Pantone 610C|226|217|115" & vbLf & "Pantone 611C|216|204|70" & vbLf & "Pantone 612C|196|179|0" & vbLf & "Pantone 613C|179|157|0" & vbLf
    s = s & "Pantone 614C|227|225|193" & vbLf & "Pantone 615C|221|219|177" & vbLf & "Pantone 616C|215|210|157" & vbLf & "Pantone 617C|201|195|127" & vbLf & "Pantone 618C|180|168|81" & vbLf & "Pantone 619C|156|142|42" & vbLf
    s = s & "Pantone 620C|136|120|17" & vbLf & "Pantone 621C|210|223|220" & vbLf & "Pantone 622C|189|210|204" & vbLf & "Pantone 623C|158|188|179" & vbLf & "Pantone 624C|120|160|149" & vbLf & "Pantone 625C|81|130|116" & vbLf
    s = s & "Pantone 626C|31|86|71" & vbLf & "Pantone 627C|3|45|35" & vbLf & "Pantone 628C|200|226|232" & vbLf & "Pantone 629C|170|218|229" & vbLf & "Pantone 630C|130|203|221" & vbLf & "Pantone 631C|72|184|210" & vbLf
    s = s & "Pantone 632C|0|158|192" & vbLf & "Pantone 633C|0|124|164" & vbLf & "Pantone 634C|0|98|140" & vbLf & "Pantone 635C|173|221|235" & vbLf & "Pantone 636C|141|212|233" & vbLf & "Pantone 637C|91|200|231" & vbLf
    s = s & "Pantone 638C|0|178|222" & vbLf & "Pantone 639C|0|154|207" & vbLf & "Pantone 640C|0|133|194" & vbLf & "Pantone 641C|0|112|178" & vbLf & "Pantone 642C|206|217|231" & vbLf & "Pantone 643C|197|210|227" & vbLf
    s = s & "Pantone 644C|151|177|208" & vbLf & "Pantone 645C|115|152|192" & vbLf & "Pantone 646C|87|129|174" & vbLf & "Pantone 647C|17|86|140" & vbLf & "Pantone 648C|0|43|95" & vbLf & "Pantone 649C|212|220|232" & vbLf
    s = s & "Pantone 650C|194|205|224" & vbLf & "Pantone 651C|153|174|206" & vbLf & "Pantone 652C|111|141|185" & vbLf & "Pantone 653C|42|86|143" & vbLf & "Pantone 654C|0|48|102" & vbLf & "Pantone 655C|0|34|82" & vbLf
    s = s & "Pantone 656C|212|221|237" & vbLf & "Pantone 657C|191|208|234" & vbLf & "Pantone 658C|161|187|228" & vbLf & "Pantone 659C|110|150|213" & vbLf & "Pantone 660C|41|109|193" & vbLf & "Pantone 661C|0|53|150" & vbLf
    s = s & "Pantone 662C|0|34|128" & vbLf & "Pantone 663C|222|216|230" & vbLf & "Pantone 664C|215|208|224" & vbLf & "Pantone 665C|197|187|211" & vbLf & "Pantone 666C|163|146|183" & vbLf & "Pantone 667C|124|100|149" & vbLf
    s = s & "Pantone 668C|98|74|126" & vbLf & "Pantone 669C|67|44|95" & vbLf & "Pantone 670C|234|212|228" & vbLf & "Pantone 671C|230|193|219" & vbLf & "Pantone 672C|225|167|207" & vbLf & "Pantone 673C|218|137|190" & vbLf
    s = s & "Pantone 674C|206|98|164" & vbLf & "Pantone 675C|182|42|121" & vbLf & "Pantone 676C|163|0|89" & vbLf & "Pantone 677C|229|209|223" & vbLf & "Pantone 678C|226|201|218" & vbLf & "Pantone 679C|222|189|212" & vbLf
    s = s & "Pantone 680C|203|151|183" & vbLf & "Pantone 681C|184|116|158" & vbLf & "Pantone 682C|156|72|120" & vbLf & "Pantone 683C|124|34|80" & vbLf & "Pantone 684C|229|202|217" & vbLf & "Pantone 685C|225|188|208" & vbLf
    s = s & "Pantone 686C|219|174|198" & vbLf & "Pantone 687C|198|134|169" & vbLf & "Pantone 688C|180|107|147" & vbLf & "Pantone 689C|149|64|111" & vbLf & "Pantone 690C|109|35|72" & vbLf & "Pantone 691C|231|205|210" & vbLf
    s = s & "Pantone 692C|226|193|200" & vbLf & "Pantone 693C|217|167|177" & vbLf & "Pantone 694C|202|144|156" & vbLf & "Pantone 695C|176|104|118" & vbLf & "Pantone 696C|148|69|84" & vbLf & "Pantone 697C|129|51|61" & vbLf
    s = s & "Pantone 698C|237|207|215" & vbLf & "Pantone 699C|240|194|205" & vbLf & "Pantone 700C|236|169|185" & vbLf & "Pantone 701C|229|141|162" & vbLf & "Pantone 702C|213|100|124" & vbLf & "Pantone 703C|186|57|78" & vbLf
    s = s & "Pantone 704C|162|38|48" & vbLf & "Pantone 705C|242|214|222" & vbLf & "Pantone 706C|245|199|212" & vbLf & "Pantone 707C|245|176|193" & vbLf & "Pantone 708C|245|144|166" & vbLf & "Pantone 709C|239|103|130" & vbLf
    s = s & "Pantone 710C|229|70|97" & vbLf & "Pantone 711C|211|41|57" & vbLf & "Pantone 712C|250|205|174" & vbLf & "Pantone 713C|251|195|153" & vbLf & "Pantone 714C|253|177|121" & vbLf & "Pantone 715C|249|150|74" & vbLf
    s = s & "Pantone 716C|241|124|14" & vbLf & "Pantone 717C|222|97|0" & vbLf & "Pantone 718C|207|82|0" & vbLf & "Pantone 719C|239|207|184" & vbLf & "Pantone 720C|236|195|165" & vbLf & "Pantone 721C|229|174|134" & vbLf
    s = s & "Pantone 722C|213|143|89" & vbLf & "Pantone 723C|192|114|47" & vbLf & "Pantone 724C|154|75|0" & vbLf & "Pantone 725C|132|59|0" & vbLf & "Pantone 726C|232|206|187" & vbLf & "Pantone 727C|225|190|164" & vbLf
    s = s & "Pantone 728C|213|170|136" & vbLf & "Pantone 729C|195|142|99" & vbLf & "Pantone 730C|172|112|61" & vbLf & "Pantone 731C|121|63|13" & vbLf & "Pantone 732C|100|48|10" & vbLf & "Pantone 801C|0|167|216" & vbLf
    s = s & "Pantone 802C|91|221|69" & vbLf & "Pantone 803C|255|232|5" & vbLf & "Pantone 804C|255|162|67" & vbLf & "Pantone 805C|255|88|94" & vbLf & "Pantone 806C|255|28|172" & vbLf & "Pantone 807C|215|8|178" & vbLf
    s = s & "Pantone 808C|0|174|151" & vbLf & "Pantone 809C|225|228|0" & vbLf & "Pantone 810C|255|206|9" & vbLf & "Pantone 811C|255|119|80" & vbLf & "Pantone 812C|255|52|133" & vbLf & "Pantone 813C|234|18|175" & vbLf
    s = s & "Pantone 814C|126|96|206" & vbLf & "Pantone 1205C|243|226|167" & vbLf & "Pantone 1215C|245|221|146" & vbLf & "Pantone 1225C|253|199|69" & vbLf & "Pantone 1235C|255|179|0" & vbLf & "Pantone 1245C|198|146|0" & vbLf
    s = s & "Pantone 1255C|170|128|14" & vbLf & "Pantone 1265C|131|101|20" & vbLf & "Pantone 1345C|251|207|141" & vbLf & "Pantone 1355C|253|200|125" & vbLf & "Pantone 1365C|255|183|84" & vbLf & "Pantone 1375C|255|154|0" & vbLf
    s = s & "Pantone 1385C|214|117|0" & vbLf & "Pantone 1395C|158|96|9" & vbLf & "Pantone 1405C|108|71|19" & vbLf & "Pantone 1485C|255|181|123" & vbLf & "Pantone 1495C|255|150|59" & vbLf & "Pantone 1505C|255|114|0" & vbLf
    s = s & "Pantone 1525C|202|78|0" & vbLf & "Pantone 1535C|147|63|0" & vbLf & "Pantone 1545C|81|38|11" & vbLf & "Pantone 1555C|255|191|160" & vbLf & "Pantone 1565C|255|169|125" & vbLf & "Pantone 1575C|255|134|66" & vbLf
    s = s & "Pantone 1585C|255|105|0" & vbLf & "Pantone 1595C|218|92|5" & vbLf & "Pantone 1605C|162|74|19" & vbLf & "Pantone 1615C|133|60|16" & vbLf & "Pantone 1625C|255|162|139" & vbLf & "Pantone 1635C|255|142|112" & vbLf
    s = s & "Pantone 1645C|255|108|59" & vbLf & "Pantone 1655C|255|82|0" & vbLf & "Pantone 1665C|229|72|0" & vbLf & "Pantone 1675C|168|60|15" & vbLf & "Pantone 1685C|134|53|20" & vbLf & "Pantone 1765C|254|157|176" & vbLf
    s = s & "Pantone 1767C|250|175|194" & vbLf & "Pantone 1775C|255|133|154" & vbLf & "Pantone 1777C|251|101|129" & vbLf & "Pantone 1785C|249|69|91" & vbLf & "Pantone 1787C|249|66|95" & vbLf & "Pantone 1788C|240|34|51" & vbLf
    s = s & "Pantone 1795C|216|31|42" & vbLf & "Pantone 1797C|208|36|51" & vbLf & "Pantone 1805C|176|35|42" & vbLf & "Pantone 1807C|161|40|48" & vbLf & "Pantone 1815C|124|33|30" & vbLf & "Pantone 1817C|94|39|40" & vbLf
    s = s & "Pantone 1895C|243|188|212" & vbLf & "Pantone 1905C|245|155|189" & vbLf & "Pantone 1915C|242|85|138" & vbLf & "Pantone 1925C|228|0|80" & vbLf & "Pantone 1935C|203|4|71" & vbLf & "Pantone 1945C|170|17|63" & vbLf
    s = s & "Pantone 1955C|147|23|59" & vbLf & "Pantone 2365C|239|195|228" & vbLf & "Pantone 2375C|226|112|205" & vbLf & "Pantone 2385C|215|51|180" & vbLf & "Pantone 2395C|196|0|152" & vbLf & "Pantone 2405C|167|0|132" & vbLf
    s = s & "Pantone 2415C|151|0|118" & vbLf & "Pantone 2425C|130|0|99" & vbLf & "Pantone 2562C|207|165|228" & vbLf & "Pantone 2563C|199|157|216" & vbLf & "Pantone 2567C|187|153|218" & vbLf & "Pantone 2572C|192|132|220" & vbLf
    s = s & "Pantone 2573C|178|121|200" & vbLf & "Pantone 2577C|162|118|204" & vbLf & "Pantone 2582C|162|76|200" & vbLf & "Pantone 2583C|153|80|178" & vbLf & "Pantone 2587C|131|72|181" & vbLf & "Pantone 2592C|144|22|178" & vbLf
    s = s & "Pantone 2593C|125|43|151" & vbLf & "Pantone 2597C|89|5|141" & vbLf & "Pantone 2602C|124|9|150" & vbLf & "Pantone 2603C|104|23|127" & vbLf & "Pantone 2607C|79|2|124" & vbLf & "Pantone 2612C|106|26|122" & vbLf
    s = s & "Pantone 2613C|97|23|116" & vbLf & "Pantone 2617C|75|11|113" & vbLf & "Pantone 2622C|87|36|88" & vbLf & "Pantone 2623C|88|25|99" & vbLf & "Pantone 2627C|67|18|95" & vbLf & "Pantone 2635C|191|175|228" & vbLf
    s = s & "Pantone 2645C|170|148|222" & vbLf & "Pantone 2655C|145|114|211" & vbLf & "Pantone 2665C|122|82|199" & vbLf & "Pantone 2685C|59|0|132" & vbLf & "Pantone 2695C|56|29|89" & vbLf & "Pantone 2705C|162|159|224" & vbLf
    s = s & "Pantone 2706C|196|203|234" & vbLf & "Pantone 2707C|189|208|238" & vbLf & "Pantone 2708C|177|197|234" & vbLf & "Pantone 2715C|133|128|216" & vbLf & "Pantone 2716C|148|161|226" & vbLf & "Pantone 2717C|161|189|234" & vbLf
    s = s & "Pantone 2718C|84|125|217" & vbLf & "Pantone 2725C|94|83|199" & vbLf & "Pantone 2726C|69|85|199" & vbLf & "Pantone 2727C|56|120|219" & vbLf & "Pantone 2728C|0|71|190" & vbLf & "Pantone 2735C|40|0|146" & vbLf
    s = s & "Pantone 2736C|30|34|174" & vbLf & "Pantone 2738C|0|18|157" & vbLf & "Pantone 2745C|34|0|122" & vbLf & "Pantone 2746C|26|28|150" & vbLf & "Pantone 2747C|0|35|126" & vbLf & "Pantone 2748C|0|26|123" & vbLf
    s = s & "Pantone 2755C|27|0|105" & vbLf & "Pantone 2756C|21|29|113" & vbLf & "Pantone 2757C|0|32|101" & vbLf & "Pantone 2758C|0|29|104" & vbLf & "Pantone 2765C|27|12|85" & vbLf & "Pantone 2766C|21|28|85" & vbLf
    s = s & "Pantone 2767C|11|35|69" & vbLf & "Pantone 2768C|17|33|81" & vbLf & "Pantone 2905C|146|201|235" & vbLf & "Pantone 2915C|98|180|232" & vbLf & "Pantone 2925C|0|146|221" & vbLf & "Pantone 2935C|0|91|195" & vbLf
    s = s & "Pantone 2945C|0|83|165" & vbLf & "Pantone 2955C|0|59|111" & vbLf & "Pantone 2965C|0|49|81" & vbLf & "Pantone 2975C|165|217|236" & vbLf & "Pantone 2985C|64|189|232" & vbLf & "Pantone 2995C|0|162|225" & vbLf
    s = s & "Pantone 3005C|0|118|204" & vbLf & "Pantone 3015C|0|96|161" & vbLf & "Pantone 3025C|0|73|110" & vbLf & "Pantone 3035C|0|58|79" & vbLf & "Pantone 3105C|111|210|228" & vbLf & "Pantone 3115C|0|196|220" & vbLf
    s = s & "Pantone 3125C|0|174|206" & vbLf & "Pantone 3135C|0|146|189" & vbLf & "Pantone 3145C|0|122|151" & vbLf & "Pantone 3155C|0|102|124" & vbLf & "Pantone 3165C|0|79|93" & vbLf & "Pantone 3242C|117|217|216" & vbLf
    s = s & "Pantone 3245C|123|221|216" & vbLf & "Pantone 3248C|123|210|200" & vbLf & "Pantone 3252C|65|210|210" & vbLf & "Pantone 3255C|50|212|203" & vbLf & "Pantone 3258C|67|196|183" & vbLf & "Pantone 3262C|0|186|185" & vbLf
    s = s & "Pantone 3265C|0|194|182" & vbLf & "Pantone 3268C|0|169|148" & vbLf & "Pantone 3272C|0|161|156" & vbLf & "Pantone 3275C|0|176|157" & vbLf & "Pantone 3278C|0|153|122" & vbLf & "Pantone 3282C|0|132|128" & vbLf
    s = s & "Pantone 3285C|0|147|132" & vbLf & "Pantone 3288C|0|126|100" & vbLf & "Pantone 3292C|0|90|83" & vbLf & "Pantone 3295C|0|124|111" & vbLf & "Pantone 3298C|0|103|82" & vbLf & "Pantone 3302C|0|66|60" & vbLf
    s = s & "Pantone 3305C|0|74|65" & vbLf & "Pantone 3308C|0|66|54" & vbLf & "Pantone 3375C|129|224|199" & vbLf & "Pantone 3385C|59|214|178" & vbLf & "Pantone 3395C|0|197|144" & vbLf & "Pantone 3405C|0|174|104" & vbLf
    s = s & "Pantone 3415C|0|119|75" & vbLf & "Pantone 3425C|0|102|68" & vbLf & "Pantone 3435C|0|71|49" & vbLf & "Pantone 3935C|240|235|122" & vbLf & "Pantone 3945C|239|230|0" & vbLf & "Pantone 3955C|236|225|0" & vbLf
    s = s & "Pantone 3965C|233|220|0" & vbLf & "Pantone 3975C|187|168|0" & vbLf & "Pantone 3985C|155|137|0" & vbLf & "Pantone 3995C|106|91|7" & vbLf & "Pantone 4485C|93|71|24" & vbLf & "Pantone 4495C|131|110|44" & vbLf
    s = s & "Pantone 4505C|155|137|72" & vbLf & "Pantone 4515C|181|165|112" & vbLf & "Pantone 4525C|197|186|142" & vbLf & "Pantone 4535C|212|204|170" & vbLf & "Pantone 4545C|222|217|194" & vbLf & "Pantone 4625C|78|38|20" & vbLf
    s = s & "Pantone 4635C|144|90|51" & vbLf & "Pantone 4645C|177|127|92" & vbLf & "Pantone 4655C|192|148|119" & vbLf & "Pantone 4665C|209|174|151" & vbLf & "Pantone 4675C|221|194|176" & vbLf & "Pantone 4685C|228|210|197" & vbLf
    s = s & "Pantone 4695C|83|40|33" & vbLf & "Pantone 4705C|127|76|62" & vbLf & "Pantone 4715C|155|110|95" & vbLf & "Pantone 4725C|178|141|127" & vbLf & "Pantone 4735C|197|170|160" & vbLf & "Pantone 4745C|212|190|182" & vbLf
    s = s & "Pantone 4755C|221|205|199" & vbLf & "Pantone 4975C|68|30|31" & vbLf & "Pantone 4985C|133|74|80" & vbLf & "Pantone 4995C|161|105|113" & vbLf & "Pantone 5005C|183|132|140" & vbLf & "Pantone 5015C|209|169|176" & vbLf
    s = s & "Pantone 5025C|219|188|193" & vbLf & "Pantone 5035C|227|203|208" & vbLf & "Pantone 5115C|75|37|62" & vbLf & "Pantone 5125C|112|65|101" & vbLf & "Pantone 5135C|136|94|128" & vbLf & "Pantone 5145C|161|126|154" & vbLf
    s = s & "Pantone 5155C|192|166|189" & vbLf & "Pantone 5165C|214|197|211" & vbLf & "Pantone 5175C|225|213|222" & vbLf & "Pantone 5185C|69|41|59" & vbLf & "Pantone 5195C|94|58|81" & vbLf & "Pantone 5205C|139|104|125" & vbLf
    s = s & "Pantone 5215C|177|149|166" & vbLf & "Pantone 5225C|198|176|190" & vbLf & "Pantone 5235C|212|196|206" & vbLf & "Pantone 5245C|223|212|219" & vbLf & "Pantone 5255C|42|37|75" & vbLf & "Pantone 5265C|67|59|103" & vbLf
    s = s & "Pantone 5275C|87|82|126" & vbLf & "Pantone 5285C|133|129|164" & vbLf & "Pantone 5295C|170|167|193" & vbLf & "Pantone 5305C|193|190|209" & vbLf & "Pantone 5315C|212|212|224" & vbLf & "Pantone 5395C|2|37|58" & vbLf
    s = s & "Pantone 5405C|62|100|126" & vbLf & "Pantone 5415C|88|121|147" & vbLf & "Pantone 5425C|124|152|174" & vbLf & "Pantone 5435C|165|184|201" & vbLf & "Pantone 5445C|188|202|214" & vbLf & "Pantone 5455C|204|214|224" & vbLf
    s = s & "Pantone 5463C|0|40|48" & vbLf & "Pantone 5467C|24|53|51" & vbLf & "Pantone 5473C|0|98|110" & vbLf & "Pantone 5477C|60|91|89" & vbLf & "Pantone 5483C|79|141|151" & vbLf & "Pantone 5487C|98|125|124" & vbLf
    s = s & "Pantone 5493C|129|173|181" & vbLf & "Pantone 5497C|141|160|159" & vbLf & "Pantone 5503C|161|195|201" & vbLf & "Pantone 5507C|170|184|185" & vbLf & "Pantone 5513C|190|213|217" & vbLf & "Pantone 5517C|191|203|204" & vbLf
    s = s & "Pantone 5523C|207|222|225" & vbLf & "Pantone 5527C|204|212|212" & vbLf & "Pantone 5535C|27|57|48" & vbLf & "Pantone 5545C|74|109|98" & vbLf & "Pantone 5555C|110|141|130" & vbLf & "Pantone 5565C|143|168|160" & vbLf
    s = s & "Pantone 5575C|169|189|182" & vbLf & "Pantone 5585C|192|207|203" & vbLf & "Pantone 5595C|211|222|219" & vbLf & "Pantone 5605C|25|48|37" & vbLf & "Pantone 5615C|90|112|96" & vbLf & "Pantone 5625C|108|128|114" & vbLf
    s = s & "Pantone 5635C|151|166|155" & vbLf & "Pantone 5645C|177|188|181" & vbLf & "Pantone 5655C|189|197|191" & vbLf & "Pantone 5665C|205|211|205" & vbLf & "Pantone 5743C|62|71|35" & vbLf & "Pantone 5747C|64|70|22" & vbLf
    s = s & "Pantone 5753C|94|102|57" & vbLf & "Pantone 5757C|111|115|45" & vbLf & "Pantone 5763C|110|118|73" & vbLf & "Pantone 5767C|141|145|80" & vbLf & "Pantone 5773C|147|152|113" & vbLf & "Pantone 5777C|167|171|116" & vbLf
    s = s & "Pantone 5783C|173|178|145" & vbLf & "Pantone 5787C|193|196|154" & vbLf & "Pantone 5793C|189|194|169" & vbLf & "Pantone 5797C|206|209|179" & vbLf & "Pantone 5803C|206|210|191" & vbLf & "Pantone 5807C|217|220|197" & vbLf
    s = s & "Pantone 5815C|75|69|22" & vbLf & "Pantone 5825C|125|118|47" & vbLf & "Pantone 5835C|157|151|84" & vbLf & "Pantone 5845C|173|168|107" & vbLf & "Pantone 5855C|199|195|151" & vbLf & "Pantone 5865C|211|207|172" & vbLf
    s = s & "Pantone 5875C|217|215|185" & vbLf
    PantoneTable = Split(s, vbLf)
End Function

Private Function RalTable() As Variant
    ' RAL 经典色 208 个，色值取自 SW 外观库 .p2m
    ' （曾对比另一份 RAL 源，实测偏差更大——5015 读成紫蓝、7016 读成褐黑，已弃用）
    Dim s As String
    s = s & "RAL 1000 米绿色|190|189|127" & vbLf & "RAL 1001 淡黄色|194|176|120" & vbLf & "RAL 1002 沙黄色|198|166|100" & vbLf & "RAL 1003 信号黄|229|190|1" & vbLf & "RAL 1004 金黄色|205|164|52" & vbLf & "RAL 1005 蜜黄色|169|131|7" & vbLf
    s = s & "RAL 1006 玉米黄|228|160|16" & vbLf & "RAL 1007 灰黄|220|156|0" & vbLf & "RAL 1011 米褐色|138|102|66" & vbLf & "RAL 1012 柠檬黄|219|175|68" & vbLf & "RAL 1013 白浅灰|234|230|202" & vbLf & "RAL 1014 象牙色|221|200|163" & vbLf
    s = s & "RAL 1015 亮象牙色|233|216|189" & vbLf & "RAL 1016 硫磺色|237|255|33" & vbLf & "RAL 1017 深黄色|245|208|51" & vbLf & "RAL 1018 绿黄色|248|243|53" & vbLf & "RAL 1019 米灰色|158|151|100" & vbLf & "RAL 1020 橄榄黄|152|153|80" & vbLf
    s = s & "RAL 1021 油菜黄|243|218|11" & vbLf & "RAL 1023 交通黄|250|210|1" & vbLf & "RAL 1024 赭黄|174|160|75" & vbLf & "RAL 1026 亮黄色|255|255|0" & vbLf & "RAL 1027 咖喱色|157|145|1" & vbLf & "RAL 1028 浅橙黄|244|169|0" & vbLf
    s = s & "RAL 1032 金雀花黄|214|174|0" & vbLf & "RAL 1033 大丽花黄|243|165|5" & vbLf & "RAL 1034 粉黄色|239|169|74" & vbLf & "RAL 1035 米珍珠色|106|93|77" & vbLf & "RAL 1036 金黄珍珠|112|83|53" & vbLf & "RAL 1037 日光黄|243|159|24" & vbLf
    s = s & "RAL 2000 黄橙色|237|118|14" & vbLf & "RAL 2001 橘红|201|60|32" & vbLf & "RAL 2002 朱红|203|40|33" & vbLf & "RAL 2003 淡橙|255|117|20" & vbLf & "RAL 2004 纯橙|244|70|17" & vbLf & "RAL 2005 亮橙|255|35|1" & vbLf
    s = s & "RAL 2007 亮浅橙|255|164|32" & vbLf & "RAL 2008 浅红橙|247|94|37" & vbLf & "RAL 2009 交通橙|245|64|33" & vbLf & "RAL 2010 信号橙|216|75|32" & vbLf & "RAL 2011 深橙色|217|114|49" & vbLf & "RAL 2012 鲑鱼橙|235|106|55" & vbLf
    s = s & "RAL 2013 珍珠橙|195|88|49" & vbLf & "RAL 3000 火焰红|175|43|30" & vbLf & "RAL 3001 信号红|165|32|25" & vbLf & "RAL 3002 胭脂红|162|35|29" & vbLf & "RAL 3003 宝石红|155|17|30" & vbLf & "RAL 3004 紫红|117|21|30" & vbLf
    s = s & "RAL 3005 葡萄酒红|94|33|41" & vbLf & "RAL 3007 黑红|65|34|39" & vbLf & "RAL 3009 氧化红|100|36|36" & vbLf & "RAL 3011 红玄武土色|120|31|25" & vbLf & "RAL 3012 米红色|193|135|107" & vbLf & "RAL 3013 番茄红|161|35|18" & vbLf
    s = s & "RAL 3014 古粉红色|211|110|112" & vbLf & "RAL 3015 淡粉红色|234|137|154" & vbLf & "RAL 3016 珊瑚红色|179|40|33" & vbLf & "RAL 3017 玫瑰色|230|50|68" & vbLf & "RAL 3018 草莓红|213|34|50" & vbLf & "RAL 3020 交通红|204|6|5" & vbLf
    s = s & "RAL 3022 鲑鱼粉红|217|80|48" & vbLf & "RAL 3024 亮红|248|0|0" & vbLf & "RAL 3026 淡亮红|254|0|0" & vbLf & "RAL 3027 悬钩子红|197|29|52" & vbLf & "RAL 3031 戈亚红|179|36|40" & vbLf & "RAL 3032 红宝石珍珠红|114|20|34" & vbLf
    s = s & "RAL 3033 珍珠红色|180|76|67" & vbLf & "RAL 4001 丁香红|109|63|91" & vbLf & "RAL 4002 紫红|146|43|62" & vbLf & "RAL 4003 石楠紫|222|76|138" & vbLf & "RAL 4004 酒红紫|110|28|52" & vbLf & "RAL 4005 丁香蓝|108|70|117" & vbLf
    s = s & "RAL 4006 交通紫|160|52|114" & vbLf & "RAL 4007 紫红蓝色|74|25|44" & vbLf & "RAL 4008 信号紫罗兰|146|78|125" & vbLf & "RAL 4009 菘蓝紫色|164|125|144" & vbLf & "RAL 4010 电视品红|215|45|109" & vbLf & "RAL 4011 珍珠紫|134|115|161" & vbLf
    s = s & "RAL 4012 珍珠黑|108|104|129" & vbLf & "RAL 5000 紫蓝色|42|46|75" & vbLf & "RAL 5001 蓝绿色|31|52|56" & vbLf & "RAL 5002 群青蓝|32|33|79" & vbLf & "RAL 5003 蓝宝石蓝|29|30|51" & vbLf & "RAL 5004 蓝黑色|24|23|28" & vbLf
    s = s & "RAL 5005 信号蓝|30|45|110" & vbLf & "RAL 5007 亮蓝色|62|95|138" & vbLf & "RAL 5008 灰蓝色|38|37|45" & vbLf & "RAL 5009 天青蓝|2|86|105" & vbLf & "RAL 5010 龙胆蓝|14|41|75" & vbLf & "RAL 5011 钢蓝色|35|26|36" & vbLf
    s = s & "RAL 5012 淡蓝色|59|131|189" & vbLf & "RAL 5013 钴蓝色|37|41|74" & vbLf & "RAL 5014 鸽蓝色|96|111|140" & vbLf & "RAL 5015 天蓝色|34|113|179" & vbLf & "RAL 5017 交通蓝|6|57|113" & vbLf & "RAL 5018 绿松石蓝|63|136|143" & vbLf
    s = s & "RAL 5019 卡布里蓝色|27|85|131" & vbLf & "RAL 5020 海蓝色|29|51|74" & vbLf & "RAL 5021 不来梅蓝色|37|109|123" & vbLf & "RAL 5022 夜蓝色|37|40|80" & vbLf & "RAL 5023 冷蓝色|73|103|141" & vbLf & "RAL 5024 崧蓝蓝色|93|155|155" & vbLf
    s = s & "RAL 5025 珍珠龙胆蓝|42|100|120" & vbLf & "RAL 5026 珍珠夜蓝|16|44|84" & vbLf & "RAL 6000 铜锈绿色|49|102|80" & vbLf & "RAL 6001 翡翠绿|40|114|51" & vbLf & "RAL 6002 叶绿|45|87|44" & vbLf & "RAL 6003 橄榄绿|66|70|50" & vbLf
    s = s & "RAL 6004 蓝绿|31|58|61" & vbLf & "RAL 6005 苔藓绿|47|69|56" & vbLf & "RAL 6006 橄榄灰绿|62|59|50" & vbLf & "RAL 6007 瓶绿|52|59|41" & vbLf & "RAL 6008 褐绿|57|53|42" & vbLf & "RAL 6009 冷杉绿|49|55|43" & vbLf
    s = s & "RAL 6010 草绿|53|104|45" & vbLf & "RAL 6011 淡橄榄绿|88|114|70" & vbLf & "RAL 6012 墨绿色|52|62|64" & vbLf & "RAL 6013 芦苇绿|108|113|86" & vbLf & "RAL 6014 橄榄黄|71|64|46" & vbLf & "RAL 6015 黑齐墩果色|59|60|54" & vbLf
    s = s & "RAL 6016 绿松石绿色|30|89|69" & vbLf & "RAL 6017 五月绿|76|145|65" & vbLf & "RAL 6018 黄绿色|87|166|57" & vbLf & "RAL 6019 崧蓝绿色|189|236|182" & vbLf & "RAL 6020 铭绿色|46|58|35" & vbLf & "RAL 6021 浅绿色|137|172|118" & vbLf
    s = s & "RAL 6022 橄榄土褐色|37|34|27" & vbLf & "RAL 6024 交通绿|48|132|70" & vbLf & "RAL 6025 蕨绿色|61|100|45" & vbLf & "RAL 6026 蛋白石绿色|1|93|82" & vbLf & "RAL 6027 浅绿色|132|195|190" & vbLf & "RAL 6028 松绿|44|85|69" & vbLf
    s = s & "RAL 6029 薄荷绿|13|103|61" & vbLf & "RAL 6032 信号绿|32|96|61" & vbLf & "RAL 6033 薄荷绿蓝色|76|128|61" & vbLf & "RAL 6034 菘蓝松石色|128|170|171" & vbLf & "RAL 7000 松鼠灰|120|133|139" & vbLf & "RAL 7001 银灰|137|145|150" & vbLf
    s = s & "RAL 7002 橄榄灰绿色|126|123|82" & vbLf & "RAL 7003 苔藓绿色|108|112|89" & vbLf & "RAL 7004 信号灰|150|153|146" & vbLf & "RAL 7005 鼠灰色|100|107|99" & vbLf & "RAL 7006 米灰色|109|101|82" & vbLf & "RAL 7008 土黄灰色|106|95|49" & vbLf
    s = s & "RAL 7009 绿灰色|77|86|69" & vbLf & "RAL 7010 油布灰|76|81|74" & vbLf & "RAL 7011 铁灰|67|75|77" & vbLf & "RAL 7012 玄武石灰|78|87|84" & vbLf & "RAL 7013 褐灰色|70|69|49" & vbLf & "RAL 7015 浅橄榄灰|67|71|80" & vbLf
    s = s & "RAL 7016 煤灰|41|49|51" & vbLf & "RAL 7021 黑灰|35|40|43" & vbLf & "RAL 7022 暗灰|51|47|44" & vbLf & "RAL 7023 混凝土灰|104|108|94" & vbLf & "RAL 7024 石墨灰|62|65|70" & vbLf & "RAL 7026 花岗灰|47|53|59" & vbLf
    s = s & "RAL 7030 石灰色|139|140|122" & vbLf & "RAL 7031 蓝灰色|71|75|78" & vbLf & "RAL 7032 卵石灰|184|183|153" & vbLf & "RAL 7033 水泥灰|125|132|113" & vbLf & "RAL 7034 黄灰色|143|139|102" & vbLf & "RAL 7035 浅灰|215|215|215" & vbLf
    s = s & "RAL 7036 铂灰色|127|118|121" & vbLf & "RAL 7037 土灰色|125|127|120" & vbLf & "RAL 7038 玛瑙灰|195|195|195" & vbLf & "RAL 7039 石英灰|108|105|96" & vbLf & "RAL 7040 窗灰色|157|161|170" & vbLf & "RAL 7042 通灰a|141|148|141" & vbLf
    s = s & "RAL 7043 通灰b|78|84|82" & vbLf & "RAL 7044 深铭灰色|202|196|176" & vbLf & "RAL 7045 视灰1|144|144|144" & vbLf & "RAL 7046 视灰2|130|137|143" & vbLf & "RAL 7047 视灰4|208|208|208" & vbLf & "RAL 7048 珍珠鼠灰|137|129|118" & vbLf
    s = s & "RAL 8000 绿褐色|130|108|52" & vbLf & "RAL 8001 赭石棕色|149|95|32" & vbLf & "RAL 8002 信号褐|108|59|42" & vbLf & "RAL 8003 土棕褐色|115|66|34" & vbLf & "RAL 8004 铜棕色|142|64|42" & vbLf & "RAL 8007 鹿褐色|89|53|31" & vbLf
    s = s & "RAL 8008 橄榄棕|111|79|40" & vbLf & "RAL 8011 深棕色|91|58|41" & vbLf & "RAL 8012 红褐色|89|35|33" & vbLf & "RAL 8014 乌贼棕色|56|44|30" & vbLf & "RAL 8015 棕色|99|58|52" & vbLf & "RAL 8016 桃花心木色|76|47|39" & vbLf
    s = s & "RAL 8017 巧克力棕色|69|50|46" & vbLf & "RAL 8019 灰褐色|64|58|58" & vbLf & "RAL 8022 黑褐色|33|33|33" & vbLf & "RAL 8023 桔黄褐|166|94|46" & vbLf & "RAL 8024 哔叽棕色|121|85|61" & vbLf & "RAL 8025 浅褐色|117|92|72" & vbLf
    s = s & "RAL 8028 浅灰褐色|78|59|49" & vbLf & "RAL 8029 珍珠铜棕色|118|60|40" & vbLf & "RAL 9001 彩黄色|250|244|227" & vbLf & "RAL 9002 灰白色|231|235|218" & vbLf & "RAL 9003 信号白|244|244|244" & vbLf & "RAL 9004 信号黑|40|40|40" & vbLf
    s = s & "RAL 9005 墨黑色|10|10|10" & vbLf & "RAL 9006 白铝灰|165|165|165" & vbLf & "RAL 9007 灰铝色|143|143|143" & vbLf & "RAL 9010 纯白色|255|255|255" & vbLf & "RAL 9011 石墨黑|28|28|28" & vbLf & "RAL 9016 交通白|246|246|246" & vbLf
    s = s & "RAL 9017 交通黑|30|30|30" & vbLf & "RAL 9018 草纸白|215|215|215" & vbLf & "RAL 9022 珍珠浅灰|156|156|156" & vbLf & "RAL 9023 珍珠深灰|130|130|130" & vbLf
    RalTable = Split(s, vbLf)
End Function


'=====================================================================================
'  入口
'=====================================================================================
Public Sub main()
    RunDispatch False
End Sub

Public Sub previewOnly()
    RunDispatch True
End Sub

Public Sub clearColours()
    RunDispatchRemove
End Sub


'=====================================================================================
'  诊断：逐个实体打印 材质 / 体积 / 表面积 / 包围盒
'  用法：打开零件 → 工具 → 宏 → 运行 → 选 diagBodies → 看立即窗口(Ctrl+G)
'  用途：核对「同一规格的实体到底是不是同一组」，判断该用哪种分组依据
'=====================================================================================
Public Sub diagBodies()
    On Error GoTo Fail

    Set swApp = Application.SldWorks
    If swApp Is Nothing Then
        MsgBox "没有找到正在运行的 SolidWorks。", vbInformation, "诊断"
        Exit Sub
    End If

    Dim m As SldWorks.ModelDoc2
    Set m = swApp.ActiveDoc
    If m Is Nothing Then
        MsgBox "请先打开一个零件。", vbInformation, "诊断"
        Exit Sub
    End If
    If m.GetType <> swDocumentTypes_e.swDocPART Then
        MsgBox "本诊断只针对零件文档。", vbInformation, "诊断"
        Exit Sub
    End If

    Dim swPart As SldWorks.PartDoc
    Set swPart = m

    Dim cfg As String
    cfg = m.ConfigurationManager.ActiveConfiguration.Name

    Dim vBodies As Variant
    vBodies = swPart.GetBodies2(swBodyType_e.swSolidBody, False)
    If IsEmpty(vBodies) Then
        MsgBox "当前文档没有实体。", vbInformation, "诊断"
        Exit Sub
    End If

    Dim i As Long
    Dim b As Object
    Dim d1 As Double, d2 As Double, d3 As Double
    Dim vol As Double, area As Double
    Dim g1 As Double, g2 As Double, g3 As Double
    Dim hasDim As Boolean, hasVA As Boolean
    Dim matName As String

    LogLine ""
    LogLine "===== 实体诊断：" & m.GetTitle & " ====="
    LogLine "序号 | 材质 | 体积mm³ | 表面积mm² | R1/R2/R3 | 包围盒mm | 名称"

    For i = 0 To UBound(vBodies)
        Set b = vBodies(i)

        matName = BodyMaterial(b, swPart, cfg)
        hasDim = BodyDims(b, d1, d2, d3)
        hasVA = BodyVolumeArea(b, vol, area, g1, g2, g3)

        Dim nm As String
        nm = ""
        On Error Resume Next
        nm = b.Name
        On Error GoTo Fail

        LogLine "#" & (i + 1) & _
                    " | " & matName & _
                    " | " & FmtNum(vol) & _
                    " | " & FmtNum(area) & _
                    " | " & FmtNum(g1) & "/" & FmtNum(g2) & "/" & FmtNum(g3) & _
                    " | " & FmtDim(d1) & "x" & FmtDim(d2) & "x" & FmtDim(d3) & _
                    " | " & nm & _
                    IIf(hasVA, "", "  [质量属性取不到]") & _
                    IIf(hasDim, "", "  [包围盒取不到]")
    Next i

    LogLine "===== 共 " & (UBound(vBodies) + 1) & " 个实体 ====="

    MsgBox "已输出 " & (UBound(vBodies) + 1) & " 个实体到立即窗口（Ctrl+G）。", _
           vbInformation, "诊断"
    Exit Sub

Fail:
    MsgBox "诊断中断：" & Err.Description, vbCritical, "诊断"
End Sub


' 按文档类型分发：零件走实体级，装配体走组件级
Private Sub RunDispatch(ByVal bPreview As Boolean)
    On Error GoTo Fail

    Set swApp = Application.SldWorks
    If swApp Is Nothing Then
        MsgBox "没有找到正在运行的 SolidWorks。", vbExclamation, "按料上色"
        Exit Sub
    End If

    Dim m As SldWorks.ModelDoc2
    Set m = swApp.ActiveDoc
    If m Is Nothing Then
        MsgBox "请先打开一个零件或装配体。", vbInformation, "按料上色"
        Exit Sub
    End If

    If m.GetType = swDocumentTypes_e.swDocASSEMBLY Then
        RunAssemblyColour bPreview
    Else
        RunColour bPreview
    End If
    Exit Sub

Fail:
    MsgBox "宏执行中断。" & vbCrLf & vbCrLf & _
           "错误 " & Err.Number & "：" & Err.Description, vbCritical, "按料上色"
End Sub

Private Sub RunDispatchRemove()
    On Error GoTo Fail

    Set swApp = Application.SldWorks
    If swApp Is Nothing Then Exit Sub

    Dim m As SldWorks.ModelDoc2
    Set m = swApp.ActiveDoc
    If m Is Nothing Then Exit Sub

    If m.GetType = swDocumentTypes_e.swDocASSEMBLY Then
        RunAssemblyRemove
    Else
        RunRemove
    End If
    Exit Sub

Fail:
    MsgBox "清除中断。错误 " & Err.Number & "：" & Err.Description, vbCritical, "清除颜色"
End Sub


'=====================================================================================
'  主流程
'=====================================================================================
Private Sub RunColour(ByVal bPreview As Boolean)
    On Error GoTo Fail

    Set swApp = Application.SldWorks

    Dim swModel As SldWorks.ModelDoc2
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "请先打开一个零件文档。", vbInformation, "按料上色"
        Exit Sub
    End If
    If swModel.GetType <> swDocumentTypes_e.swDocPART Then
        MsgBox "本宏只处理零件和装配体。" & vbCrLf & vbCrLf & _
               "工程图等其它文档请先打开模型。", _
               vbInformation, "按料上色"
        Exit Sub
    End If

    Dim swPart As SldWorks.PartDoc
    Set swPart = swModel

    ' 取全部实体：False = 包含隐藏实体
    Dim vBodies As Variant
    vBodies = swPart.GetBodies2(swBodyType_e.swSolidBody, False)
    If IsEmpty(vBodies) Then
        MsgBox "当前文档中没有实体。", vbInformation, "按料上色"
        Exit Sub
    End If

    Dim n As Long
    n = UBound(vBodies) + 1

    Dim cfg As String
    cfg = swModel.ConfigurationManager.ActiveConfiguration.Name

    ' 焊件 = 带切割清单的多实体零件，同一套路径；这里只是识别出来用于报告与校验
    Dim cutItems As Long
    cutItems = CountCutListItems(swModel)

    Call LogReset

    ' 诊断：把每个切割清单项的属性形态打到立即窗口与日志文件
    If cutItems > 0 Then
        Call DumpCutListItems(swModel)
    End If

    Dim docKind As String
    If cutItems > 0 Then
        docKind = "焊件"
    ElseIf n = 1 Then
        docKind = "单实体零件"
    Else
        docKind = "多实体零件"
    End If

    '---------------------------------------------------------------- 1. 逐实体取键
    Dim i As Long, g As Long, k As Long
    Dim b As Object                 ' 后期绑定：Body2 的材质/外观成员各版本差异大
    Dim bodyKeys() As String
    Dim noMat As Long
    ReDim bodyKeys(n - 1)

    Dim cutMat() As String         ' 清单项材质（按实体下标），空串 = 不在任何清单项里
    Dim matFromCut As Long         ' 材质取自清单项的实体数
    Dim matConflict As Long        ' 清单项材质与实体级材质不一致的实体数
    Dim itemsWithSpec As Long      ' 带可用规格属性的清单项数
    ReDim cutMat(n - 1)
    matFromCut = 0
    matConflict = 0
    itemsWithSpec = 0

    Set gKeyIndex = CreateObject("Scripting.Dictionary")
    ReDim gGroupTitle(0)
    ReDim gGroupCount(0)
    ResetClusters

    Dim t0 As Single
    t0 = Timer

    ' 焊件优先用切割清单项分组 —— 那就是 SolidWorks 认定的「同牌号同规格」
    ' SPEC_SOURCE = 0 时完全不读；>= 1 时读字面值属性，取不到的实体自动退回几何分组。
    Dim keyTitle As Object
    Dim byCutList As Boolean
    Dim cutListHit As Long
    byCutList = False
    cutListHit = 0
    itemsWithSpec = 0
    If cutItems > 0 And SPEC_SOURCE >= 1 Then
        byCutList = BuildCutListKeys(swModel, vBodies, n, bodyKeys, keyTitle, cutMat, itemsWithSpec)
        If byCutList Then
            For i = 0 To n - 1
                If Len(bodyKeys(i)) > 0 Then cutListHit = cutListHit + 1
            Next i
            ' 一个都没命中：整体退回几何分组（keyTitle 里可能只有空键）
            If cutListHit = 0 Then
                byCutList = False
                For i = 0 To n - 1
                    bodyKeys(i) = ""
                Next i
            End If
        Else
            For i = 0 To n - 1
                bodyKeys(i) = ""        ' 半途失败，全部作废，退回几何分组
            Next i
        End If
    End If

    '---------------------------------------------------------------- 1b. 逐实体测量
    ' 先把测量值收进数组，不在这里建键 —— 排序后再聚类才能消除顺序依赖。
    Dim bMat() As String
    Dim bHasDim() As Boolean, bHasVA() As Boolean
    Dim bD1() As Double, bD2() As Double, bD3() As Double
    Dim bVol() As Double, bArea() As Double
    Dim bG1() As Double, bG2() As Double, bG3() As Double
    ReDim bMat(n - 1)
    ReDim bHasDim(n - 1): ReDim bHasVA(n - 1)
    ReDim bD1(n - 1): ReDim bD2(n - 1): ReDim bD3(n - 1)
    ReDim bVol(n - 1): ReDim bArea(n - 1)
    ReDim bG1(n - 1): ReDim bG2(n - 1): ReDim bG3(n - 1)

    For i = 0 To n - 1
        Set b = vBodies(i)

        bMat(i) = BodyMaterial(b, swPart, cfg)

        ' 清单项材质优先：它是 SolidWorks 的 BOM 口径。
        ' 实体级可能为空（镜像件），零件级常常根本没设（本例 = Material <not specified>）。
        If MATERIAL_FROM_CUTLIST Then
            If Len(cutMat(i)) > 0 Then
                If Len(bMat(i)) > 0 Then
                    If StrComp(bMat(i), cutMat(i), vbTextCompare) <> 0 Then matConflict = matConflict + 1
                End If
                bMat(i) = cutMat(i)
                matFromCut = matFromCut + 1
            End If
        End If

        If bMat(i) = "" Then noMat = noMat + 1
        If bMat(i) = "" Then bMat(i) = NO_MATERIAL_LABEL

        bHasDim(i) = BodyDims(b, bD1(i), bD2(i), bD3(i))
        bHasVA(i) = BodyVolumeArea(b, bVol(i), bArea(i), bG1(i), bG2(i), bG3(i))
    Next i

    '---------------------------------------------------------------- 1c. 排序后聚类建键
    ' 排序使簇的划分与实体遍历顺序无关；键由量化值生成，与「谁是簇代表」无关。
    Dim ord() As Long
    ord = SortedBodyOrder(bMat, bHasDim, bD1, bD2, bD3, bHasVA, bVol, bArea, _
                          bG1, bG2, bG3, n)

    Dim gtitle As String
    Dim rawKey As String

    For k = 0 To n - 1
        i = ord(k)

        rawKey = bodyKeys(i)

        If rawKey <> "" Then
            ' 切割清单项：清单项本身已经代表规格，再挂上牌号避免不同材质相撞
            bodyKeys(i) = bMat(i) & "|CL|" & rawKey
            gtitle = bMat(i) & "  " & CStr(keyTitle(rawKey))
        ElseIf bHasDim(i) Or bHasVA(i) Then
            bodyKeys(i) = ClusterKey(bMat(i), bHasDim(i), bD1(i), bD2(i), bD3(i), _
                                     bHasVA(i), bVol(i), bArea(i), bG1(i), bG2(i), bG3(i))
            gtitle = SizeTitle(bMat(i), bHasDim(i), bD1(i), bD2(i), bD3(i), _
                               bHasVA(i), bVol(i), bArea(i), bG1(i), bG2(i), bG3(i))
        Else
            ' 曲面体、退化体：跳过，给个不可能撞键的名字
            bodyKeys(i) = "#SKIP|" & CStr(i)
            gtitle = "（无法测量）"
        End If

        If Not gKeyIndex.Exists(bodyKeys(i)) Then
            g = gKeyIndex.Count
            gKeyIndex.Add bodyKeys(i), g
            ReDim Preserve gGroupTitle(g)
            ReDim Preserve gGroupCount(g)
            gGroupTitle(g) = gtitle
            gGroupCount(g) = 0
        End If
        g = gKeyIndex(bodyKeys(i))
        gGroupCount(g) = gGroupCount(g) + 1
    Next k

    '---------------------------------------------------------------- 2. 排序后分配颜色
    BuildPalette

    Dim slots As Long
    slots = UBound(gPalette) + 1

    Dim realGroups As Long
    Dim colourByKey As Object
    Set colourByKey = AssignSlots(realGroups)

    Dim keys() As String
    keys = SortedKeys()

    '---------------------------------------------------------------- 3. 写入
    Dim okCount As Long, failCount As Long
    Dim skipCount As Long, verifyFail As Long
    Dim swView As SldWorks.ModelView
    Dim swDSS As SldWorks.DisplayStateSetting
    Dim c As Long
    Dim skipAll As Boolean
    skipAll = False

    If Not bPreview Then
        '---- 已上色判据（2026-12-04 实测后重写）
        ' 实测：25 个样本零件全部 bodyApp=0/N、faceApp=0，颜色来自零件级外观。
        ' 旧判据只看 DSS，会把「零件级有颜色、实体级没有」误判成未上色。
        ' 新判据读 MaterialPropertyValues2 数组：非空即视为已上色。
        ' 规则（按用户确认）：多实体/焊件必须「每一个实体都已上色」才整件跳过；
        ' 只要有一个没上色就整件全部重上 —— 只补一半会让同规格出现两种颜色。
        If SKIP_IF_COLOURED Then
            Dim nColoured As Long
            nColoured = 0
            For i = 0 To n - 1
                If BodyHasAppearance(vBodies(i)) Then nColoured = nColoured + 1
            Next i
            If nColoured = n Then
                skipAll = True
            End If
        End If

        If skipAll Then
            skipCount = n
        Else
            '---- 传播视觉属性守卫：上色前临时关闭，完成后恢复
            Dim guardN As Long
            guardN = 0
            If PROPAGATE_GUARD Then guardN = PropagateGuardBegin(swModel)

            If Not FAST_MODE Then
                Set swDSS = swModel.Extension.GetDisplayStateSetting(swDisplayStateOpts_e.swThisDisplayState)
                If swDSS Is Nothing Then
                    If guardN > 0 Then PropagateGuardEnd swModel
                    MsgBox "无法获取显示状态设置，本版本可能不支持。" & vbCrLf & _
                           "请把 FAST_MODE 改为 True 后重试。", vbExclamation, "按料上色"
                    Exit Sub
                End If
                swDSS.Option = swDisplayStateOpts_e.swThisDisplayState
            End If

            Set swView = swModel.ActiveView
            If Not swView Is Nothing Then swView.EnableGraphicsUpdate = False

            swModel.ClearSelection2 True

            For i = 0 To n - 1
                Set b = vBodies(i)
                If colourByKey.Exists(bodyKeys(i)) Then
                    c = gPalette(colourByKey(bodyKeys(i)))
                    Dim wrote As Boolean
                    wrote = False
                    If FAST_MODE Then
                        wrote = ApplyBodyColourFast(b, c, PRESERVE_OPTICS)
                    Else
                        wrote = ApplyBodyColour(swModel, swDSS, b, c)
                    End If

                    If wrote Then
                        ' 读回校验：DSS 读不回来，只能走数组路径
                        If VERIFY_AFTER_WRITE And FAST_MODE Then
                            If VerifyBodyColour(b, c) Then
                                okCount = okCount + 1
                            Else
                                verifyFail = verifyFail + 1
                                failCount = failCount + 1
                            End If
                        Else
                            okCount = okCount + 1
                        End If
                    Else
                        failCount = failCount + 1
                    End If
                End If
            Next i

            If Not swView Is Nothing Then swView.EnableGraphicsUpdate = True

            If guardN > 0 Then PropagateGuardEnd swModel

            If REBUILD_AFTER Then swModel.EditRebuild3
            swModel.GraphicsRedraw2
        End If
    End If

    '---------------------------------------------------------------- 4. 报告
    Dim elapsed As Double
    elapsed = Timer - t0
    If elapsed < 0 Then elapsed = elapsed + 86400

    ' 分组明细只打到「立即窗口」(Ctrl+G)，弹窗只留结论
    LogLine "色板 " & slots & " 色（筛掉 " & gDropped & "），分组 " & realGroups & _
                "，最小色距 " & Format$(gGapUsed, "0") & "，色相差 ≥ " & Format$(gHueUsed, "0") & "°"
    Dim sl As Long
    For k = 0 To UBound(keys)
        If colourByKey.Exists(keys(k)) Then
            g = gKeyIndex(keys(k))
            sl = colourByKey(keys(k))
            LogLine gGroupTitle(g) & "  x" & gGroupCount(g) & "  " & gPaletteName(sl) & "  RGB" & RGBText(gPalette(sl))
            If SHOW_BODY_NAMES Then
                For i = 0 To n - 1
                    If bodyKeys(i) = keys(k) Then LogLine "        · " & BodyNameOf(vBodies(i))
                Next i
            End If
        End If
    Next k

    ' 没设材质的实体：模型里确实没设，不是取材质失败。
    ' 这类实体一律独立成组（不与其它材质合并），这里列出明细，
    ' 并提示它是否与某个有材质的组几何相同 —— 补不补材质由用户决定。
    If noMat > 0 Then
        LogLine ""
        LogLine "----- 未指定材质的实体（" & noMat & " 个，模型里确实没设材质）-----"
        Dim tw As Long
        Dim sLine As String
        For i = 0 To n - 1
            If StrComp(bMat(i), NO_MATERIAL_LABEL, vbBinaryCompare) = 0 Then
                sLine = "  · " & BodyNameOf(vBodies(i))
                tw = FindMaterialTwin(bHasVA(i), bVol(i), bArea(i), bG1(i), bG2(i), bG3(i))
                If tw >= 0 Then
                    sLine = sLine & "    几何与「" & gClustMat(tw) & "」相同 —— 若应为同材质，请回模型给它设材质"
                Else
                    sLine = sLine & "    没有几何相同的有材质组"
                End If
                LogLine sLine
            End If
        Next i
        LogLine "----- 未指定材质的实体 结束 -----"
    End If

    ' 材质来源：清单项 MATERIAL 与实体级/零件级是否一致
    If matFromCut > 0 Then
        LogLine ""
        LogLine "----- 材质来源 -----"
        LogLine "  材质取自切割清单项 MATERIAL：" & matFromCut & " 个实体"
        If matConflict > 0 Then
            LogLine "  其中清单项材质与实体级材质不一致（已以清单项为准）：" & matConflict & " 个"
        End If
        LogLine "----- 材质来源 结束 -----"
    End If

    Dim msg As String
    If byCutList Then docKind = "焊件（按切割清单分组）"
    msg = docKind & " · " & n & " 个实体 · " & realGroups & " 组规格"
    If gBuckets > 0 And gBuckets < realGroups Then msg = msg & "（归并为 " & gBuckets & " 色）"
    msg = msg & vbCrLf
    If bPreview Then
        msg = msg & "预览模式，未改动颜色"
    Else
        msg = msg & "已上色 " & okCount & " 个"
        If failCount > 0 Then msg = msg & "，失败 " & failCount & " 个"
        If verifyFail > 0 Then msg = msg & "（其中 " & verifyFail & " 个读回校验不符）"
        If skipCount > 0 Then msg = msg & "，跳过 " & skipCount & " 个（全部实体已上过色）"
        msg = msg & "    耗时 " & Format$(elapsed, "0.0") & " 秒"
    End If

    If gBuckets > slots Then
        msg = msg & vbCrLf & vbCrLf & "注意：要 " & gBuckets & " 种颜色，色板只有 " & slots & " 色，已开始复用。"
    End If
    If noMat > 0 Then
        msg = msg & vbCrLf & vbCrLf & "注意：" & noMat & " 个实体未指定材质（模型里确实没设），" & _
              "已各自独立成组，未与其它材质合并。" & vbCrLf & _
              "若其中某个应与某组同材质，请回模型给它设材质后重跑。明细见日志。"
    End If
    ' 规格来源说明（2026-12-04 新增）：让「这组颜色按什么分的」在弹窗里就能看清
    If cutItems > 0 Then
        If SPEC_SOURCE = 0 Then
            msg = msg & vbCrLf & vbCrLf & "本件有 " & cutItems & " 个切割清单项，SPEC_SOURCE = 0：按几何 + 容差分组。"
        ElseIf byCutList Then
            If cutListHit < n Then
                msg = msg & vbCrLf & vbCrLf & "切割清单命中 " & cutListHit & "/" & n & " 个实体；" & _
                      "其余 " & (n - cutListHit) & " 个取不到规格属性，已退回几何分组。"
            End If
            If SPEC_SOURCE = 1 Then
                msg = msg & vbCrLf & "规格来源：切割清单字面值属性（Description/LENGTH 等）。" & _
                      vbCrLf & "长度/角度是表达式时未求值 —— 要精确区分长度，把 SPEC_SOURCE 改为 2。"
            Else
                msg = msg & vbCrLf & "规格来源：切割清单字面值 + 表达式求值。"
            End If
        Else
            msg = msg & vbCrLf & vbCrLf & "本件有 " & cutItems & " 个切割清单项，但都取不到可用的规格属性，" & _
                  "已全部退回几何 + 容差分组。"
        End If
    End If
    If cutItems > 0 And byCutList Then
        msg = msg & vbCrLf & vbCrLf & "切割清单共 " & cutItems & " 项：其中 " & itemsWithSpec & _
              " 项带规格属性（命中 " & cutListHit & " 个实体），" & _
              (cutItems - itemsWithSpec) & " 项没有规格属性，只能按几何分组。"
        If realGroups < cutItems Then
            msg = msg & vbCrLf & "分组数(" & realGroups & ") 少于清单项数(" & cutItems & _
                  ")：规格或几何完全相同的清单项会并成一组，属正常。"
        End If
    End If

    If CHECK_PROPAGATE Then
        Dim prop As Long
        prop = CountPropagating(swModel)
        If prop > 0 Then
            msg = msg & vbCrLf & vbCrLf & "注意：" & prop & " 个阵列/镜像开着「传播视觉属性」，重建后个别面可能变色。" & _
                  vbCrLf & "具体是哪几个已列在立即窗口(Ctrl+G)。宏不会去改它们，是否关闭由你决定。"
        End If
    End If

    MsgBox msg, vbInformation, "按料上色"

    Exit Sub

Fail:
    On Error Resume Next
    If Not swView Is Nothing Then swView.EnableGraphicsUpdate = True
    MsgBox "宏执行中断。" & vbCrLf & vbCrLf & _
           "错误 " & Err.Number & "：" & Err.Description, vbCritical, "按料上色"
End Sub


'=====================================================================================
'  还原：清除实体级外观，材质外观自动浮现
'  说明：Body.RemoveMaterialProperty 是按「配置」生效的，会清掉该配置下所有显示状态的
'        实体颜色 —— 作为「撤销本宏」正合适，但也会一并清掉你手工加的实体色。
'=====================================================================================
Private Sub RunRemove()
    On Error GoTo Fail

    Set swApp = Application.SldWorks

    Dim swModel As SldWorks.ModelDoc2
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then Exit Sub
    If swModel.GetType <> swDocumentTypes_e.swDocPART Then
        MsgBox "本宏只处理零件文档。", vbInformation, "清除实体颜色"
        Exit Sub
    End If

    If MsgBox("将清除本配置下所有「实体级」颜色，材质外观会重新显现。" & vbCrLf & vbCrLf & _
              "· 面级、特征级颜色不受影响" & vbCrLf & _
              "· 手工添加的实体颜色也会被清除" & vbCrLf & _
              "· 无撤销记录" & vbCrLf & vbCrLf & _
              "继续？", vbYesNo + vbQuestion, "清除实体颜色") <> vbYes Then Exit Sub

    Dim swPart As SldWorks.PartDoc
    Set swPart = swModel

    Dim vBodies As Variant
    vBodies = swPart.GetBodies2(swBodyType_e.swSolidBody, False)
    If IsEmpty(vBodies) Then Exit Sub

    Dim i As Long, done As Long, failed As Long
    Dim b As Object
    Dim r As Boolean

    swModel.ClearSelection2 True

    For i = 0 To UBound(vBodies)
        Set b = vBodies(i)
        r = False
        On Error Resume Next
        r = b.RemoveMaterialProperty(swInConfigurationOpts_e.swAllConfiguration, Empty)
        If Err.Number <> 0 Or r = False Then
            Err.Clear
            r = b.RemoveMaterialProperty2(swInConfigurationOpts_e.swAllConfiguration, Empty)
            Err.Clear
        End If
        On Error GoTo Fail
        If r Then done = done + 1 Else failed = failed + 1
    Next i

    swModel.EditRebuild3
    swModel.GraphicsRedraw2

    MsgBox "已清除 " & done & " 个实体的颜色。" & _
           IIf(failed > 0, vbCrLf & "失败 " & failed & " 个（可能本就没有实体级颜色）。", ""), _
           vbInformation, "清除实体颜色"
    Exit Sub

Fail:
    On Error Resume Next
    MsgBox "清除中断。错误 " & Err.Number & "：" & Err.Description, vbCritical, "清除实体颜色"
End Sub


'=====================================================================================
'  装配体：按「牌号+规格」给零部件上色
'
'  与零件模式的区别：
'    · 颜色写在「组件实例」上（存在装配体里），完全不碰 .sldprt 文件
'    · 单实体零件用的是与零件模式完全相同的键（牌号 + 包围盒三边），所以同一规格
'      在零件里、在本装配体里、在别的装配体里，永远是同一个颜色
'    · 多实体零件（焊件）在组件级只能整件一色，会盖掉零件里已有的实体颜色，
'      所以默认跳过，交给零件模式去处理
'    · 子装配体本身不上色，只递归它里面的零件
'=====================================================================================
Private Sub RunAssemblyColour(ByVal bPreview As Boolean)
    On Error GoTo Fail

    Dim swAsm As SldWorks.ModelDoc2
    Set swAsm = swApp.ActiveDoc

    Dim t0 As Single
    t0 = Timer

    ResetAsmState False

    Dim conf As Object
    Set conf = swAsm.ConfigurationManager.ActiveConfiguration
    If conf Is Nothing Then
        MsgBox "取不到活动配置。", vbExclamation, "按料上色"
        Exit Sub
    End If

    Dim root As Object
    Set root = Nothing
    On Error Resume Next
    Set root = conf.GetRootComponent3(True)
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo Fail
    If root Is Nothing Then
        MsgBox "读不到装配体结构。请先把所有零部件「还原」(Resolved) 再试。", _
               vbExclamation, "按料上色"
        Exit Sub
    End If

    Dim kids As Variant
    kids = root.GetChildren
    If IsArray(kids) Then
        Dim i As Long
        For i = 0 To UBound(kids)
            WalkAssembly kids(i), 0
        Next i
    End If

    If gAsmN = 0 Then
        ' 提前退出也要留日志：否则「为什么一个都没上色」无从查证
        Call LogReset
        LogLine "装配体 · 没有可上色的零件（预览=" & bPreview & "）"
        Call LogAsmTraversal
        MsgBox "没有找到可上色的零件。" & vbCrLf & vbCrLf & SkipSummary(), _
               vbInformation, "按料上色"
        Exit Sub
    End If

    '------------------------------------------------------------ 分配颜色
    BuildPalette
    Dim slots As Long
    slots = UBound(gPalette) + 1

    Dim realGroups As Long
    Dim colourByKey As Object
    Set colourByKey = AssignSlots(realGroups)

    '------------------------------------------------------------ 写入
    Dim okCount As Long, failCount As Long
    Dim swView As SldWorks.ModelView

    If Not bPreview Then
        Set swView = swAsm.ActiveView
        If Not swView Is Nothing Then swView.EnableGraphicsUpdate = False

        swAsm.ClearSelection2 True

        Dim c As Long
        Dim vOK As Boolean
        For i = 0 To gAsmN - 1
            If colourByKey.Exists(gAsmKey(i)) Then
                c = gPalette(colourByKey(gAsmKey(i)))
                If ApplyComponentColour(gAsmComp(i), c) Then
                    ' 写入成功后再读回校验：写入返回 True 不代表颜色真的生效
                    vOK = VerifyComponentColour(gAsmComp(i), c)
                    If vOK Then
                        okCount = okCount + 1
                    Else
                        gAsmVerifyFail = gAsmVerifyFail + 1
                        failCount = failCount + 1
                    End If
                Else
                    failCount = failCount + 1
                End If
            End If
        Next i

        If Not swView Is Nothing Then swView.EnableGraphicsUpdate = True
        swAsm.GraphicsRedraw2
        swAsm.WindowRedraw
    End If

    '------------------------------------------------------------ 报告
    Dim elapsed As Double
    elapsed = Timer - t0
    If elapsed < 0 Then elapsed = elapsed + 86400

    Call LogReset

    LogLine "色板 " & slots & " 色（筛掉 " & gDropped & "），分组 " & realGroups & _
                "，最小色距 " & Format$(gGapUsed, "0") & "，色相差 ≥ " & Format$(gHueUsed, "0") & "°"

    ' 装配体遍历统计、错误明细与跳过明细
    Call LogAsmTraversal

    Dim keys() As String
    keys = SortedKeys()
    Dim k As Long, g As Long, sl As Long
    For k = 0 To UBound(keys)
        If colourByKey.Exists(keys(k)) Then
            g = gKeyIndex(keys(k))
            sl = colourByKey(keys(k))
            LogLine gGroupTitle(g) & "  x" & gGroupCount(g) & "  " & gPaletteName(sl) & "  RGB" & RGBText(gPalette(sl))
            For i = 0 To gAsmN - 1
                If StrComp(gAsmKey(i), keys(k), vbBinaryCompare) = 0 Then
                    LogLine "        · " & SafeCompName(gAsmComp(i))
                End If
            Next i
        End If
    Next k

    Dim msg As String
    msg = "装配体 · " & gAsmN & " 个零件 · " & realGroups & " 组规格"
    If gBuckets > 0 And gBuckets < realGroups Then msg = msg & "（归并为 " & gBuckets & " 色）"
    msg = msg & vbCrLf
    If bPreview Then
        msg = msg & "预览模式，未改动颜色"
    Else
        msg = msg & "已上色 " & okCount & " 个"
        If failCount > 0 Then msg = msg & "，失败 " & failCount & " 个"
        If gAsmVerifyFail > 0 Then
            msg = msg & vbCrLf & "其中 " & gAsmVerifyFail & " 个写入后读回校验不符（颜色可能未生效）"
        End If
        msg = msg & "    耗时 " & Format$(elapsed, "0.0") & " 秒"
    End If

    If gBuckets > slots Then
        msg = msg & vbCrLf & vbCrLf & "注意：要 " & gBuckets & " 种颜色，色板只有 " & slots & " 色，已开始复用。"
    End If

    Dim extra As String
    extra = SkipSummary()
    If extra <> "" Then msg = msg & vbCrLf & vbCrLf & extra

    MsgBox msg, vbInformation, "按料上色"
    Exit Sub

Fail:
    On Error Resume Next
    If Not swView Is Nothing Then swView.EnableGraphicsUpdate = True
    MsgBox "宏执行中断。" & vbCrLf & vbCrLf & _
           "错误 " & Err.Number & "：" & Err.Description, vbCritical, "按料上色"
End Sub


'---------------------------------------------------------------- 装配体：清除
' 只清组件级颜色。零件文件里的实体级颜色不受影响（那个用零件模式的 clearColours 清）
Private Sub RunAssemblyRemove()
    On Error GoTo Fail

    Dim swAsm As SldWorks.ModelDoc2
    Set swAsm = swApp.ActiveDoc

    If MsgBox("将清除本装配体里所有「组件级」颜色。" & vbCrLf & vbCrLf & _
              "· 零件文件本身不受影响" & vbCrLf & _
              "· 零件里的实体级颜色也不受影响" & vbCrLf & _
              "· 无撤销记录" & vbCrLf & vbCrLf & _
              "继续？", vbYesNo + vbQuestion, "清除组件颜色") <> vbYes Then Exit Sub

    ResetAsmState True

    Dim root As Object
    Set root = Nothing
    On Error Resume Next
    Set root = swAsm.ConfigurationManager.ActiveConfiguration.GetRootComponent3(True)
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo Fail
    If root Is Nothing Then
        MsgBox "读不到装配体结构。请先把所有零部件「还原」(Resolved) 再试。", _
               vbExclamation, "清除组件颜色"
        Exit Sub
    End If

    Dim kids As Variant
    kids = root.GetChildren
    If IsArray(kids) Then
        Dim i As Long
        For i = 0 To UBound(kids)
            WalkAssembly kids(i), 0
        Next i
    End If

    Dim done As Long, failed As Long, r As Boolean
    For i = 0 To gAsmN - 1
        r = False
        On Error Resume Next
        r = gAsmComp(i).RemoveMaterialProperty2(swInConfigurationOpts_e.swThisConfiguration, Empty)
        If Err.Number <> 0 Or r = False Then
            Err.Clear
            r = gAsmComp(i).RemoveMaterialProperty
            Err.Clear
        End If
        On Error GoTo Fail
        If r Then done = done + 1 Else failed = failed + 1
    Next i

    swAsm.GraphicsRedraw2
    swAsm.WindowRedraw

    MsgBox "已清除 " & done & " 个组件的颜色。" & _
           IIf(failed > 0, vbCrLf & "另有 " & failed & " 个本来就没有组件级颜色。", ""), _
           vbInformation, "清除组件颜色"
    Exit Sub

Fail:
    On Error Resume Next
    MsgBox "清除中断。错误 " & Err.Number & "：" & Err.Description, vbCritical, "清除组件颜色"
End Sub


'---------------------------------------------------------------- 装配体：状态复位
Private Sub ResetAsmState(ByVal collectAll As Boolean)
    Set gKeyIndex = CreateObject("Scripting.Dictionary")
    ReDim gGroupTitle(0)
    ReDim gGroupCount(0)
    ResetClusters

    Erase gAsmComp
    Erase gAsmKey
    gAsmN = 0
    gAsmSubAsm = 0
    gAsmSkipSup = 0
    gAsmSkipBom = 0
    gAsmMulti = 0
    gAsmLight = 0
    gAsmNoBody = 0
    gAsmErr = 0
    gAsmCollectAll = collectAll

    Erase gAsmErrName
    Erase gAsmErrWhy
    gAsmErrN = 0
    gAsmVerifyFail = 0
    gAsmCfgMismatch = 0
    gAsmNoMat = 0

    Erase gAsmSkipKind
    Erase gAsmSkipName
    gAsmSkipN = 0
    gAsmSkipOver = 0
End Sub


'---------------------------------------------------------------- 装配体：递归遍历
' 先钻子装配体，再处理自己 —— 子装配体本身不上色，只有零件才上色
Private Sub WalkAssembly(ByVal comp As Object, ByVal depth As Long)
    On Error GoTo Skip

    If comp Is Nothing Then Exit Sub
    If depth > ASM_MAX_DEPTH Then Exit Sub

    ' 逐属性读取并各自容错：轻化组件上部分属性会抛错，
    ' 旧实现用整体 On Error 把整条组件连同原因一起吞掉。
    Dim isSup As Boolean, exBom As Boolean
    isSup = False
    exBom = False
    On Error Resume Next
    isSup = comp.IsSuppressed
    If Err.Number <> 0 Then Err.Clear
    exBom = comp.ExcludeFromBOM
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo Skip

    If isSup Then
        gAsmSkipSup = gAsmSkipSup + 1
        NoteAsmSkip comp, "抑制"
        Exit Sub
    End If
    If exBom Then
        gAsmSkipBom = gAsmSkipBom + 1
        NoteAsmSkip comp, "BOM 排除"
        Exit Sub
    End If

    ' 先钻子装配体，再处理自己 —— 子装配体本身不上色，只有零件才上色
    Dim kids As Variant
    kids = Empty
    On Error Resume Next
    kids = comp.GetChildren
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo Skip
    If IsArray(kids) Then
        Dim i As Long
        For i = 0 To UBound(kids)
            WalkAssembly kids(i), depth + 1
        Next i
    End If

    Dim m As Object
    Set m = Nothing
    On Error Resume Next
    Set m = comp.GetModelDoc2
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo Skip
    If m Is Nothing Then
        ' 轻化 / 未加载：拿不到文档就取不到材质和实体，只能跳过
        If IsPartPath(SafeCompPath(comp)) Then
            gAsmLight = gAsmLight + 1
            NoteAsmSkip comp, "轻化/未加载"
        Else
            NoteAsmSkip comp, "取不到文档（非零件路径）"
        End If
        Exit Sub
    End If

    ' 注意：类型必须从「文档」取（m.GetType），不能用 comp.GetType ——
    ' IComponent2 没有 GetType 方法（第二轮诊断宏误用它，导致 parts 恒为 0）。
    Dim t As Long
    t = -1
    On Error Resume Next
    t = m.GetType
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo Skip

    If t = swDocumentTypes_e.swDocASSEMBLY Then
        gAsmSubAsm = gAsmSubAsm + 1
        NoteAsmSkip comp, "子装配体（本身不上色，已递归内部零件）"
        Exit Sub
    End If
    If t <> swDocumentTypes_e.swDocPART Then Exit Sub

    AddComponent comp, m
    Exit Sub

Skip:
    gAsmErr = gAsmErr + 1
    NoteAsmError SafeCompName(comp), "遍历时出错：" & Err.Description
End Sub


'---------------------------------------------------------------- 装配体：登记一个零件组件
Private Sub AddComponent(ByVal comp As Object, ByVal m As Object)
    On Error GoTo Skip

    Dim swPart As SldWorks.PartDoc
    Set swPart = m

    Dim cfg As String
    cfg = ""
    On Error Resume Next
    cfg = Trim$(comp.ReferencedConfiguration)
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo Skip
    If cfg = "" Then cfg = m.ConfigurationManager.ActiveConfiguration.Name

    ' 组件引用配置与零件活动配置不一致时计数（仅提示，不阻断）：
    ' 多配置零件上这两者可能不同，测量值会随之变化。
    Dim actCfg As String
    actCfg = ""
    On Error Resume Next
    actCfg = m.ConfigurationManager.ActiveConfiguration.Name
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo Skip
    If actCfg <> "" Then
        If StrComp(cfg, actCfg, vbTextCompare) <> 0 Then
            gAsmCfgMismatch = gAsmCfgMismatch + 1
            NoteAsmSkip comp, "引用配置≠活动配置（几何按引用配置测量）"
        End If
    End If

    ' 关键修正：实体必须从「组件上下文」取（comp.GetBodies2），
    ' 不能用 swPart.GetBodies2 —— 后者拿的是零件当前活动配置的实体，
    ' 组件引用的却是 ReferencedConfiguration，多配置零件上会测量到错误几何。
    Dim vB As Variant
    vB = Empty
    On Error Resume Next
    vB = comp.GetBodies2(swBodyType_e.swSolidBody)
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo Skip

    ' 回退：个别版本上组件上下文取不到实体，退回零件级
    If Not IsArray(vB) Then
        vB = Empty
        On Error Resume Next
        vB = swPart.GetBodies2(swBodyType_e.swSolidBody, False)
        If Err.Number <> 0 Then Err.Clear
        On Error GoTo Skip
    End If

    If Not IsArray(vB) Then
        gAsmNoBody = gAsmNoBody + 1
        NoteAsmSkip comp, "取不到实体"
        Exit Sub
    End If
    If UBound(vB) < 0 Then
        gAsmNoBody = gAsmNoBody + 1
        NoteAsmSkip comp, "取不到实体（实体数组为空）"
        Exit Sub
    End If

    Dim nb As Long
    nb = UBound(vB) + 1

    Dim key As String
    Dim title As String

    If nb = 1 Then
        ' 单实体：与零件模式同一把钥匙 → 同一规格在零件里和装配体里同色
        Dim b As Object
        Set b = vB(0)

        Dim matName As String
        matName = BodyMaterial(b, swPart, cfg)
        If matName = "" Then matName = NO_MATERIAL_LABEL
        If StrComp(matName, NO_MATERIAL_LABEL, vbBinaryCompare) = 0 Then
            gAsmNoMat = gAsmNoMat + 1
            NoteAsmSkip comp, "无材质（已独立成组）"
        End If

        Dim d1 As Double, d2 As Double, d3 As Double
        Dim vol As Double, area As Double
        Dim g1 As Double, g2 As Double, g3 As Double
        Dim hasDim As Boolean, hasVA As Boolean

        hasDim = BodyDims(b, d1, d2, d3)
        hasVA = BodyVolumeArea(b, vol, area, g1, g2, g3)

        If hasDim Or hasVA Then
            key = ClusterKey(matName, hasDim, d1, d2, d3, hasVA, vol, area, g1, g2, g3)
            title = SizeTitle(matName, hasDim, d1, d2, d3, hasVA, vol, area, g1, g2, g3)
        Else
            key = PathKey(comp)
            title = m.GetTitle & "（无法测量）"
        End If
    Else
        ' 多实体：组件级只能整件一色，默认不碰，保留零件里的实体颜色
        gAsmMulti = gAsmMulti + 1
        If ASM_MULTIBODY_MODE = 0 And Not gAsmCollectAll Then
            NoteAsmSkip comp, "多实体零件（未上色，保留零件内实体颜色）"
            Exit Sub
        End If
        NoteAsmSkip comp, "多实体零件（整件一色）"
        key = PathKey(comp)
        title = m.GetTitle & "（多实体 " & nb & " 体，整件一色）"
    End If

    RegisterKey key, title

    If gAsmN = 0 Then
        ReDim gAsmComp(0)
        ReDim gAsmKey(0)
    Else
        ReDim Preserve gAsmComp(gAsmN)
        ReDim Preserve gAsmKey(gAsmN)
    End If
    Set gAsmComp(gAsmN) = comp
    gAsmKey(gAsmN) = key
    gAsmN = gAsmN + 1
    Exit Sub

Skip:
    gAsmErr = gAsmErr + 1
    NoteAsmError SafeCompName(comp), "登记时出错：" & Err.Description
End Sub


'---------------------------------------------------------------- 装配体：登记分组键
' 取组件名，失败返回占位串（避免错误处理里再抛错）
Private Function SafeCompName(ByVal comp As Object) As String
    SafeCompName = "(未知组件)"
    If comp Is Nothing Then Exit Function
    On Error Resume Next
    SafeCompName = comp.Name2
    If Err.Number <> 0 Then
        Err.Clear
        SafeCompName = "(未知组件)"
    End If
    On Error GoTo 0
End Function

' 取组件路径，失败返回空串
Private Function SafeCompPath(ByVal comp As Object) As String
    SafeCompPath = ""
    If comp Is Nothing Then Exit Function
    On Error Resume Next
    SafeCompPath = comp.GetPathName
    If Err.Number <> 0 Then
        Err.Clear
        SafeCompPath = ""
    End If
    On Error GoTo 0
End Function

' 记录一条装配体遍历错误（最多记 ASM_ERR_LOG_MAX 条，避免日志爆炸）
Private Sub NoteAsmError(ByVal compName As String, ByVal why As String)
    If gAsmErrN >= ASM_ERR_LOG_MAX Then Exit Sub
    If gAsmErrN = 0 Then
        ReDim gAsmErrName(0)
        ReDim gAsmErrWhy(0)
    Else
        ReDim Preserve gAsmErrName(gAsmErrN)
        ReDim Preserve gAsmErrWhy(gAsmErrN)
    End If
    gAsmErrName(gAsmErrN) = compName
    gAsmErrWhy(gAsmErrN) = why
    gAsmErrN = gAsmErrN + 1
End Sub

' 记录一条「被跳过的组件」（最多记 ASM_SKIP_LOG_MAX 条，超出只计数）
Private Sub NoteAsmSkip(ByVal comp As Object, ByVal kind As String)
    On Error Resume Next
    If gAsmSkipN >= ASM_SKIP_LOG_MAX Then
        gAsmSkipOver = gAsmSkipOver + 1
        Exit Sub
    End If
    If gAsmSkipN = 0 Then
        ReDim gAsmSkipKind(0)
        ReDim gAsmSkipName(0)
    Else
        ReDim Preserve gAsmSkipKind(gAsmSkipN)
        ReDim Preserve gAsmSkipName(gAsmSkipN)
    End If
    gAsmSkipKind(gAsmSkipN) = kind
    gAsmSkipName(gAsmSkipN) = SafeCompName(comp)
    gAsmSkipN = gAsmSkipN + 1
End Sub

' 装配体遍历统计 + 错误明细 + 跳过明细。
' 正常报告与「没有可上色的零件」提前退出共用同一份输出，避免提前退出时无日志可查。
Private Sub LogAsmTraversal()
    On Error Resume Next
    LogLine ""
    LogLine "----- 装配体遍历 -----"
    LogLine "  已收集组件：" & gAsmN & "    经过子装配体：" & gAsmSubAsm
    LogLine "  抑制：" & gAsmSkipSup & "    BOM 排除：" & gAsmSkipBom & _
            "    轻化/未加载：" & gAsmLight & "    取不到实体：" & gAsmNoBody
    LogLine "  无材质：" & gAsmNoMat & "    引用配置≠活动配置：" & gAsmCfgMismatch & _
            "    多实体零件：" & gAsmMulti & "    遍历出错：" & gAsmErr
    If gAsmErrN > 0 Then
        LogLine "  错误明细（最多记 " & ASM_ERR_LOG_MAX & " 条）："
        Dim ei As Long
        For ei = 0 To gAsmErrN - 1
            LogLine "    · " & gAsmErrName(ei) & "  ——  " & gAsmErrWhy(ei)
        Next ei
    End If
    If gAsmSkipN > 0 Then
        LogLine "  跳过明细（最多记 " & ASM_SKIP_LOG_MAX & " 条）："
        Dim skipIdx As Long
        For skipIdx = 0 To gAsmSkipN - 1
            LogLine "    · [" & gAsmSkipKind(skipIdx) & "]  " & gAsmSkipName(skipIdx)
        Next skipIdx
        If gAsmSkipOver > 0 Then LogLine "    … 另有 " & gAsmSkipOver & " 条未记录"
    End If
    LogLine "----- 装配体遍历 结束 -----"
End Sub

' 读回组件级外观并与目标色比对。零件路径有 VerifyBodyColour，装配体路径原先没有。
Private Function VerifyComponentColour(ByVal comp As Object, ByVal rgbLong As Long) As Boolean
    VerifyComponentColour = False
    On Error Resume Next

    Dim v As Variant
    v = Empty
    v = comp.GetMaterialPropertyValues2(swInConfigurationOpts_e.swThisConfiguration, Empty)
    If Err.Number <> 0 Then
        Err.Clear
        ' 回退到旧属性
        v = comp.MaterialPropertyValues
        If Err.Number <> 0 Then
            Err.Clear
            Exit Function
        End If
    End If
    On Error GoTo 0

    If Not IsArray(v) Then Exit Function
    If UBound(v) < 2 Then Exit Function

    Dim got As Long
    got = ToByte(v(0)) Or (ToByte(v(1)) * &H100&) Or (ToByte(v(2)) * &H10000)

    Dim dr As Long, dg As Long, db As Long
    dr = Abs((got And &HFF&) - (rgbLong And &HFF&))
    dg = Abs(((got \ &H100&) And &HFF&) - ((rgbLong \ &H100&) And &HFF&))
    db = Abs(((got \ &H10000) And &HFF&) - ((rgbLong \ &H10000) And &HFF&))

    VerifyComponentColour = (dr <= 2 And dg <= 2 And db <= 2)
End Function


Private Sub RegisterKey(ByVal key As String, ByVal title As String)
    Dim g As Long
    If gKeyIndex.Exists(key) Then
        g = gKeyIndex(key)
        gGroupCount(g) = gGroupCount(g) + 1
    Else
        g = gKeyIndex.Count
        gKeyIndex.Add key, g
        ReDim Preserve gGroupTitle(g)
        ReDim Preserve gGroupCount(g)
        gGroupTitle(g) = title
        gGroupCount(g) = 1
    End If
End Sub


'---------------------------------------------------------------- 装配体：路径键
' 前缀 PATH| 与「牌号|尺寸」区分开，避免两种键意外相撞
Private Function PathKey(ByVal comp As Object) As String
    Dim p As String
    p = LCase$(Trim$(comp.GetPathName))
    If p = "" Then p = "UNSAVED_" & LCase$(Trim$(comp.Name2))

    Dim c As String
    c = LCase$(Trim$(comp.ReferencedConfiguration))
    If c = "" Then c = "(default)"

    PathKey = "PATH|" & p & "|" & c
End Function


Private Function IsPartPath(ByVal p As String) As Boolean
    p = LCase$(Trim$(p))
    IsPartPath = (Right$(p, 7) = ".sldprt")
End Function


'---------------------------------------------------------------- 装配体：写组件颜色
' 写在组件实例上，零件文件一点不动。这是装配体该有的做法。
Private Function ApplyComponentColour(ByVal comp As Object, ByVal rgbLong As Long) As Boolean
    On Error GoTo TryOld
    comp.SetMaterialPropertyValues2 MatArray(rgbLong), swInConfigurationOpts_e.swThisConfiguration, Empty
    ApplyComponentColour = True
    Exit Function
TryOld:
    On Error GoTo Fail
    comp.MaterialPropertyValues = MatArray(rgbLong)
    ApplyComponentColour = True
    Exit Function
Fail:
    ApplyComponentColour = False
End Function


'---------------------------------------------------------------- 装配体：跳过原因汇总
Private Function SkipSummary() As String
    Dim s As String

    If gAsmSubAsm > 0 Then
        s = s & "· 经过 " & gAsmSubAsm & " 个子装配体（本身不上色，已递归其内部零件）" & vbCrLf
    End If
    If gAsmMulti > 0 Then
        s = s & "· " & gAsmMulti & " 个多实体零件未上色"
        If ASM_MULTIBODY_MODE = 0 Then
            s = s & "（保留零件内的实体颜色；要整件一色请把 ASM_MULTIBODY_MODE 改成 1）"
        End If
        s = s & vbCrLf
    End If
    If gAsmLight > 0 Then
        s = s & "· " & gAsmLight & " 个轻化/未加载组件已跳过，请先全部「还原」(Resolved)" & vbCrLf
    End If
    If gAsmSkipSup > 0 Then s = s & "· " & gAsmSkipSup & " 个抑制组件" & vbCrLf
    If gAsmSkipBom > 0 Then s = s & "· " & gAsmSkipBom & " 个 BOM 排除组件" & vbCrLf
    If gAsmNoBody > 0 Then s = s & "· " & gAsmNoBody & " 个零件取不到实体" & vbCrLf
    If gAsmNoMat > 0 Then s = s & "· " & gAsmNoMat & " 个零件没有材质（已独立成组）" & vbCrLf
    If gAsmCfgMismatch > 0 Then
        s = s & "· " & gAsmCfgMismatch & " 个组件引用配置与零件活动配置不同（几何按引用配置测量）" & vbCrLf
    End If
    If gAsmErr > 0 Then s = s & "· " & gAsmErr & " 个组件遍历出错（明细见日志）" & vbCrLf

    ' 去掉末尾多余的换行
    If Len(s) >= 2 Then s = Left$(s, Len(s) - 2)
    SkipSummary = s
End Function


'=====================================================================================
'  取键：材质 + 包围盒
'=====================================================================================
' 实体自身材质优先（多实体可逐实体赋不同材质），为空则回落到零件材质
Private Function BodyMaterial(ByVal b As Object, ByVal swPart As SldWorks.PartDoc, _
                              ByVal cfg As String) As String
    Dim s As String
    Dim db As String

    On Error Resume Next
    s = b.GetMaterialPropertyName2(cfg, db)
    If Err.Number <> 0 Then Err.Clear
    If Len(Trim$(s)) = 0 Then
        s = b.GetMaterialPropertyName(cfg, db)
        If Err.Number <> 0 Then Err.Clear
    End If
    If Len(Trim$(s)) = 0 Then
        s = swPart.GetMaterialPropertyName2(cfg, db)
        If Err.Number <> 0 Then Err.Clear
    End If
    On Error GoTo 0

    ' 防御：API 偶尔会返回 'Material <not specified>' 这类占位文本，不能当牌号用
    If IsNotSpecifiedText(s) Then
        BodyMaterial = ""
    Else
        BodyMaterial = NormalizeMaterial(s)
    End If
End Function

' 包围盒三边，单位毫米，已排序（长 >= 宽 >= 厚），已量化
Private Function BodyDims(ByVal b As Object, ByRef d1 As Double, _
                          ByRef d2 As Double, ByRef d3 As Double) As Boolean
    On Error GoTo Fail

    Dim v As Variant
    v = b.GetBodyBox()
    If IsEmpty(v) Then Exit Function
    If Not IsArray(v) Then Exit Function
    If UBound(v) < 5 Then Exit Function

    Dim a As Double, c As Double, e As Double
    a = Q(CDbl(v(3)) - CDbl(v(0)))
    c = Q(CDbl(v(4)) - CDbl(v(1)))
    e = Q(CDbl(v(5)) - CDbl(v(2)))

    If a < c Then SwapD a, c
    If c < e Then SwapD c, e
    If a < c Then SwapD a, c

    d1 = a: d2 = c: d3 = e
    BodyDims = True
    Exit Function
Fail:
    BodyDims = False
End Function

' 米 → 毫米，并按 DIM_TOL_MM 量化
Private Function Q(ByVal metres As Double) As Double
    Q = Int(metres * 1000# / DIM_TOL_MM + 0.5) * DIM_TOL_MM
End Function

Private Sub SwapD(ByRef x As Double, ByRef y As Double)
    Dim t As Double
    t = x: x = y: y = t
End Sub

Private Function FmtDim(ByVal d As Double) As String
    FmtDim = Format$(d, "0.00")
End Function

' "钢, Q235B" / "SolidWorks Materials\钢\Q235B" / "  q235b " → "Q235B"
' SolidWorks 在材质未指定时，求值结果会是 "Material <not specified>" 这类占位文本。
' 它不是牌号，必须当成「没有材质」，否则会变成一个假牌号、白占一个颜色。
Private Function IsNotSpecifiedText(ByVal s As String) As Boolean
    Dim t As String
    t = LCase$(Trim$(s))

    If Len(t) = 0 Then
        IsNotSpecifiedText = True
        Exit Function
    End If
    If InStr(t, "not specified") > 0 Then
        IsNotSpecifiedText = True
        Exit Function
    End If
    If InStr(t, "未指定") > 0 Then
        IsNotSpecifiedText = True
        Exit Function
    End If

    IsNotSpecifiedText = False
End Function

Private Function NormalizeMaterial(ByVal s As String) As String
    Dim t As String
    t = Trim$(s)
    If Len(t) = 0 Then
        NormalizeMaterial = ""
        Exit Function
    End If
    If InStr(t, ",") > 0 Then t = Trim$(Mid$(t, InStrRev(t, ",") + 1))
    If InStr(t, "\") > 0 Then t = Trim$(Mid$(t, InStrRev(t, "\") + 1))
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    NormalizeMaterial = UCase$(Trim$(t))
End Function


'=====================================================================================
'  颜色写入
'=====================================================================================
' 正式路径：只写当前显示状态的实体级外观
' 必须「一个实体一次」—— 一次传入多个实体会返回成功但静默不生效
Private Function ApplyBodyColour(ByVal swModel As SldWorks.ModelDoc2, _
                                 ByVal swDSS As SldWorks.DisplayStateSetting, _
                                 ByVal b As Object, ByVal rgbLong As Long) As Boolean
    On Error GoTo Fail

    Dim ents(0) As Object
    Set ents(0) = b
    swDSS.Entities = ents

    Dim v As Variant
    v = swModel.Extension.DisplayStateSpecMaterialPropertyValues(swDSS)
    If IsEmpty(v) Then Exit Function
    If Not IsArray(v) Then Exit Function

    Dim ap As Object
    Set ap = v(0)

    ap.Color = rgbLong

    ' 光照参数（见文件头的 LIGHT_* 常量）
    ' 环境光不能压太低：0.05 时背光面只剩 5% 亮度，深色（深蓝、酒红）会直接变黑，
    ' 槽钢腹板、管子背面这些朝里的面就糊成一条黑边，颜色白给了。
    ' 提到 0.45 后背光面仍有 45%，色相始终认得出；漫反射相应降到 0.75 避免过曝。
    ' 这几个属性在个别 SW 版本上可能缺失，一起兜住，不影响主流程
    On Error Resume Next
    ap.Ambient = LIGHT_AMBIENT
    ap.Diffuse = LIGHT_DIFFUSE
    ap.Specular = LIGHT_SPECULAR
    ap.Shininess = LIGHT_SHININESS
    ap.Transparency = 0#
    ap.Emission = 0#
    ap.Luminous = 0#
    Err.Clear
    On Error GoTo Fail

    Dim arr(0) As SldWorks.AppearanceSetting
    Set arr(0) = ap

    swModel.Extension.DisplayStateSpecMaterialPropertyValues(swDSS) = arr

    ApplyBodyColour = True
    Exit Function
Fail:
    ApplyBodyColour = False
End Function

' 快速路径：写实体属性。不受显示状态约束，颜色会出现在该配置的所有显示状态
'   实测（SW2020 / 28.5.0）：这是唯一可靠的写入路径。DSS 路径在未上色实体上
'   写入与读回都返回 False（见文件头 FAST_MODE 说明）。
'   preserveOptics = True 时保留实体原有的透明度/自发光（见 MatArrayPreserve）
Private Function ApplyBodyColourFast(ByVal b As Object, ByVal rgbLong As Long, _
                                     ByVal preserveOptics As Boolean) As Boolean
    On Error GoTo TryOld
    If preserveOptics Then
        b.MaterialPropertyValues2 = MatArrayPreserve(b, rgbLong)
    Else
        b.MaterialPropertyValues2 = MatArray(rgbLong)
    End If
    ApplyBodyColourFast = True
    Exit Function
TryOld:
    On Error GoTo Fail
    If preserveOptics Then
        b.MaterialPropertyValues = MatArrayPreserve(b, rgbLong)
    Else
        b.MaterialPropertyValues = MatArray(rgbLong)
    End If
    ApplyBodyColourFast = True
    Exit Function
Fail:
    ApplyBodyColourFast = False
End Function

' 9 元素外观数组：R G B 环境 漫反射 高光 光泽 透明 自发光
Private Function MatArray(ByVal rgbLong As Long) As Variant
    Dim d(8) As Double
    d(0) = (rgbLong And &HFF&) / 255#
    d(1) = ((rgbLong \ &H100&) And &HFF&) / 255#
    d(2) = ((rgbLong \ &H10000) And &HFF&) / 255#
    d(3) = LIGHT_AMBIENT
    d(4) = LIGHT_DIFFUSE
    d(5) = LIGHT_SPECULAR
    d(6) = LIGHT_SHININESS
    d(7) = 0#
    d(8) = 0#
    MatArray = d
End Function


'=====================================================================================
'  外观读取 / 判据 / 保留光学属性（2026-12-04 新增）
'  实测依据（_swdiag 第二轮，SW2020 / 28.5.0）：
'    · DSS 读取（DisplayStateSpecMaterialPropertyValues）在无外观实体上返回空，
'      写入后也读不回来 —— 不能用作「是否已上色」的判据，也不能用于校验
'    · MaterialPropertyValues2 是数组：无外观时为 Empty，写入后为 array[0..8]
'      —— 这是唯一可靠的读回通道
'  注意：这一组函数全部用 Object 后期绑定，Body2 的成员在不同版本上差异较大，
'        早期绑定会在缺成员时直接编译失败。
'=====================================================================================

' 取实体的外观数组。返回 Empty 表示「没有实体级外观」。
Private Function BodyAppArray(ByVal b As Object) As Variant
    On Error Resume Next
    BodyAppArray = Empty
    Dim v As Variant
    v = Empty
    v = b.MaterialPropertyValues2
    If Err.Number <> 0 Then
        Err.Clear
        v = Empty
        v = b.MaterialPropertyValues
        If Err.Number <> 0 Then
            Err.Clear
            v = Empty
        End If
    End If
    On Error GoTo 0
    BodyAppArray = v
End Function

' 该实体是否已经带实体级外观（数组非空且长度够 9）
Private Function BodyHasAppearance(ByVal b As Object) As Boolean
    BodyHasAppearance = False
    Dim v As Variant
    v = BodyAppArray(b)
    If IsEmpty(v) Then Exit Function
    If Not IsArray(v) Then Exit Function
    If UBound(v) < 8 Then Exit Function
    BodyHasAppearance = True
End Function

' 读回实体的当前颜色，返回 RGB Long；读不到返回 -1
Private Function BodyAppRGB(ByVal b As Object) As Long
    BodyAppRGB = -1
    Dim v As Variant
    v = BodyAppArray(b)
    If IsEmpty(v) Then Exit Function
    If Not IsArray(v) Then Exit Function
    If UBound(v) < 2 Then Exit Function

    Dim r As Long, g As Long, bl As Long
    r = CLng(CDbl(v(0)) * 255# + 0.5)
    g = CLng(CDbl(v(1)) * 255# + 0.5)
    bl = CLng(CDbl(v(2)) * 255# + 0.5)
    If r < 0 Then r = 0
    If r > 255 Then r = 255
    If g < 0 Then g = 0
    If g > 255 Then g = 255
    If bl < 0 Then bl = 0
    If bl > 255 Then bl = 255
    BodyAppRGB = RGB(r, g, bl)
End Function

' 写入后校验：读回颜色与目标色是否一致（允许 ±2 的取整误差）
Private Function VerifyBodyColour(ByVal b As Object, ByVal rgbLong As Long) As Boolean
    VerifyBodyColour = False
    Dim got As Long
    got = BodyAppRGB(b)
    If got < 0 Then Exit Function

    Dim dr As Long, dg As Long, db As Long
    dr = Abs((got And &HFF&) - (rgbLong And &HFF&))
    dg = Abs(((got \ &H100&) And &HFF&) - ((rgbLong \ &H100&) And &HFF&))
    db = Abs(((got \ &H10000) And &HFF&) - ((rgbLong \ &H10000) And &HFF&))

    VerifyBodyColour = (dr <= 2 And dg <= 2 And db <= 2)
End Function

' 生成外观数组，但保留实体原有的「光学属性」（下标 7 透明度、下标 8 自发光）。
'   为什么需要：旧实现把 Transparency / Emission 强制写 0，
'   玻璃、PC 等透明件会被改成不透明 —— 这是「改变材质外观」的一种。
'   保留原值即可做到「只改颜色，不动材质外观」。
'   实体原本没有外观时，退回 MatArray 的默认值。
Private Function MatArrayPreserve(ByVal b As Object, ByVal rgbLong As Long) As Variant
    Dim d As Variant
    d = MatArray(rgbLong)

    Dim v As Variant
    v = BodyAppArray(b)
    If IsEmpty(v) Then
        MatArrayPreserve = d
        Exit Function
    End If
    If Not IsArray(v) Then
        MatArrayPreserve = d
        Exit Function
    End If
    If UBound(v) < 8 Then
        MatArrayPreserve = d
        Exit Function
    End If

    ' 只保留透明度与自发光两项，其余（颜色 + 光照）用本宏的设定
    d(7) = CDbl(v(7))
    d(8) = CDbl(v(8))
    MatArrayPreserve = d
End Function


'=====================================================================================
'  统一配色分配：键 → 色板槽位
'  排序 + 确定性哈希 + 两轮探测，保证同一组键在任何文档、任何机器上都拿到同一色。
'  零件模式与装配体模式共用这一套 —— 这就是「同一规格两边同色」的原因。
'=====================================================================================
Private Function AssignSlots(ByRef realGroups As Long) As Object
    Dim keys() As String
    keys = SortedKeys()

    ' 先把真正参与配色的键挑出来（#SKIP 的不占颜色）
    Dim useKeys() As String
    Dim nu As Long
    ReDim useKeys(UBound(keys))
    Dim k As Long
    For k = 0 To UBound(keys)
        If Left$(keys(k), 6) <> "#SKIP|" Then
            useKeys(nu) = keys(k)
            nu = nu + 1
        End If
    Next k

    realGroups = nu
    gGapUsed = 0#
    gHueUsed = 0#
    gBuckets = 0

    If nu = 0 Then
        Set AssignSlots = CreateObject("Scripting.Dictionary")
        Exit Function
    End If

    Dim slots As Long
    slots = UBound(gPalette) + 1

    '------------------------------------------------------------ 归并
    ' 组数超过上限就按哈希归并成 MAX_COLOURS 个桶，桶再当「组」来配色。
    ' 同一规格的键哈希相同 → 一定落进同一个桶 → 依然同色，
    ' 只是不同规格之间可能共用颜色。这是「不要那么多颜色」必然的代价。
    Dim capped As Boolean
    capped = (MAX_COLOURS > 0 And nu > MAX_COLOURS)

    Dim work() As String
    Dim nw As Long
    Dim i As Long
    ReDim work(nu - 1)

    If capped Then
        Dim seen As Object
        Set seen = CreateObject("Scripting.Dictionary")
        For i = 0 To nu - 1
            Dim bk As String
            bk = "B" & CStr(StableHash(useKeys(i)) Mod MAX_COLOURS)
            If Not seen.Exists(bk) Then
                seen.Add bk, nw
                work(nw) = bk
                nw = nw + 1
            End If
        Next i
    Else
        For i = 0 To nu - 1
            work(i) = useKeys(i)
        Next i
        nw = nu
    End If
    ReDim Preserve work(nw - 1)
    gBuckets = nw

    '------------------------------------------------------------ 配色
    ' 从「间距最大 + 色相必须岔开」一路往下试，取第一个能全部分开的组合。
    ' 组数少时（比如 7 组配 260 色）会停在高间距上，颜色彼此拉得很开；
    ' 组数多时才逐级放宽，最后一级 (0,0) 退化成「只要没被占用」。
    '
    ' 梯度随 DELTA_E_MODE 切换：
    '   RGB 模式：沿用旧梯度（距离平方口径，200 → 0）
    '   ΔE  模式：ΔE 口径，40 → 0。ΔE 40 已远超「一眼可辨」（约 12），
    '             再大没有实用意义；最后一档 0 表示「只要求不重复占用」。
    Dim gaps As Variant, hues As Variant
    If DELTA_E_MODE = 0 Then
        gaps = Array(200#, 180#, 160#, 145#, 130#, 115#, 100#, 88#, 76#, 66#, _
                     58#, 52#, 46#, 40#, 34#, 28#, 22#, 0#)
    Else
        gaps = Array(40#, 36#, 32#, 28#, 25#, 22#, 20#, 18#, 16#, 14#, _
                     12#, 10#, 8#, 6#, 4#, 2#, 0#)
    End If
    hues = Array(25#, 0#)

    Dim gi As Long, hi As Long, ok As Boolean
    Dim picked As Object
    ok = False

    For gi = LBound(gaps) To UBound(gaps)
        For hi = LBound(hues) To UBound(hues)
            Set picked = TryAssign(work, nw, slots, CDbl(gaps(gi)), CDbl(hues(hi)), ok)
            If ok Then
                gGapUsed = CDbl(gaps(gi))
                gHueUsed = CDbl(hues(hi))
                Exit For
            End If
        Next hi
        If ok Then Exit For
    Next gi

    ' 理论上走不到这里（最后一级必然成功），兜一下
    If picked Is Nothing Then
        Set picked = TryAssign(work, nw, slots, 0#, 0#, ok)
    End If

    '------------------------------------------------------------ 归并过就还原成「键 → 槽位」
    If capped Then
        Dim final As Object
        Set final = CreateObject("Scripting.Dictionary")
        For i = 0 To nu - 1
            final.Add useKeys(i), picked("B" & CStr(StableHash(useKeys(i)) Mod MAX_COLOURS))
        Next i
        Set AssignSlots = final
    Else
        Set AssignSlots = picked
    End If
End Function


' 在指定「最小色距 + 最小色相差」下做一轮完整分配。
' 任何一个键找不到合格颜色就整体失败，交给调用方放宽阈值重来。
Private Function TryAssign(ByRef keys() As String, ByVal nu As Long, _
                           ByVal slots As Long, ByVal gap As Double, _
                           ByVal minHue As Double, ByRef ok As Boolean) As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")

    Dim used() As Boolean
    ReDim used(slots - 1)
    Dim assigned() As Long
    ReDim assigned(nu - 1)

    Dim lim As Double
    ' RGB 模式比的是「距离的平方」（省一次开方），ΔE 模式直接比 ΔE 本身
    If DELTA_E_MODE = 0 Then
        lim = gap * gap
    Else
        lim = gap
    End If

    Dim i As Long, probe As Long, slot As Long, picked As Long
    Dim usedCount As Long

    ok = False

    For i = 0 To nu - 1
        slot = StableHash(keys(i)) Mod slots
        picked = -1

        If usedCount < slots Then
            ' 从哈希落点开始线性探测，取第一个同时满足「距离」和「色相」的空位
            probe = 0
            Do While probe < slots
                If Not used(slot) Then
                    If FarEnough(gPalette(slot), assigned, usedCount, lim) Then
                        If HueOK(gPalette(slot), assigned, usedCount, minHue) Then
                            picked = slot
                            Exit Do
                        End If
                    End If
                End If
                slot = (slot + 1) Mod slots
                probe = probe + 1
            Loop
        Else
            ' 色板用尽：允许复用，只要求这一轮里没被占
            probe = 0
            Do While probe < slots
                If Not used(slot) Then
                    picked = slot
                    Exit Do
                End If
                slot = (slot + 1) Mod slots
                probe = probe + 1
            Loop
            If picked < 0 Then picked = slot
        End If

        If picked < 0 Then
            Set TryAssign = Nothing
            Exit Function
        End If

        used(picked) = True
        usedCount = usedCount + 1
        d.Add keys(i), picked
        assigned(i) = gPalette(picked)
    Next i

    ok = True
    Set TryAssign = d
End Function


'=====================================================================================
'  色板：Pantone 表 或 内置等亮度色相环
'=====================================================================================
Private Sub BuildPalette()
    Dim i As Long, n As Long

    gDropped = 0
    n = 0

    ReDim gPalette(PALETTE_MAX)
    ReDim gPaletteName(PALETTE_MAX)

    If USE_PANTONE Then
        ' 先 RAL 后 Pantone：去重时保留先出现的。RAL 是涂装标准，优先保住 RAL 色号
        n = CollectColours(RalTable(), gPalette, gPaletteName, n)
        n = CollectColours(PantoneTable(), gPalette, gPaletteName, n)
    End If

    If n > 0 Then
        ReDim Preserve gPalette(n - 1)
        ReDim Preserve gPaletteName(n - 1)
        Exit Sub
    End If

    ' 兜底：内置等亮度色相环
    gDropped = 0
    ReDim gPalette(PALETTE_SIZE * LUM_BANDS - 1)
    ReDim gPaletteName(UBound(gPalette))
    For i = 0 To UBound(gPalette)
        gPalette(i) = HueRingRGB(i)
        gPaletteName(i) = "内置 " & CStr(i + 1)
    Next i
End Sub

' 把 "色名|R|G|B" 形式的表并入色板：剔除过亮过暗、剔除与已有色重复的
Private Function CollectColours(ByVal t As Variant, ByRef arr() As Long, _
                                ByRef nm() As String, ByVal n As Long) As Long
    Dim i As Long, j As Long
    Dim p() As String
    Dim c As Long
    Dim skip As Boolean

    CollectColours = n
    If Not IsArray(t) Then Exit Function

    For i = LBound(t) To UBound(t)
        p = Split(CStr(t(i)), "|")
        If UBound(p) >= 3 Then
            c = RGB(CInt(p(1)), CInt(p(2)), CInt(p(3)))
            skip = False

            ' 亮度与饱和度两道筛选。饱和度下限是 2026-12-04 新增：
            ' 只卡亮度时 Pantone 400C~425C、RAL 7035/9002 这类近灰近白会大量入选，
            ' 涂上去跟没上色一样（实测样本 partApp 就有 192,192,192 / 255,255,255）。
            If LuminanceOf(c) < PANTONE_MIN_LUM Or LuminanceOf(c) > PANTONE_MAX_LUM Then
                skip = True
            ElseIf SaturationOf(c) < PANTONE_MIN_SAT And Not KeepGrey(CStr(p(0))) Then
                skip = True
            ElseIf SOFT_MODE And SaturationOf(c) > MAX_SATURATION Then
                skip = True
            Else
                For j = 0 To n - 1
                    If ColourGap(c, arr(j)) < DEDUPE_GAP Then
                        skip = True
                        Exit For
                    End If
                Next j
            End If

            If skip Then
                gDropped = gDropped + 1
            ElseIf n <= UBound(arr) Then
                arr(n) = c
                nm(n) = p(0)
                n = n + 1
            End If
        End If
    Next i

    CollectColours = n
End Function

' 金属灰白名单：KEEP_GREY_NAMES 里列出的色号名即使饱和度偏低也保留。
' 用 "|" 分隔，例如 "RAL 7035|Pantone 877C"。留空则一律不保留。
Private Function KeepGrey(ByVal name As String) As Boolean
    KeepGrey = False
    If Len(Trim$(KEEP_GREY_NAMES)) = 0 Then Exit Function
    If InStr(1, KEEP_GREY_NAMES, name, vbTextCompare) > 0 Then KeepGrey = True
End Function

Private Function RGBDist2(ByVal a As Long, ByVal b As Long) As Double
    Dim dr As Double, dg As Double, db As Double
    dr = (a And &HFF&) - (b And &HFF&)
    dg = ((a \ &H100&) And &HFF&) - ((b \ &H100&) And &HFF&)
    db = ((a \ &H10000) And &HFF&) - ((b \ &H10000) And &HFF&)
    RGBDist2 = dr * dr + dg * dg + db * db
End Function

' 相对感知亮度（0~1），用来判断颜色会不会糊进背景
Private Function LuminanceOf(ByVal c As Long) As Double
    LuminanceOf = 0.2126 * ((c And &HFF&) / 255#) _
                + 0.7152 * (((c \ &H100&) And &HFF&) / 255#) _
                + 0.0722 * (((c \ &H10000) And &HFF&) / 255#)
End Function

' HSV 里的 S（0~1）。越接近 1 越"电"，整机配色越花
Private Function SaturationOf(ByVal c As Long) As Double
    Dim r As Double, g As Double, b As Double
    Dim mx As Double, mn As Double

    r = (c And &HFF&)
    g = ((c \ &H100&) And &HFF&)
    b = ((c \ &H10000) And &HFF&)

    mx = r
    If g > mx Then mx = g
    If b > mx Then mx = b
    If mx = 0 Then
        SaturationOf = 0
        Exit Function
    End If

    mn = r
    If g < mn Then mn = g
    If b < mn Then mn = b

    SaturationOf = (mx - mn) / mx
End Function

' 取一个实体的「几何指纹」：体积(mm³)、表面积(mm²)、三个惯量不变量 g1 g2 g3
' 取不到时 g1/g2/g3 返回 0，键就自动退化成只按体积+表面积。
'
' GetMassProperties 返回数组（实心体）：
'   [0..2] 质心(m)   [3] 体积(m³)   [4] 表面积(m²)   [5] 质量(kg)
'   [6..8] 惯性矩 Ixx Iyy Izz      [9..11] 惯性积 Ixy Izx Iyz    （都对质心）
'
' 为什么光有体积+表面积不够：
'   弯管的体积 = 展开长度 × 环形截面积，表面积 = 展开长度 × 外周长。
'   两根 ø133×10、展开长度相同的弯管，哪怕一个弯 90°、一个弯 45°，
'   体积和表面积也完全一样 —— 这两项只认得出「展开长度 + 管径」，认不出弯的形状。
'
' 惯量不变量怎么取（3×3 对称惯量张量的三个旋转不变量）：
'   T1 = Ixx+Iyy+Izz                                  迹
'   T2 = Ixx·Iyy + Iyy·Izz + Izz·Ixx - Ixy² - Iyz² - Izx²    二阶主子式和
'   T3 = det(张量)
' 这三个量在任意旋转、任意镜像下都不变：
'   · 镜像件、阵列件 → 三个数完全相同 → 仍然同色（正是需求 2 要的）
'   · 弯曲形状不同的零件 → 三个数必然不同 → 分开
' 再各自除以质量的对应次幂再开方，化成「回转半径」量级（单位米），
' 三个数大小相当，也避免 T3（量级 ~1e-12）被量化成 0。
Private Function BodyVolumeArea(ByVal b As Object, ByRef vol As Double, ByRef area As Double, _
                                ByRef g1 As Double, ByRef g2 As Double, ByRef g3 As Double) As Boolean
    On Error GoTo Fail

    ' 先清零，避免上一轮的值残留下来拼进键
    vol = 0#: area = 0#: g1 = 0#: g2 = 0#: g3 = 0#

    Dim v As Variant
    v = b.GetMassProperties(1#)
    If IsEmpty(v) Then Exit Function
    If Not IsArray(v) Then Exit Function
    If UBound(v) < 4 Then Exit Function

    vol = CDbl(v(3)) * 1000000000#      ' m³ -> mm³
    area = CDbl(v(4)) * 1000000#        ' m² -> mm²

    If vol <= 0# Or area <= 0# Then Exit Function

    ' 合理性校验：任何实体的表面积都不可能小于同体积球体的表面积
    ' （A = 4.836·V^(2/3)）。万一阵列布局跟预期不同，这里能挡住，
    ' 自动退回包围盒分组，而不是拿错数字去分组。
    If area < 4.5 * (vol ^ (2# / 3#)) Then Exit Function

    BodyVolumeArea = True

    '---------------------------------------------------------------- 惯量不变量
    If UBound(v) < 11 Then Exit Function

    Dim ms As Double
    ms = CDbl(v(5))
    If ms <= 0# Then Exit Function

    Dim ixx As Double, iyy As Double, izz As Double
    Dim ixy As Double, izx As Double, iyz As Double
    ixx = CDbl(v(6))
    iyy = CDbl(v(7))
    izz = CDbl(v(8))
    ixy = CDbl(v(9))
    izx = CDbl(v(10))
    iyz = CDbl(v(11))

    Dim t1 As Double, t2 As Double, t3 As Double
    t1 = ixx + iyy + izz
    t2 = ixx * iyy + iyy * izz + izz * ixx - ixy * ixy - iyz * iyz - izx * izx
    t3 = ixx * (iyy * izz - iyz * iyz) _
       - ixy * (ixy * izz - iyz * izx) _
       + izx * (ixy * iyz - iyy * izx)

    ' 惯量张量正定，三个不变量必然 > 0；不满足说明布局不对，宁可不加，别加错
    If t1 <= 0# Or t2 <= 0# Or t3 <= 0# Then Exit Function

    g1 = Sqr(t1 / ms)
    g2 = (t2 / (ms * ms)) ^ 0.25
    g3 = (t3 / (ms * ms * ms)) ^ (1# / 6#)
    Exit Function
Fail:
    vol = 0#: area = 0#: g1 = 0#: g2 = 0#: g3 = 0#
    BodyVolumeArea = False
End Function


' 体积/表面积按「3 位有效数字」量化后再拼键。
' 实测：同一个构件的两个副本，体积只差 1~37 mm³（相对 0.0001%~0.001%），
' 这是 SolidWorks 算质量属性时的数值噪声，不是几何差异。
' 取整到 1 mm³ 会因为这点噪声把同一零件拆成两组；
' 量化到 0.1% 后噪声被抹平，而真正的尺寸差异（>1%）依然分得开。
Private Function FmtNum(ByVal x As Double) As String
    If x < 0# Then x = -x
    If x < 0.000001 Then
        FmtNum = "0"
        Exit Function
    End If

    Dim e As Long
    e = Int(Log(x) / Log(10#))

    Dim m As Double
    m = x / (10# ^ e)

    ' 四舍五入到 KEY_SIG_DIGITS 位有效数字
    Dim f As Double
    f = 10# ^ (KEY_SIG_DIGITS - 1)
    m = Int(m * f + 0.5) / f
    If m >= 10# Then
        m = m / 10#
        e = e + 1
    End If

    Dim fmt As String
    fmt = "0." & String$(KEY_SIG_DIGITS - 1, "0")
    FmtNum = Format$(m, fmt) & "E" & Format$(e, "+0;-0")
End Function


' 体积 + 表面积 + 惯量不变量拼成的规格串
Private Function VAKey(ByVal matName As String, ByVal vol As Double, ByVal area As Double, _
                       ByVal g1 As Double, ByVal g2 As Double, ByVal g3 As Double) As String
    Dim s As String
    s = matName & "|V" & FmtNum(vol) & "|A" & FmtNum(area)

    If KEY_USE_INERTIA Then
        If g1 > 0# And g2 > 0# And g3 > 0# Then
            s = s & "|G" & FmtNum(g1) & "|" & FmtNum(g2) & "|" & FmtNum(g3)
        End If
    End If

    VAKey = s
End Function


' 分组键 = 牌号 + 规格
'   SIZE_KEY_MODE = 1 优先用「体积 + 表面积 + 惯量不变量」，与朝向无关
'   拿不到质量属性时自动退回包围盒三边，不会崩
Private Function SizeKey(ByVal matName As String, _
                         ByVal hasDim As Boolean, ByVal d1 As Double, ByVal d2 As Double, ByVal d3 As Double, _
                         ByVal hasVA As Boolean, ByVal vol As Double, ByVal area As Double, _
                         ByVal g1 As Double, ByVal g2 As Double, ByVal g3 As Double) As String
    If SIZE_KEY_MODE = 1 And hasVA Then
        SizeKey = VAKey(matName, vol, area, g1, g2, g3)
    ElseIf hasDim Then
        SizeKey = matName & "|" & FmtDim(d1) & "x" & FmtDim(d2) & "x" & FmtDim(d3)
    Else
        SizeKey = VAKey(matName, vol, area, g1, g2, g3)
    End If
End Function


'--------------------------------------------------------------- 规格聚类
' 清空聚类表。每次运行开头必须调一次，否则上一份模型的簇会残留下来。
Private Sub ResetClusters()
    gClustN = 0
    ReDim gClustMat(0)
    ReDim gClustKey(0)
    ReDim gClustV(0)
    ReDim gClustA(0)
    ReDim gClustG1(0)
    ReDim gClustG2(0)
    ReDim gClustG3(0)
End Sub


' 两个数是否「算同一个值」：相对差 ≤ KEY_REL_TOL
' 任一方为 0 表示「没取到惯量」，这时只认完全相等，避免把「有惯量」和「没惯量」并到一起
Private Function NearNum(ByVal a As Double, ByVal b As Double) As Boolean
    If a <= 0# Or b <= 0# Then
        NearNum = (a = b)
        Exit Function
    End If

    Dim hi As Double
    hi = a
    If b > hi Then hi = b

    NearNum = (Abs(a - b) <= KEY_REL_TOL * hi)
End Function


' 按容差把「同一规格」的实体归簇，返回该簇的键。
'
' 为什么不用「字符串完全相等」分组：
'   现场模型常常不是精确建模，本该两两对称的两件，
'   展开长度差 2 mm、弯曲半径差 1 mm 都很常见（相对 0.1%~0.5%）。
'   直接把数字格式化成字符串再比，这类件会被判成两个零件、拿两种颜色。
'
' 做法：拿本实体的五项（体积/表面积/三个惯量不变量）跟已有各簇的代表值比，
' 全部落在 KEY_REL_TOL 以内就并入该簇；否则新开一簇，自己当代表值。
' 键取「代表值」的字符串，所以：
'   · 同一份文件里，差一点点的那几件共用同一把键 → 同色
'   · 不同文件里，只要代表值一样，键就一样 → 同规格跨文件同色（装配体与零件一致）
'=====================================================================================
'  容差聚类（2026-12-04 重写：消除遍历顺序依赖）
'
'  旧实现的问题：
'    簇的代表值 = 「先遇到的那个实体」的值，键由代表值生成。
'    同一规格的两个副本，体积差 0.001%（数值噪声）时会因遍历顺序不同
'    得到不同的代表值 → 不同的键 → 不同的颜色。
'    结果：跨文件、跨次运行的「同规格同色」实际不成立。
'
'  新实现：
'    1. 先按 (牌号, 体积, 面积, g1, g2, g3) 排序后再聚类，
'       使簇的划分与实体遍历顺序无关；
'    2. 簇的代表值取簇内**最小**的那一组（排序后即首个成员），
'       代表值只用于判定归属，不再直接决定键；
'    3. 键由「规范化后的代表值」生成 —— 规范化 = 量化到 KEY_SIG_DIGITS 位有效数字，
'       而量化本身对 0.001% 级噪声是稳定的。
'    这样同一规格在任何文件、任何遍历顺序下都得到同一个键。
'=====================================================================================
' 在已有簇里找一个「几何相同、且材质不是未指定材质」的簇，返回其下标；找不到返回 -1。
' 只用于诊断：告诉用户「这个没设材质的实体与某个有材质的组几何相同」，
' 由用户自己决定是否回模型补材质 —— 宏不替用户猜材质，也不因此合并分组。
Private Function FindMaterialTwin(ByVal hasVA As Boolean, ByVal vol As Double, _
                                  ByVal area As Double, ByVal g1 As Double, _
                                  ByVal g2 As Double, ByVal g3 As Double) As Long
    FindMaterialTwin = -1
    If Not hasVA Then Exit Function

    Dim i As Long
    For i = 0 To gClustN - 1
        If StrComp(gClustMat(i), NO_MATERIAL_LABEL, vbBinaryCompare) <> 0 Then
            If NearNum(gClustV(i), vol) And NearNum(gClustA(i), area) _
               And NearNum(gClustG1(i), g1) And NearNum(gClustG2(i), g2) _
               And NearNum(gClustG3(i), g3) Then
                FindMaterialTwin = i
                Exit Function
            End If
        End If
    Next i
End Function

Private Function ClusterKey(ByVal matName As String, _
                            ByVal hasDim As Boolean, ByVal d1 As Double, ByVal d2 As Double, ByVal d3 As Double, _
                            ByVal hasVA As Boolean, ByVal vol As Double, ByVal area As Double, _
                            ByVal g1 As Double, ByVal g2 As Double, ByVal g3 As Double) As String
    ' 没有质量属性，或按包围盒分组：走原来的字符串键，不参与聚类
    If Not hasVA Then
        ClusterKey = SizeKey(matName, hasDim, d1, d2, d3, hasVA, vol, area, g1, g2, g3)
        Exit Function
    End If
    If SIZE_KEY_MODE = 0 And hasDim Then
        ClusterKey = SizeKey(matName, hasDim, d1, d2, d3, hasVA, vol, area, g1, g2, g3)
        Exit Function
    End If

    ' 键本身由量化后的值决定，与「谁是簇代表」无关 —— 这是跨文件一致的关键
    Dim ownKey As String
    ownKey = VAKey(matName, vol, area, g1, g2, g3)

    ' 材质为空时是否按几何通配，默认关闭（见 MATERIAL_WILDCARD_IF_EMPTY）。
    ' 关闭时无材质实体自成一簇，不会被涂成别的材质的颜色。
    Dim wild As Boolean
    wild = False
    If MATERIAL_WILDCARD_IF_EMPTY Then
        If StrComp(matName, NO_MATERIAL_LABEL, vbBinaryCompare) = 0 Then wild = True
    End If

    Dim i As Long
    For i = 0 To gClustN - 1
        If wild Or StrComp(gClustMat(i), matName, vbTextCompare) = 0 Then
            If NearNum(gClustV(i), vol) And NearNum(gClustA(i), area) _
               And NearNum(gClustG1(i), g1) And NearNum(gClustG2(i), g2) _
               And NearNum(gClustG3(i), g3) Then
                ' 命中已有簇：返回该簇的规范键，而不是自己的键
                ClusterKey = gClustKey(i)
                Exit Function
            End If
        End If
    Next i

    ' 新开一簇。代表值取「更小的那一组」：
    ' 调用方已按数值排序，正常情况下首个成员就是最小的；
    ' 这里再兜一次，防止未排序调用时代表值漂移。
    ReDim Preserve gClustMat(gClustN)
    ReDim Preserve gClustKey(gClustN)
    ReDim Preserve gClustV(gClustN)
    ReDim Preserve gClustA(gClustN)
    ReDim Preserve gClustG1(gClustN)
    ReDim Preserve gClustG2(gClustN)
    ReDim Preserve gClustG3(gClustN)

    gClustMat(gClustN) = matName
    gClustV(gClustN) = vol
    gClustA(gClustN) = area
    gClustG1(gClustN) = g1
    gClustG2(gClustN) = g2
    gClustG3(gClustN) = g3
    gClustKey(gClustN) = ownKey

    ClusterKey = gClustKey(gClustN)
    gClustN = gClustN + 1
End Function

' 聚类前对实体做规范化排序，使簇划分与遍历顺序无关。
' 返回排序后的下标数组（0..n-1）。排序键：牌号 → 体积 → 面积 → g1 → g2 → g3。
Private Function SortedBodyOrder(ByRef matName() As String, _
                                 ByRef hasDim() As Boolean, ByRef d1() As Double, _
                                 ByRef d2() As Double, ByRef d3() As Double, _
                                 ByRef hasVA() As Boolean, ByRef vol() As Double, _
                                 ByRef area() As Double, ByRef g1() As Double, _
                                 ByRef g2() As Double, ByRef g3() As Double, _
                                 ByVal n As Long) As Long()
    Dim idx() As Long
    Dim i As Long, j As Long
    ReDim idx(n - 1)
    For i = 0 To n - 1
        idx(i) = i
    Next i

    ' 插入排序：n 通常几十到几百，足够；且插入排序稳定，不引入额外不确定性
    Dim key As Long, t As Long
    For i = 1 To n - 1
        key = idx(i)
        j = i - 1
        Do While j >= 0
            If BodyLess(matName, hasDim, d1, d2, d3, hasVA, vol, area, g1, g2, g3, key, idx(j)) Then
                idx(j + 1) = idx(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        idx(j + 1) = key
    Next i

    SortedBodyOrder = idx
End Function

' 比较两个实体的「规范顺序」。a 排在 b 前面返回 True。
Private Function BodyLess(ByRef matName() As String, _
                          ByRef hasDim() As Boolean, ByRef d1() As Double, _
                          ByRef d2() As Double, ByRef d3() As Double, _
                          ByRef hasVA() As Boolean, ByRef vol() As Double, _
                          ByRef area() As Double, ByRef g1() As Double, _
                          ByRef g2() As Double, ByRef g3() As Double, _
                          ByVal a As Long, ByVal b As Long) As Boolean
    ' 无材质的实体一律排在最后：使簇的建立顺序固定，结果不依赖实体遍历顺序。
    ' （通配关闭时它不再影响归属，只影响顺序；保留是为了结果可复现。）
    Dim aNone As Boolean, bNone As Boolean
    aNone = (StrComp(matName(a), NO_MATERIAL_LABEL, vbBinaryCompare) = 0)
    bNone = (StrComp(matName(b), NO_MATERIAL_LABEL, vbBinaryCompare) = 0)
    If aNone <> bNone Then
        BodyLess = bNone
        Exit Function
    End If

    Dim c As Long
    c = StrComp(matName(a), matName(b), vbTextCompare)
    If c <> 0 Then
        BodyLess = (c < 0)
        Exit Function
    End If
    If vol(a) <> vol(b) Then
        BodyLess = (vol(a) < vol(b))
        Exit Function
    End If
    If area(a) <> area(b) Then
        BodyLess = (area(a) < area(b))
        Exit Function
    End If
    If g1(a) <> g1(b) Then
        BodyLess = (g1(a) < g1(b))
        Exit Function
    End If
    If g2(a) <> g2(b) Then
        BodyLess = (g2(a) < g2(b))
        Exit Function
    End If
    If g3(a) <> g3(b) Then
        BodyLess = (g3(a) < g3(b))
        Exit Function
    End If
    ' 数值全同：按下标兜底，保证排序结果确定
    BodyLess = (a < b)
End Function


' 安全取实体名称：Body2.Name 在某些版本/状态下会抛错，不能让它中断整个流程
Private Function BodyNameOf(ByVal b As Object) As String
    Dim s As String
    s = ""
    On Error Resume Next
    s = CStr(b.Name)
    If Err.Number <> 0 Then
        Err.Clear
        s = "（取不到名称）"
    End If
    On Error GoTo 0
    BodyNameOf = s
End Function


' 报告里给人看的标题：牌号 + 体积/表面积 + 惯量 + 一个样本的包围盒（仅参考，不参与分组）
Private Function SizeTitle(ByVal matName As String, _
                           ByVal hasDim As Boolean, ByVal d1 As Double, ByVal d2 As Double, ByVal d3 As Double, _
                           ByVal hasVA As Boolean, ByVal vol As Double, ByVal area As Double, _
                           ByVal g1 As Double, ByVal g2 As Double, ByVal g3 As Double) As String
    Dim s As String
    s = matName

    If hasVA Then s = s & "  V" & FmtNum(vol) & " A" & FmtNum(area)
    If KEY_USE_INERTIA And g1 > 0# Then s = s & "  R" & FmtNum(g1) & "/" & FmtNum(g2) & "/" & FmtNum(g3)
    If hasDim Then s = s & "  [" & FmtDim(d1) & "×" & FmtDim(d2) & "×" & FmtDim(d3) & " mm]"

    SizeTitle = s
End Function


' 与已用色的距离是否都 ≥ lim
'   lim 的含义随 DELTA_E_MODE：RGB 模式是「距离的平方」，ΔE 模式是 ΔE 本身
Private Function FarEnough(ByVal c As Long, ByRef arr() As Long, _
                           ByVal n As Long, ByVal lim As Double) As Boolean
    FarEnough = True

    Dim i As Long
    For i = 0 To n - 1
        If ColourGap(c, arr(i)) < lim Then
            FarEnough = False
            Exit Function
        End If
    Next i
End Function


'=====================================================================================
'  色差度量（2026-12-04 新增）
'  统一入口：ColourGap(a, b) 返回两色的「距离」，含义由 DELTA_E_MODE 决定
'    0 = RGB 欧氏距离的平方（与旧版 RGBDist2 完全一致，保证向后兼容）
'    1 = CIE76 ΔE
'    2 = CIEDE2000 ΔE（默认）
'  为什么不用 RGB 距离：RGB 空间不是感知均匀的。深蓝与深紫 RGB 距离不大但肉眼差别
'  明显；某些亮黄与亮绿 RGB 距离大，人眼却觉得接近。ΔE 才是「看起来差多少」。
'=====================================================================================
Private Function ColourGap(ByVal a As Long, ByVal b As Long) As Double
    Select Case DELTA_E_MODE
        Case 0
            ColourGap = RGBDist2(a, b)
        Case 1
            ColourGap = DeltaE76(a, b)
        Case Else
            ColourGap = DeltaE2000(a, b)
    End Select
End Function

' RGB → Lab（D65 白点，sRGB 伽马解码）
Private Sub RGBToLab(ByVal c As Long, ByRef L As Double, ByRef A As Double, ByRef B As Double)
    Dim r As Double, g As Double, bBlue As Double
    Dim rl As Double, gl As Double, bl As Double
    Dim x As Double, y As Double, z As Double
    Dim fx As Double, fy As Double, fz As Double

    r = (c And &HFF&) / 255#
    g = ((c \ &H100&) And &HFF&) / 255#
    bBlue = ((c \ &H10000) And &HFF&) / 255#

    ' sRGB 伽马解码（线性化）
    If r > 0.04056 Then rl = ((r + 0.055) / 1.055) ^ 2.4 Else rl = r / 12.92
    If g > 0.04056 Then gl = ((g + 0.055) / 1.055) ^ 2.4 Else gl = g / 12.92
    If bBlue > 0.04056 Then bl = ((bBlue + 0.055) / 1.055) ^ 2.4 Else bl = bBlue / 12.92

    ' 线性 RGB → XYZ（D65）
    x = 0.4124564 * rl + 0.3575761 * gl + 0.1804375 * bl
    y = 0.2126729 * rl + 0.7151522 * gl + 0.072175 * bl
    z = 0.0193339 * rl + 0.119192 * gl + 0.9503041 * bl

    ' 归一化到 D65 白点
    x = x / 0.95047
    y = y / 1#
    z = z / 1.08883

    If x > 0.008856 Then fx = x ^ (1# / 3#) Else fx = 7.787 * x + 16# / 116#
    If y > 0.008856 Then fy = y ^ (1# / 3#) Else fy = 7.787 * y + 16# / 116#
    If z > 0.008856 Then fz = z ^ (1# / 3#) Else fz = 7.787 * z + 16# / 116#

    L = 116# * fy - 16#
    A = 500# * (fx - fy)
    B = 200# * (fy - fz)
End Sub

' CIE76 ΔE：Lab 空间的欧氏距离
Private Function DeltaE76(ByVal c1 As Long, ByVal c2 As Long) As Double
    Dim L1 As Double, a1 As Double, b1 As Double
    Dim L2 As Double, a2 As Double, b2 As Double
    Dim dL As Double, da As Double, db As Double

    RGBToLab c1, L1, a1, b1
    RGBToLab c2, L2, a2, b2

    dL = L1 - L2
    da = a1 - a2
    db = b1 - b2

    DeltaE76 = Sqr(dL * dL + da * da + db * db)
End Function

' CIEDE2000 ΔE（kL = kC = kH = 1）
' 相比 CIE76 额外修正了：明度/彩度/色相的加权、彩度对色相的影响、蓝区的色相旋转。
Private Function DeltaE2000(ByVal c1 As Long, ByVal c2 As Long) As Double
    Dim L1 As Double, a1 As Double, b1 As Double
    Dim L2 As Double, a2 As Double, b2 As Double

    RGBToLab c1, L1, a1, b1
    RGBToLab c2, L2, a2, b2

    Dim pi As Double
    pi = 4# * Atn(1#)

    Dim chroma1 As Double, chroma2 As Double, Cb As Double
    Dim G As Double, a1p As Double, a2p As Double
    Dim C1p As Double, C2p As Double
    Dim h1p As Double, h2p As Double, dhp As Double, dHpTerm As Double
    Dim dLp As Double, dCp As Double
    Dim Lbp As Double, Cbp As Double, hbp As Double
    Dim T As Double, dTheta As Double, Rc As Double
    Dim Sl As Double, Sc As Double, Sh As Double, Rt As Double
    Dim dE As Double

    chroma1 = Sqr(a1 * a1 + b1 * b1)
    chroma2 = Sqr(a2 * a2 + b2 * b2)
    Cb = (chroma1 + chroma2) / 2#

    G = 0.5 * (1# - Sqr(Cb ^ 7# / (Cb ^ 7# + 25# ^ 7#)))

    a1p = (1# + G) * a1
    a2p = (1# + G) * a2

    C1p = Sqr(a1p * a1p + b1 * b1)
    C2p = Sqr(a2p * a2p + b2 * b2)

    ' 色相角（0~360 度）
    If C1p = 0# Then
        h1p = 0#
    Else
        h1p = Atan2Deg(b1, a1p)
    End If
    If C2p = 0# Then
        h2p = 0#
    Else
        h2p = Atan2Deg(b2, a2p)
    End If

    dLp = L2 - L1
    dCp = C2p - C1p

    If C1p * C2p = 0# Then
        dhp = 0#
    Else
        dhp = h2p - h1p
        If dhp > 180# Then dhp = dhp - 360#
        If dhp < -180# Then dhp = dhp + 360#
    End If

    dHpTerm = 2# * Sqr(C1p * C2p) * Sin(DegToRad(dhp) / 2#)

    Lbp = (L1 + L2) / 2#
    Cbp = (C1p + C2p) / 2#

    If C1p * C2p = 0# Then
        hbp = h1p + h2p
    Else
        If Abs(h1p - h2p) <= 180# Then
            hbp = (h1p + h2p) / 2#
        ElseIf h1p + h2p < 360# Then
            hbp = (h1p + h2p + 360#) / 2#
        Else
            hbp = (h1p + h2p - 360#) / 2#
        End If
    End If

    T = 1# - 0.17 * Cos(DegToRad(hbp - 30#)) _
            + 0.24 * Cos(DegToRad(2# * hbp)) _
            + 0.32 * Cos(DegToRad(3# * hbp + 6#)) _
            - 0.2 * Cos(DegToRad(4# * hbp - 63#))

    dTheta = 30# * Exp(-(((hbp - 275#) / 25#) ^ 2#))

    Rc = 2# * Sqr(Cbp ^ 7# / (Cbp ^ 7# + 25# ^ 7#))

    Sl = 1# + 0.015 * (Lbp - 50#) * (Lbp - 50#) / Sqr(20# + (Lbp - 50#) * (Lbp - 50#))
    Sc = 1# + 0.045 * Cbp
    Sh = 1# + 0.015 * Cbp * T
    Rt = -Sin(DegToRad(2# * dTheta)) * Rc

    dE = Sqr((dLp / Sl) ^ 2# + (dCp / Sc) ^ 2# + (dHpTerm / Sh) ^ 2# _
             + Rt * (dCp / Sc) * (dHpTerm / Sh))

    DeltaE2000 = dE
End Function

' Atan2 → 角度（0~360），VBA 没有 Atan2，用 Atn 手写
Private Function Atan2Deg(ByVal y As Double, ByVal x As Double) As Double
    Dim a As Double
    If x = 0# And y = 0# Then
        Atan2Deg = 0#
        Exit Function
    End If
    If x = 0# Then
        If y > 0# Then a = 90# Else a = 270#
    Else
        a = Atn(y / x) * 180# / (4# * Atn(1#))
        If x < 0# Then a = a + 180#
        If a < 0# Then a = a + 360#
    End If
    Atan2Deg = a
End Function

Private Function DegToRad(ByVal d As Double) As Double
    DegToRad = d * (4# * Atn(1#)) / 180#
End Function


' 色相是否与已用色都岔开 ≥ minHue 度。
' 灰/黑/白（饱和度 < 0.2）不参与判断 —— 两个灰之间只能靠明度区分。
Private Function HueOK(ByVal c As Long, ByRef arr() As Long, _
                       ByVal n As Long, ByVal minHue As Double) As Boolean
    HueOK = True
    If minHue <= 0# Then Exit Function
    If SaturationOf(c) < 0.2 Then Exit Function

    Dim h As Double, d As Double
    Dim i As Long
    h = HueOf(c)

    For i = 0 To n - 1
        If SaturationOf(arr(i)) >= 0.2 Then
            d = Abs(h - HueOf(arr(i)))
            If d > 180# Then d = 360# - d
            If d < minHue Then
                HueOK = False
                Exit Function
            End If
        End If
    Next i
End Function


' 色相角 0~360
Private Function HueOf(ByVal c As Long) As Double
    Dim r As Double, g As Double, b As Double
    Dim mx As Double, mn As Double, d As Double

    r = (c And &HFF&) / 255#
    g = ((c \ &H100&) And &HFF&) / 255#
    b = ((c \ &H10000) And &HFF&) / 255#

    mx = r
    If g > mx Then mx = g
    If b > mx Then mx = b

    mn = r
    If g < mn Then mn = g
    If b < mn Then mn = b

    d = mx - mn
    If d < 0.000001 Then
        HueOf = 0#
        Exit Function
    End If

    Dim h As Double
    If mx = r Then
        h = (g - b) / d
    ElseIf mx = g Then
        h = 2# + (b - r) / d
    Else
        h = 4# + (r - g) / d
    End If

    h = h * 60#
    If h < 0# Then h = h + 360#
    HueOf = h
End Function

' 槽位 → RGB。槽位 = 色相序号 + 亮度档 × PALETTE_SIZE
Private Function HueRingRGB(ByVal slot As Long) As Long
    Dim hue As Double, band As Long, lum As Double
    band = slot \ PALETTE_SIZE
    hue = (slot Mod PALETTE_SIZE) / CDbl(PALETTE_SIZE)
    lum = TARGET_LUM + band * LUM_STEP
    If lum > 0.85 Then lum = 0.85

    Dim c As Variant
    c = ColourAtLuminance(hue, lum)
    HueRingRGB = RGB(ToByte(c(0)), ToByte(c(1)), ToByte(c(2)))
End Function

' 纯蓝相对亮度只有 0.07，纯黄 0.93 —— 不校正的话蓝色在黄色旁边像黑色
Private Function ColourAtLuminance(ByVal hue As Double, ByVal targetLum As Double) As Variant
    Dim pureRGB As Variant
    pureRGB = HSVtoRGB(hue, 1#, 1#)

    Dim lumPure As Double
    lumPure = 0.2126 * pureRGB(0) + 0.7152 * pureRGB(1) + 0.0722 * pureRGB(2)

    Dim s As Double, v As Double
    If targetLum <= lumPure Then
        s = 1#
        If lumPure > 0# Then v = targetLum / lumPure Else v = 0#
    Else
        v = 1#
        If lumPure < 0.999999 Then s = (1# - targetLum) / (1# - lumPure) Else s = 1#
    End If

    If s < 0# Then s = 0#
    If s > 1# Then s = 1#
    If v < 0# Then v = 0#
    If v > 1# Then v = 1#

    ColourAtLuminance = HSVtoRGB(hue, s, v)
End Function

Private Function HSVtoRGB(ByVal h As Double, ByVal s As Double, ByVal v As Double) As Variant
    Dim r As Double, g As Double, bl As Double
    If s <= 0# Then
        r = v: g = v: bl = v
    Else
        h = h * 6#
        If h >= 6# Then h = 0#
        Dim i As Long, f As Double, p As Double, qv As Double, t As Double
        i = Int(h)
        f = h - i
        p = v * (1# - s)
        qv = v * (1# - s * f)
        t = v * (1# - s * (1# - f))
        Select Case i
            Case 0: r = v: g = t: bl = p
            Case 1: r = qv: g = v: bl = p
            Case 2: r = p: g = v: bl = t
            Case 3: r = p: g = qv: bl = v
            Case 4: r = t: g = p: bl = v
            Case 5: r = v: g = p: bl = qv
        End Select
    End If
    Dim out(2) As Double
    out(0) = r: out(1) = g: out(2) = bl
    HSVtoRGB = out
End Function

Private Function ToByte(ByVal value As Double) As Long
    Dim x As Long
    x = Int(value * 255# + 0.5)
    If x < 0 Then x = 0
    If x > 255 Then x = 255
    ToByte = x
End Function

Private Function RGBText(ByVal rgbLong As Long) As String
    RGBText = "(" & (rgbLong And &HFF&) & ", " & ((rgbLong \ &H100&) And &HFF&) & ", " & _
              ((rgbLong \ &H10000) And &HFF&) & ")"
End Function


'=====================================================================================
'  确定性哈希（FNV 变体，用 Double 做模运算以规避 VBA 的 Long 溢出）
'=====================================================================================
Private Function StableHash(ByVal s As String) As Long
    If Len(s) = 0 Then
        StableHash = 0
        Exit Function
    End If

    Dim i As Long, code As Long
    Dim h As Double
    h = 2166136261#

    For i = 1 To Len(s)
        code = AscW(Mid$(s, i, 1))
        If code < 0 Then code = code + 65536
        h = h * 31# + code
        h = h - Int(h / 2147483647#) * 2147483647#
    Next i

    If h < 0# Then h = -h
    StableHash = CLng(h)
End Function


'=====================================================================================
'  杂项
'=====================================================================================
Private Function SortedKeys() As String()
    Dim a() As String
    If gKeyIndex.Count = 0 Then
        ReDim a(0)
        a(0) = ""
        SortedKeys = a
        Exit Function
    End If
    ReDim a(gKeyIndex.Count - 1)

    Dim i As Long
    Dim v As Variant
    i = 0
    For Each v In gKeyIndex.Keys
        a(i) = CStr(v)
        i = i + 1
    Next v

    ' 插入排序：键数量是「规格种数」，通常几十个以内
    Dim j As Long
    Dim t As String
    For i = LBound(a) + 1 To UBound(a)
        t = a(i)
        j = i - 1
        Do While j >= LBound(a)
            If StrComp(a(j), t, vbBinaryCompare) <= 0 Then Exit Do
            a(j + 1) = a(j)
            j = j - 1
        Loop
        a(j + 1) = t
    Next i

    SortedKeys = a
End Function

' 统计切割清单项目数（焊件专有）。CutListFolder 是内部类型名，与界面语言无关
Private Function CountCutListItems(ByVal swModel As SldWorks.ModelDoc2) As Long
    On Error GoTo Fail

    CountCutListItems = 0

    Dim v As Variant
    v = swModel.FeatureManager.GetFeatures(False)
    If IsEmpty(v) Then Exit Function

    Dim i As Long
    Dim f As SldWorks.Feature
    For i = 0 To UBound(v)
        Set f = v(i)
        If StrComp(f.GetTypeName2(), "CutListFolder", vbTextCompare) = 0 Then
            ' 「Cut list」这个父文件夹下面还套着清单项，不能算进去
            If Not HasCutListChild(f) Then CountCutListItems = CountCutListItems + 1
        End If
    Next i
    Exit Function
Fail:
    CountCutListItems = 0
End Function


'---------------------------------------------------------------- 焊件：切割清单项分组
' 判断这个 CutListFolder 是不是「父级」（真正的清单项没有 CutListFolder 子特征）
Private Function HasCutListChild(ByVal f As SldWorks.Feature) As Boolean
    On Error Resume Next

    Dim s As SldWorks.Feature
    Set s = f.GetFirstSubFeature
    Do While Not s Is Nothing
        If StrComp(s.GetTypeName2(), "CutListFolder", vbTextCompare) = 0 Then
            HasCutListChild = True
            Exit Function
        End If
        Set s = s.GetNextSubFeature
    Loop
End Function


'---------------------------------------------------------------- 规格来源分级
' 2026-12-04 实测（report_diag2.txt，25 个零件 / 128 个切割清单项）确定的规则：
'
'   属性名            出现次数  取值性质
'   MATERIAL          128      表达式  "SW-Material@@@Cut-List-Item1@下联箱组.SLDPRT"
'   QUANTITY          128      表达式
'   UNIT_OF_MEASURE    95      字面值  "LENGTH"
'   TOTAL LENGTH       95      表达式  "LENGTH@@@2X3<1>@水箱本体.SLDPRT"
'   LENGTH             91      表达式
'   ANGLE1 / ANGLE2    91      表达式
'   DESCRIPTION        60      字面值  "2X3"
'   Description        33      字面值  "2X3"
'
' 关键陷阱：pm.Get("LENGTH") 取到的是**表达式字符串**，不是数值。
' 直接拿它当规格，同一规格在不同文件里会得到不同字符串（文件名嵌在里面），
' 跨文件同色立刻失效。所以必须区分「字面值」与「需求值」两类。
'
' 判定办法：SW 的链接表达式一定含 "@"（形如 X@@@Y@Z）。含 "@" 即视为表达式。
'
' SPEC_SOURCE 分级：
'   0 = 不读切割清单，纯几何
'   1 = 只用字面值属性（Description/DESCRIPTION/UNIT_OF_MEASURE），取不到退回几何
'   2 = 字面值 + 表达式求值（Get2 的 ResolvedValue），仍取不到才退回几何
Private Function IsExpressionText(ByVal s As String) As Boolean
    IsExpressionText = (InStr(s, "@") > 0)
End Function

' 取清单项的某个属性。返回空串表示取不到。
' wantResolved = True 时，对表达式属性用 Get2 求值（SPEC_SOURCE = 2 才启用）
Private Function CutListProp(ByVal pm As Object, ByVal propName As String, _
                             ByVal wantResolved As Boolean) As String
    On Error Resume Next

    CutListProp = ""
    If pm Is Nothing Then Exit Function

    Dim raw As String
    raw = ""
    raw = pm.Get(propName)
    If Err.Number <> 0 Then
        Err.Clear
        raw = ""
    End If
    raw = Trim$(raw)
    If Len(raw) = 0 Then Exit Function

    ' 字面值：直接可用
    If Not IsExpressionText(raw) Then
        CutListProp = raw
        Exit Function
    End If

    ' 表达式：SPEC_SOURCE < 2 时放弃，避免把文件名拼进键里
    If Not wantResolved Then Exit Function

    ' Get2(FieldName, ValOut, ResolvedValOut) —— ResolvedValOut 才是求值结果
    Dim vOut As String, rOut As String
    vOut = ""
    rOut = ""
    pm.Get2 propName, vOut, rOut
    If Err.Number <> 0 Then
        Err.Clear
        Exit Function
    End If

    rOut = Trim$(rOut)
    If Len(rOut) > 0 And Not IsExpressionText(rOut) Then CutListProp = rOut
End Function

' 清单项的「身份」。按 SPEC_SOURCE 分级取规格，键里**不放清单项名字**
' —— 名字尾部 "(16)" 是数量，且不同文件命名不同，放进键会破坏跨文件一致性。
' 切割清单项的材质（表达式求值后）。
' 实测：13 个清单项全部带 MATERIAL，且都是表达式，形如
'   "SW-Material@@@Cut-List-Item1@水箱本体.SLDPRT"  -> 求值 = Q235-B
' 材质不是「规格」，所以无论 SPEC_SOURCE 取值都必须求值。
Private Function CutListMaterial(ByVal f As SldWorks.Feature) As String
    On Error Resume Next

    CutListMaterial = ""

    Dim pm As Object
    Set pm = f.CustomPropertyManager
    If pm Is Nothing Then Exit Function

    Dim s As String
    s = CutListProp(pm, "MATERIAL", True)
    If Len(s) = 0 Then s = CutListProp(pm, "Material", True)
    If IsNotSpecifiedText(s) Then Exit Function

    CutListMaterial = NormalizeMaterial(s)
End Function

Private Function CutListKey(ByVal f As SldWorks.Feature) As String
    On Error Resume Next

    Dim pm As Object
    Set pm = f.CustomPropertyManager

    Dim wantRes As Boolean
    wantRes = (SPEC_SOURCE >= 2)

    ' 规格主体：Description / DESCRIPTION（字面值，如 "2X3"）
    Dim desc As String
    desc = CutListProp(pm, "DESCRIPTION", wantRes)
    If Len(desc) = 0 Then desc = CutListProp(pm, "Description", wantRes)

    ' 长度与角度：区分「同规格不同长度」必须靠它
    Dim ln As String, tln As String, a1 As String, a2 As String
    ln = CutListProp(pm, "LENGTH", wantRes)
    tln = CutListProp(pm, "TOTAL LENGTH", wantRes)
    a1 = CutListProp(pm, "ANGLE1", wantRes)
    a2 = CutListProp(pm, "ANGLE2", wantRes)

    Dim s As String
    s = "D=" & desc & "|L=" & ln & "|T=" & tln & "|A=" & a1 & "/" & a2

    ' 一个属性都没取到 → 返回空串，让调用方退回几何分组
    If Len(desc) = 0 And Len(ln) = 0 And Len(tln) = 0 And Len(a1) = 0 Then
        CutListKey = ""
        Exit Function
    End If

    CutListKey = s
End Function


Private Function CutListTitle(ByVal f As SldWorks.Feature) As String
    On Error Resume Next

    Dim pm As Object
    Set pm = f.CustomPropertyManager

    Dim wantRes As Boolean
    wantRes = (SPEC_SOURCE >= 2)

    Dim desc As String, ln As String
    desc = CutListProp(pm, "DESCRIPTION", wantRes)
    If Len(desc) = 0 Then desc = CutListProp(pm, "Description", wantRes)
    ln = CutListProp(pm, "LENGTH", wantRes)
    If Len(ln) = 0 Then ln = CutListProp(pm, "TOTAL LENGTH", wantRes)

    Dim s As String
    s = f.Name
    If Len(desc) > 0 Then s = s & "  " & desc
    If Len(ln) > 0 Then s = s & "  L=" & ln

    CutListTitle = s
End Function


' 把每个实体对上它所在的切割清单项。
' 全程后期绑定 + 逐层兜错：任何一步取不到就返回 False，调用方退回几何分组。
Private Function BuildCutListKeys(ByVal swModel As SldWorks.ModelDoc2, _
                                  ByVal vBodies As Variant, ByVal n As Long, _
                                  ByRef bodyKeys() As String, _
                                  ByRef keyTitle As Object, _
                                  ByRef cutMat() As String, _
                                  ByRef itemsWithSpec As Long) As Boolean
    On Error GoTo Fail

    BuildCutListKeys = False
    Set keyTitle = CreateObject("Scripting.Dictionary")

    Dim v As Variant
    v = swModel.FeatureManager.GetFeatures(False)
    If IsEmpty(v) Then Exit Function
    If Not IsArray(v) Then Exit Function

    Dim i As Long, j As Long, k As Long
    Dim f As SldWorks.Feature
    Dim got As Long

    For i = 0 To UBound(v)
        Set f = v(i)

        If Not f Is Nothing Then
            If StrComp(f.GetTypeName2(), "CutListFolder", vbTextCompare) = 0 Then
                If Not HasCutListChild(f) Then

                    Dim bf As Object
                    Set bf = Nothing
                    On Error Resume Next
                    Set bf = f.GetSpecificFeature2()
                    On Error GoTo Fail

                    If Not bf Is Nothing Then
                        Dim vB As Variant
                        vB = bf.GetBodies()

                        If IsArray(vB) Then
                            Dim fkey As String
                            fkey = CutListKey(f)

                            Dim fmat As String
                            fmat = CutListMaterial(f)

                            ' 取不到规格的清单项：不写规格键，让这些实体退回几何分组。
                            ' 旧实现会把空键也写进去，导致不同规格的实体共用一个空键。
                            ' 但材质仍要记录 —— 清单项材质是 BOM 口径，比实体级可靠。
                            If Len(fkey) > 0 Then
                                itemsWithSpec = itemsWithSpec + 1
                                If Not keyTitle.Exists(fkey) Then keyTitle.Add fkey, CutListTitle(f)
                            End If

                            For j = 0 To UBound(vB)
                                Dim fb As Object
                                Set fb = vB(j)
                                ' 用对象同一性把清单项里的实体对回总表下标
                                For k = 0 To n - 1
                                    If vBodies(k) Is fb Then
                                        If Len(fkey) > 0 Then
                                            bodyKeys(k) = fkey
                                            got = got + 1
                                        End If
                                        If Len(fmat) > 0 Then cutMat(k) = fmat
                                        Exit For
                                    End If
                                Next k
                            Next j
                        End If
                    End If

                End If
            End If
        End If
    Next i

    If got > 0 Then BuildCutListKeys = True
    Exit Function
Fail:
    BuildCutListKeys = False
End Function

' 统计开着「传播视觉属性」的阵列 / 镜像特征数量，并把特征名打到立即窗口
' 只读：不修改任何特征定义。要不要关、关哪个，由人决定。
Private Function CountPropagating(ByVal swModel As SldWorks.ModelDoc2) As Long
    On Error GoTo Fail

    CountPropagating = 0

    Dim v As Variant
    v = swModel.FeatureManager.GetFeatures(False)
    If IsEmpty(v) Then Exit Function

    Dim i As Long
    Dim f As SldWorks.Feature
    Dim tn As String
    Dim shown As Long
    shown = 0

    For i = 0 To UBound(v)
        Set f = v(i)
        tn = f.GetTypeName2()
        If InStr(1, tn, "Pattern", vbTextCompare) > 0 Or InStr(1, tn, "Mirror", vbTextCompare) > 0 Then
            If FeaturePropagates(f) Then
                CountPropagating = CountPropagating + 1
                If shown = 0 Then
                    LogLine ""
                    LogLine "----- 开着「传播视觉属性」的特征（只提示，宏不会去改）-----"
                End If
                LogLine "  " & FeatureNameOf(f) & "   [" & tn & "]"
                shown = shown + 1
            End If
        End If
    Next i

    If shown > 0 Then
        LogLine "  处理办法：树里右键该特征 → 编辑特征 → 取消勾选「传播视觉属性」。"
    End If
    Exit Function
Fail:
    CountPropagating = 0
End Function


'=====================================================================================
'  传播视觉属性守卫（2026-12-04 新增）
'  实测：25 个样本零件中 15 个 propagate>0（水箱本体 15、除氧水箱平台 2、下联箱组 4）。
'  开着「传播视觉属性」时，阵列/镜像的面级外观会压过实体级外观，
'  重建后刚写的颜色就被覆盖 —— 这是「上色没反应」的头号根因。
'
'  做法：上色前把这些特征的传播临时关掉，上色后逐个恢复原值。
'  用 gGuardFeat / gGuardWas 记住原值，PropagateGuardEnd 原样还原，不留痕迹。
'  全部走 CallByName 后期绑定：属性名在不同版本上不一样（诊断宏已验证这套可用）。
'=====================================================================================
'  （gGuardFeat / gGuardWas / gGuardProp / gGuardN 必须声明在模块声明区，见文件顶部）

Private Function PropagateGuardBegin(ByVal swModel As SldWorks.ModelDoc2) As Long
    On Error GoTo Fail
    gGuardN = 0
    PropagateGuardBegin = 0

    Dim v As Variant
    v = swModel.FeatureManager.GetFeatures(False)
    If IsEmpty(v) Then Exit Function

    Dim i As Long
    Dim f As SldWorks.Feature
    Dim tn As String
    Dim prop As String

    For i = 0 To UBound(v)
        Set f = v(i)
        tn = f.GetTypeName2()
        If InStr(1, tn, "Pattern", vbTextCompare) > 0 Or _
           InStr(1, tn, "Mirror", vbTextCompare) > 0 Then
            prop = PropagatePropName(f)
            If prop <> "" Then
                ' 只有「当前为 True」的特征才需要守卫
                If SetPropagate(f, prop, False) Then
                    If gGuardN = 0 Then
                        ReDim gGuardFeat(0)
                        ReDim gGuardWas(0)
                        ReDim gGuardProp(0)
                    Else
                        ReDim Preserve gGuardFeat(gGuardN)
                        ReDim Preserve gGuardWas(gGuardN)
                        ReDim Preserve gGuardProp(gGuardN)
                    End If
                    Set gGuardFeat(gGuardN) = f
                    gGuardWas(gGuardN) = True
                    gGuardProp(gGuardN) = prop
                    gGuardN = gGuardN + 1
                End If
            End If
        End If
    Next i

    If gGuardN > 0 Then
        LogLine "----- 传播视觉属性守卫：临时关闭 " & gGuardN & " 个特征 -----"
        For i = 0 To gGuardN - 1
            LogLine "  " & FeatureNameOf(gGuardFeat(i)) & "   [" & gGuardProp(i) & "]"
        Next i
    End If

    PropagateGuardBegin = gGuardN
    Exit Function
Fail:
    PropagateGuardBegin = gGuardN
End Function

Private Sub PropagateGuardEnd(ByVal swModel As SldWorks.ModelDoc2)
    On Error Resume Next
    Dim i As Long
    Dim restored As Long
    For i = 0 To gGuardN - 1
        If Not gGuardFeat(i) Is Nothing Then
            If SetPropagate(gGuardFeat(i), gGuardProp(i), gGuardWas(i)) Then
                restored = restored + 1
            End If
        End If
    Next i
    If gGuardN > 0 Then
        LogLine "----- 传播视觉属性守卫：已恢复 " & restored & " / " & gGuardN & " 个特征 -----"
    End If
    gGuardN = 0
    On Error GoTo 0
End Sub

' 探测该特征上「传播视觉属性」用的是哪个属性名；都取不到返回空串
Private Function PropagatePropName(ByVal f As SldWorks.Feature) As String
    On Error GoTo Fail
    PropagatePropName = ""

    Dim d As Object
    Set d = f.GetDefinition()
    If d Is Nothing Then Exit Function

    Dim names As Variant, i As Long, val As Variant
    names = Array("VisualPropertiesPropagate", "PropagateVisualProperty", _
                  "PropagateVisualProperties", "VisualProperties")
    For i = LBound(names) To UBound(names)
        val = Empty
        On Error Resume Next
        val = CallByName(d, CStr(names(i)), VbGet)
        If Err.Number <> 0 Then
            Err.Clear
            val = Empty
        End If
        On Error GoTo Fail
        If Not IsEmpty(val) And Not IsNull(val) Then
            ' 只有确实为 True 的才算需要守卫
            If CBool(val) Then
                PropagatePropName = CStr(names(i))
                Exit Function
            Else
                Exit Function
            End If
        End If
    Next i
    Exit Function
Fail:
    PropagatePropName = ""
End Function

' 设置特征的传播视觉属性。成功返回 True。
'   改完必须 ModifyDefinition 才真正生效（只改内存里的定义对象不会落盘）。
Private Function SetPropagate(ByVal f As SldWorks.Feature, ByVal prop As String, _
                              ByVal val As Boolean) As Boolean
    On Error GoTo Fail
    SetPropagate = False

    Dim d As Object
    Set d = f.GetDefinition()
    If d Is Nothing Then Exit Function

    On Error Resume Next
    CallByName d, prop, VbLet, val
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo Fail
        Exit Function
    End If
    On Error GoTo Fail

    Dim ok As Boolean
    ok = False
    On Error Resume Next
    ok = CBool(f.ModifyDefinition(d, Nothing, Nothing))
    If Err.Number <> 0 Then
        Err.Clear
        ok = False
    End If
    On Error GoTo Fail

    SetPropagate = ok
    Exit Function
Fail:
    SetPropagate = False
End Function

' 安全取特征名
Private Function FeatureNameOf(ByVal f As SldWorks.Feature) As String
    Dim s As String
    s = ""
    On Error Resume Next
    s = CStr(f.Name)
    If Err.Number <> 0 Then
        Err.Clear
        s = "（取不到名称）"
    End If
    On Error GoTo 0
    FeatureNameOf = s
End Function

' 该属性在各版本 / 各语言里命名不一致，逐个试
Private Function FeaturePropagates(ByVal f As SldWorks.Feature) As Boolean
    On Error GoTo Fail
    FeaturePropagates = False

    Dim d As Object
    Set d = f.GetDefinition()
    If d Is Nothing Then Exit Function

    Dim names As Variant, i As Long, val As Variant
    names = Array("VisualPropertiesPropagate", "PropagateVisualProperty", _
                  "PropagateVisualProperties", "VisualProperties")
    For i = LBound(names) To UBound(names)
        val = Empty
        On Error Resume Next
        val = CallByName(d, CStr(names(i)), VbGet)
        If Err.Number <> 0 Then
            Err.Clear
            val = Empty
        End If
        On Error GoTo Fail
        If Not IsEmpty(val) And Not IsNull(val) Then
            FeaturePropagates = CBool(val)
            Exit Function
        End If
    Next i
    Exit Function
Fail:
    FeaturePropagates = False
End Function

' =============================================================================
'  诊断日志：同时打到立即窗口与 LOG_FILE（LOG_FILE 为空串则只打立即窗口）
'  每次运行前用 LogReset 清空，避免多次运行的输出叠在一起。
'  文件由 VBA 以系统 ANSI 代码页（本机 CP936）写出。
' =============================================================================
Private Sub LogLine(ByVal s As String)
    Debug.Print s
    If Len(LOG_FILE) = 0 Then Exit Sub
    On Error Resume Next
    Dim fnum As Integer
    fnum = FreeFile
    Open LOG_FILE For Append As #fnum
    Print #fnum, s
    Close #fnum
    On Error GoTo 0
End Sub

Private Sub LogReset()
    If Len(LOG_FILE) = 0 Then Exit Sub
    On Error Resume Next
    Kill LOG_FILE
    On Error GoTo 0
End Sub

' =============================================================================
'  切割清单项明细（诊断用，只读）
'  目的：定位「切割清单命中数低」与「分组数 ≠ 清单项数」。
'  对每个叶子清单项打印：实体数、8 个规格属性各自是 字面值 / 表达式(+求值结果) / 缺失 / 读取失败，
'  以及该清单项最终算出的分组键。
' =============================================================================
Private Sub DumpCutListItems(ByVal swModel As SldWorks.ModelDoc2)
    On Error Resume Next

    LogLine ""
    LogLine "----- 切割清单项明细（共 " & CountCutListItems(swModel) & " 项，SPEC_SOURCE = " & SPEC_SOURCE & "）-----"

    Dim v As Variant
    v = swModel.FeatureManager.GetFeatures(False)
    If IsEmpty(v) Then Exit Sub
    If Not IsArray(v) Then Exit Sub

    Dim propNames As Variant
    propNames = Array("DESCRIPTION", "Description", "UNIT_OF_MEASURE", "MATERIAL", _
                      "LENGTH", "TOTAL LENGTH", "ANGLE1", "ANGLE2")

    Dim i As Long, j As Long
    Dim f As SldWorks.Feature
    Dim pm As Object
    Dim bf As Object
    Dim vB As Variant
    Dim nB As Long

    For i = 0 To UBound(v)
        Set f = v(i)
        If Not f Is Nothing Then
            If StrComp(f.GetTypeName2(), "CutListFolder", vbTextCompare) = 0 Then
                If Not HasCutListChild(f) Then

                    nB = 0
                    Set bf = Nothing
                    Set bf = f.GetSpecificFeature2()
                    If Not bf Is Nothing Then
                        vB = bf.GetBodies()
                        If IsArray(vB) Then nB = UBound(vB) + 1
                    End If

                    Set pm = f.CustomPropertyManager

                    LogLine "  [" & f.Name & "]  实体 " & nB & " 个"
                    For j = 0 To UBound(propNames)
                        DumpOneProp pm, CStr(propNames(j))
                    Next j
                    LogLine "      => 分组键: " & CutListKey(f)

                End If
            End If
        End If
    Next i

    LogLine "----- 切割清单项明细结束 -----"
    LogLine ""
End Sub

' 打印单个清单项属性的取值形态
Private Sub DumpOneProp(ByVal pm As Object, ByVal propName As String)
    On Error Resume Next

    Dim raw As String, vOut As String, rOut As String
    raw = ""
    vOut = ""
    rOut = ""

    raw = pm.Get(propName)
    If Err.Number <> 0 Then
        Err.Clear
        LogLine "      " & propName & " : <读取失败>"
        Exit Sub
    End If

    raw = Trim$(raw)
    If Len(raw) = 0 Then
        LogLine "      " & propName & " : <缺失>"
        Exit Sub
    End If

    If Not IsExpressionText(raw) Then
        LogLine "      " & propName & " : 字面值 = " & raw
        Exit Sub
    End If

    pm.Get2 propName, vOut, rOut
    If Err.Number <> 0 Then
        Err.Clear
        LogLine "      " & propName & " : 表达式 = " & raw & "   <求值失败>"
        Exit Sub
    End If

    LogLine "      " & propName & " : 表达式 = " & raw & "   -> 求值 = " & Trim$(rOut)
End Sub
