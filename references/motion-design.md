# 原生 PPT 动效：先写解释，再安排时间

用户要求学习动态效果，并明确偏爱此前10页绿色排版优化版。动效应延续已选视觉方向；不能借学习动效自行改成另一种风格。

## 按讲解任务选动效

|任务|优先实现|判断是否有用|
|--|--|--|
|一页有多个阅读步骤|按语义分组，逐组出现或淡入|当前只让观众读一个新重点，结论随解释揭示|
|说明总量守恒、分配或位置关系|同一批原生对象沿路径移动|数量、大小、颜色身份和目标位置可核对|
|同一对象跨页改变位置或尺寸|目标软件支持时使用 Morph|前后对象一一对应，实播有中间位置而非仅交叉淡化|
|强调当前讲解位置|克制的局部标记、遮罩或高亮|标记移动不被误解为人、物或因果的真实流动|

先定义起点、改变、终点和停顿。淡入约0.3–0.6秒、解释性移动约1–2秒可作为试排起点，这是设计建议，不是软件标准。正式课堂按讲解需要安排点击；短视频预览可另设自动计时，不能用20秒试播时长代替教师完整讲课节奏。不要默认给每个字或装饰都添加动画。

## 已实测的实现方式（2026-12-01）

4页绿色动效试稿已由本机 PowerPoint 16.0 build20625 打开、保存、直接导出1280×720 MP4。逐帧查看了分步淡入、视线标记移动、方块重排及两题依次出现。视频约20.09秒；仅验证该文件与该机器，不保证所有Office/WPS/网页预览环境。

- 原始值2、3、3、4、4、20；共36个原生单位块。16绿、20棕，均摊成6列每列6块。34个对象实际移动，2个原位不动；数量、颜色与大小保留。例子为教学思想实验，不是新测量。
- `Sequence.AddEffect(shape,10,0,2)` 为本次实测的淡入；`Timing.Duration`与`TriggerDelayTime`控制时长和时间。触发常量1为点击、2为与前一动画同时、3为上一动画之后；复杂序列仍须实播核对累计时序。
- 路径用`AddEffect(shape,149,0,2)`添加，再设`Behaviors.Item(1).MotionEffect.Path`。本次路径字符串`M 0 0 L dx dy E`；dx/dy用目标与起点的位置差除以幻灯片宽/高。用不受系统小数逗号影响的InvariantCulture写入。对象中心相对位移与左上角位置差相同。
- 本机`SlideShowTransition.EntryEffect=3954`被接口拒绝，故试稿实际采用原生路径动画，不能称为已验证Morph。该拒绝只证明本机该调用失败，不能据此断言所有16.0版不支持Morph。可在明确支持的目标软件另验。
- Morph对象强制匹配可采用唯一`!!名称`；一页中不能重复，前后同类对象一一对应。图表的Morph可能仅交叉淡化，不得宣传成柱形连续几何变形。

## 本次发现的易错点

1. 导入页的不同图片可能重名。按`Shapes.Range(names)`分组前，为全部顶层对象建立唯一名称（保留需匹配的`!!`名称）。本次同名照片曾让背景被错分进动画组，真实视频首帧才暴露问题；修复后重新导出查看。
2. 同一位置的文字先退出、另一段再进入，属于时间分层。直接导出静态PDF会同时显示两段。应在加入替换文字前导出可读的关键状态，或另行制作阅读版；不能把叠字PDF交给用户当成静态成品。
3. 按语义分组，而不是只按坐标机械分组。图片、底板、注释应同一步出现；箭头与结论也要检查揭示时机。全页背景和导航通常保持稳定。
4. 动画结构存在不代表已播放正确。PPTX里的`p:timing`、`p:animMotion`只能作结构证据；必须由目标软件实播或直接导出视频，查看起点、中间帧、终点、换页衔接及文字替换。
5. `CreateVideo`异步状态0无任务、1进行中、2排队、3完成、4失败。完成前保持所属演示文稿与应用存活；设超时并保留原稿，勿全局杀掉用户Office进程。

## 官方来源

- 动画与切换区别：https://support.microsoft.com/en-us/powerpoint/the-difference-between-animations-and-transitions
- Morph匹配与边界：https://support.microsoft.com/en-us/powerpoint/morph-transition-tips-and-tricks
- 添加原生动画：https://learn.microsoft.com/en-us/office/vba/api/powerpoint.sequence.addeffect
- 触发类型：https://learn.microsoft.com/en-us/office/vba/api/powerpoint.msoanimtriggertype
- 路径属性：https://learn.microsoft.com/en-us/office/vba/api/powerpoint.motioneffect.path
- 视频导出：https://learn.microsoft.com/en-us/office/vba/api/powerpoint.presentation.createvideo
- 导出状态：https://learn.microsoft.com/en-us/office/vba/api/powerpoint.ppmediataskstatus

局部放大、交互导航、复杂遮罩、3D与音画同步可按新任务研究；本次未实作验收，不能声称已经掌握或验证。
