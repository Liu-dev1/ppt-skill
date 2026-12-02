# ppt-skill

一套保留个人审美与制作方式的中文PPT skill：**场景与材料融入页面，几何关系解释内容，混合字体各有角色，画面丰富而有主次，动态配合讲解。** 从用户确认的成稿学习制作方法，根据新主题独立构图。

## 已认可的十页样稿

![大学教学管理十页总览](assets/approved-university/overview.jpg)

[可编辑PPTX](assets/approved-university/deck.pptx) · [逐页预览与构图拆解](references/approved-style.md)

《大学教学管理》于2026-12-02获用户认可。样稿包含政策材料叠放、职责色带、课程设计书页、冲突周历、图文反馈、支持记录、问题台账、指标分式和实施台阶。文字、关系图、记录单与表格主要为原生对象；插画与照片为位图。

确认的是场景、材料、几何和文字协同的方法，不是固定使用校园、绿色或笔记本。保留用户两轮反馈作为检查依据：既避免重复和杂乱，也避免收简后只剩配色、细字与普通表格。

## 能做什么

- 根据内容关系设计可编辑的调研汇报、答辩与教学PPT。
- 使用方块或斜切章节、混合中文字体、适配图片和渐隐底纹，保持清楚的阅读路线。
- 按讲解顺序出现内容，用原生路径移动解释过程与总量守恒。
- 渲染后逐页检查，区分动画结构存在与真实播放通过。

从[入口](SKILL.md)开始，按任务读取[认可样稿](references/approved-style.md)、[设计方法](references/design-method.md)、[扩展技巧](references/ppt-techniques.md)、[教学设计](references/lecture-design.md)、[动效](references/motion-design.md)与[技术实现](references/implementation.md)。

## 安装与调用

Windows PowerShell示例：

```powershell
git clone https://github.com/Liu-dev1/ppt-skill.git "$env:USERPROFILE/.codex/skills/ppt-skill"
```

自定义`CODEX_HOME`时安装到其`skills`目录；已有同名文件夹时先检查个人修改。安装后在能读取新skill的会话中调用：

> 使用 $ppt-skill，做一份10页调查方法公开课。参考已认可样稿的图文组织方式，根据新内容独立排版，关键推导加入适量动画。

仅阅读skill无需Python依赖。生成代码示例需要[requirements.txt](requirements.txt)中的库；PowerPoint动效和渲染脚本需要Windows桌面PowerPoint，使用见[技术实现](references/implementation.md)。

## 随附资源与验证边界

- [assets/approved-university](assets/approved-university)：认可的新稿、十页总览和逐页PNG。
- [examples/build_units.py](examples/build_units.py)：无需外部图片的两页36单位重排示例。
- [scripts](scripts)：原生动效和PDF/PNG导出工具。

基础淡入、路径动画及示例视频导出已在Windows桌面PowerPoint实测；Morph未完成跨版本验证。网站预览、PDF、WPS与实际播放可能不同，最终稿仍需在目标环境检查。认可样稿是一次完整风格确认，跨行业和跨课型的稳定性需要继续实测。

样稿内容包含方案示例，不是某所大学已实现的成果。AI生成场景属于示意素材；写作照片为Yender Gonzalez的[Unsplash作品](https://unsplash.com/photos/person-writing-on-white-paper-pKSygGpQmZE)，政策和图片出处保留在备注与[素材说明](references/approved-style.md#素材与事实边界)中。

仓库不收录用户原始参考PPT、参考截图、含原稿截图的对照图、本机路径、密钥或运行环境。示例可用于学习构图方法，不能将示意材料冒充真实调研结论。
