# ppt-demo

一个可安装的中文PPT制作skill，整合内容构图、绿色调研风格、公开课教学设计与原生动画实践。它记录设计判断和验证方法，不是把所有主题塞进同一份模板。

## 能做什么

- 根据内容关系设计可编辑的汇报、答辩与教学PPT。
- 使用方块章节、混合中文字体、适配照片和渐隐底纹，保持清楚的阅读路线。
- 按讲解顺序出现内容，用路径移动解释重排与总量守恒。
- 渲染逐页检查，并区分“动画结构存在”和“真实播放通过”。

## 安装为Codex skill

把仓库克隆到个人skills目录下的`ppt-demo`文件夹。Windows PowerShell示例：

```powershell
git clone https://github.com/Liu-dev1/ppt-demo.git "$env:USERPROFILE/.codex/skills/ppt-demo"
```

安装完成后，开启能读取新skill的会话，调用：

> 使用 $ppt-demo，做一份10页的调查方法公开课。风格沿用绿色图文排版，内容保持可编辑，关键推导加入适量动画。

自定义`CODEX_HOME`的用户应安装到其`skills`目录。文件夹已存在时，检查内容后更新，不覆盖个人修改。Python依赖、示例和PowerPoint工具使用方法见[技术实现](references/implementation.md)。仅阅读skill无需安装Python库。

## 目录

- [SKILL.md](SKILL.md)：入口和制作工作流。
- [references](references)：设计方法、扩展技巧、教学设计、动效与实现。
- [examples/build_units.py](examples/build_units.py)：无外部图片的36单位重排示例。
- [scripts](scripts)：原生动效与PDF/PNG导出工具。

默认绿色方向来自本次用户偏好，新的品牌与用途优先。仓库不含用户提供的原始PPT、截图、聊天原文、密钥或虚拟环境。示例数字为虚构教学数据。未包含第三方商业模板或原作者作品截图；外部学习资料保留原作者链接。

## 验证边界

路径动画与淡入的基础方法已在Windows桌面PowerPoint实测。本机曾拒绝Morph的COM设置，不能声称已完成跨版本Morph验证。网站预览、PDF和WPS的呈现可能不同；请在最终播放环境检查。示例不需要图片生成服务或API密钥。

2026-12-02已运行本仓库独立示例，完成两页PPT、34条原生移动路径、MP4导出及PDF/PNG渲染；skill格式和本地文档引用检查通过。自动化运行结果不代替最终课件的逐页与实播检查。
