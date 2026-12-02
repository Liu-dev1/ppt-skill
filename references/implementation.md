# 技术实现与使用

## 安装依赖

Python 3.10+；从仓库根目录执行`python -m pip install -r requirements.txt`。示例锁定开发时使用的`pptx-designer==1.0.0b11`；升级时先核对公开API，再做一次实际生成和渲染。其依赖的`python-pptx`用于原生对象读写，不把图片当作文本替代物。第三方包遵循各自许可。

Windows的渲染和动效脚本需要桌面版Microsoft PowerPoint与PowerShell。不内置Office、字体或FFmpeg。其他系统可使用目标渲染器检查静态稿；本仓库的COM动效路径没有在其他环境验证。使用前检查`python -c "import pptx_designer; print(pptx_designer.__file__)"`，防止运行到另一套环境。

## 运行可编辑示例

```powershell
python examples/build_units.py --output ./work/units
pwsh -File scripts/apply_motion.ps1 -InputPptx ./work/units/units.pptx -SpecFile ./work/units/motion.json -OutputPptx ./work/units/units-animated.pptx -ExportVideo
pwsh -File scripts/render.ps1 -InputPptx ./work/units/units.pptx -OutputDir ./work/units/render
```

生成静态初始/终止状态、路径配置、真实带动画PPTX与MP4。PPT进入“幻灯片放映”才能看到效果；编辑界面与PDF不播放动画。例子仅说明单位守恒与重排，不代表完整课件的版式质量。

`motion.json`包含`slide_seconds`数组及`effects`数组。效果包含`slide`、唯一`shape`名称、`kind`（`fade`/`exit`/`move`）、`delay`与`duration`；`move`另有`to_x`、`to_y`，单位为英寸，指目标左上角。所给工具采用从页开始的自动时间线，不会替代正式课堂的点击与停顿设计。路径配置是可信任务输入，不读取或执行脚本字符串。

## 原生组件注意事项

- 创建完整主题后传入`Presentation(theme=theme, strict_theme=True)`，不要把几项配色直接当成完整主题。示例展示最小公开API。
- 坐标以英寸计，COM转为点乘72。原生图表保留数据来源与嵌入工作簿，验证值与轴范围。
- 中文字体需同时检查拉丁、东亚和复杂文字的font节点。若已有`a:ea`或`a:cs`，更新而不是重复追加；本次实践发现重复节点可使PowerPoint拒绝打开。
- 检查封面与章节的实际字体粗细。辅助函数若对全部标题强制`bold=False`，会消掉已设计的粗标题；字体角色应由调用方明确传入并在渲染中确认。
- 透明照片优先保留源图与原生透明处理。生成全尺寸PNG裁切可能使文件膨胀；交付前检查媒体大小、输出尺寸和文件体积。
- 原生渐变的`gradFill`放在几何之后、线条之前；XML节点顺序影响实际显示。
- 按名称操作前检查唯一性，尤其是不同照片重名。`!!`对象跨页一一匹配，不代表Morph已在目标软件验证。
- 同位替换文字应在不同时间出现。阅读版导出关键状态，避免PDF把时间分层叠成重影。

## 验收

实际打开PPTX、导出PDF/PNG并逐页看图；检测对象越界、数字守恒、原生可编辑范围。动画由PowerPoint直接导出视频，检查中间帧、换页衔接与触发顺序。视频导出失败应保留源稿并明确状态，不回报“已验证”。脚本不覆盖原稿，输出已存在时停止，用户可指定另一个文件名重试。
