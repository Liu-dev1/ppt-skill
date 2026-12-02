"""Build two editable states plus native motion configuration; no external assets."""
import argparse
import json
from pathlib import Path
from pptx_designer import Presentation, validate_resolved_theme
from pptx_designer.renderer.theme import ThemeComposer
from pptx_designer.tools.shapes import rect
from pptx_designer.tools.text import text
from pptx.dml.color import RGBColor
from pptx.util import Pt
from pptx.oxml.xmlchemy import OxmlElement

def build(output: Path):
    output.mkdir(parents=True, exist_ok=True)
    if any((output/n).exists() for n in ('units.pptx','motion.json','theme.json')):
        raise FileExistsError('Choose a fresh output directory; existing examples are preserved.')
    ink,green,paper,rust='#28543B','#60984F','#F7F8F2','#AF7045'
    theme=ThemeComposer().compose(palette='forest-green',fonts='chinese-classical',decoration='no-decoration',layout='asymmetric',seed=41)
    theme['colors'].update(background=paper,foreground=ink,primary=ink,accent=green)
    theme['typography']={'heading':'STKaiti','body':'Microsoft YaHei'}
    validate_resolved_theme(theme)
    prs=Presentation(theme=theme,strict_theme=True)
    prs.core_properties.title='36分钟的均摊 · 原生动效示例'
    positions=[]
    effects=[]
    initial=[(c,k) for c,n in enumerate([2,3,3,4,4,20]) for k in range(n)]
    for state in (0,1):
        s=prs.slides.add_slide(prs.slide_layouts[6])
        s.background.fill.solid();s.background.fill.fore_color.rgb=RGBColor.from_string(paper[1:])
        def tx(value,x,y,w,h,size=20,font='Microsoft YaHei',name=None):
            sh=text(s,left=x,top=y,width=w,height=h,txt=value,font_size=size,color=ink,font_name=font)
            sh.name=name or f'text-{state}-{len(s.shapes)}'
            sh.text_frame.margin_left=sh.text_frame.margin_right=0
            sh.text_frame.margin_top=sh.text_frame.margin_bottom=0
            for p in sh.text_frame.paragraphs:
                p.space_before=Pt(0);p.space_after=Pt(0)
                for run in p.runs:
                    props=run._r.get_or_add_rPr()
                    for tag in ('ea','cs'):
                        node=props.find('{http://schemas.openxmlformats.org/drawingml/2006/main}'+tag)
                        if node is None:node=OxmlElement('a:'+tag);props.append(node)
                        node.set('typeface',font)
            return sh
        rect(s,left=0,top=0,width=13.333,height=.065,fill=ink)
        rect(s,left=.6,top=.35,width=.40,height=.40,fill=green)
        tx('原生路径 / 单位守恒',1.16,.38,8,.35,15)
        tx('同样的36分钟，怎样分成6份？',.65,1.05,12,.7,34,'STKaiti')
        tx('每块表示1分钟；16块绿色、20块棕色，移动不改变总量。',.70,1.90,12,.42,18)
        tx('观察原始分布 → 移动方块，重新分配' if not state else '均摊完成：36 ÷ 6 = 6 分钟',.70,2.65,8,.55,24,'STKaiti')
        for i,(c,k) in enumerate(initial):
            if state:c,k=divmod(i,6)
            x,y=2+c*1.68,6.05-k*.18
            sh=rect(s,left=x,top=y,width=.30,height=.155,fill=green if i<16 else rust)
            sh.name=f'!!minute-{i+1:02d}'
            if not state:positions.append((x,y))
            elif positions[i]!=(x,y):
                effects.append(dict(slide=1,shape=sh.name,kind='move',delay=2,duration=2,to_x=x,to_y=y))
        for c,n in enumerate([2,3,3,4,4,20] if not state else [6]*6):
            name=f'count-{c}'
            tx(str(n),1.98+c*1.68,6.37,.6,.40,18,name=name)
            if not state:effects.append(dict(slide=1,shape=name,kind='exit',delay=2,duration=.25))
        tx('虚构教学数据；均摊为计算思想实验，非重新测量。',.70,7.08,12,.25,11)
        s.notes_slide.notes_text_frame.text='数据2、3、3、4、4、20；总数36，均值6。36个可编辑单位块，16绿20棕。演示均摊而非真实人员或时间发生流动。'
    assert len(initial)==36 and sum([2,3,3,4,4,20])==36
    prs.save(str(output/'units.pptx'))
    (output/'motion.json').write_text(json.dumps(dict(slide_seconds=[7,3],effects=effects),ensure_ascii=False,indent=2),encoding='utf-8')
    (output/'theme.json').write_text(json.dumps(theme,ensure_ascii=False,indent=2),encoding='utf-8')
    print(output/'units.pptx')

if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--output',type=Path,required=True)
    build(parser.parse_args().output.resolve())
