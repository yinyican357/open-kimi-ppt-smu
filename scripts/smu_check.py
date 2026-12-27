"""Geometry, text fit and round-trip validation for the SMU course edition."""
from functools import lru_cache
from zipfile import ZipFile
import re
from PIL import Image, ImageFont, ImageDraw
from pptx import Presentation
from pptx.oxml.ns import qn
from smu_layouts import require, progress, TYPES, FOOTER, TRACK, BAR
from export_pptx import validate_transition_order

@lru_cache(maxsize=128)
def font(bold,latin,size):
    name=('timesbd.ttf' if bold else 'times.ttf') if latin else ('msyhbd.ttc' if bold else 'msyh.ttc')
    try:return ImageFont.truetype(name,round(size*2))
    except OSError as exc:raise ValueError('请先安装微软雅黑及 Times New Roman，缺少 '+name) from exc

def wrap(c,w):
    f=font(c['bold'],False,c['fontSize'])
    l=font(c['bold'],True,c['fontSize'])
    lines=[[]]
    width=0
    for token in re.findall(r'[a-zA-Z0-9./_:=+-]+|.',c['text']):
        ft=l if token.isascii() else f
        length=ft.getlength(token)
        if length>w*2+.5:raise ValueError('单词或路径超过栏宽，需换版式或分段')
        if width+length>2*w+.5:
            lines.append([])
            width=0
        lines[-1].append((token,ft,length))
        width+=length
    return lines

def cells(el):
    x,y,w,h=el['bounds']
    for r,(row,rh) in enumerate(zip(el['rows'],el['rowHeights'])):
        left=x
        for k,(c,cw) in enumerate(zip(row,el['columnWidths'])):
            yield r,k,[left,y,w*cw,h*rh],c
            left+=w*cw
        y+=h*rh

def visible(el):
    if el['elementType']=='table':
        for r,k,(x,y,w,h),c in cells(el):
            yield f'单元格{r+1}-{k+1}',[x+7.2,y+3.6,w-14.4,h-7.2],c
    elif el['elementType']=='text':
        yield el['elementId'],el['bounds'],el['content']

def preflight(plan,cfg):
    # The expected style and the rendered slide can both be wrong if a
    # configuration regresses. Check the readability floor independently.
    for role,style in cfg['styles'].items():
        if role!='footer':
            require(style['fontSize']>=16,f'样式 {role} 只有 {style["fontSize"]} 磅，课件内容至少 16 磅')
    for i,(pg,media,kind) in enumerate(plan,1):
        from smu_layouts import RUNNER,runner_box
        occupied=[]
        ids=set()
        expected=dict((key,b) for key,b,color in progress(cfg,i,len(plan),kind))
        require(any(el['elementId']==RUNNER for el in pg['elements'])==bool(expected and cfg['progress'].get('runner',True)),f'第 {i} 页跑步图标开关不匹配')
        for el in pg['elements']:
            key=el['elementId']
            name=f'第 {i} 页 {key}'
            require(key not in ids,name+' 对象重名')
            ids.add(key)
            x,y,w,h=el['bounds']
            require(min(x,y)>=0 and min(w,h)>0 and x+w<=960.01 and y+h<=540.01,name+' 超出页面')
            if key in (TRACK,BAR):
                require(el['bounds']==expected.pop(key,None),name+' 进度条位置或长度不符')
                continue
            if key==RUNNER:
                require(el['bounds']==runner_box(960*i/len(plan),cfg['progress']['height']),name+' 跑步位置不符')
                with Image.open(media[el['src']]) as anim:
                    require(anim.n_frames>1 and anim.info.get('loop')==0,name+' 需要循环动图')
            elif pg['pageType']=='content':
                if key=='title':require(x>=88 and x+w<=780 and y+h<=64,name+' 侵入校徽或页眉边界')
                elif key==FOOTER:require(el['content']['text']==f'{i:02} / {len(plan):02}',name+' 错误页码')
                else:require(y>=67 and y+h<=499,name+' 侵入页眉或页脚')
            if el['elementType']!='shape':
                for ok,a,b,c,d in occupied:
                    require(min(a+c,x+w)-max(a,x)<.05 or min(b+d,y+h)-max(b,y)<.05,name+' 遮挡 '+ok)
                occupied.append((key,x,y,w,h))
            if el['elementType']=='image':
                with Image.open(media[el['src']]) as im:
                    crop=el.get('crop',{})
                    iw=im.width*(1-crop.get('left',0)-crop.get('right',0))
                    ih=im.height*(1-crop.get('top',0)-crop.get('bottom',0))
                    require(abs((w/h)/(iw/ih)-1)<.001,name+' 图片比例变化')
            for tag,(_,_,tw,th),c in visible(el):
                if tag!=FOOTER:
                    require(c['fontSize']>=16,f'第 {i} 页 {tag} 低于 16 磅')
                try:
                    lines=wrap(c,tw)
                    need=len(lines)*c['fontSize']*1.14*c['lineHeight']
                    require(need<=th+1,'文字可能溢出，需缩短内容或调整版式')
                except ValueError as err:raise ValueError(f'第 {i} 页 {tag}：{err}（{c["text"][:24]}）') from err
        require(not expected,f'第 {i} 页缺少进度条')
        if pg['pageType']=='content':require(FOOTER in ids,f'第 {i} 页缺少页码')

def preview(pg,root,out):
    # Approximate measurement only. PowerPoint determines the final type metrics.
    canvas=Image.open(root/pg['background']['src']).convert('RGB').resize((1920,1080))
    draw=ImageDraw.Draw(canvas)
    def fill(box,color):
        x,y,w,h=[round(2*z) for z in box]
        draw.rectangle((x,y,x+w-1,y+h-1),fill=color)
    for el in pg['elements']:
        x,y,w,h=[round(2*z) for z in el['bounds']]
        if el['elementType']=='shape':fill(el['bounds'],el['fill']['color'])
        if el['elementType']=='image':
            with Image.open(root/el['src']) as im:
                crop=el.get('crop',{})
                box=(im.width*crop.get('left',0),im.height*crop.get('top',0),
                     im.width*(1-crop.get('right',0)),im.height*(1-crop.get('bottom',0)))
                rgba=im.convert('RGBA').resize((w,h),Image.Resampling.LANCZOS,box=box)
                canvas.paste(rgba,(x,y),rgba)
        if el['elementType']=='table':
            for _,_,box,c in cells(el):fill(box,c['fill']['color'])
        for _,box,c in visible(el):
            x,y,w,h=[z*2 for z in box]
            lines=wrap(c,box[2])
            dy=c['fontSize']*2.28*c['lineHeight']
            top=y if c['align'][1]=='top' else y+(h-len(lines)*dy)/2
            for line in lines:
                gap=w-sum(u[2] for u in line)
                left=x+gap*{'left':0,'center':.5,'right':1}[c['align'][0]]
                for t,f,length in line:
                    draw.text((left,top+dy/2),t,font=f,fill=c['color'],anchor='lm')
                    left+=length
                top+=dy
    canvas.thumbnail((1120,630))
    canvas.save(out,quality=94)

def check_text(frame,c,where):
    require(frame.text==c['text'],where+' 文本与提纲不同')
    expected=(c['fontFamily']['ea'],c['fontFamily']['latin'],str(round(c['fontSize']*100)),c['color'][1:].upper(),c['bold'])
    for p in frame.paragraphs:
        require(abs((p.line_spacing or 1)-c['lineHeight'])<.002,where+' 行距不符')
        for run in p.runs:
            if not run.text:continue
            rp=run._r.find(qn('a:rPr'))
            require(rp is not None,where+' 未写明字体')
            def attr(tag,key):
                node=rp.find('/'.join(qn('a:'+s) for s in tag.split('/')))
                return node.get(key,'') if node is not None else ''
            got=(attr('ea','typeface'),attr('latin','typeface'),rp.get('sz'),attr('solidFill/srgbClr','val').upper(),rp.get('b') in ('true','1'))
            if got[2]!=expected[2] and str(got[2]).isdigit():
                raise ValueError(f'{where} 字号不符，实际 {int(got[2])/100:g} 磅，应为 {c["fontSize"]} 磅')
            require(got==expected,f'{where} 字体、字号、颜色或加粗不符，实际 {got}，应为 {expected}')

def audit(path,plan,cfg):
    preflight(plan,cfg)
    prs=Presentation(path)
    require((prs.slide_width,prs.slide_height)==(12192000,6858000),'幻灯片尺寸变化')
    require(len(prs.slides)==len(plan),'页数与提纲不同')
    results=[]
    with ZipFile(path) as z:
        require(z.testzip() is None,'PPTX 压缩包损坏')
        for i,(slide,(pg,media,kind)) in enumerate(zip(prs.slides,plan),1):
            tag=f'第 {i} 页'
            validate_transition_order(slide._element.xml.encode('utf8'),'fade')
            bg=slide._element.xpath('./p:cSld/p:bg//a:blip')
            require(len(bg)==1 and slide.part.related_part(bg[0].get(qn('r:embed'))).blob==media[pg['background']['src']].read_bytes(),tag+' 模板背景不同')
            require(len(slide.shapes)==len(pg['elements']),tag+' 对象增减')
            def inspect(tf,c,key):
                check_text(tf,c,tag+' '+key)
                results.append([i,TYPES[kind],key,c['fontFamily']['ea'],c['fontFamily']['latin'],c['fontSize'],c['color'],'是' if c['bold'] else '否',c['lineHeight'],'通过'])
            for sh,el in zip(slide.shapes,pg['elements']):
                key=el['elementId']
                where=tag+' '+key
                actual=(sh.left,sh.top,sh.width,sh.height)
                require(all(abs(p/12700-b)<.05 for p,b in zip(actual,el['bounds'])),where+' 位置或尺寸不符')
                t=el['elementType']
                if t=='text':inspect(sh.text_frame,el['content'],key)
                elif t=='image':
                    require(sh.image.blob==media[el['src']].read_bytes(),where+' 素材不同')
                    for side in ('left','right','top','bottom'):
                        require(abs(getattr(sh,'crop_'+side)-el.get('crop',{}).get(side,0))<.001,where+' 图片裁剪不符')
                elif t=='shape':
                    require(str(sh.fill.fore_color.rgb)==el['fill']['color'][1:].upper(),where+' 填充色错误')
                elif t=='table':
                    require(sh.has_table,where+' 未保留原生表格')
                    table=sh.table
                    for axis,ratios,width in [(table.rows,el['rowHeights'],sh.height),(table.columns,el['columnWidths'],sh.width)]:
                        require(len(axis)==len(ratios) and all(abs((v.height if hasattr(v,'height') else v.width)-ratio*width)<1270 for v,ratio in zip(axis,ratios)),where+' 行高或列宽错误')
                    for r,k,box,c in cells(el):
                        inspect(table.cell(r,k).text_frame,c,f'{key}-{r+1}-{k+1}')
                if key in (BAR,TRACK,FOOTER):require(sh.name==key,where+' 标记名称改变')
    return results

