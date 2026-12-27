"""Convert a structured outline to native, editable PPTD pages on the SMU template."""
import re
from pathlib import Path
import yaml
from PIL import Image

BASE = Path(__file__).resolve().parents[1]
CFG = BASE / 'reference/smu.yaml'
TYPES = dict(formula='数学公式讲解', compare='算法对比', points='知识点介绍',
             blocks='分块讲解', results='实验结果分析',gallery='多张实验图片',feature='研究成果展示',
             cover='封面', final='结束页')
NAMES = {v:k for k,v in TYPES.items()}
# Accept older outlines without keeping dedicated layouts.
NAMES.update(dict.fromkeys(('files','steps','文件结构介绍','软件操作演示'),'results'))
NAMES.update(dict.fromkeys(('four','rules','四个知识点介绍','多项操作规范'),'points'))
RUNNER='smu-runner'
def runner_box(width,height):
    size=28 if width>=92 else min(18,22-height)
    return [max(0,min(960-size,width-size/2)),540-height-size,size,size]

def footer_x(width,animated):
    if not animated:return 815
    size=28 if width>=92 else 14
    rx=max(0,min(960-size,width-size/2))
    return min(815,rx-114-8) if rx+size>815 and rx<929 else 815

TRACK, BAR, FOOTER = 'smu-track','smu-progress','smu-page-number'

def read(p):
    return yaml.safe_load(Path(p).read_text(encoding='utf-8-sig'))

def save(p,v):
    Path(p).write_text(yaml.safe_dump(v,allow_unicode=True,sort_keys=False,width=300),encoding='utf8')

def require(condition,msg):
    if not condition:
        raise ValueError(msg)

def plain(s):
    require(isinstance(s,str) and s.strip() and not re.search(r'[\r\n\t]|</?[a-zA-Z][^>]*>',s),
            f'请提供单段纯文本，数字或布尔值请用引号括起来：{s!r}')
    return s.strip()

def choose(p):
    """Resolve the explicitly declared layout; no content-based auto selection."""
    if p.get('type') in ('cover','final'):
        return p['type']
    forced=p.get('layout')
    if forced in (None,'auto','自动'):
        return 'points'
    key=NAMES.get(forced,forced)
    require(key in TYPES,'未知版式 '+str(key))
    return key

def progress(cfg,i,n,kind):
    st=cfg['progress']
    if not st['enabled'] or (kind=='cover' and not st['cover']): return []
    h=st['height']
    require(0<h<=8,'进度条高度应在 0 至 8 磅之间')
    return [(TRACK,[0,540-h,960,h],st['track']),(BAR,[0,540-h,960*i/n,h],st['color'])]

def build_page(i,n,p,folder,cfg):
    require(isinstance(p,dict),'每页应为一个映射')
    title=plain(p['title'])
    kind=choose(p)
    is_body=kind not in ('cover','final')
    require(p.get('type','content') in ('cover','content','final'),'type 只能是 cover、content 或 final')
    require(p.get('type','content')=='content' or p['type']==kind,'type 和 layout 冲突')
    require((kind!='cover' or i==1) and (kind!='final' or i==n),'封面应在首页，结束页应在末页')
    fields={'cover':'author course subtitle','final':'subtitle','compare':'columns rows widths caption',
            'formula':'formula items caption','points':'items','blocks':'items caption image','gallery':'images',
            'feature':'image missing summary'}
    allowed=set(fields.get(kind,'image missing items caption').split())|{'title','layout','type'}
    if 'image' in p:allowed.add('crop')
    require(not set(p)-allowed,f'{TYPES[kind]}不支持这些字段 {set(p)-allowed}，请核对内容与版式')
    frame='content' if is_body else kind
    bg=f'media/{frame}.png'
    media={bg:BASE/'assets/smu'/cfg['profile']/(frame+'.png')}
    e=[]
    colors=cfg['palette']
    def style(t,role,a='left'):
        return dict(text=plain(t),fontFamily=dict(cfg['fonts']),align=[a,'middle'],**cfg['styles'][role])
    def txt(k,box,t,role='body',a='left'):
        e.append(dict(elementId=k,elementType='text',bounds=box,content=style(t,role,a)))
    def rect(k,box,color):
        e.append(dict(elementId=k,elementType='shape',shapeName='rect',bounds=box,fill=dict(type='solid',color=color)))
    def pic(k,obj,box,caption=True):
        require(('image' in obj) != ('missing' in obj),'请提供 image 或明确的 missing 缺图说明')
        x,y,w,h=box
        if caption and 'caption' in obj:
            h-=32
            txt(k+'-label',[x,y+h+3,w,27],obj['caption'],'caption','center')
        if 'missing' in obj:
            rect(k+'-empty',[x,y,w,h],colors['panel'])
            txt(k+'-missing',[x+12,y+8,w-24,h-16],'待补图：'+plain(obj['missing']),'body','center')
            return
        src=folder/plain(obj['image'])
        with Image.open(src) as im:
            require(im.format in ('PNG','JPEG'),'图片需为 PNG 或 JPEG')
            require(im.getexif().get(274,1)==1,'请先按 EXIF 方向转正图片')
            iw,ih=im.size
            ext='png' if im.format=='PNG' else 'jpg'
            im.load()
        crop=obj.get('crop',[0,0,0,0])
        require(len(crop)==4 and all(0<=v<1 for v in crop),'crop 依次填写左、上、右、下裁掉的比例')
        l,t,r,b=crop
        require(l+r<1 and t+b<1,'裁剪范围无效')
        iw*=1-l-r
        ih*=1-t-b
        f=min(w/iw,h/ih)
        if caption and 'caption' in obj:
            e[-1]['bounds'][1]=y+(h+ih*f)/2+5
        name=f'media/{i:02}-{k}.{ext}'
        media[name]=src
        e.append(dict(elementId=k,elementType='image',src=name,fit={'mode':'contain'},
                      bounds=[x+(w-iw*f)/2,y+(h-ih*f)/2,iw*f,ih*f]))
        if any(crop):e[-1]['crop']=dict(left=l,top=t,right=r,bottom=b)
    if not is_body:
        txt(kind+'-title',[32,212 if 'subtitle' in p else 242,896,69],title,'cover','center')
        if 'subtitle' in p:txt('subtitle',[32,297,896,49],p['subtitle'],'subtitle','center')
        for key,x in [('author',75),('course',505)]:
            if key in p:txt(key,[x,466,380,44],p[key],'meta','center')
    else:
        txt('title',[92,14,685,43],title,'title')
        txt(FOOTER,[footer_x(960*i/n,cfg['progress']['enabled'] and cfg['progress'].get('runner',True)),503,114,27],f'{i:02} / {n:02}','footer','right')
    if kind in {'results','points','formula'}:
        items=p['items']
        require(isinstance(items,list) and all(isinstance(r,list) and len(r)==2 for r in items),'items 每项需含小标题、说明两项')
        count=len(items)
        if kind=='points':
            require(1<=count<=7,'知识点每页支持 1–7 项')
            d=min(113,399/count)
            y=288-count*d/2
            for j,(a,b) in enumerate(items,1):
                rect(f'line{j}',[44,y,872,.9],colors['rule'])
                txt(f'num{j}',[46,y+3,55,d-6],f'{j:02}','number')
                txt(f'key{j}',[103,y+3,200,d-6],a,'sub')
                txt(f'body{j}',[320,y+3,596,d-6],b)
                y+=d
        else:
            require(1<=count<=4,'左右分栏支持 1–4 组解说')
            split=539 if kind=='results' else 482
            w=split-74
            if kind=='formula':
                rect('equation-bg',[44,203,w,130],colors['panel'])
                txt('equation',[51,210,w-14,116],p['formula'],'body','center')
                if 'caption' in p:txt('eq-caption',[44,344,w,42],p['caption'],'caption','center')
            else:pic('visual',p,[44,97,w,379])
            gap=8
            dh=min(128,(394-gap*(count-1))/count)
            y=288-(dh*count+gap*(count-1))/2
            for j,(a,b) in enumerate(items,1):
                rect(f'panel{j}',[split,y,916-split,dh],colors['panel'])
                x=split+17
                pad=7 if count==4 else 15
                txt(f'key{j}',[x,y+pad,900-x,27],a,'sub')
                txt(f'body{j}',[x,y+pad+31,900-x,dh-pad-35],b)
                e[-1]['content']['align'][1]='top'
                y+=dh+gap
    elif kind=='blocks':
        items=p['items']
        require(isinstance(items,list) and 1<=len(items)<=6 and
                all(isinstance(r,list) and len(r)==2 for r in items),'分块讲解每页 1–6 项，每项需含小标题、说明两项')
        caption='caption' in p
        top,bottom=88,466 if caption else 492
        if caption:txt('block-caption',[44,472,872,26],p['caption'],'caption','center')
        if 'image' in p:
            pic('visual',p,[44,97,465,354 if caption else 379],False)
            x,w,gap=539,377,14
        else:
            x,w,gap=44,872,26
        # Leave room for one full heading and at least one line of body per block.
        if len(items)>1:
            gap=min(gap,max(4,(bottom-top-56*len(items))/(len(items)-1)))
        dh=(bottom-top-gap*(len(items)-1))/len(items)
        y=top
        for j,(a,b) in enumerate(items,1):
            txt(f'block-key{j}',[x,y,w,27],a,'sub')
            txt(f'block-body{j}',[x,y+30,w,dh-30],b,'body','left')
            e[-1]['content']['align'][1]='top'
            y+=dh+gap
    elif kind=='compare':
        cols,rows=p['columns'],p['rows']
        require(isinstance(cols,list) and 2<=len(cols)<=6 and isinstance(rows,list) and 1<=len(rows)<=8,'表格需 2–6 列、1–8 行数据')
        m=len(cols)
        widths=p.get('widths',[1]*m)
        require(len(widths)==m and all(isinstance(v,(int,float)) and v>0 for v in widths),'列宽比例无效')
        height=min(360 if 'caption' in p else 398,83*(len(rows)+1))
        y=(538 if 'caption' in p else 566)/2-height/2
        cells=[]
        for j,row in enumerate([cols]+rows):
            require(isinstance(row,list) and len(row)==m,f'第 {j+1} 行与表头列数不同')
            fill=colors['header'] if j==0 else (colors['alternate'] if j%2 else '#FFFFFF')
            cells.append([dict(**style(v,'header' if not j else ('key' if k==0 else 'cell'),'center'),
                               fill=dict(type='solid',color=fill)) for k,v in enumerate(row)])
        e.append(dict(elementId='comparison',elementType='table',bounds=[44,y,872,height],
                      columnWidths=[v/sum(widths) for v in widths],rowHeights=[1/len(cells)]*len(cells),rows=cells))
        if 'caption' in p:txt('table-caption',[44,y+height+5,872,28],p['caption'],'caption','center')
    elif kind=='gallery':
        imgs=p['images']
        require(isinstance(imgs,list) and 2<=len(imgs)<=6,'多图版需要 2–6 张图片')
        cols=2 if len(imgs) in (2,4) else 3
        rows=(len(imgs)+cols-1)//cols
        w=(872-(cols-1)*20)/cols
        h=(396-(rows-1)*14)/rows
        for j,img in enumerate(imgs):
            require('caption' in img and set(img)<={'caption','image','missing','crop'},'多图必须提供图注 caption')
            r,c=divmod(j,cols)
            offset=(cols-min(cols,len(imgs)-r*cols))*(w+20)/2
            pic('photo'+str(j+1),img,[44+c*(w+20)+offset,88+r*(h+14),w,h])
    elif kind=='feature':
        pic('hero',p,[45,82,870,345],False)
        txt('summary',[53,433,854,53],p['summary'],'body','center')
    bars=progress(cfg,i,n,kind)
    if bars and cfg['progress'].get('runner',True):
        media['media/runner.gif']=BASE/'assets/smu/runner.gif'
        e.append(dict(elementId=RUNNER,elementType='image',src='media/runner.gif',
                      fit={'mode':'contain'},bounds=runner_box(bars[-1][1][2],cfg['progress']['height'])))
    for args in bars:rect(*args)
    page=dict(pageType=frame,background=dict(type='image',src=bg,fit={'mode':'contain'}),elements=e)
    return page,media,kind

def specs(src,cfg):
    pages=read(src)
    require(isinstance(pages,list) and pages,'请提供按顺序排列的逐页提纲')
    plan=[]
    for i,p in enumerate(pages,1):
        try:plan.append(build_page(i,len(pages),p,src.parent,cfg))
        except (ValueError,OSError,KeyError,TypeError) as err:raise ValueError(f'第 {i} 页：{err}') from err
    return plan

