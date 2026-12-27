"""Refresh generated footer shapes in slide order. Write a separate PPTX, never in place."""
import argparse
from copy import deepcopy
from pathlib import Path
from zipfile import ZipFile
import posixpath
from lxml import etree as ET
from smu_layouts import BAR, TRACK, FOOTER, require, RUNNER, runner_box, footer_x

P='{http://schemas.openxmlformats.org/presentationml/2006/main}'
A='{http://schemas.openxmlformats.org/drawingml/2006/main}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'

def tagged(tree):
    return {n.find(P+'nvSpPr/'+P+'cNvPr').get('name'):n for n in tree.findall(P+'sp')}

def runner(tree):
    return next((pic for pic in tree.findall(P+'pic') if pic.find(P+'nvPicPr/'+P+'cNvPr').get('name')==RUNNER),None)

def refresh(src,dest,skip=()):
    src,dest=Path(src),Path(dest)
    require(src.suffix.lower()==dest.suffix.lower()=='.pptx','仅支持 .pptx')
    require(not dest.exists(),'请指定尚不存在的新输出文件')
    edits={}
    with ZipFile(src) as book:
        require(book.testzip() is None,'输入压缩包损坏')
        deck=ET.fromstring(book.read('ppt/presentation.xml'))
        width=int(deck.find(P+'sldSz').get('cx'))
        require(width==12192000 and int(deck.find(P+'sldSz').get('cy'))==6858000,'只更新本技能的 960 × 540 文件')
        rels={r.get('Id'):r.get('Target') for r in ET.fromstring(book.read('ppt/_rels/presentation.xml.rels'))}
        paths=[posixpath.normpath(posixpath.join('ppt',rels[id.get(R+'id')])).lstrip('/')
               for id in deck.find(P+'sldIdLst')]
        slides=[ET.fromstring(book.read(p)) for p in paths]
        trees=[s.find(P+'cSld/'+P+'spTree') for s in slides]
        count=len(trees)
        require(bool(count) and all(1<=i<=count for i in skip),'请检查页数或跳过的页码')
        sample=None
        for tree,path in zip(trees,paths):
            sample=runner(tree)
            if sample is not None:
                rid=sample.find('.//'+A+'blip').get(R+'embed')
                root=ET.fromstring(book.read(posixpath.join(posixpath.dirname(path),'_rels',posixpath.basename(path)+'.rels')))
                rel=next(r for r in root if r.get('Id')==rid)
                target=posixpath.normpath(posixpath.join(posixpath.dirname(path),rel.get('Target'))).lstrip('/')
                require(target in book.namelist(),'跑步动图缺失')
                break
        samples={}
        for tree in trees:
            for k,v in tagged(tree).items():
                if k in (TRACK,BAR,FOOTER):samples.setdefault(k,deepcopy(v))
        require(TRACK in samples and BAR in samples,'找不到 校版进度条，请用提纲重新生成课件')
        for idx,(tree,slide,path) in enumerate(zip(trees,slides,paths),1):
            obj=tagged(tree)
            if idx in skip or ('cover-title' in obj and BAR not in obj):continue
            needed=[TRACK,BAR]
            if 'final-title' not in obj and 'cover-title' not in obj:
                require(FOOTER in samples,'缺少 校版页码样式')
                needed.append(FOOTER)
            maxid=max(int(x.get('id')) for x in tree.iter(P+'cNvPr'))
            for key in needed:
                if key in obj:continue
                el=deepcopy(samples[key])
                maxid+=1
                el.find(P+'nvSpPr/'+P+'cNvPr').set('id',str(maxid))
                tree.insert(tree.index(obj[BAR]) if key==TRACK and BAR in obj else len(tree),el)
                obj[key]=el
            for key,w in ((TRACK,width),(BAR,round(width*idx/count))):
                size=obj[key].find(P+'spPr/'+A+'xfrm/'+A+'ext')
                size.set('cx',str(w))
                obj[key].find(P+'spPr/'+A+'xfrm/'+A+'off').set('x','0')
            if sample is not None:
                pic=runner(tree)
                if pic is None:
                    pic=deepcopy(sample)
                    pic.find(P+'nvPicPr/'+P+'cNvPr').set('id',str(maxid+1))
                    folder=posixpath.dirname(path)
                    key=posixpath.join(folder,'_rels',posixpath.basename(path)+'.rels')
                    root=ET.fromstring(book.read(key))
                    used={r.get('Id') for r in root}
                    rid=next('rId'+str(j) for j in range(1,len(used)+2) if 'rId'+str(j) not in used)
                    ET.SubElement(root,rel.tag,Id=rid,Type=rel.get('Type'),Target=posixpath.relpath(target,folder))
                    edits[key]=ET.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
                    pic.find('.//'+A+'blip').set(R+'embed',rid)
                    tree.insert(tree.index(obj[TRACK]),pic)
                h=int(obj[BAR].find(P+'spPr/'+A+'xfrm/'+A+'ext').get('cy'))/12700
                x,y,w,h=runner_box(960*idx/count,h)
                xf=pic.find(P+'spPr/'+A+'xfrm')
                for k,a,b in [('off',x,y),('ext',w,h)]:
                    prefix='c' if k=='ext' else ''
                    xf.find(A+k).attrib.update({prefix+'x':str(round(a*12700)),prefix+'y':str(round(b*12700))})
                if FOOTER in obj:
                    obj[FOOTER].find(P+'spPr/'+A+'xfrm/'+A+'off').set('x',str(round(12700*footer_x(960*idx/count,True))))
            if FOOTER in obj:
                texts=list(obj[FOOTER].iter(A+'t'))
                require(bool(texts),f'第 {idx} 页的页码字段已改变')
                texts[0].text=f'{idx:02} / {count:02}'
                for t in texts[1:]:t.text=''
            edits[path]=ET.tostring(slide,encoding='UTF-8',xml_declaration=True,standalone=True)
        with ZipFile(dest,'x') as out:
            for info in book.infolist():
                data=edits[info.filename] if info.filename in edits else book.read(info)
                out.writestr(info,data)
    with ZipFile(dest) as check:require(check.testzip() is None,'写入文件损坏')
    print(f'共 {count} 页，更新 {len(edits)} 页。另存至 {dest.resolve()}')

if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('src')
    parser.add_argument('dest')
    parser.add_argument('--skip',type=int,nargs='+',default=[])
    args=parser.parse_args()
    refresh(args.src,args.dest,args.skip)

