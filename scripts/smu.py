"""School PPTD project generation, native export and automated QA."""
import argparse, csv, sys, shutil, tempfile
from export_pptx import export
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor
import yaml
from smu_layouts import BASE, CFG, TYPES, BAR, specs, read, save, require
from smu_check import preflight, preview, audit

def report(path,rows):
    with path.open('w',encoding='utf-8-sig',newline='') as f:
        csv.writer(f).writerows(rows)

def project(root,plan,create):
    manifest={'version':'v2','size':[960,540],'pages':[f'pages/{i:02}.page' for i in range(1,len(plan)+1)]}
    if create:
        root.mkdir(parents=True,exist_ok=False)
        for d in ['pages','media','preview']:(root/d).mkdir()
        save(root/'deck.pptd',manifest)
        for _,media,_ in plan:
            for key,file in media.items():
                if not (root/key).exists():shutil.copyfile(file,root/key)
        def write_page(i):
            pg=plan[i][0]
            save(root/manifest['pages'][i],pg)
            preview(pg,root,root/f'preview/{i+1:02}.jpg')
        with ThreadPoolExecutor(max_workers=3) as pool:list(pool.map(write_page,range(len(plan))))
    require(read(root/'deck.pptd')==manifest,'PPTD 清单页序、尺寸或版本发生变化')
    for i,(pg,media,_) in enumerate(plan):
        require(read(root/manifest['pages'][i])==pg,f'第 {i+1} 页与提纲或配置不同')
        for name,path in media.items():require((root/name).read_bytes()==path.read_bytes(),'素材内容不同 '+name)

def verify_office(deck,out):
    # Use only an explicitly requested local PowerPoint, never auto-install Office.
    if sys.platform!='win32':raise ValueError('--office 需要 Windows 桌面 PowerPoint')
    import win32com.client
    app=win32com.client.Dispatch('PowerPoint.Application')
    out.mkdir(parents=True,exist_ok=False)
    pres=app.Presentations.Open(str(deck.resolve()),-1,0,0)
    issues=[]
    try:
        for slide in pres.Slides:
            num=slide.SlideIndex
            slide.Export(str((out/f'{num:02}.png').resolve()),'PNG',1600,900)
            def check(sh,key):
                if not sh.HasTextFrame or not sh.TextFrame.HasText:return
                t=sh.TextFrame.TextRange
                if t.BoundWidth>sh.Width+1.5 or t.BoundHeight>sh.Height+1.5:
                    issues.append(f'第 {num} 页 {key} 文字超出边界：{t.Text[:45]}')
            for sh in slide.Shapes:
                if sh.HasTable:
                    table=sh.Table
                    for i in range(1,table.Rows.Count+1):
                        for j in range(1,table.Columns.Count+1):
                            check(table.Cell(i,j).Shape,f'单元格 {i}-{j}')
                else:check(sh,sh.Name)
    finally:pres.Close()
    require(not issues,'\n'.join(issues))

def run():
    ap=argparse.ArgumentParser(description='按提纲生成课程汇报课件并核验导出结果')
    ap.add_argument('action',choices=['build','prepare','export','check'])
    ap.add_argument('outline',type=Path)
    ap.add_argument('project',type=Path)
    ap.add_argument('--style',default=CFG,type=Path)
    ap.add_argument('--deck',type=Path,help='check 可指定另存的 PPTX')
    ap.add_argument('--office',action='store_true',help='额外调用本地 PowerPoint 检查并导出预览')
    args=ap.parse_args()
    root=args.project.resolve()
    require(not args.deck or args.action=='check','--deck 仅用于 check')
    require(not args.office or args.action!='prepare','--office 需要已导出的 PPTX')
    cfg=read(args.style)
    plan=specs(args.outline.resolve(),cfg)
    preflight(plan,cfg)
    project(root,plan,args.action in ('build','prepare'))
    stats=[['页码','版式','页序比例','蓝条宽度（磅）','图片状态']]
    for i,(pg,_,kind) in enumerate(plan,1):
        width=next((round(el['bounds'][2],3) for el in pg['elements'] if el['elementId']==BAR),'隐藏')
        state='需补图' if any(el['elementId'].endswith('-missing') for el in pg['elements']) else '无占位符'
        stats.append([i,TYPES[kind],f'{i/len(plan):.2%}',width,state])
        print(i,TYPES[kind],state)
    if args.action!='check':report(root/'页面.csv',stats)
    if args.action=='prepare':return
    path=args.deck or root/'deck.pptx'
    if args.action=='check':
        rows=audit(path,plan,cfg)
        if args.office:
            from uuid import uuid4
            verify_office(path,root/('复核-'+uuid4().hex[:8]))
    else:
        require(all(not (root/k).exists() for k in ('deck.pptx','检查.csv','PowerPoint')),'请使用新的输出目录')
        with tempfile.TemporaryDirectory() as td:
            tmp=Path(td)/'deck.pptx'
            export(plan,tmp)
            rows=audit(tmp,plan,cfg)
            if args.office:verify_office(tmp,root/'PowerPoint')
            with path.open('xb') as f:f.write(tmp.read_bytes())
        report(root/'检查.csv',[['页码','版式','元素','中文','西文和数字','字号','颜色','加粗','行距倍数','结果']]+rows)
    print(f'校验通过：{len(plan)} 页，{len(rows)} 个文本框及表格单元格。{path.resolve()}')
    print('已执行 PowerPoint 渲染和文字边界检查' if args.office else '已执行静态检查和导出回读，尚未进行 PowerPoint 实机检查')

if __name__=='__main__':
    try:run()
    except (ValueError,KeyError,TypeError,OSError,yaml.YAMLError,AttributeError) as exc:
        sys.exit('未通过：'+str(exc))

