"""A host-driven, local layout experiment. No model, scripts or auto-winner."""
from collections import Counter
from uuid import uuid4
from copy import deepcopy
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
from zipfile import ZipFile, ZIP_DEFLATED

from docx import Document
from lxml import etree as ET
from . import align, pagination_review as pagination, reformat as rf, rich_fit, runtime, style_extraction as sx, word_desktop
from .reformat import require, q, PART

FLAGS = ('keepNext','keepLines','widowControl','pageBreakBefore')
SCHEMA = 'paperfit-layout/1'


def register(sub):
    p=sub.add_parser('layout',help='本地排版复核，试排和选用副本')
    p.add_argument('source',type=Path)
    p.add_argument('--case',required=True,type=Path)
    mode=p.add_mutually_exclusive_group()
    mode.add_argument('--plan',type=Path)
    mode.add_argument('--pick')
    rendering=p.add_mutually_exclusive_group()
    rendering.add_argument('--prepare',action='store_true',help='准备交给会话内本地渲染器的副本')
    rendering.add_argument('--host-pdf',type=Path,help='会话对当前副本生成的本地 PDF')
    p.add_argument('--renderer',help='会话实际使用的渲染器名称')
    p.add_argument('--candidate',type=Path)
    p.add_argument('--why')
    p.add_argument('--compare',help='保留摘要与正文同页时，提供已实际试排的正文另起页候选 ID')
    p.add_argument('--lessons',type=Path,help='可选的项目内匿名排版经验目录')
    p.add_argument('--out',type=Path)
    p.add_argument('--preview',action='store_true')


def read(path):
    return json.loads(path.read_text(encoding='utf-8-sig'))


def write(path,obj):
    with path.open('x',encoding='utf8') as f:
        json.dump(obj,f,ensure_ascii=False,indent=2)


def sha(path):
    return sx.digest(path.read_bytes())


def page_break(p):
    """Only a separate, otherwise empty page-break paragraph can disappear."""
    allowed={q(k) for k in ['p','pPr','r','br','spacing','ind','jc','rPr','sz','szCs','rFonts','b','bCs','lang','color','pStyle']}
    return (p.tag==q('p') and len(p.findall(q('r')))==1 and
            all(n.tag in allowed for n in p.iter()) and
            len(list(p.iter(q('br'))))==1 and
            p.find(q('r')+'/'+q('br')) is not None and
            p.find(q('r')+'/'+q('br')).get(q('type'))=='page')


def inventory(doc,pages):
    """Approximate locations are hints, and are deliberately not used as write keys."""
    page_text=[''.join(page) for page in pages]
    def locate(text):
        if len(text)<4:
            return []
        return [i for i,body in enumerate(page_text,1) if text[:22] in body]
    result=[]
    for i,n in enumerate(doc.find(q('body'))):
        if n.tag not in (q('p'),q('tbl')):
            continue
        t=align.key(sx.txt(n))
        row=dict(id=i,kind=sx.local(n.tag),text=sx.txt(n)[:72],possible_pages=locate(t))
        if n.tag==q('tbl'):
            row.update(rows=len(n.findall(q('tr'))),possible_end_pages=locate(t[-22:]))
        else:
            pr=n.find(q('pPr'))
            sp=sx.child(pr,'spacing')
            row.update(style=sx.val(pr,'pStyle'),
                       heading=(sx.val(pr,'outlineLvl') in ('0','1','2','3') or
                                bool(re.match(r'(?i)(heading|标题)\s*[1-4]$',sx.val(pr,'pStyle','')))),
                       standalone_break=page_break(n),
                       section_end=sx.child(pr,'sectPr') is not None,
                       image=any(x.tag in {q('drawing'),q('pict')} for x in n.iter()),
                       spacing=sx.attr(sp,{'before','after','line','lineRule'}) if sp is not None else {},
                       flags={k:sx.val(pr,k,'1') for k in FLAGS if sx.child(pr,k) is not None})
        result.append(row)
    return result


def actions(doc,edits):
    blocks=list(doc.find(q('body')))
    require(isinstance(edits,list) and edits,'缺少试排操作。')
    seen=set()
    for item in edits:
        ids=item['ids']
        require(isinstance(ids,list) and ids and set(item)=={'ids','set'},'缺少目标块或属性。')
        values=item['set']
        require(isinstance(values,dict) and values,'缺少排版参数。')
        for i in ids:
            require(type(i) is int and 0<=i<len(blocks),'目标块不存在。')
            n=blocks[i]
            for name,v in values.items():
                require((i,name) not in seen,'同一属性不能重复设置。')
                seen.add((i,name))
                if name=='drop_break':
                    require(v is True and len(values)==1 and page_break(n) and n.getparent() is not None,
                            '只能去掉不含文字、对象、书签或分节的独立分页符。')
                    n.getparent().remove(n)
                elif name=='cantSplit':
                    require(n.tag==q('tbl') and type(v) is bool,'应选择表格并指定布尔值。')
                    for tr in n.findall(q('tr')):
                        pr=tr.find(q('trPr'))
                        if pr is None:
                            pr=sx.elt('trPr')
                            tr.insert(int(tr.find(q('tblPrEx')) is not None),pr)
                        rf.replace_props(pr,{name:{'val':int(v)}},
                            'cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden ins del trPrChange'.split())
                else:
                    require(n.tag==q('p') and n.getparent() is not None,'应选择段落。')
                    pr=rf.prop_container(n,'pPr')
                    if name in FLAGS:
                        require(type(v) is bool,'分页开关应为布尔值。')
                        rf.replace_props(pr,{name:{'val':int(v)}},rf.P_ORDER)
                    else:
                        require(name in ('before','after') and type(v) in (float,int) and 0<=v<=720,
                                '只接受有效段距磅值或分页属性。')
                        if pr.find(q('spacing')) is None:
                            rf.replace_props(pr,{'spacing':{}},rf.P_ORDER)
                        pr.find(q('spacing')).set(q(name),str(round(20*v)))


def masked(doc):
    """Allow layout-only differences. Protect text, fonts, line spacing, sections and objects."""
    root=deepcopy(doc)
    for n in list(root.find(q('body'))):
        if page_break(n):
            n.getparent().remove(n)
            continue
        if n.tag not in (q('p'),q('tbl')):
            continue
        for pr in n.xpath('./w:pPr|./w:tr/w:trPr|./w:tr/w:tc/w:tcPr|./w:tr/w:tc/w:p/w:pPr',
                          namespaces=sx.NS):
            for el in list(pr):
                if el.tag==q('spacing'):
                    for key in ('before','after'):
                        el.attrib.pop(q(key),None)
                    if not el.attrib and not len(el):
                        pr.remove(el)
                elif el.tag in {q(k) for k in (*FLAGS,'cantSplit','tblHeader','vAlign','textAlignment')}:
                    if not len(el) and set(el.attrib)<={q('val')}:
                        pr.remove(el)
            if not len(pr) and not pr.attrib:
                pr.getparent().remove(pr)
    return ET.tostring(root,method='c14n',exclusive=True)


def planned_document(base,plan):
    doc=sx.xml(base[PART])
    if 'pagination' in plan:
        pagination.apply(doc,plan['pagination'],base)
        require(isinstance(plan['edits'],list),'试排操作应为列表。')
        require(not any('pageBreakBefore' in edit['set'] and item['id'] in edit['ids']
                        for edit in plan['edits'] for item in plan['pagination']['boundaries']),
                '同一段的分页策略不能重复指定。')
    if plan['edits'] or 'pagination' not in plan:
        actions(doc,plan['edits'])
    return sx.serial(doc) if ET.tostring(doc)!=ET.tostring(sx.xml(base[PART])) else base[PART]


def verify_trial(base,trial,plan):
    if plan and 'pagination' in plan:
        # Section changes are only accepted by replaying the full typed plan.
        # External candidates still use the original section-preserving guard.
        require(trial=={**base,PART:planned_document(base,plan)},'候选与分页计划不一致。')
    else:
        compare(base,trial)


def compare(base,trial):
    require(base.keys()==trial.keys() and all(base[k]==trial[k] for k in base if k!=PART),
            '修改了图片、样式、关系或其他受保护部件。')
    left,right=(sx.xml(pkg[PART]) for pkg in (base,trial))
    require(masked(left)==masked(right),'存在分页和版面调整以外的改动，拒绝使用。')
    require(sum(page_break(n) for n in right.find(q('body')))<=sum(page_break(n) for n in left.find(q('body'))),
            '请用段前分页设置新增分页。')


def observe(pages):
    # Numerical hints are never acceptance criteria. Large figures, covers and
    # intentional blank pages frequently have little extractable text.
    rows=[]
    for i,page in enumerate(pages,1):
        lines=[s for j,s in enumerate(page) if not (j in (0,len(page)-1) and
               re.fullmatch(r'[-—]?\d{1,5}[-—]?',s))]
        t=''.join(lines)
        rows.append(dict(page=i,lines=len(lines),chars=len(t),first=t[:32],last=t[-32:],
                         inspect_sparse=len(lines)<=5 or len(t)<100))
    return rows


def signals(blocks):
    """Surface evidence to inspect. Mapping ambiguity is never a repair instruction."""
    notes=[]
    for i,b in enumerate(blocks):
        if b.get('standalone_break'):
            notes.append(dict(kind='manual_break',block=b['id']))
        pages=b['possible_pages']
        if len(pages)!=1:
            continue
        if b['kind']=='tbl' and len(b['possible_end_pages'])==1 and b['possible_end_pages']!=pages:
            notes.append(dict(kind='possible_split_table',block=b['id'],pages=pages+b['possible_end_pages']))
        if not b.get('heading'):
            continue
        nxt=next((r for r in blocks[i+1:] if r['text'].strip() or r.get('image')),None)
        if nxt and len(nxt['possible_pages'])==1 and pages!=nxt['possible_pages']:
            notes.append(dict(kind='possible_detached_heading',block=b['id'],pages=pages+nxt['possible_pages']))
    return notes + pagination.hints(blocks)


def page_images(pdf,folder,count):
    # Optional, for hosts which accept PNG but cannot view a PDF directly.
    tool=shutil.which('pdftoppm')
    if not tool or count>40:
        return []
    try:
        subprocess.run([tool,'-scale-to','950','-png',str(pdf),str(folder/'page')],
                       stderr=subprocess.PIPE,stdout=subprocess.DEVNULL,timeout=90,check=True)
    except (OSError,subprocess.SubprocessError):
        return []
    return sorted(p.name for p in folder.glob('page-*.png'))


def checked_audit(path):
    from .cli import audit_document
    word_desktop.gate(path)
    audit=audit_document(path)
    require(audit['status']=='PASS','请先解决结构或引用问题，再进行视觉试排。')
    return audit


def prepare(stage,request,source_hash,plan,candidate,importing):
    # DOCX ZIP timestamps can change across runs. Check the regenerated parts
    # against the exact bytes handed to the host, then use that frozen copy.
    frozen=request/'copy.docx'
    if not request.exists():
        require(not importing,'请先准备副本，再由会话渲染该副本。')
        audit=checked_audit(stage/'copy.docx')
        request.parent.mkdir(exist_ok=True)
        write(stage/'request.json',dict(source_sha256=source_hash,plan=plan,
              docx_sha256=sha(stage/'copy.docx'),audit=audit))
        stage.rename(request)
    info=read(request/'request.json')
    require(info['source_sha256']==source_hash and info['plan']==plan and
            sha(frozen)==info['docx_sha256'] and sx.package(frozen)==candidate,
            '试排副本或原稿已变化，请新建试排目录。')
    if importing:
        shutil.copyfile(frozen,stage/'copy.docx')
        require(sha(stage/'copy.docx')==info['docx_sha256'],'待渲染副本已变化。')
        return
    return dict(status='REVIEW_REQUIRED',visual='NOT_RUN',id=request.name,
                source_sha256=source_hash,docx_sha256=info['docx_sha256'],render_input=str(frozen),
                next_action='若会话可在本地导出 PDF，请渲染 render_input，原命令去掉 --prepare 并加 --host-pdf 文件 --renderer 名称。否则保留副本并说明未试排。')


def host_pages(path,pdf,preview):
    require(pdf.is_file() and pdf.suffix.lower()=='.pdf' and pdf.stat().st_size<=200_000_000,
            '需要本地渲染的 PDF。')
    shutil.copyfile(pdf,preview)
    with preview.open('rb') as f:
        require(f.read(5)==b'%PDF-','无效的会话 PDF。')
    pages=align.pdf_pages(preview)
    # Reject obvious mix-ups, not proof of which program produced the PDF.
    body=sx.xml(sx.package(path)[PART]).find(q('body'))
    chunks=set()
    for block in body:
        text=align.key(sx.txt(block))
        chunks.update(text[i:i+10] for i in range(0,len(text)-7,10))
    visible=align.key(''.join(''.join(page) for page in pages))
    require(chunks and sum(chunk in visible for chunk in chunks)>=.7*len(chunks),
            'PDF 可核对文字不足或与副本不符，请核对渲染来源。')
    return pages


def review(path,folder,host_pdf=None,renderer=None):
    audit=checked_audit(path)
    preview=folder/'preview.pdf'
    if host_pdf:
        pages=host_pages(path,host_pdf,preview)
        engine='host:'+renderer
    else:
        with runtime.staging(folder) as temp:
            pdf,pages=align.render(path,temp)
            shutil.copyfile(pdf,preview)
        engine=str(align.office_command())
    doc=Document(path)
    toc=None
    if align.rows(doc):
        try:
            toc=rich_fit.toc_verification(doc,pages)
        except ValueError as exc:
            toc=dict(status='REVIEW_REQUIRED',message=str(exc)[:180])
    elif any(re.match(r'^\s*TOC\b',s,re.I) for s in doc._element.xpath('.//w:instrText/text()|.//w:fldSimple/@w:instr')):
        toc=dict(status='REVIEW_REQUIRED',message='目录域尚未核实。')
    return dict(audit=audit,toc=toc,pages=observe(pages),
                docx_sha256=sha(path),pdf_sha256=sha(folder/'preview.pdf'),
                renderer=engine,evidence='HOST_PDF' if host_pdf else 'LOCAL_RENDER',
                page_text_sha256=sx.digest(json.dumps(pages,ensure_ascii=False).encode())),pages


def verify(folder,source_hash):
    report=read(folder/'review.json')
    require(report.get('schema')==SCHEMA and report['source_sha256']==source_hash and report['docx_sha256']==sha(folder/'copy.docx')
            and report['pdf_sha256']==sha(folder/'preview.pdf'),'输入或候选文件已变化，请在新目录重新检查。')
    return report


def summary(report):
    return dict(pages=len(report['pages']),sparse=[p['page'] for p in report['pages'] if p['inspect_sparse']],
                toc=report['toc']['status'] if report['toc'] else 'NONE',
                chars=sum(p['chars'] for p in report['pages']))


def assess(base, spec, pages):
    doc=sx.xml(base[PART])
    return pagination.review_choice(doc,spec,pages,inventory(doc,pages))


def compare_choice(args,base,source_hash,renderer,checked):
    if not checked or checked['status']!='COMPARE_REQUIRED':
        return checked
    other=args.compare
    require(other and re.fullmatch(r'[0-9a-f]{20}',other) and other!=args.pick,
            '缺少同一边界的明确依据。先试排正文另起页，若仍保留同页，用 --compare 指定对照并说明理由。')
    folder=args.case/other
    report=verify(folder,source_hash)
    plan=report['plan']
    require(plan and plan.get('pagination') and plan.get('source_sha256')==source_hash
            and sx.digest(json.dumps(plan,sort_keys=True).encode())[:20]==other
            and report['renderer']==renderer and report['audit']['status']=='PASS'
            and (not report['toc'] or report['toc']['status']=='PASS'),
            '须用同一文档、同一渲染环境且审计通过的分页方案进行对照。')
    verify_trial(base,word_desktop.gate(folder/'copy.docx'),plan)
    pages=align.pdf_pages(folder/'preview.pdf')
    alt=assess(base,plan['pagination'],pages)
    require(alt==report['pagination'] and alt['status']=='PASS'
            and set(checked['compare_blocks'])<={row['id'] for row in alt['boundaries']
                if row['status']=='PASS' and row['start'] in ('new_page','roman_restart')
                and row['previous_page'] and row['page']>row['previous_page']},
            '对照稿未在相同边界实现另起页。')
    return dict(checked,status='AGENT_COMPARED',alternative=other)


def select(args,folder,source_hash,base,report):
    from .cli import audit_document
    from .delivery import destination
    require(args.out and args.why and args.why.strip(),'选用副本需给出核对结论和新输出路径。')
    out=destination(args.source,args.out,args.preview)
    require(not out.resolve().is_relative_to(args.case.resolve()),'交付副本请放在试排目录之外。')
    with runtime.staging(out.parent) as td:
        docx=Path(td)/'chosen.docx'
        pdf=docx.with_suffix('.pdf')
        shutil.copyfile(folder/'copy.docx',docx)
        shutil.copyfile(folder/'preview.pdf',pdf)
        require(sha(docx)==report['docx_sha256'] and sha(pdf)==report['pdf_sha256'],'候选已变动。')
        plan=report['plan']
        spec=(plan or {}).get('pagination')
        if spec is not None:
            require(args.pick==sx.digest(json.dumps(plan,sort_keys=True).encode())[:20]
                    and plan['source_sha256']==source_hash,'分页计划已变化。')
        verify_trial(base,word_desktop.gate(docx),plan)
        require(audit_document(docx)['status']=='PASS' and sha(args.source)==source_hash,'原稿或审计结果有变化。')
        require(not report['toc'] or report['toc']['status']=='PASS','需先刷新并核对目录，禁止交付旧页码。')
        host=report['renderer'].startswith('host:')
        require(host==bool(args.host_pdf),'使用会话渲染时需对所选副本再次导出 PDF 并传入。内置渲染请勿附加 PDF。')
        if host:
            require(not args.host_pdf.samefile(folder/'preview.pdf'),'请重新渲染所选副本。')
        rerun,pages=review(docx,Path(td),args.host_pdf,args.renderer)
        checked=assess(base,spec,pages)
        require(checked==report.get('pagination') and (not checked or checked['status']!='REVIEW_REQUIRED'),
                '分页位置或页码未通过复核，请查看报告并重新试排。')
        checked=compare_choice(args,base,source_hash,rerun['renderer'],checked)
        require(rerun['page_text_sha256']==report.get('page_text_sha256',rerun['page_text_sha256']),
                '复查时逐页文字已变化。')
        require(rerun['renderer']==report['renderer'] and rerun['pages']==report['pages']
                and rerun['toc']==report['toc'],'重渲染结果已变化，请重新核对排版。')
        require(not rerun['toc'] or rerun['toc']['status']=='PASS','目录复查未通过。')
        require(sha(docx)==report['docx_sha256'] and sha(args.source)==source_hash,'文件已变更。')
        os.link(docx,out)
        try:
            if args.preview:
                os.link(pdf,out.with_suffix('.pdf'))
        except OSError:
            out.unlink()
            raise
    warnings=[]
    try:
        write(folder/('selection-'+uuid4().hex+'.json'),dict(id=args.pick,why=args.why,summary=summary(report),pagination=checked))
        if args.lessons and report['plan']:
            record_lesson(args.lessons,report)
    except (OSError,ValueError):
        warnings.append('已保存文档，复核记录或经验未保存。')
    return dict(status='SELECTED',output=str(out),warnings=warnings,preview=str(out.with_suffix('.pdf')) if args.preview else None,
                selected=args.pick,pagination=checked,evidence=rerun['evidence'],renderer=rerun['renderer'],agent_review=args.why,desktop_word='NOT_RUN',summary=summary(report))


def lesson_key(report):
    # Only parameter names, never text, model explanations, paths, school or offsets.
    ops=sorted({k for edit in report['plan']['edits'] for k in edit['set']})
    require(set(ops)<=set(FLAGS+('before','after','drop_break','cantSplit')),'未知操作。')
    if report['plan'].get('pagination'):
        ops.append('pagination')
    return ops or ['external_layout']


def record_lesson(folder,report):
    before=report['baseline']
    after=summary(report)
    data=dict(ops=lesson_key(report),page_delta=after['pages']-before['pages'],
              sparse_delta=len(after['sparse'])-len(before['sparse']))
    folder.mkdir(exist_ok=True,parents=True)
    write(folder/('layout-'+uuid4().hex+'.json'),data)


def examples(folder):
    if not folder or not folder.is_dir():
        return []
    counts=Counter()
    allowed=set(FLAGS+('before','after','drop_break','cantSplit','external_layout','pagination'))
    for p in sorted(folder.glob('layout-*.json'))[:500]:
        try:
            if p.is_symlink() or p.stat().st_size>1024:
                continue
            data=read(p)
            ops=data['ops']
            if not isinstance(ops,list) or not set(ops)<=allowed:
                continue
            a,b=data['page_delta'],data['sparse_delta']
            if type(a) is int and type(b) is int:
                counts[tuple(sorted(ops)),a,b]+=1
        except (OSError,ValueError,KeyError,TypeError):
            continue
    return [dict(ops=list(ops),page_delta=a,sparse_delta=b,selections=n)
            for (ops,a,b),n in counts.most_common(10)]


def run(args):
    src=args.source.resolve(strict=True)
    require(src.suffix.lower()=='.docx','需要 Word 排版副本。')
    source_hash=sha(src)
    base=word_desktop.gate(src)
    require(sha(src)==source_hash,'原文件已变化。')
    rf.require_editable(base)
    case=args.case.resolve()
    require(bool(args.host_pdf)==bool(args.renderer) and
            (not args.renderer or (args.renderer.strip() and len(args.renderer)<=120)),
            '会话 PDF 和渲染器名称需一同提供。')
    require(not (args.prepare and args.pick),'选用时不能指定 --prepare。')
    require(not args.candidate or args.plan,'外部候选也需要写明试排依据。')
    require(args.pick or not (args.why or args.out or args.preview or args.compare),'仅选用时可指定交付选项。')
    if args.pick is not None:
        require(re.fullmatch(r'base|[0-9a-f]{20}',args.pick),'候选标识无效。')
        folder=case/args.pick
        return select(args,folder,source_hash,base,verify(folder,source_hash))
    plan=None
    name='base'
    baseline=None
    if args.plan:
        baseline=verify(case/'base',source_hash)
        plan=read(args.plan)
        require(plan.get('source_sha256')==source_hash and set(plan)-{'pagination'}=={'source_sha256','reason','edits'}
                and ('pagination' not in plan or isinstance(plan['pagination'],dict))
                and isinstance(plan['reason'],str) and plan['reason'].strip(),'试排需绑定原稿并说明观察和假设。')
        if args.candidate:
            require(args.candidate.suffix.lower()=='.docx','只接受 DOCX 候选副本。')
            require('pagination' not in plan and plan['edits']==[],'外部候选不得混入第二组操作。')
        candidate_hash=sha(args.candidate) if args.candidate else ''
        name=sx.digest(json.dumps(plan,sort_keys=True).encode()+candidate_hash.encode())[:20]
    case.mkdir(parents=True,exist_ok=True)
    folder=case/name
    if folder.exists():
        result=verify(folder,source_hash)
        if args.host_pdf:
            require(result['renderer']=='host:'+args.renderer and result['pdf_sha256']==sha(args.host_pdf),
                    '已有不同的试排结果，请换新目录。')
        require(result.get('plan')==plan,'此试排目录已被占用。')
    else:
        with runtime.staging(case) as td:
            stage=Path(td)/'review'
            stage.mkdir()
            path=stage/'copy.docx'
            if args.candidate:
                shutil.copyfile(args.candidate,path)
                require(sha(path)==candidate_hash,'候选已变化。')
            elif plan:
                data=planned_document(base,plan)
                with ZipFile(path,'x',ZIP_DEFLATED) as z:
                    for key,raw in base.items():
                        z.writestr(key,data if key==PART else raw)
            else:
                shutil.copyfile(src,path)
                require(sha(path)==source_hash,'基线文件发生变化。')
            candidate=sx.package(path)
            verify_trial(base,candidate,plan)
            require(not plan or 'pagination' in plan or candidate[PART]!=base[PART],'候选没有变化。')
            if args.host_pdf or args.prepare or (baseline and baseline['renderer'].startswith('host:')) or not align.office_command():
                if baseline:
                    require(baseline['renderer'].startswith('host:'),'请用同一渲染器重新建立基线。')
                pending=prepare(stage,case/'requests'/name,source_hash,plan,candidate,bool(args.host_pdf))
                if pending:
                    return pending
            result,pages=review(path,stage,args.host_pdf,args.renderer)
            if args.host_pdf and baseline and candidate[PART]!=base[PART]:
                require(result['pdf_sha256']!=baseline['pdf_sha256'],'候选 PDF 与基线完全相同，无法确认变更。')
            blocks=inventory(sx.xml(candidate[PART]),pages)
            result['pagination']=assess(base,(plan or {}).get('pagination'),pages)
            result.update(schema=SCHEMA,source_sha256=source_hash,plan=plan,signals=signals(blocks),
                          images=page_images(stage/'preview.pdf',stage,len(pages)))
            if not plan:
                write(stage/'blocks.json',blocks)
            else:
                require(baseline['renderer']==result['renderer'],'渲染环境已变化，请新建基线。')
                result['baseline']=summary(baseline)
                result['page_delta']=len(result['pages'])-len(baseline['pages'])
                result['moved_blocks']=[dict(id=a['id'],previous=a['possible_pages'],current=b['possible_pages'])
                    for a,b in zip(read(case/'base'/'blocks.json'),inventory(sx.xml(base[PART]),pages))
                    if a['possible_pages']!=b['possible_pages']]
            write(stage/'review.json',result)
            require(sha(src)==source_hash,'原文件已变化。')
            stage.rename(folder)
    return dict(status='REVIEW_REQUIRED',id=name,renderer=result['renderer'],
                evidence=result.get('evidence','LOCAL_RENDER'),summary=summary(result),baseline=result.get('baseline'),
                folder=str(folder),preview=str(folder/'preview.pdf'),report=str(folder/'review.json'),
                pagination=result.get('pagination'),signals=result.get('signals',[]),previous_examples=examples(args.lessons),
                blocks=str(case/'base'/'blocks.json'),source_sha256=source_hash,
                next_action=('摘要与后文同页。后续章节的分页不能证明此处应同页。先试排 compare_blocks 处另起页，'
                             '普通课程论文优先正文独立起页。若用户或模板明确要求连排，在对应边界提供 source_excerpt。'
                             if (result.get('pagination') or {}).get('status')=='COMPARE_REQUIRED' else
                             '按用户要求、模板和文稿体裁复核分页，参见 docs/REFORMAT.md 的 pagination。'))
