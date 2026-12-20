"""Apply small host-reviewed layout corrections to a verified delivery copy."""
from pathlib import Path
import os
from zipfile import ZipFile, ZIP_DEFLATED
from . import reformat as rf, style_extraction as sx, runtime
from .reformat import require, q, prop_container, replace_props, P_ORDER


def inherited_title(ref, p):
    if sx.child(p.find(q('pPr')), 'pBdr') is not None:
        return False
    for style in reversed(ref.chain(ref.sid(p))):
        border = sx.child(style.find(q('pPr')), 'pBdr')
        if border is not None:
            bottom = border.find(q('bottom'))
            return (bottom is not None and bottom.get(q('val')) not in (None,'nil','none')
                    and all(x.tag==q('bottom') for x in border))
    return False


def clean_title(p):
    props=prop_container(p,'pPr')
    replace_props(props,{'pBdr':{}},P_ORDER)
    props.find(q('pBdr')).append(sx.elt('bottom',{'val':'nil'}))


def cover(doc):
    blocks=[]
    for n in doc.find(q('body')):
        if n.tag==q('sectPr'):
            break
        if n.find(q('pPr')+'/'+q('sectPr')) is not None:
            return blocks
        blocks.append(n)
    raise ValueError('仅支持有独立分节的封面。')


def valid_length(value):
    require(type(value) in (int,float) and 0<=value<=720,'封面尺寸须为有效的磅值。')
    return str(round(20*value))


def adjust(blocks, plan, original):
    """All offsets come from the agent's measurement of this pair of documents."""
    require(set(plan)<=set(('source_sha256','original_sha256','reference_sha256','reason',
                             'spacing','tables','retain')) and isinstance(plan.get('reason'),str)
            and plan['reason'].strip(),'需要说明封面核对依据。')
    for group in ('spacing','tables'):
        for key,values in plan.get(group,{}).items():
            require(key.isdecimal() and int(key)<len(blocks),'封面段落不存在。')
            n=blocks[int(key)]
            if group=='spacing':
                require(n.tag==q('p') and set(values)<={'before','after','left','right'},'只允许段落间距与缩进。')
                pr=prop_container(n,'pPr')
                for k,v in values.items():
                    tag='spacing' if k in ('before','after') else 'ind'
                    if pr.find(q(tag)) is None:
                        replace_props(pr,{tag:{}},P_ORDER)
                    pr.find(q(tag)).set(q(k),valid_length(v))
            else:
                require(n.tag==q('tbl') and set(values)<={'indent','single'} and
                        not n.xpath('./w:tblPr/w:tblpPr|.//w:tbl',namespaces=sx.NS),'仅调整独立行内表。')
                pr=n.find(q('tblPr'))
                if 'indent' in values:
                    replace_props(pr,{'jc':{'val':'left'},'tblInd':{'type':'dxa','w':valid_length(values['indent'])}},
                        'tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook'.split())
                if values.get('single') is True:
                    for p in n.iter(q('p')):
                        replace_props(prop_container(p,'pPr'),{'spacing':dict(before=0,after=0,line=240,lineRule='auto')},P_ORDER)
    item=plan.get('retain')
    if item is None:
        return ''
    src=original.find(q('body'))
    i,j,value=item['block'],item['after'],item['text']
    require(type(i) is int and 0<=i<len(src) and src[i].tag==q('p') and
            type(j) is int and 0<=j<len(blocks) and blocks[j].tag==q('p') and
            isinstance(value,str) and 0<len(value.strip())<=80 and value in sx.txt(src[i])
            and value not in ''.join(sx.txt(n) for n in blocks),'补回内容须逐字来自原稿，且不能重复。')
    p=sx.elt('p')
    replace_props(prop_container(p,'pPr'),{'jc':{'val':'center'},'ind':{'firstLine':0},
        'spacing':dict(before=0,after=valid_length(item['gap']),line=240,lineRule='auto')},P_ORDER)
    r=sx.elt('r')
    t=sx.elt('t')
    t.text=value
    r.append(t)
    p.append(r)
    blocks[j].addnext(p)
    return value


def run(args):
    from .cli import audit_document
    from .delivery import destination
    from .auto_fit import cli_json
    src=args.source.resolve(strict=True)
    digest=sx.digest(src.read_bytes())
    ref=rf.load(src)
    doc=ref.doc
    if args.inspect:
        require(args.original and args.reference and not (args.out or args.plan or args.clean_title),
                '封面检查需原稿、模板与已排版副本。')
        def inventory(nodes):
            return [dict(block=i,kind=sx.local(n.tag),text=sx.txt(n)[:120],
                         graphics=len(n.xpath('.//w:drawing|.//w:pict',namespaces=sx.NS)))
                    for i,n in enumerate(nodes)]
        return dict(status='REVIEW_REQUIRED',cover=inventory(cover(doc)),
                    original=inventory(rf.load(args.original).doc.find(q('body'))[:16]),
                    plan=dict(source_sha256=digest,original_sha256=sx.digest(args.original.read_bytes()),
                              reference_sha256=sx.digest(args.reference.read_bytes()),
                              reason='',spacing={},tables={}))
    require(args.out,'请指定新副本路径。')
    old_text=sx.txt(doc)
    report={}
    if args.plan:
        plan=cli_json(args.plan)
        require(args.original and args.reference and not args.clean_title,'请同时提供原始文稿和模板。')
        for key,path in [('source',src),('original',args.original),('reference',args.reference)]:
            require(sx.digest(path.read_bytes())==plan.get(key+'_sha256'),'文件已变化，请重新核对封面。')
        blocks=cover(doc)
        require(blocks,'缺少独立封面内容。')
        retained=adjust(blocks,plan,rf.load(args.original).doc)
        report.update(retained=retained,reason=plan['reason'])
        if retained:
            pos=sum(len(sx.txt(b)) for b in blocks[:plan['retain']['after']+1])
            old_text=old_text[:pos]+retained+old_text[pos:]
    else:
        require(args.clean_title and not args.reference and not args.original,'请选择基础版标题清理或学校封面复核。')
        title=next((p for p in doc.find(q('body')) if p.tag==q('p') and sx.txt(p).strip()),None)
        require(title is not None and rf.classify(ref,title)[0]=='title' and inherited_title(ref,title),
                '没有匹配的继承式标题底线。')
        clean_title(title)
        report['cleaned_title']=True
    require(sx.txt(doc)==old_text,'文字回读不一致。')
    output=destination(src,args.out,False)
    parts=dict(ref.pkg)
    parts[rf.PART]=sx.serial(doc)
    with runtime.staging(output.parent) as td:
        staged=Path(td)/'copy.docx'
        with ZipFile(staged,'x',ZIP_DEFLATED) as z:
            for name,data in parts.items():
                z.writestr(name,data)
        require(sx.package(staged)==parts and sx.digest(src.read_bytes())==digest,'副本或输入发生变化。')
        audit=audit_document(staged)
        require(audit['status']=='PASS','排版副本未通过结构检查。')
        os.link(staged,output)
    return dict(status='REVIEW_REQUIRED',output=str(output),audit=audit,visual='NOT_RUN',**report)
