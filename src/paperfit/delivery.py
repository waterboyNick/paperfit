"""One safe entry for an editable copy. Leave model review to the host agent."""
from pathlib import Path
import os
from . import align, auto_cover, auto_fit, reformat, rich_fit, runtime, style_extraction as sx
from .thesis_structure import check


def destination(src, target, preview):
    def available(path):
        return not os.path.lexists(path) and (not preview or not os.path.lexists(path.with_suffix('.pdf')))
    if target:
        path=Path(target).expanduser().absolute()
        check(path.suffix.lower()=='.docx' and available(path),'请另存为新文件，原文件已保留。')
        path.parent.mkdir(exist_ok=True,parents=True)
        return path
    for i in range(1,1001):
        path=src.with_name(src.stem+'-排版稿'+('' if i==1 else f'-{i}')+'.docx')
        if available(path):
            return path
    raise ValueError('请指定一个可用的新文件名。')


def reminders(report):
    notes=list(report.get('layout_notes',[]))
    if report.get('appendix',{}).get('message'):
        notes.append(report['appendix']['message'])
    toc=report.get('toc_verification',{})
    if toc.get('status')=='REVIEW_REQUIRED':
        notes.append(toc['message'])
    cover=report.get('cover',{})
    if cover.get('unfilled'):
        labels={'year':'年份','title_en':'英文题目','company':'校外导师','udc':'UDC 分类号',
                'institution':'学校名称','grade_major':'年级与专业','advisor2':'第二导师'}
        names=[labels.get(k,auto_cover.ALIASES.get(k,'待填信息').split()[0])
               for k in dict.fromkeys(cover['unfilled'])]
        notes.append('封面还需填写'+'、'.join(names)+'。')
    if cover.get('pending_graphics'):
        notes.append('封面有待确认的图形，未自动复制。')
    if cover.get('mode')=='semantic_fields':
        notes.append('模板缺少可复用的完整封面，已用初稿信息生成通用封面。')
    if report.get('body_sample_missing'):
        notes.append('模板缺少明确的正文样例，请核对正文和标题。')
    if report.get('written_audit',{}).get('status')=='NO_RULES':
        notes.append('已按可识别的样式排版，本次未提取到可单独核验的文字规则。')
    if report.get('written_audit',{}).get('status')=='REVIEW':
        notes.append('有格式要求未能验证或与模板不一致，详见检查记录。')
    if report.get('chapter_captions',{}).get('review_required'):
        notes.append('模板中的图表编号示例不一致，请核对编号。')
    if report.get('display_equations',{}).get('review_required'):
        notes.append('模板里的公式编号示例不一致，请核对公式编号。')
    if report.get('reference_review',{}).get('status')=='REVIEW_REQUIRED':
        notes.append('部分手工引用无法自动关联，已保留原文。')
    if report.get('end_matter_warning'):
        notes.append(report['end_matter_warning'])
    if report.get('toc')=='UPDATE_REQUIRED':
        notes.append(report.get('toc_note','目录页码尚未核对。'))
    notes.extend(v['message'] for v in report.get('content_review',{}).get('reminders',[]))
    return notes


def run(args):
    from .cli import audit_document
    source=args.source.expanduser().resolve(strict=True)
    check(source.suffix.lower()=='.docx','请提供 DOCX 格式的初稿。')
    from . import manuscript
    decisions=auto_fit.cli_json(getattr(args,'decisions',None))
    if getattr(args,'diagnose',False):
        return manuscript.prepare(source,None,decisions,True)
    reference=args.reference
    check(not (decisions or {}).get('sections') or reference,'章节别名仅适用于模板重建。')
    check(not reference or 'links' not in (decisions or {}),'学校版请通过模板编号复核处理图表。')
    check(reference or not (args.approved_image or args.fields or args.rules),
          '提供学校要求时请同时指定参考文档。')
    if reference:
        reference=reference.expanduser().resolve(strict=True)
        check(not reference.samefile(source),'初稿和模板必须分别提供。')
        check(not args.review,'段落角色复核只用于基础版。')
        if not args.rules:
            # The model performs the semantic step, without requiring an API key,
            # persisting a school default or asking the user to prepare JSON.
            from . import harness_rules
            packet=harness_rules.packet(sx.Reference(reference),sx.digest(reference.read_bytes()),'hybrid',True)
            return dict(status='REVIEW_REQUIRED',next_action='REVIEW_TEMPLATE',packet=packet,
                        message='正在核对模板要求，暂未生成文件。')
    output=destination(source,args.out,args.preview)
    immutable={p:sx.digest(p.read_bytes()) for p in (source,reference) if p}
    with runtime.staging(output.parent) as td:
        root=Path(td)
        original=source
        draft=(decisions or {}).get('draft')
        if decisions is not None:
            source=manuscript.prepare(original,root/'prepared.docx',decisions,False)
            check(immutable[original]==decisions['source_sha256'],'初稿已变化。')
            if draft is not None:
                check(not reference and '待复核' in output.stem,'保留原稿疑点时仅可另存为基础版待复核稿，请在文件名中标注待复核。')
        result=root/'formatted.docx'
        pdf=root/'formatted.pdf' if args.preview and align.office_command() else None
        available_renderer=bool(pdf)
        if reference:
            fields=auto_fit.cli_json(args.fields) if args.fields else {}
            check(isinstance(fields,dict) and all(isinstance(v,str) for v in fields.values()),'封面字段应为文字。')
            report=rich_fit.build(reference,source,result,auto_fit.cli_json(args.rules),fields,
                                  args.approved_image,pdf,allow_preview_fallback=True,sections=(decisions or {}).get("sections"))
            if pdf and not pdf.is_file():
                pdf=None
                report.setdefault('layout_notes',[]).append('离线预览未通过核对，已保留可编辑稿。')
        else:
            from . import basic_structure
            review=auto_fit.cli_json(args.review)
            if review and source!=original:
                reformat.reviewed_overrides(original,review,len(reformat.paragraphs(sx.xml(sx.package(original)['word/document.xml']))))
                review=dict(review,source_sha256=sx.digest(source.read_bytes()))
            choice=(review or {}).get('structure','auto')
            check(choice in ('auto','thesis','preserve'),'请检查基础版结构选项。')
            if draft is not None:
                choice='preserve'
            if ('preserve' in (review or {}).get('overrides',{}).values() or
                    (review or {}).get('layout',{}).get('headings')=='preserve'):
                choice='preserve'
            report=reformat.apply(source,None,result,review=review,publication=True,keep_story=draft is not None)
            report.update(layout_source='built-in',word_profile='CN_REPORT')
            pdf=basic_structure.finish(result,root,report,choice,bool(pdf))
        audit=audit_document(result)
        pending=audit['status']!='PASS'
        if pending and not (draft and not reference and manuscript.unchanged_draft(source,result,audit,draft)):
            return dict(status='BLOCKED',audit=audit,next_action='REVIEW_MANUSCRIPT',
                        message='排版副本未通过行距或交叉引用检查，已保留初稿。')
        check(all(sx.digest(p.read_bytes())==h for p,h in immutable.items()),'原文件有变化，请核对后重新排版。')
        notes=reminders(report)
        if decisions is not None:
            report.update(manuscript_review=decisions,source_sha256=immutable[original],
                          prepared_sha256=sx.digest(source.read_bytes()))
        for token,choice in ((decisions or {}).get('links') or {}).get('resolve',{}).items():
            notes.append(f"已依据上下文调整引用（段落 {token.split(':')[0]}），请核对。{choice['reason']}")
        if pending:
            notes.append('待复核稿保留了初稿中尚未验证的编号或引用，交叉引用检查未通过。')
            report['draft_only']=True
        if args.preview and not available_renderer:
            notes.append('已保留 Word 副本。本机缺少可用的离线排版工具，未生成 PDF 预览。')
        report.update(output=str(output),desktop_word='NOT_RUN',audit=audit,notes=notes,
                      output_sha256=sx.digest(result.read_bytes()),
                      status='REVIEW_REQUIRED' if notes or report.get('review_required') else 'PASS',
                      message='已另存待复核稿，原稿引用疑点仍保留。' if pending else '已生成可编辑的排版稿，原稿已保留。')
        if not pending:
            report['next_action']='REVIEW_LAYOUT' if align.office_command() else 'PREPARE_HOST_RENDER'
            report['layout_review']=dict(source=str(output),guide='docs/REFORMAT.md',
                                          status='NOT_RUN',command='layout')
        # Link only after all checks have passed. A simultaneous run cannot
        # replace existing output. If the second link fails, retire our first.
        os.link(result,output)
        if pdf:
            try:
                os.link(pdf,output.with_suffix('.pdf'))
            except OSError:
                output.unlink()
                raise
            report['preview']=str(output.with_suffix('.pdf'))
        return report
