import json
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from docx import Document
from paperfit import cli, layout_loop as loop, pagination_review as pg, style_extraction as sx
from paperfit.reformat import q


def decision(a='same_page', b='roman_restart', genre='seminar', basis='convention'):
    return dict(genre=genre, basis=basis, boundaries=[
        dict(id=2,role='second summary',start=a),dict(id=4,role='main',start=b)])


class Pagination(TestCase):
    def setUp(self):
        tmp=TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root=Path(tmp.name)
        self.source=self.root/'draft.docx'
        self.case=self.root/'case'
        self.plan=self.root/'trial.json'
        self.out=self.root/'selected.docx'
        doc=Document()
        doc.add_heading('Summary',1)
        doc.add_paragraph('关键词：例子')
        doc.add_heading('Second summary',1)
        doc.add_paragraph('Keywords: test')
        doc.add_heading('First chapter',1)
        doc.sections[0].footer.paragraphs[0]._p.append(sx.elt('fldSimple',{'instr':' PAGE '}))
        doc.save(self.source)
        self.base=sx.package(self.source)
        self.doc=sx.xml(self.base[loop.PART])
        self.pages=[['Summary','关键词：例子','Second summary','Keywords: test','I'],['First chapter','1']]

    def invoke(self,*args):
        def render(path,folder):
            pdf=Path(folder)/'preview.pdf'
            pdf.write_bytes(b'test')
            return pdf,self.pages
        with patch.object(loop.align,'office_command',return_value='test'), \
             patch.object(loop.align,'render',side_effect=render),patch.object(loop,'page_images',return_value=[]):
            return loop.run(cli.parser().parse_args(['layout',str(self.source),'--case',str(self.case),*map(str,args)]))

    def trial(self,spec,edits=None):
        self.plan.write_text(json.dumps(dict(source_sha256=loop.sha(self.source),reason='Structure reviewed',
                                             edits=edits or [],pagination=spec)))
        return self.invoke('--plan',self.plan)

    def test_group_restart_and_pick(self):
        self.invoke()
        result=self.trial(decision())
        self.assertEqual(result['pagination']['status'],'PASS')
        self.invoke('--pick',result['id'],'--why','checked','--out',self.out)
        d=Document(self.out)
        self.assertEqual([s._sectPr.find(q('pgNumType')).get(q('fmt')) for s in d.sections],['upperRoman','decimal'])
        self.assertEqual([p.text for p in d.paragraphs],[p.text for p in Document(self.source).paragraphs])
        self.assertEqual(sx.package(self.source),self.base)

    def test_template_split_and_user_flow(self):
        self.invoke()
        self.pages=[['Summary','关键词：例子','I'],['Second summary','Keywords: test','II'],['First chapter','1']]
        self.pages[1][-1]='IV'
        self.assertEqual(pg.check(self.doc,decision('new_page'),self.pages)['status'],'REVIEW_REQUIRED')
        self.pages[1][-1]='II'
        split=self.trial(decision('new_page',genre='dissertation',basis='template'))
        self.assertEqual(split['pagination']['status'],'PASS')
        self.assertTrue(Document(Path(split['folder'])/'copy.docx').paragraphs[2].paragraph_format.page_break_before)
        flow=self.trial(decision('flow','flow','custom','user'))
        self.assertEqual(flow['pagination']['status'],'OBSERVED')
        self.assertEqual(self.base,sx.package(Path(flow['folder'])/'copy.docx'))

    def test_mixed_pages_wrong_labels_or_missing_anchor(self):
        self.invoke()
        for pages in [[sum(self.pages,[])],[self.pages[0],['First chapter','2']],
                      [self.pages[0],['Other chapter','1']]]:
            self.assertEqual(pg.check(self.doc,decision(),pages)['status'],'REVIEW_REQUIRED')
        self.pages=[sum(self.pages,[])]
        bad=self.trial(decision())
        with self.assertRaises(ValueError):
            self.invoke('--pick',bad['id'],'--why','looks fine','--out',self.out)
        self.assertFalse(self.out.exists())

    def test_ambiguity_and_unsupported_sections(self):
        self.invoke()
        for spec in (decision('code'),decision(basis='guess'),decision('roman_restart'),{}):
            with self.assertRaises(ValueError):
                self.trial(spec)
        with self.assertRaises(ValueError):
            self.trial(decision(),[dict(ids=[4],set=dict(pageBreakBefore=False))])
        pg.apply(self.doc,decision(),self.base)
        with self.assertRaises(ValueError):
            pg.apply(self.doc,decision(),self.base)

    def test_section_replay_is_strict(self):
        plan=dict(pagination=decision(),edits=[])
        data=loop.planned_document(self.base,plan)
        mutated=sx.xml(data)
        mutated.find('.//'+q('pgMar')).set(q('top'),'100')
        trial={**self.base,loop.PART:sx.serial(mutated)}
        with self.assertRaises(ValueError):
            loop.verify_trial(self.base,trial,plan)
        with self.assertRaises(ValueError):
            loop.compare(self.base,{**self.base,loop.PART:data})

    def test_no_restart_on_static_footer(self):
        static={k:v.replace(b' PAGE ',b' DATE ') if k.startswith('word/footer') else v
                for k,v in self.base.items()}
        with self.assertRaises(ValueError):
            loop.planned_document(static,dict(pagination=decision(),edits=[]))

    def test_signal_is_not_a_rule(self):
        blocks=loop.inventory(self.doc,[list(map(loop.align.key,sum(self.pages,[])))])
        notes=pg.hints(blocks)
        self.assertEqual(notes[-1]['shared_page'],1)
        self.assertEqual(sx.package(self.source),self.base)

    def test_same_page_plan_is_not_its_own_justification(self):
        self.pages=[[loop.align.key(v) for v in sum(self.pages,[])]]
        baseline=self.invoke()
        self.assertEqual(baseline['pagination']['compare_blocks'],[4])
        plan=decision(b='same_page')
        shared=self.trial(plan)
        self.assertEqual(shared['pagination']['plan_check'],'PASS')
        self.assertEqual(shared['pagination']['status'],'COMPARE_REQUIRED')
        plan['boundaries'].pop()
        self.assertEqual(self.trial(plan)['pagination']['status'],'COMPARE_REQUIRED')
        for name in ['base',shared['id']]:
            with self.assertRaisesRegex(ValueError,'compare'):
                self.invoke('--pick',name,'--why','later break','--out',self.out)
        self.assertFalse(self.out.exists())

    def test_explicit_preference_must_cover_this_boundary(self):
        self.pages=[[loop.align.key(v) for v in sum(self.pages,[])]]
        self.invoke()
        plan=decision(b='flow',basis='user')
        plan['boundaries'][0]['source_excerpt']='Group both summaries.'
        self.assertEqual(self.trial(plan)['pagination']['status'],'COMPARE_REQUIRED')
        plan['boundaries'][1]['source_excerpt']='Continue directly into the first chapter.'
        chosen=self.trial(plan)
        self.assertEqual(chosen['pagination']['status'],'AGENT_CITED')
        self.invoke('--pick',chosen['id'],'--why','explicit preference','--out',self.out)
        self.assertEqual(sx.package(self.out),self.base)
        plan['basis']='convention'
        with self.assertRaises(ValueError):
            self.trial(plan)

    def test_choice_with_verified_alternative(self):
        separate=[[loop.align.key(v) for v in page] for page in self.pages]
        self.pages=[sum(separate,[])]
        self.invoke()
        combined=self.trial(decision(b='same_page'))
        self.pages=separate
        alt=self.trial(decision(b='new_page'))
        self.pages=[sum(separate,[])]
        args=['--pick',combined['id'],'--why','prefer continuous for this genre','--out',self.out,'--compare']
        with self.assertRaises(ValueError):
            self.invoke(*args,combined['id'])
        with patch.object(loop.align,'pdf_pages',return_value=self.pages):
            with self.assertRaises(ValueError):
                self.invoke(*args,alt['id'])
        with patch.object(loop.align,'pdf_pages',return_value=separate):
            result=self.invoke(*args,alt['id'])
        self.assertEqual(result['pagination']['status'],'AGENT_COMPARED')
        self.assertEqual(result['pagination']['alternative'],alt['id'])
