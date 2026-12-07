"""Create the editable review document and apply explicit human decisions to its latest copy."""
import argparse
import json
import re
import uuid
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from prepare import read, write

TAG = re.compile(r'\[\[(Q[1-9]\d*)\]\]')
RED = RGBColor.from_string('B71C1C')


def elem(tag, **attrs):
    e=OxmlElement('w:'+tag)
    for k,v in attrs.items():
        e.set(qn('w:'+k),str(v))
    return e


def bookmark(p,name,num):
    p._p.insert(1 if p._p.pPr is not None else 0,elem('bookmarkStart',name=name,id=num))
    p._p.append(elem('bookmarkEnd',id=num))


def configure(doc):
    sec=doc.sections[0]
    sec.page_width,sec.page_height=Cm(21),Cm(29.7)
    sec.left_margin=sec.right_margin=Cm(2.25)
    sec.top_margin=sec.bottom_margin=Cm(2.1)
    for name,size,font in [('Normal',12,'宋体'),('Title',23,'微软雅黑'),('Heading 1',18,'微软雅黑'),('Heading 2',14,'微软雅黑')]:
        style=doc.styles[name]
        style.font.name=font
        style.font.size=Pt(size)
        style.font.color.rgb=RGBColor.from_string('203A34')
        fonts=style.element.get_or_add_rPr().rFonts
        for a in list(fonts.attrib):
            if 'theme' in a.lower():
                del fonts.attrib[a]
        fonts.set(qn('w:eastAsia'),font)
    title_style=doc.styles['Title'].element.get_or_add_pPr()
    border=title_style.find(qn('w:pBdr'))
    if border is not None:
        title_style.remove(border)
    body=doc.styles['Normal'].paragraph_format
    body.line_spacing=1.35
    body.space_after=Pt(6)
    for name in ('SRT Review Term','SRT Review ID'):
        st=doc.styles.add_style(name,WD_STYLE_TYPE.CHARACTER)
        st.font.color.rgb=RED
    doc.styles['SRT Review ID'].font.superscript=True
    footer=sec.footer.paragraphs[0]
    footer.alignment=1
    footer._p.append(elem('fldSimple',instr='PAGE'))


def toc_link(doc,title,anchor):
    p=doc.add_paragraph()
    link=elem('hyperlink',anchor=anchor)
    run=elem('r')
    t=elem('t')
    t.text=title
    run.append(t)
    link.append(run)
    p._p.append(link)


def table(doc,rows,render):
    if not rows or not rows[0] or any(len(r)!=len(rows[0]) for r in rows):
        raise ValueError('表格应为非空矩形')
    tab=doc.add_table(rows=0,cols=len(rows[0]))
    tab.style='Table Grid'
    for i,values in enumerate(rows):
        row=tab.add_row()
        if not i:
            row._tr.get_or_add_trPr().append(elem('tblHeader',val='1'))
        for cell,value in zip(row.cells,values):
            render(cell.paragraphs[0],value)
    return tab


def ranges(numbers,count):
    if len(numbers)!=2 or not (1<=numbers[0]<=numbers[1]<=count):
        raise ValueError(f'无效字幕区间 {numbers}，共 {count} 条')
    return range(numbers[0],numbers[1]+1)


def persist(doc,work,out,state):
    if out.exists():
        raise FileExistsError(out)
    uid=uuid.uuid4().hex
    for old in doc.element.body.xpath('.//w:bookmarkStart[starts-with(@w:name,"SRTv_")]'):
        number=old.get(qn('w:id'))
        for e in doc.element.body.xpath(f'.//w:bookmarkEnd[@w:id="{number}"]'):
            e.getparent().remove(e)
        old.getparent().remove(old)
    ids=doc.element.body.xpath('.//w:bookmarkStart/@w:id')
    bookmark(doc.paragraphs[0],'SRTv_'+uid,max([int(v) for v in ids]+[0])+1)
    doc.core_properties.identifier=uid
    doc.core_properties.category='SRT review' if state['pending'] or not state['confirmed'] else 'SRT confirmed'
    write(work/'reviews'/(uid+'.json'),state)
    out.parent.mkdir(parents=True,exist_ok=True)
    # Exclusive create so an edited Word file can never be replaced by regeneration.
    with out.open('xb') as f:
        doc.save(f)


def build(work,out,title):
    manifest=read(work/'manifest.json')
    if manifest.get('errors') or not manifest['lectures']:
        raise ValueError('请先处理清单中未成功解析的文件，避免漏讲。')
    doc=Document()
    configure(doc)
    doc.core_properties.title=title
    doc.add_paragraph(title,style='Title')
    doc.add_paragraph('目录',style='Subtitle')
    chapters=[]
    for i,lecture in enumerate(manifest['lectures'],1):
        folder=work/'lectures'/lecture['key']
        chapter=read(folder/'chapter.json')
        if chapter['source_key']!=lecture['key'] or not chapter['blocks']:
            raise ValueError(f'底稿来源或正文无效：{folder}')
        heading=chapter.get('title',lecture['title'])
        toc_link(doc,heading,f'Lecture_{i}')
        chapters.append((lecture,folder,chapter,heading))
    issues={}
    bookmark_id=10000
    for i,(lecture,folder,chapter,heading) in enumerate(chapters,1):
        p=doc.add_heading(heading,1)
        p.paragraph_format.page_break_before=True
        bookmark(p,f'Lecture_{i}',i)
        cues=read(folder/'cues.json')
        covered=set()
        definitions=chapter.get('issues',{})
        current={}
        selected=chapter.get('video')
        if selected is not None and selected not in lecture['videos']:
            raise ValueError(f'视频映射须先核实并记入 manifest：{selected}')
        videos=[selected] if selected else lecture['videos']
        source=Path(videos[0]).name if len(videos)==1 else Path(lecture['subtitle']).name+'（仅据字幕）'
        if len(videos)!=1:
            doc.add_paragraph('本讲仅据字幕整理。',style='Caption')
        for local,item in definitions.items():
            if not re.fullmatch(r'Q[1-9]\d*',local) or not item.get('original') or not item.get('evidence') or not item['cues']:
                raise ValueError(f'疑点缺少原词、依据或出处：{local}')
            gid=f'L{i:03}-{local}'
            records=[]
            for n in item['cues']:
                if not (1<=n<=len(cues)):
                    raise ValueError(f'{gid} 字幕索引 {n} 出界')
                c=cues[n-1]
                records.append(f"{c['start']} → {c['end']}　{c['text']}")
            current[local]=dict(**item, id=gid, source=source, records=records, anchors=[])
            issues[gid]=current[local]

        def render(p,text):
            for j,part in enumerate(TAG.split(text)):
                if j%2==0:
                    if '[[' in part or ']]' in part:
                        raise ValueError(f'疑点标记不完整：{part}')
                    p.add_run(part)
                    continue
                nonlocal bookmark_id
                item=current[part]
                bookmark_id+=1
                anchor=f"Term_{i}_{part}_{len(item['anchors'])+1}"
                item['anchors'].append(anchor)
                p._p.append(elem('bookmarkStart',name=anchor,id=bookmark_id))
                p.add_run(item.get('suggestion') or item['original'],'SRT Review Term')
                p._p.append(elem('bookmarkEnd',id=bookmark_id))
                p.add_run('〔'+item['id']+'〕','SRT Review ID')

        for b in chapter['blocks']:
            covered.update(ranges(b['src'],len(cues)))
            if 'p' in b:
                render(doc.add_paragraph(),b['p'])
            elif 'h' in b:
                render(doc.add_heading(level=2),b['h'])
            elif 'table' in b:
                table(doc,b['table'],render)
            elif 'image' in b:
                doc.add_picture(str(folder/b['image']),width=Cm(13))
                render(doc.add_paragraph(style='Caption'),b['caption'])
            else:
                raise ValueError(f'未知段类型 {list(b)}')
        for drop in chapter.get('omit',[]):
            if not drop.get('reason'):
                raise ValueError('删减须记录原因')
            covered.update(ranges(drop['src'],len(cues)))
        missing=set(range(1,len(cues)+1))-covered
        if missing:
            raise ValueError(f'{heading} 尚未交代的字幕序号：{sorted(missing)}')
        for item in current.values():
            if not item['anchors']:
                raise ValueError(f"正文缺少 {item['id']}")
    if issues:
        p=doc.add_heading('疑点校对表',1)
        p.paragraph_format.page_break_before=True
        bookmark(p,'SRT_Appendix',bookmark_id+1)
        p=doc.add_paragraph('红色表示待确认。可以直接修改正文，也可以按编号回复。每项附有对应视频或字幕文件和时间范围。')
        rows=[['编号','视频、时间与 SRT 原句','候选写法与依据']]
        for gid,item in issues.items():
            rows.append([gid,item['source']+'\n'+'\n'.join(item['records']),
                         (item.get('suggestion') or '保留原词，待核')+'\n'+item['evidence']])
        tab=table(doc,rows,lambda p,v:p.add_run(v))
        tab.autofit=False
        for col,width in zip(tab.columns,(2.5,8.4,5.4)):
            col.width=Cm(width)
            for cell in col.cells:
                cell.width=Cm(width)
    state=dict(title=title,chapters=[c[3] for c in chapters],pending=issues,history=[],confirmed=False)
    persist(doc,work,out,state)
    print(f'{len(chapters)} 讲，{len(issues)} 个待核事项。{out}')


def state_for(doc,work):
    uid=doc.core_properties.identifier
    names=doc.element.body.xpath('.//w:bookmarkStart[starts-with(@w:name,"SRTv_")]/@w:name')
    if len(names)==1:
        uid=names[0][5:]
    if not uid or not re.fullmatch('[a-f0-9]{32}',uid):
        raise ValueError('文档缺少校对版本标识，请核实工作目录和 Word 版本。')
    return read(work/'reviews'/(uid+'.json'))


def resolve(work,source,out,decisions_file,confirm):
    doc=Document(source)
    state=state_for(doc,work)
    decisions=read(decisions_file)
    pending=state['pending']
    if not set(decisions)<=set(pending):
        raise ValueError('反馈中含此版本不存在的编号')
    if confirm and set(pending)!=set(decisions):
        raise ValueError(f'尚未确认：{sorted(set(pending)-set(decisions))}')
    body=doc.element.body
    if body.xpath('.//w:ins | .//w:del | .//w:commentRangeStart') and confirm:
        raise ValueError('确认稿仍含修订或批注，请先依照用户反馈处理。')
    for gid,decision in decisions.items():
        item=pending[gid]
        if decision!={'keep':True} and not (set(decision)=={'text'} and isinstance(decision['text'],str)):
            raise ValueError(f'{gid} 应给出 keep 或经确认的 text')
        marker='〔'+gid+'〕'
        term_style=doc.styles['SRT Review Term'].style_id
        marker_nodes=[n for n in body.xpath('.//w:t') if marker in (n.text or '')]
        for nth,anchor in enumerate(item['anchors']):
            starts=body.xpath(f'.//w:bookmarkStart[@w:name="{anchor}"]')
            if not starts and len(marker_nodes)==len(item['anchors']):
                # WPS deletes the enclosing bookmark when a selected word is replaced.
                # Locate the exact visible ID and the adjacent styled runs, never search/replace prose.
                mark_run=marker_nodes[nth].getparent()
                first=mark_run
                r=mark_run.getprevious()
                while r is not None and r.tag==qn('w:r') and r.xpath(f'./w:rPr/w:rStyle[@w:val="{term_style}"]'):
                    first=r
                    r=r.getprevious()
                if first is mark_run and 'text' in decision:
                    raise ValueError(f'{gid} 缺少可安全替换的文字范围，先在 Word 该编号处改字，再用 keep')
                ids=body.xpath('.//w:bookmarkStart/@w:id')
                tag_id=max([int(v) for v in ids]+[0])+1
                start=elem('bookmarkStart',name=anchor,id=tag_id)
                first.addprevious(start)
                mark_run.addprevious(elem('bookmarkEnd',id=tag_id))
                starts=[start]
            if len(starts)!=1:
                raise ValueError(f'{gid} 书签及编号无法唯一定位，请在最新文稿中核对标记。')
            start=starts[0]
            parent=start.getparent()
            end=parent.xpath(f'./w:bookmarkEnd[@w:id="{start.get(qn("w:id"))}"]')
            if len(end)!=1:
                raise ValueError(f'{gid} 的词语跨段或书签不完整，需核对最新文稿。')
            span=list(parent)[parent.index(start)+1:parent.index(end[0])]
            if 'text' in decision:
                for e in span:
                    parent.remove(e)
                r=elem('r')
                t=elem('t')
                t.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
                t.text=decision['text']
                r.append(t)
                start.addnext(r)
            else:
                for e in span:
                    for st in e.xpath(f'.//w:rStyle[@w:val="{term_style}"] | .//w:color[@w:val="B71C1C"]'):
                        st.getparent().remove(st)
            parent.remove(start)
            parent.remove(end[0])
        marker='〔'+gid+'〕'
        # Remove only our marker, preserving any other text in the same Word run.
        for node in body.xpath('.//w:t'):
            if marker in (node.text or ''):
                node.text=node.text.replace(marker,'')
        appendix=body.xpath('.//w:bookmarkStart[@w:name="SRT_Appendix"]')
        if len(appendix)!=1:
            raise ValueError('校对表定位书签被修改')
        after=appendix[0].getparent().getnext()
        while after is not None and after.tag!=qn('w:tbl'):
            after=after.getnext()
        if after is None:
            raise ValueError('无法定位疑点表')
        for row in after.xpath('./w:tr'):
            cells=row.xpath('./w:tc')
            if cells and ''.join(cells[0].xpath('.//w:t/text()'))==gid:
                after.remove(row)
        state['history'].append(dict(id=gid,decision=decision,source_version=doc.core_properties.identifier))
        del pending[gid]
    if not pending:
        for mark in body.xpath('.//w:bookmarkStart[@w:name="SRT_Appendix"]'):
            heading=mark.getparent()
            info=heading.getnext()
            tab=info.getnext() if info is not None else None
            if tab is None or tab.tag!=qn('w:tbl'):
                raise ValueError('校对表结构已改变，请核对后单独移除校对附录。')
            for e in (heading,info,tab):
                body.remove(e)
    if confirm:
        titles=[]
        for i in range(1,len(state['chapters'])+1):
            marks=body.xpath(f'.//w:bookmarkStart[@w:name="Lecture_{i}"]')
            links=body.xpath(f'.//w:hyperlink[@w:anchor="Lecture_{i}"]')
            if not links:
                # WPS saves internal hyperlinks as complex fields with a visible result.
                fields=body.xpath('.//w:instrText')
                links=[f.getparent().getparent() for f in fields
                       if 'HYPERLINK' in (f.text or '') and f'"Lecture_{i}"' in f.text]
            if len(marks)!=1 or len(links)!=1:
                raise ValueError(f'第 {i} 讲的标题或目录锚点需核实')
            title=''.join(marks[0].getparent().xpath('.//w:t/text()')).strip()
            if not title:
                raise ValueError(f'第 {i} 讲标题为空')
            nodes=links[0].xpath('.//w:t')
            if not nodes:
                raise ValueError(f'第 {i} 讲目录文字为空')
            nodes[0].text=title
            for node in nodes[1:]:
                node.text=''
            titles.append(title)
        state['chapters']=titles
    state['confirmed']=confirm
    persist(doc,work,out,state)
    print(f'剩余 {len(pending)} 项。{out}')


if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__)
    subs=p.add_subparsers(dest='command',required=True)
    b=subs.add_parser('build')
    b.add_argument('work',type=Path)
    b.add_argument('out',type=Path)
    b.add_argument('--title',required=True)
    r=subs.add_parser('resolve')
    for field in ('work','source','out','decisions'):
        r.add_argument(field,type=Path)
    r.add_argument('--confirm',action='store_true')
    a=p.parse_args()
    if a.command=='build':
        build(a.work,a.out,a.title)
    else:
        resolve(a.work,a.source,a.out,a.decisions,a.confirm)


