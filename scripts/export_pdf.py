"""Export the human-reviewed Word file through a private Word/WPS instance and verify it."""
import argparse
import os
import re
import tempfile
from pathlib import Path

import fitz
from docx import Document
from win32com.client import DispatchEx
from manuscript import state_for


def convert(source, target, chapters):
    for name in ('Kwps.Application','Word.Application'):
        try:
            app=DispatchEx(name)
            break
        except Exception:
            continue
    else:
        raise RuntimeError('未找到可用的 WPS 或 Microsoft Word COM 实例。')
    doc=None
    try:
        app.Visible=False
        app.DisplayAlerts=0
        doc=app.Documents.Open(str(source.resolve()),False,True)
        doc.Repaginate()
        positions=[]
        for i in range(1,len(chapters)+1):
            mark=doc.Bookmarks.Item(f'Lecture_{i}').Range
            positions.append(int(mark.Information(3)))
        doc.ExportAsFixedFormat(str(target),17)
        return positions
    finally:
        try:
            if doc is not None:
                doc.Close(False)
        finally:
            app.Quit()


def normalized(text):
    return re.sub(r'\s+','',text)


def export(work,source,target,preview,proof=None):
    manuscript=Document(source)
    state=state_for(manuscript,work)
    if not preview and (not state['confirmed'] or state['pending']):
        raise ValueError('正式 PDF 需要人工确认版本；检查校对稿可使用 --preview。')
    if target.suffix.lower()!='.pdf' or target.exists():
        raise ValueError('请选择尚不存在的 .pdf 输出路径')
    target.parent.mkdir(parents=True,exist_ok=True)
    with tempfile.TemporaryDirectory(dir=target.parent) as td:
        native=Path(td)/'native.pdf'
        chapters=state['chapters']
        pages=convert(source,native,chapters)
        result=Path(td)/'verified.pdf'
        with fitz.open(native) as pdf:
            if any(not 1<=p<=len(pdf) for p in pages):
                raise ValueError('Word 页码与生成的 PDF 不符')
            outlines=[[1,title,page] for title,page in zip(chapters,pages)]
            pdf.set_toc(outlines)
            # A visible TOC can span multiple pages. Replace only links within the matched entries.
            used=set()
            for title,page in zip(chapters,pages):
                found=False
                for j in range(pages[0]-1):
                    tocpage=pdf[j]
                    for rect in tocpage.search_for(title):
                        key=(j,tuple(rect))
                        if key in used:
                            continue
                        used.add(key)
                        for link in tocpage.get_links():
                            if link['from'].intersects(rect):
                                tocpage.delete_link(link)
                        tocpage.insert_link({'kind':fitz.LINK_GOTO,'from':rect,'page':page-1,'to':fitz.Point(0,0)})
                        found=True
                        break
                    if found:
                        break
                if not found:
                    raise ValueError(f'目录缺少可定位的条目：{title}')
            pdf.save(result,garbage=3,deflate=True)
        with fitz.open(result) as pdf:
            if pdf.get_toc()!=outlines:
                raise ValueError('PDF 书签与讲次不一致')
            destinations=[lnk.get('page') for j in range(pages[0]-1) for lnk in pdf[j].get_links() if lnk.get('kind')==fitz.LINK_GOTO]
            if any(p-1 not in destinations for p in pages):
                raise ValueError('PDF 目录目标不完整')
            content=''
            for page in pdf:
                # Exclude running header/footer when comparing paragraphs across a page break.
                content+=page.get_text(clip=fitz.Rect(0,28,page.rect.width,page.rect.height-38))
            content=normalized(content)
            if '\ufffd' in content:
                raise ValueError('PDF 包含无法解码的文字')
            for para in manuscript.element.body.xpath('.//w:p'):
                text=normalized(''.join(para.xpath('.//w:t/text()')))
                if not text or text in content:
                    continue
                # Table rows may interleave paragraphs across columns in PDF text order.
                parts=[text[i:i+10] for i in range(0,len(text),10)]
                if not all(part in content for part in parts):
                    raise ValueError(f'请核对 PDF 中的文字：{text[:65]}')
            if proof:
                proof.mkdir(parents=True,exist_ok=True)
                for i,page in enumerate(pdf,1):
                    page.get_pixmap(matrix=fitz.Matrix(1.4,1.4),alpha=False).save(proof/f'page-{i:04}.png')
            print(f'{len(pdf)} 页，{len(chapters)} 个讲次跳转已核对。')
        # On this Windows workflow rename fails safely if another writer created the destination.
        os.rename(result,target)
    print(target)


if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    for field in ('work','source','target'):
        parser.add_argument(field,type=Path)
    parser.add_argument('--preview',action='store_true',help='生成带红词的预览 PDF，不更改确认状态')
    parser.add_argument('--proof',type=Path,help='输出逐页 PNG 以供版面检查')
    args=parser.parse_args()
    export(args.work,args.source,args.target,args.preview,args.proof)


