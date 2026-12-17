"""Named Word styles and the small set of field primitives used by the compositor."""
from __future__ import annotations

import re
from copy import deepcopy

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as ALIGN, WD_TAB_ALIGNMENT as TAB, WD_TAB_LEADER
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from docx.text.paragraph import Paragraph

from .ooxml import NS, W, SPACE, x, prop, remove, local, val

LATIN="Times New Roman"
SONG="宋体"
HEI="黑体"
KAI="楷体"
TEXT_W=Mm(160)
TWIPS=round(TEXT_W.twips)
BLACK=RGBColor(0,0,0)
CENTER=ALIGN.CENTER
LEFT=ALIGN.LEFT
JUSTIFY=ALIGN.JUSTIFY
RIGHT=ALIGN.RIGHT


def fonts(rpr,east=SONG,west=LATIN):
    node=rpr.find(W+"rFonts")
    if node is None:
        node=x("w:rFonts")
        rpr.insert(0,node)
    node.attrib.clear()
    for k,f in (("ascii",west),("hAnsi",west),("eastAsia",east),("cs",west)):
        node.set(W+k,f)


def font(obj,size=12,east=SONG,bold=False,west=LATIN):
    f=obj.font
    f.name=west
    f.size=Pt(size)
    f.bold=bold
    f.italic=False
    f.color.rgb=BLACK
    fonts(obj._element.get_or_add_rPr(),east,west)
    return obj


def style_def(doc,name,size,east=SONG,align=LEFT,line=1.2,before=0,after=0,indent=0,
              bold=False,keep=False,outline=None,west=LATIN):
    styles=doc.styles
    st=styles[name] if name in styles else styles.add_style(name,WD_STYLE_TYPE.PARAGRAPH)
    if name!="Normal":
        st.base_style=styles["Normal"]
    font(st,size,east,bold,west)
    st.next_paragraph_style=styles["Normal"]
    fmt=st.paragraph_format
    fmt.alignment=align
    fmt.line_spacing=float(line)
    fmt.space_before=Pt(before)
    fmt.space_after=Pt(after)
    fmt.first_line_indent=Pt(indent)
    fmt.left_indent=Pt(0)
    fmt.right_indent=Pt(0)
    fmt.keep_with_next=keep
    fmt.keep_together=keep
    fmt.widow_control=True
    fmt.page_break_before=False
    pp=st.element.get_or_add_pPr()
    if outline is not None:
        old=pp.find(W+"outlineLvl")
        if old is not None:
            pp.remove(old)
        prop(pp,"w:outlineLvl",val=outline)
    return st


def baseline():
    doc=Document()
    styles=doc.styles
    settings=doc.settings.element
    doc.settings.odd_and_even_pages_header_footer=True
    for i in ("updateFields","trackRevisions","attachedTemplate","doNotAutoCompressPictures"):
        for n in settings.findall("w:"+i,NS):
            remove(n)
    # Prevent Word from resampling original figures during SaveAs.
    pic=x("w:doNotAutoCompressPictures")
    ahead=next((c for c in settings if local(c) in ("shapeDefaults","decimalSymbol","listSeparator","docId","defaultImageDpi")),None)
    if ahead is None:
        settings.append(pic)
    else:
        ahead.addprevious(pic)
    for n in settings.findall(".//w:compatSetting",NS):
        if n.get(W+"name")=="compatibilityMode":
            n.set(W+"val","15")
    for n in settings.findall(".//{*}defaultImageDpi"):
        for k in n.attrib:
            if k.endswith("}val"):
                n.set(k,"0")
    style_def(doc,"Normal",12,align=JUSTIFY,indent=24)
    style_def(doc,"CRText",12,align=JUSTIFY,indent=24)
    style_def(doc,"CRAbs",12,align=JUSTIFY,indent=24,line=1.5)
    style_def(doc,"CRKeys",12,align=LEFT,before=18,line=1.5)
    style_def(doc,"CRAbsHead",18,HEI,CENTER,before=10,after=20,keep=True,outline=0)
    style_def(doc,"CREnHead",18,HEI,CENTER,before=10,after=20,bold=True,keep=True,outline=0)
    style_def(doc,"CRTocHead",18,SONG,CENTER,before=10,after=20,bold=True,keep=True,outline=0)
    style_def(doc,"CRSection",16,HEI,CENTER,before=16,after=16,keep=True,outline=0)
    for i in range(1,10):
        style_def(doc,"Heading "+str(i),16 if i==1 else 14 if i==2 else 12,HEI,
                  CENTER if i==1 else LEFT,before=16 if i==1 else 7,after=16 if i==1 else 7,keep=True,outline=i-1)
    for i in range(1,4):
        st=style_def(doc,"toc "+str(i),12,SONG,LEFT,line=1.2)
        fmt=st.paragraph_format
        fmt.left_indent=Pt((i-1)*22)
        fmt.tab_stops.clear_all()
        fmt.tab_stops.add_tab_stop(Mm(159.5), TAB.RIGHT, WD_TAB_LEADER.DOTS)
    style_def(doc,"CRFigure",10.5,HEI,CENTER,before=5.25,after=5.25)
    style_def(doc,"CRTable",10.5,HEI,CENTER,before=5.25,after=5.25,keep=True)
    style_def(doc,"CRContinue",10.5,HEI,CENTER,before=0,after=5.25,keep=True)
    style_def(doc,"CRPicture",10.5,SONG,CENTER,line=1,before=5,keep=True)
    style_def(doc,"CRCell",10.5,SONG,CENTER,line=1.05)
    style_def(doc,"CRNote",10.5,SONG,LEFT,before=3,after=4)
    style_def(doc,"CRMath",10.5,SONG,LEFT,line=1.2,before=6,after=6)
    st=style_def(doc,"CRBib",12,SONG,LEFT,indent=-27,after=2)
    st.paragraph_format.left_indent=Pt(27)
    st.paragraph_format.tab_stops.add_tab_stop(Pt(27))
    style_def(doc,"CRRunning",10.5,SONG,CENTER,line=1)
    style_def(doc,"CRBlank",1,SONG,CENTER,line=1)
    style_def(doc,"CRFront",12,SONG,LEFT,line=1.2)
    style_def(doc,"CRFrontCenter",12,SONG,CENTER,line=1.2)
    style_def(doc,"CRSpine",14,SONG,CENTER,line=1)
    style_def(doc,"CRInfo",14,SONG,LEFT,line=1.5)
    title=style_def(doc,"CRSignHead",22,HEI,CENTER,line=1.2,before=25,after=38,bold=True)
    title.element.get_or_add_rPr().insert_element_before(x("w:w",val="95"),"w:sz")
    style_def(doc,"CRDeclaration",16,SONG,JUSTIFY,line=1.5,indent=32)
    # The institute's blank authorization form uses 14 pt, condensed by 0.9 pt.
    form=style_def(doc,"CRSign",14,SONG,LEFT,line=1.5,indent=28)
    form.element.get_or_add_rPr().insert_element_before(x("w:spacing",val="-18"),"w:sz")
    style_def(doc,"Footnote Text",10,SONG,LEFT,line=1.1)
    for k in ("Hyperlink","FollowedHyperlink","Footnote Reference","CRSup"):
        st=styles[k] if k in styles else styles.add_style(k,WD_STYLE_TYPE.CHARACTER)
        st.font.color.rgb=BLACK
        st.font.underline=False
        if k in ("Footnote Reference","CRSup"):
            st.font.superscript=True
    # Clear the starter template's example identity.
    cp=doc.core_properties
    cp.author=cp.last_modified_by=cp.keywords=cp.comments=cp.subject=cp.title=cp.category=""
    return doc


def append_run(p,content,size=None,east=SONG,bold=None,west=LATIN,super_=False):
    r=p.add_run(str(content))
    if size:
        font(r,size,east,bool(bold),west)
    if bold is not None:
        r.bold=bold
    if super_:
        r.style="CRSup"
        r.font.superscript=True
    return r


def field_run(p,kind,sup=False):
    run=append_run(p,"",super_=sup)
    prop(run._r,"w:fldChar",fldCharType=kind)
    return run


def field(p,code,cached,sup=False):
    field_run(p,"begin",sup)
    r=append_run(p,"",super_=sup)
    el=prop(r._r,"w:instrText")
    el.set(SPACE,"preserve")
    el.text=" "+code.strip()+" "
    field_run(p,"separate",sup)
    result=append_run(p,cached,super_=sup)
    field_run(p,"end",sup)
    return result


def locus(p,name,num,begin=True,at_start=False):
    node=x("w:bookmarkStart",id=num,name=name) if begin else x("w:bookmarkEnd",id=num)
    if at_start:
        pos=1 if p._p.find(W+"pPr") is not None else 0
        p._p.insert(pos,node)
    else:
        p._p.append(node)
    return node


def linked_number(p,target,sup=False):
    return field(p,"REF "+target.mark+r" \h \* MERGEFORMAT",target.new,sup)


def minimal(p):
    p.style="CRBlank"
    p.paragraph_format.line_spacing=Pt(1)
    p.paragraph_format.widow_control=False
    return p


def section(doc,first,mode,heading,degree,restart=False):
    if first:
        sec=doc.sections[0]
    else:
        sec=doc.add_section(WD_SECTION.NEW_PAGE)
        minimal(doc.paragraphs[-1])
    sec.page_width=Mm(210)
    sec.page_height=Mm(297)
    sec.left_margin=sec.top_margin=sec.right_margin=sec.bottom_margin=Mm(25)
    sec.header_distance=sec.footer_distance=Mm(18)
    sec.gutter=Mm(0)
    sec.different_first_page_header_footer=False
    sp=sec._sectPr
    for n in list(sp):
        if local(n) in ("docGrid","pgNumType","titlePg","vAlign"):
            remove(n)
    if mode:
        pg=x("w:pgNumType",fmt="upperRoman" if mode=="front" else "decimal")
        if restart:
            pg.set(W+"start","1")
        sp.insert_element_before(pg,"w:cols","w:formProt","w:vAlign","w:titlePg","w:docGrid")
    if mode or (not mode and not first):
        for el,txt in ((sec.header,heading),(sec.even_page_header,"长江科学院"+degree+"学位论文"),
                       (sec.footer,None),(sec.even_page_footer,None)):
            el.is_linked_to_previous=False
            p=el.paragraphs[0]
            p.style="CRRunning"
            if mode:
                if txt is not None:
                    p.add_run(txt)
                    pp=p._p.get_or_add_pPr()
                    border=x("w:pBdr")
                    prop(border,"w:bottom",val="single",sz=5,space=3,color="000000")
                    pp.insert_element_before(border,"w:spacing","w:ind","w:jc","w:rPr")
                else:
                    field(p,"PAGE","I" if mode=="front" else "1")
    return sec


def table_grid(doc,rows,widths,align=WD_TABLE_ALIGNMENT.CENTER):
    tbl=doc.add_table(rows=rows,cols=len(widths))
    tbl.alignment=align
    tbl.autofit=False
    for col,w in zip(tbl.columns,widths):
        col.width=Mm(w)
        for c in col.cells:
            c.width=Mm(w)
            c.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            c.paragraphs[0].style="CRFront"
    return tbl


def small_borders(tbl,top=0,bot=0,side=0):
    pr=tbl._tbl.tblPr
    border=x("w:tblBorders")
    for tag,width in (("top",top),("left",side),("bottom",bot),("right",side),("insideH",0),("insideV",0)):
        prop(border,"w:"+tag,val="single" if width else "nil",color="000000",sz=width)
    pr.insert_element_before(border,"w:tblLayout","w:tblCellMar","w:tblLook")


def set_bottom(cell,width=5,color="222222"):
    prop(prop(cell._tc.get_or_add_tcPr(),"w:tcBorders"),"w:bottom",val="single",sz=width,color=color)


def front_line(doc,txt,*,size=14,east=SONG,align=CENTER,line=1.2,before=0,after=0,bold=False,west=LATIN):
    p=doc.add_paragraph(style="CRFrontCenter" if align==CENTER else "CRFront")
    p.alignment=align
    p.paragraph_format.line_spacing=float(line)
    p.paragraph_format.space_before=Pt(before)
    p.paragraph_format.space_after=Pt(after)
    append_run(p,txt,size,east,bold,west)
    return p
