"""Chinese typography shared by the translation editions, separate from canIPA."""
from base64 import b64encode
from copy import deepcopy
from functools import lru_cache
from hashlib import sha256
from io import BytesIO
from itertools import groupby
from pathlib import Path
import re
from uuid import UUID
from zipfile import ZipFile, ZIP_DEFLATED

from docx.oxml.ns import qn
from fontTools.ttLib import TTFont
from lxml import etree as ET

FAMILY='寒蝉半圆体'
POSTSCRIPT='ChillRoundM'
PATH=Path(__file__).parent/'fonts'/'ChillRoundM-1.805'/'ChillRoundM.otf'
DIGEST='2c8da065414e3cab951744f15c25b17a9ab4ae93e48def22004bc917550d1219'
EAST=re.compile(r'[\u2e80-\u303f\u31c0-\u31ef\u3400-\u9fff\uf900-\ufaff'
                r'\ufe10-\ufe1f\ufe30-\ufe4f\uff01-\uff60\U00020000-\U000323af]')
PUNCT='‘’“”—…'
LATIN_FALLBACK={'Microsoft YaHei','SimSun'}
TEXT_PARTS=re.compile(r'word/(?:document|header\d+|footer\d+|footnotes|endnotes)\.xml')
KEY=UUID('B35FEEB2-1B5E-4E70-9C2F-02FA7D9568AC')
XMLSPACE='{http://www.w3.org/XML/1998/namespace}space'


@lru_cache(None)
def font_bytes():
    data=PATH.read_bytes()
    if sha256(data).hexdigest()!=DIGEST:
        raise ValueError(f'Expected ChillRoundM v1.805 at {PATH}')
    return data


@lru_cache(None)
def font():
    face=TTFont(BytesIO(font_bytes()))
    assert face['name'].getDebugName(6)==POSTSCRIPT
    assert face['name'].getName(1,3,1,2052).toUnicode()==FAMILY
    assert face['name'].getDebugName(5).startswith('Version 1.805;')
    assert face['OS/2'].fsType==0
    return face


def coverage(text):
    chars=set(EAST.findall(text))
    missing=sorted(c for c in chars if ord(c) not in font().getBestCmap())
    if missing:
        raise ValueError('Missing in ChillRoundM v1.805: '+''.join(missing))
    return len(chars)


@lru_cache(None)
def webfont():
    return b64encode(font_bytes()).decode('ascii')


def _face(node):
    for attr in list(node.attrib):
        if 'theme' in attr.lower() or attr==qn('w:hint'):
            del node.attrib[attr]
    for name in ('ascii','hAnsi','eastAsia','cs'):
        node.set(qn('w:'+name),FAMILY)


def _format_runs(root):
    # Do not apply a Chinese face to an entire mixed-language run. Keep the
    # original Latin styling, every tab, and all phonetic runs intact.
    for run in list(root.iter(qn('w:r'))):
        props=run.find(qn('w:rPr'))
        names=props.find(qn('w:rFonts')) if props is not None else None
        if names is None:
            continue
        old=names.get(qn('w:ascii'))
        if old==FAMILY:
            continue
        punctuation=old in LATIN_FALLBACK
        def chinese(char):
            return bool(EAST.fullmatch(char)) or (punctuation and char in PUNCT)
        if not any(chinese(c) for t in run.iter(qn('w:t')) for c in (t.text or '')):
            continue
        # Only the affected text and tab runs are split. No duplication of
        # drawings, field instructions, bookmarks or relationship targets.
        segments=[]
        for child in run:
            if child is props:
                continue
            if child.tag!=qn('w:t'):
                segments.append((False,deepcopy(child)))
                continue
            for use,letters in groupby(child.text or '',chinese):
                new=deepcopy(child)
                new.text=''.join(letters)
                if new.text.strip()!=new.text:
                    new.set(XMLSPACE,'preserve')
                segments.append((use,new))
        for use,parts in groupby(segments,lambda pair:pair[0]):
            other=ET.Element(run.tag,attrib=run.attrib)
            style=deepcopy(props)
            faces=style.find(qn('w:rFonts'))
            if use:
                _face(faces)
            elif punctuation:
                faces.set(qn('w:eastAsia'),FAMILY)
            other.append(style)
            other.extend(part for _,part in parts)
            run.addprevious(other)
        run.getparent().remove(run)


def _xml(node):
    return ET.tostring(node,encoding='UTF-8',xml_declaration=True,standalone=True)


def _obfuscate(data):
    out=bytearray(data)
    mask=KEY.bytes[::-1]
    for i in range(32):
        out[i]^=mask[i%16]
    return bytes(out)


def _embed(files):
    table=ET.fromstring(files['word/fontTable.xml'])
    rels=ET.fromstring(files['word/_rels/fontTable.xml.rels'])
    existing=[e for e in table if e.get(qn('w:name'))==FAMILY]
    if existing:
        assert _obfuscate(files['word/fonts/chillround.odttf'])==font_bytes()
        return
    entry=ET.SubElement(table,qn('w:font'),{qn('w:name'):FAMILY})
    for name,value in [('altName',POSTSCRIPT),('charset','86'),('family','swiss'),('pitch','variable')]:
        ET.SubElement(entry,qn('w:'+name),{qn('w:val'):value})
    assert all(r.get('Id')!='rIdChillRound' for r in rels)
    ET.SubElement(entry,qn('w:embedRegular'),{
        qn('r:id'):'rIdChillRound',qn('w:fontKey'):'{'+str(KEY).upper()+'}',qn('w:subsetted'):'false'})
    ET.SubElement(rels,rels[0].tag,Id='rIdChillRound',Type=rels[0].get('Type'),
                  Target='fonts/chillround.odttf')
    files['word/fonts/chillround.odttf']=_obfuscate(font_bytes())
    files['word/fontTable.xml']=_xml(table)
    files['word/_rels/fontTable.xml.rels']=_xml(rels)


def apply_docx(source,target):
    """Format a translated book after the normal SimonCani embedding step."""
    with ZipFile(source) as z:
        files={n:z.read(n) for n in z.namelist()}
    for part in files:
        if TEXT_PARTS.fullmatch(part):
            root=ET.fromstring(files[part])
            _format_runs(root)
            files[part]=_xml(root)
        elif part in ('word/styles.xml','word/stylesWithEffects.xml'):
            styles=ET.fromstring(files[part])
            for names in styles.iter(qn('w:rFonts')):
                names.attrib.pop(qn('w:eastAsiaTheme'),None)
                names.set(qn('w:eastAsia'),FAMILY)
            files[part]=_xml(styles)
    _embed(files)
    temp=target.with_suffix('.chill.tmp')
    with ZipFile(temp,'w',ZIP_DEFLATED) as z:
        for part,data in files.items():
            z.writestr(part,data)
    check_docx(temp,source)
    temp.replace(target)


def check_docx(path,original=None):
    def sequence(root):
        # Ignore run boundaries but keep the positions of structural elements.
        return [(p.tag,''.join(t.text or '' if t.tag==qn('w:t') else '\t'
                          for t in p.iter() if t.tag in (qn('w:t'),qn('w:tab'))))
                for p in root.iter(qn('w:p'))]
    with ZipFile(path) as z:
        assert z.testzip() is None
        assert _obfuscate(z.read('word/fonts/chillround.odttf'))==font_bytes()
        count=0
        for name in z.namelist():
            if not TEXT_PARTS.fullmatch(name):
                continue
            root=ET.fromstring(z.read(name))
            for t in root.iter(qn('w:t')):
                hits=EAST.findall(t.text or '')
                if hits:
                    r=t.getparent()
                    names=r.find('.//'+qn('w:rFonts'))
                    assert names is not None and all(names.get(qn('w:'+k))==FAMILY
                        for k in ('ascii','hAnsi','eastAsia','cs')),(name,t.text)
                    count+=len(hits)
            coverage(''.join(t.text or '' for t in root.iter(qn('w:t'))))
            if original:
                with ZipFile(original) as old:
                    prior=ET.fromstring(old.read(name))
                    assert sequence(root)==sequence(prior),(path,name)
                    for tag in ('w:bookmarkStart','w:bookmarkEnd','a:blip','w:hyperlink'):
                        assert [n.attrib for n in root.iter(qn(tag))]==[n.attrib for n in prior.iter(qn(tag))]
        if original:
            with ZipFile(original) as old:
                for name in old.namelist():
                    if name.startswith(('word/media/','word/fonts/')):
                        assert old.read(name)==z.read(name)
        assert count
        return count
