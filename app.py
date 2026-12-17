import argparse
import csv
import html
import io
import json
import math
import os
import re
import secrets
import shutil
import signal
import subprocess
import sys
import tempfile
import threading
import warnings
import zipfile
import hmac
from contextlib import closing, suppress
from html.parser import HTMLParser
from pathlib import Path, PurePosixPath
from types import SimpleNamespace

VERSION = '1.0.0'
MAX_PAGES = 200
MAX_PIXELS = 40_000_000
MAX_RENDER_PIXELS = 240_000_000
MAX_TEXT = 1_000_000
MAX_FILES = 20
MAX_ZIP_MEMBERS = 5_000
IMAGE_FORMATS = ('png','jpg','webp','gif','bmp','tiff','ico','avif','ppm')
TEXT_FORMATS = ('txt','md','html','docx','pptx','csv','tsv')
OFFICE_FORMATS = ('docx','doc','odt','rtf','xlsx','xls','ods','pptx','ppt','odp')
MIME = {
    'pdf':'application/pdf',
    'txt':'text/plain; charset=utf-8',
    'md':'text/markdown; charset=utf-8',
    'html':'text/html; charset=utf-8',
    'docx':'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    'zip':'application/zip',
    'json':'application/json'
}
OPERATIONS = {
    'merge':'pdf', 'split':'zip', 'extract-pages':'pdf', 'rotate':'pdf',
    'compress':'pdf', 'watermark':'pdf', 'protect':'pdf', 'unlock':'pdf',
    'extract-images':'zip', 'info':'json'
}


class PdfProblem(Exception):
    pass


def extension(value):
    ext = value.strip().lower().lstrip('.')
    return {'jpeg':'jpg','jpe':'jpg','tif':'tiff','markdown':'md','htm':'html'}.get(ext,ext)


def program(name):
    return shutil.which(os.getenv('FILEAPI_'+name.upper()) or name)


def config(keys=None):
    conf=SimpleNamespace()
    bounds=(
        ('upload_bytes','FILEAPI_UPLOAD_MB',50,1,1024,1048576),
        ('output_bytes','FILEAPI_OUTPUT_MB',100,1,2048,1048576),
        ('expanded_bytes','FILEAPI_EXPANDED_MB',200,1,4096,1048576),
        ('timeout','FILEAPI_TIMEOUT_SECONDS',120,5,3600,1),
        ('memory_mb','FILEAPI_MEMORY_MB',4096 if os.getenv('FILEAPI_ENABLE_OFFICE')=='1' else 2048,256,16384,1),
        ('workers','FILEAPI_WORKERS',2,1,16,1)
    )
    for field,var,default,lo,hi,multiplier in bounds:
        n=int(os.getenv(var,str(default)))
        if not lo<=n<=hi:
            raise ValueError(f'{var} must be between {lo} and {hi}.')
        setattr(conf,field,n*multiplier)
    folder=os.getenv('FILEAPI_DATA')
    conf.data=Path(folder).resolve() if folder else None
    if conf.data:
        conf.data.mkdir(parents=True,exist_ok=True,mode=0o700)
    entries=keys if keys is not None else os.getenv('FILEAPI_KEYS','').split(',')
    conf.keys=list(dict.fromkeys(k.strip() for k in entries if k.strip()))
    if any(len(k)<24 for k in conf.keys):
        raise ValueError('API keys must contain at least 24 characters.')
    return conf


def conversion_catalog():
    from PIL import Image
    Image.init()
    readable={extension(ext) for ext,name in Image.registered_extensions().items() if name in Image.OPEN}
    writable={extension(ext) for ext,name in Image.registered_extensions().items() if name in Image.SAVE}
    available={}
    for src in IMAGE_FORMATS:
        if src in readable:
            available[src,'pdf']=('pdf','Images, including multiple frames when present, on PDF pages.')
    for src in TEXT_FORMATS:
        available[src,'pdf']=('pdf','Text reconstruction, not a layout-preserving conversion.')
    if os.getenv('FILEAPI_ENABLE_OFFICE')=='1' and (program('soffice') or program('libreoffice')):
        for src in OFFICE_FORMATS:
            available[src,'pdf']=('pdf','Rendered with LibreOffice; fonts and pagination may differ.')
    if os.getenv('FILEAPI_ENABLE_SVG')=='1' and program('inkscape'):
        available['svg','pdf']=('pdf','Static, self-contained SVG rendered by Inkscape.')
    for dst in ('txt','md','html','docx'):
        available['pdf',dst]=(dst,'Embedded text only; scanned pages need OCR.')
    for dst in ('png','jpg','webp'):
        if dst in writable:
            available['pdf',dst]=('zip','One rendered image per PDF page, packaged in a ZIP.')
    return available


def read_pdf(path,password=''):
    from pypdf import PdfReader
    with path.open('rb') as fp:
        if b'%PDF-' not in fp.read(1024):
            raise PdfProblem('File does not contain a PDF header.')
    reader=PdfReader(path,strict=False)
    if reader.is_encrypted:
        if not password:
            raise PdfProblem('This PDF needs a password.')
        if not reader.decrypt(password):
            raise PdfProblem('Incorrect PDF password.')
    if not 1<=len(reader.pages)<=MAX_PAGES:
        raise PdfProblem(f'PDF must contain 1 to {MAX_PAGES} pages.')
    return reader


def choose_pages(spec,count):
    if not spec or spec.strip().lower() in ('all','*'):
        return list(range(count))
    if len(spec)>4096:
        raise PdfProblem('Page selection is too long.')
    chosen=[]
    used=set()
    for part in spec.split(','):
        match=re.fullmatch(r'\s*([0-9]+)\s*(?:-\s*([0-9]+)\s*)?',part)
        if not match:
            raise PdfProblem('Use page numbers or ranges, for example 1,3-5.')
        a=int(match.group(1))
        b=int(match.group(2) or a)
        if not 1<=a<=b<=count:
            raise PdfProblem(f'Page selection must be between 1 and {count}.')
        for n in range(a-1,b):
            if n in used:
                raise PdfProblem('Page selection contains a duplicate page.')
            used.add(n)
            chosen.append(n)
    return chosen


def pdf_writer(reader=None):
    from pypdf import PdfWriter
    return PdfWriter(clone_from=reader) if reader is not None else PdfWriter()


def save_pdf(writer,path):
    if not len(writer.pages):
        raise PdfProblem('No pages to save.')
    with path.open('wb') as fp:
        writer.write(fp)


def zip_member_check(path,max_size):
    # Office Open XML files are ZIP containers. Never unpack uploaded paths.
    with zipfile.ZipFile(path) as package:
        members=package.infolist()
        if len(members)>MAX_ZIP_MEMBERS:
            raise PdfProblem('Document contains too many archive entries.')
        expanded=0
        seen=set()
        for info in members:
            raw=info.filename
            parts=PurePosixPath(raw).parts
            if not raw or raw.startswith('/') or '\\' in raw or ':' in raw or '..' in parts or '\x00' in raw:
                raise PdfProblem('Unsafe document package path.')
            if raw in seen or info.flag_bits&1 or (info.external_attr>>16)&0o170000 not in (0,0o100000,0o040000):
                raise PdfProblem('Unsupported document package entry.')
            seen.add(raw)
            expanded+=info.file_size
            if expanded>max_size:
                raise PdfProblem('Expanded document exceeds the configured size limit.')


class HtmlText(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts=[]
        self.hidden=0

    def handle_starttag(self,tag,attrs):
        if tag in ('head','script','style'):
            self.hidden+=1
        elif not self.hidden and tag in ('br','p','div','li','tr','h1','h2','h3','h4','h5','h6'):
            self.parts.append('\n')

    def handle_endtag(self,tag):
        if tag in ('head','script','style'):
            self.hidden=max(0,self.hidden-1)
        elif not self.hidden and tag in ('td','th'):
            self.parts.append('\t')

    def handle_data(self,data):
        if not self.hidden:
            self.parts.append(data)


def extract_text(path,source,max_size,password='',pages=''):
    if source=='pdf':
        reader=read_pdf(path,password)
        chunks=[]
        length=0
        for n in choose_pages(pages,len(reader.pages)):
            chunk=reader.pages[n].extract_text() or ''
            length+=len(chunk)+2
            if length>MAX_TEXT:
                raise PdfProblem('Extracted text is too long.')
            chunks.append(chunk)
        text='\n\n'.join(chunks)
    elif source in ('txt','md'):
        text=path.read_text(encoding='utf-8-sig')
    elif source=='html':
        parser=HtmlText()
        parser.feed(path.read_text(encoding='utf-8-sig'))
        parser.close()
        text=''.join(parser.parts).strip()
    elif source=='docx':
        from docx import Document
        zip_member_check(path,max_size)
        doc=Document(path)
        paragraphs=[]
        for block in doc.iter_inner_content():
            if hasattr(block,'text'):
                paragraphs.append(block.text)
            elif hasattr(block,'rows'):
                paragraphs.extend('\t'.join(cell.text for cell in row.cells) for row in block.rows)
        text='\n'.join(paragraphs)
    elif source=='pptx':
        from pptx import Presentation
        zip_member_check(path,max_size)
        deck=Presentation(path)
        text='\n\n'.join('\n'.join(shape.text for shape in slide.shapes if shape.has_text_frame)
                         for slide in deck.slides)
    elif source in ('csv','tsv'):
        rows=[]
        total=0
        with path.open(encoding='utf-8-sig',newline='') as fp:
            for row in csv.reader(fp,delimiter=',' if source=='csv' else '\t',strict=True):
                line='\t'.join(row)
                total+=len(line)+1
                if total>MAX_TEXT:
                    raise PdfProblem('Table text exceeds the PDF text limit.')
                rows.append(line)
        text='\n'.join(rows)
    else:
        raise PdfProblem('Unsupported text format.')
    if len(text)>MAX_TEXT:
        raise PdfProblem('Document text exceeds the limit.')
    return text


def text_pdf(text,path):
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.lib.utils import simpleSplit
    font='Helvetica'
    for font_path in (os.getenv('FILEAPI_PDF_FONT',''),'/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
                      'C:/Windows/Fonts/arial.ttf','/System/Library/Fonts/Supplemental/Arial.ttf'):
        if font_path and Path(font_path).is_file():
            pdfmetrics.registerFont(TTFont('DocumentFont',font_path))
            font='DocumentFont'
            break
    if font=='Helvetica' and any(ord(ch)>255 for ch in text):
        raise PdfProblem('Set FILEAPI_PDF_FONT to a Unicode TrueType font.')
    doc=canvas.Canvas(str(path),pagesize=A4)
    w,h=A4
    y=h-48
    pages=1
    doc.setFont(font,11)
    line_width=w-96
    for paragraph in text.split('\n'):
        for line in simpleSplit(paragraph.expandtabs(4),font,11,line_width) or ['']:
            while True:
                if y<48:
                    pages+=1
                    if pages>MAX_PAGES:
                        raise PdfProblem('Generated PDF page limit exceeded.')
                    doc.showPage()
                    doc.setFont(font,11)
                    y=h-48
                text_width=pdfmetrics.stringWidth(line,font,11)
                if text_width<=line_width:
                    doc.drawString(48,y,line)
                    y-=15
                    break
                end=max(1,int(len(line)*line_width/text_width))
                while end>1 and pdfmetrics.stringWidth(line[:end],font,11)>line_width:
                    end-=1
                doc.drawString(48,y,line[:end])
                y-=15
                line=line[end:]
    doc.save()

def image_pdf(path,destination,source):
    from PIL import Image,ImageOps
    from reportlab.pdfgen import canvas
    from reportlab.lib.utils import ImageReader
    expected={'jpg':'JPEG','tiff':'TIFF','avif':'AVIF','ppm':'PPM'}
    Image.MAX_IMAGE_PIXELS=MAX_PIXELS
    doc=canvas.Canvas(str(destination))
    pixels=0
    with warnings.catch_warnings():
        warnings.simplefilter('error',Image.DecompressionBombWarning)
        with Image.open(path) as image:
            if image.format!=expected.get(source,source.upper()):
                raise PdfProblem('Image contents do not match the declared source format.')
            count=getattr(image,'n_frames',1)
            if not 1<=count<=MAX_PAGES:
                raise PdfProblem('Image has too many frames.')
            for n in range(count):
                image.seek(n)
                frame=ImageOps.exif_transpose(image).convert('RGBA')
                w,h=frame.size
                pixels+=w*h
                if w*h>MAX_PIXELS or pixels>MAX_RENDER_PIXELS:
                    raise PdfProblem('Image exceeds the raster work limit.')
                rgb=Image.new('RGB',frame.size,'white')
                rgb.paste(frame,mask=frame.getchannel('A'))
                frame.close()
                # 96dpi makes screenshots a reasonable physical size. Very large
                # images are scaled to avoid oversized PDF page coordinates.
                scale=min(.75,14400/max(w,h))
                doc.setPageSize((w*scale,h*scale))
                doc.drawImage(ImageReader(rgb),0,0,w*scale,h*scale)
                doc.showPage()
                rgb.close()
    doc.save()


def svg_pdf(input_path, output_path):
    from lxml import etree as ET
    parser = ET.XMLParser(
        resolve_entities=False,
        load_dtd=False,
        no_network=True,
        huge_tree=False,
        remove_comments=True,
        remove_pis=True)
    tree = ET.parse(str(input_path), parser)
    if tree.docinfo.doctype:
        raise PdfProblem('SVG DTDs are not supported.')
    root = tree.getroot()
    ns = '{http://www.w3.org/2000/svg}'
    if root.tag != ns + 'svg':
        raise PdfProblem("Expected an SVG root element.")
    tags = set((
        'circle clipPath defs desc ellipse g line linearGradient mask path polygon polyline '
        'radialGradient rect stop svg text title tspan use ')).split()
    attributes = set((
        'clip-path clip-rule clipPathUnits cx cy d dominant-baseline fill fill-opacity fill-rule '
        'font-family font-size font-weight fx fy gradientTransform gradientUnits height href id mask '
        'maskContentUnits maskUnits offset opacity points preserveAspectRatio r rx ry stop-color '
        'stop-opacity stroke stroke-dasharray stroke-dashoffset stroke-linecap stroke-linejoin '
        'stroke-opacity stroke-width text-anchor transform version viewBox width x x1 x2 y y1 y2 ')).split()
    allowed_tags={ns+tag for tag in tags}
    count = 0
    for el in root.iter():
        count = count + 1
        if count > 100000 or el.tag not in allowed_tags:
            raise PdfProblem('SVG contains an unsupported element.')
        for raw, value in el.attrib.items():
            attr = raw.removeprefix('{http://www.w3.org/1999/xlink}')
            if attr not in attributes or '\\' in value:
                raise PdfProblem('SVG contains unsupported attributes or CSS.')
            if attr == 'href' and (not re.fullmatch('#[A-Za-z0-9_.:-]+', value)):
                raise PdfProblem('External SVG references are not supported.')
            if re.search('url\\s*\\(',value, re.I) and (not re.fullmatch('url\\(\\s*#[A-Za-z0-9_.:-]+\\s*\\)',value,re.I)):
                raise PdfProblem('External SVG references are not supported.')
            if any(word in value.lower() for word in ('javascript:','file:','http:','https:','@import','data:')):
                raise PdfProblem('External SVG references are not supported.')
    box = root.get('viewBox')
    if box:
        numbers=[float(x) for x in re.split('[ ,]+',box.strip())]
        if len(numbers) !=4:
            raise PdfProblem('Invalid SVG viewBox.')
        width,height = numbers[2:]
    else:

        def dimension(name):
            match = re.fullmatch('([0-9]+(?:\\.[0-9]+)?)(?:px)?', root.get(name, ''))
            if not match:
                raise PdfProblem("SVG needs a viewBox or numeric pixel dimensions.")
            return float(match.group(1))
        width,  height = (dimension('width'), dimension('height'))
    if not (math.isfinite(width) and math.isfinite(height) and (0 < width < 1000000.0) and (0 < height < 1000000.0) and (0.02 <= width / height <= 50)):
        raise PdfProblem('SVG dimensions are outside allowed limits.')

    ratio=width/height
    root.set('width',str(round(min(1600,1600*ratio),2)))
    root.set('height',str(round(min(1600,1600/ratio),2)))
    if not box:
        root.set('viewBox',f'0 0 {width} {height}')
    sanitized=input_path.parent/'sanitized.svg'
    sanitized.write_bytes(ET.tostring(root,encoding='utf-8',xml_declaration=True))
    subprocess.run([program('inkscape'),str(sanitized), '--export-type=pdf', '--export-filename='+str(output_path)], stdin=subprocess.DEVNULL,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,check=True)
    if not output_path.is_file():
        raise PdfProblem('Inkscape did not generate a PDF.')
    read_pdf(output_path)


def office_pdf(path,destination,source,max_size):
    if source in ('docx','xlsx','pptx','odt','ods','odp'):
        zip_member_check(path,max_size)
    office=program('soffice') or program('libreoffice')
    if not office:
        raise PdfProblem('LibreOffice is not installed.')
    with tempfile.TemporaryDirectory(dir=path.parent) as folder:
        folder=Path(folder)
        profile=folder/'profile'
        user=profile/'user'
        user.mkdir(parents=True)
        (user/'registrymodifications.xcu').write_text('<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry"><item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item></oor:items>',encoding='utf-8')
        subprocess.run([office,f'-env:UserInstallation={profile.as_uri()}','--headless','--nologo','--nodefault','--norestore','--convert-to','pdf','--outdir',str(folder),str(path)],stdin=subprocess.DEVNULL,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,check=True)
        converted=folder/(path.stem+'.pdf')
        if not converted.is_file():
            raise PdfProblem('LibreOffice did not generate a PDF.')
        read_pdf(converted)
        shutil.move(converted,destination)


def rendered_pages(path,password,pages,dpi):
    import pypdfium2 as pdfium
    if not 72<=dpi<=300:
        raise PdfProblem('DPI must be between 72 and 300.')
    # Validate page selections using the same PDF parser used by editing tools.
    reader=read_pdf(path,password)
    indices=choose_pages(pages,len(reader.pages))
    pixels=0
    with closing(pdfium.PdfDocument(path,password=password or None)) as doc:
        for n in indices:
            with closing(doc[n]) as page:
                w,h=page.get_size()
                scale=dpi/72
                if not math.isfinite(w) or not math.isfinite(h) or w<=0 or h<=0:
                    raise PdfProblem('Page has invalid raster dimensions.')
                pcount=math.ceil(w*scale)*math.ceil(h*scale)
                pixels+=pcount
                if pcount>MAX_PIXELS or pixels>MAX_RENDER_PIXELS:
                    raise PdfProblem('Page exceeds the raster work limit.')
                with closing(page.render(scale=scale)) as bitmap:
                    picture=bitmap.to_pil().convert('RGB')
                try:
                    yield n,w,h,picture
                finally:
                    picture.close()


def render_zip(path,destination,fmt,options,limits):
    quality=int(options.get('quality',90))
    if not 30<=quality<=95:
        raise PdfProblem('Image quality must be between 30 and 95.')
    dpi=int(options.get('dpi',150))
    requested=options.get('pages','')
    password=options.get('password','')
    fmt_name='JPEG' if fmt=='jpg' else fmt.upper()
    kwargs={} if fmt=='png' else {'quality':quality}
    total=0
    with zipfile.ZipFile(destination,'w',compression=zipfile.ZIP_DEFLATED) as pages_zip:
        with closing(rendered_pages(path,password,requested,dpi)) as rasters:
            for n,w,h,picture in rasters:
                buf=io.BytesIO()
                picture.save(buf,format=fmt_name,**kwargs)
                total+=buf.tell()
                if total>limits:
                    raise PdfProblem('Rendered page images exceed the expanded size limit.')
                pages_zip.writestr(f'page-{n+1:04d}.{fmt}',buf.getvalue())


def convert_pdf_related(source,destination,src,dst,options,max_size):
    if (src,dst) not in conversion_catalog():
        raise PdfProblem('Only supported conversions to or from PDF are available.')
    if dst=='pdf':
        if src in IMAGE_FORMATS:
            image_pdf(source,destination,src)
        elif src=='svg':
            svg_pdf(source,destination)
        elif src in OFFICE_FORMATS and os.getenv('FILEAPI_ENABLE_OFFICE')=='1' and (program('soffice') or program('libreoffice')):
            office_pdf(source,destination,src,max_size)
        else:
            text_pdf(extract_text(source,src,max_size),destination)
        return
    if dst in ('png','jpg','webp'):
        render_zip(source,destination,dst,options,max_size)
        return
    text=extract_text(source,'pdf',max_size,options.get('password',''),options.get('pages',''))
    if dst in ('txt','md'):
        destination.write_text(text,encoding='utf-8')
    elif dst=='html':
        destination.write_text('<!doctype html><html lang="en"><meta charset="utf-8"><title>PDF text</title><pre style="white-space:pre-wrap">'+html.escape(text)+'</pre></html>',encoding='utf-8')
    elif dst=='docx':
        from docx import Document
        doc=Document()
        for paragraph in text.splitlines():
            doc.add_paragraph(paragraph)
        doc.save(destination)


def raster_pdf(source,destination,options):
    from reportlab.pdfgen import canvas
    from reportlab.lib.utils import ImageReader
    dpi=int(options.get('dpi',120))
    quality=int(options.get('quality',65))
    if not 30<=quality<=95:
        raise PdfProblem('JPEG quality must be between 30 and 95.')
    doc=canvas.Canvas(str(destination))
    with closing(rendered_pages(source,options.get('password',''),'',dpi)) as images:
        for n,w,h,picture in images:
            buf=io.BytesIO()
            picture.save(buf,format='JPEG',quality=quality,optimize=True)
            buf.seek(0)
            doc.setPageSize((w,h))
            doc.drawImage(ImageReader(buf),0,0,w,h)
            doc.showPage()
    doc.save()


def pdf_info(source,destination,password):
    reader=read_pdf(source,password)
    pages=[]
    for i,page in enumerate(reader.pages,1):
        pages.append({'page':i,'width_pt':float(page.mediabox.width),'height_pt':float(page.mediabox.height),'rotation':int(page.rotation or 0)})
    destination.write_text(json.dumps({'pages':len(pages),'encrypted':bool(reader.is_encrypted),'page_info':pages},indent=2,allow_nan=False),encoding='utf-8')


def embedded_images(source,destination,options,max_size):
    reader=read_pdf(source,options.get('password',''))
    total,count=0,0
    with zipfile.ZipFile(destination,'w',compression=zipfile.ZIP_DEFLATED) as out:
        for n in choose_pages(options.get('pages',''),len(reader.pages)):
            for i,image in enumerate(reader.pages[n].images,1):
                count+=1
                data=image.data
                total+=len(data)
                if count>MAX_ZIP_MEMBERS or total>max_size:
                    raise PdfProblem('Embedded images exceed the extraction limits.')
                suffix=extension(Path(image.name).suffix)
                if suffix not in IMAGE_FORMATS and suffix not in ('jp2','jbig2','jpx'):
                    suffix='bin'
                out.writestr(f'page-{n+1:04d}-image-{i:03d}.{suffix}',data)
    if not count:
        raise PdfProblem('No embedded raster images were found. Use PDF to PNG for rendered pages.')


def watermark_pdf(reader,destination,options,indices):
    from pypdf import PdfReader
    from reportlab.pdfgen import canvas
    text=options.get('text','')
    if not text.strip() or len(text)>200 or '\n' in text or '\r' in text:
        raise PdfProblem('Watermark text must be a single line of 1 to 200 characters.')
    if any(ord(ch)>255 for ch in text):
        raise PdfProblem('Watermark currently supports Latin-1 text.')
    opacity=float(options.get('opacity',.2))
    if not .05<=opacity<=1:
        raise PdfProblem('Opacity must be between 0.05 and 1.')
    writer=pdf_writer(reader)
    for n in indices:
        page=writer.pages[n]
        if page.rotation:
            page.transfer_rotation_to_content()
        box=page.cropbox
        w,h=float(box.width),float(box.height)
        if not 1<=w<=14400 or not 1<=h<=14400:
            raise PdfProblem('Unsupported page dimensions for watermark.')
        overlay=io.BytesIO()
        doc=canvas.Canvas(overlay,pagesize=(w,h))
        doc.translate(w/2,h/2)
        doc.rotate(35)
        size=max(8,min(54,w/(max(len(text),1)*.65)))
        doc.setFont('Helvetica',size)
        doc.setFillColorRGB(.35,.35,.35)
        doc.setFillAlpha(opacity)
        doc.drawCentredString(0,0,text)
        doc.save()
        overlay.seek(0)
        stamp=PdfReader(overlay).pages[0]
        page.merge_translated_page(stamp,float(box.left),float(box.bottom),over=True)
    save_pdf(writer,destination)


def ocr_pdf(source,destination,options,work):
    engine=program('tesseract')
    if not engine:
        raise PdfProblem('OCR requires the Tesseract executable and the chosen language pack.')
    lang=options.get('language','eng')
    if not re.fullmatch(r'[a-zA-Z0-9_]+(?:\+[a-zA-Z0-9_]+)*',lang) or len(lang)>80:
        raise PdfProblem('Invalid OCR language. Example: eng or eng+hin.')
    mode=options.get('output_format','pdf')
    if mode not in ('pdf','txt'):
        raise PdfProblem('OCR result must be PDF or TXT.')
    dpi=int(options.get('dpi',200))
    if not 100<=dpi<=300:
        raise PdfProblem('OCR DPI must be between 100 and 300.')
    writer=pdf_writer() if mode=='pdf' else None
    chunks=[]
    text_size=0
    with closing(rendered_pages(source,options.get('password',''),options.get('pages',''),dpi)) as images:
        for n,w,h,picture in images:
            image=work/f'ocr-{n+1}.png'
            picture.save(image,format='PNG',dpi=(dpi,dpi))
            prefix=work/f'ocr-{n+1}'
            try:
                subprocess.run([engine,str(image),str(prefix),'-l',lang,'--dpi',str(dpi),mode],stdin=subprocess.DEVNULL,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,check=True)
                if mode=='pdf':
                    generated=prefix.with_suffix('.pdf')
                    pdf=read_pdf(generated)
                    writer.append(pdf,import_outline=False)
                    generated.unlink()
                else:
                    generated=prefix.with_suffix('.txt')
                    text=generated.read_text(encoding='utf-8')
                    text_size+=len(text)+2
                    if text_size>MAX_TEXT:
                        raise PdfProblem('OCR text exceeds the limit.')
                    chunks.append(text)
                    generated.unlink()
            except subprocess.CalledProcessError:
                raise PdfProblem('OCR failed. Check that the Tesseract language is installed.') from None
            finally:
                image.unlink(missing_ok=True)
    if mode=='pdf':
        save_pdf(writer,destination)
    else:
        destination.write_text('\n\n'.join(chunks),encoding='utf-8')


def apply_operation(action,inputs,destination,options,max_size,work):
    source=inputs[0]
    password=options.get('password','')
    if action=='merge':
        if not 2<=len(inputs)<=MAX_FILES:
            raise PdfProblem(f'Merge requires between 2 and {MAX_FILES} PDFs.')
        writer=pdf_writer()
        total=0
        for path in inputs:
            reader=read_pdf(path,password)
            total+=len(reader.pages)
            if total>MAX_PAGES:
                raise PdfProblem('Merged file exceeds the page limit.')
            writer.append(reader,import_outline=False)
        save_pdf(writer,destination)
        return
    if action=='ocr':
        ocr_pdf(source,destination,options,work)
        return
    if action=='extract-images':
        embedded_images(source,destination,options,max_size)
        return
    if action=='info':
        pdf_info(source,destination,password)
        return
    reader=read_pdf(source,password)
    indices=choose_pages(options.get('pages',''),len(reader.pages))
    if action=='split':
        total=0
        with zipfile.ZipFile(destination,'w',compression=zipfile.ZIP_DEFLATED) as split:
            for n in indices:
                single=pdf_writer()
                single.add_page(reader.pages[n])
                buf=io.BytesIO()
                single.write(buf)
                total+=buf.tell()
                if total>max_size:
                    raise PdfProblem('Split PDF files exceed the expanded size limit.')
                split.writestr(f'page-{n+1:04d}.pdf',buf.getvalue())
        return
    if action=='extract-pages':
        writer=pdf_writer()
        for n in indices:
            writer.add_page(reader.pages[n])
        save_pdf(writer,destination)
        return
    if action=='watermark':
        watermark_pdf(reader,destination,options,indices)
        return
    if action=='compress' and options.get('mode')=='raster':
        raster_pdf(source,destination,options)
        if not reader.is_encrypted and destination.stat().st_size>source.stat().st_size:
            shutil.copyfile(source,destination)
        return
    writer=pdf_writer(reader)
    if action=='rotate':
        angle=int(options.get('degrees',90))
        if angle not in (-270,-180,-90,90,180,270):
            raise PdfProblem('Rotation must be 90, 180 or 270 degrees (positive or negative).')
        for n in indices:
            writer.pages[n].rotate(angle)
    elif action=='compress':
        if options.get('mode','lossless')!='lossless':
            raise PdfProblem('Compression mode must be lossless or raster.')
        for page in writer.pages:
            page.compress_content_streams(level=9)
        writer.compress_identical_objects(remove_duplicates=True,remove_unreferenced=True)
    elif action=='protect':
        user_password=options.get('new_password','')
        owner_password=options.get('owner_password') or user_password
        if not 1<=len(user_password.encode('utf-8'))<=127 or len(owner_password.encode('utf-8'))>127:
            raise PdfProblem('New password must be 1–127 UTF-8 bytes.')
        writer.encrypt(user_password=user_password,owner_password=owner_password,algorithm='AES-256')
    elif action=='unlock':
        if not reader.is_encrypted:
            raise PdfProblem('This PDF is not encrypted.')
    else:
        raise PdfProblem('Unknown PDF operation.')
    save_pdf(writer,destination)
    if action=='compress' and not reader.is_encrypted and destination.stat().st_size>source.stat().st_size:
        shutil.copyfile(source,destination)


def job_extension(action,src='',dst='',options=None):
    options=options or {}
    if action=='convert':
        pair=conversion_catalog().get((src,dst))
        if pair is None:
            raise PdfProblem('No such PDF conversion. At least one format must be PDF.')
        return pair[0]
    if action=='ocr':
        fmt=options.get('output_format','pdf')
        if fmt not in ('pdf','txt'):
            raise PdfProblem('OCR result must be PDF or TXT.')
        if not program('tesseract'):
            raise PdfProblem('Tesseract is unavailable.')
        return fmt
    if action not in OPERATIONS:
        raise PdfProblem('Unknown PDF operation.')
    return OPERATIONS[action]


def worker(argv):
    if len(argv)!=5:
        return 2
    work=Path(argv[0]).resolve()
    expanded,max_output,ram,seconds=map(int,argv[1:])
    if sys.platform.startswith('linux'):
        import resource
        for kind,bounds in ((resource.RLIMIT_AS,(ram*1048576,ram*1048576)),(resource.RLIMIT_FSIZE,(max_output,max_output)),(resource.RLIMIT_CPU,(seconds,seconds+2)),(resource.RLIMIT_CORE,(0,0))):
            resource.setrlimit(kind,bounds)
    destination=None
    try:
        job_path=work/'job.json'
        job=json.loads(job_path.read_text(encoding='utf-8'))
        job_path.unlink()
        action=job['action']
        src,dst=job.get('source','pdf'),job.get('target','pdf')
        options=job.get('options',{})
        count=job['count']
        ext=job_extension(action,src,dst,options)
        if not 1<=count<=MAX_FILES or (action!='merge' and count!=1):
            raise PdfProblem('Invalid number of uploaded files.')
        suffix=src if action=='convert' else 'pdf'
        sources=[work/f'input-{n}.{suffix}' for n in range(count)]
        destination=work/f'converted.{ext}'
        if action=='convert':
            convert_pdf_related(sources[0],destination,src,dst,options,expanded)
        else:
            apply_operation(action,sources,destination,options,expanded,work)
        if not destination.is_file() or not 0<destination.stat().st_size<=max_output:
            raise PdfProblem('Operation did not produce a nonempty file within the output limit.')
        return 0
    except PdfProblem as err:
        message=str(err)
    except Exception:
        message='The PDF operation failed. The supplied file may be invalid or unsupported.'
    if destination:
        destination.unlink(missing_ok=True)
    (work/'error.txt').write_text(message[:500],encoding='utf-8')
    return 1


def execute_job(uploads,work,action,src,dst,options,conf):
    ext=job_extension(action,src,dst,options)
    count=len(uploads)
    if action=='merge':
        if not 2<=count<=MAX_FILES:
            raise PdfProblem(f'Merge requires 2 to {MAX_FILES} PDFs.')
    elif count!=1:
        raise PdfProblem('This operation needs one file.')
    suffix=src if action=='convert' else 'pdf'
    nbytes=0
    for n,upload in enumerate(uploads):
        previous_count=nbytes
        with (work/f'input-{n}.{suffix}').open('xb') as stored:
            while chunk:=upload.read(1048576):
                nbytes+=len(chunk)
                if nbytes>conf.upload_bytes:
                    raise OverflowError('Total uploaded file size exceeds the limit.')
                stored.write(chunk)
        if nbytes==previous_count:
            raise PdfProblem('An uploaded file is empty.')
    # Passwords are passed through the private job file, not command-line args.
    job_path=work/'job.json'
    fd=os.open(job_path,os.O_WRONLY|os.O_CREAT|os.O_EXCL,0o600)
    with os.fdopen(fd,'w',encoding='utf-8') as meta:
        json.dump({'action':action,'source':src,'target':dst,'count':count,'options':options},meta)
    allowed=('PATH','SYSTEMROOT','WINDIR','COMSPEC','LANG','TZ','PYTHONPATH','LD_LIBRARY_PATH','DYLD_LIBRARY_PATH','QT_QPA_PLATFORM','NUMBER_OF_PROCESSORS','PATHEXT','TESSDATA_PREFIX')
    env={k:v for k,v in os.environ.items() if k.upper() in allowed or k.startswith('LC_') or k.startswith('FILEAPI_') and k not in ('FILEAPI_KEYS','FILEAPI_CLIENT_KEY')}
    for k in ('HOME','USERPROFILE','TMPDIR','TEMP','TMP'):
        env[k]=str(work)
    for k,sub in [('APPDATA','appdata'),('LOCALAPPDATA','localappdata'),('XDG_CONFIG_HOME','config'),('XDG_CACHE_HOME','cache'),('XDG_DATA_HOME','share')]:
        env[k]=str(work/sub)
    for k in ('OPENBLAS_NUM_THREADS','OMP_NUM_THREADS','OMP_THREAD_LIMIT','MKL_NUM_THREADS'):
        env[k]='1'
    proc=subprocess.Popen([sys.executable,str(Path(__file__).resolve()),'_worker',str(work),str(conf.expanded_bytes),str(conf.output_bytes),str(conf.memory_mb),str(conf.timeout)],env=env,stdin=subprocess.DEVNULL,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,start_new_session=os.name=='posix')
    timed_out=False
    try:
        proc.wait(timeout=conf.timeout)
    except subprocess.TimeoutExpired:
        timed_out=True
        raise TimeoutError('PDF operation timed out.') from None
    finally:
        job_path.unlink(missing_ok=True)
        if timed_out or proc.poll() is None:
            if os.name=='posix':
                with suppress(ProcessLookupError):
                    os.killpg(proc.pid,signal.SIGKILL)
            else:
                subprocess.run(['taskkill','/PID',str(proc.pid),'/T','/F'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,check=False)
                if proc.poll() is None:
                    proc.kill()
            proc.wait()
    converted=work/f'converted.{ext}'
    if proc.returncode or not converted.is_file():
        error=work/'error.txt'
        message=error.read_text(encoding='utf-8')[:500] if error.is_file() else 'PDF worker failed or ran out of resources.'
        raise PdfProblem(message)
    if converted.stat().st_size>conf.output_bytes:
        raise PdfProblem('Generated PDF-related file exceeds the output limit.')
    return converted


def create_app(conf=None):
    from fastapi import FastAPI,UploadFile,File,Form,HTTPException,Query,Security
    from fastapi.security import APIKeyHeader
    from fastapi.responses import FileResponse,JSONResponse
    from starlette.background import BackgroundTask
    conf=conf or config()
    if not conf.keys:
        raise ValueError('Set FILEAPI_KEYS first. Generate a key using the key command.')
    api=FastAPI(title='Standalone PDF API',version=VERSION,description='Conversions, page editing and PDF utilities.')
    api_header=APIKeyHeader(name='X-API-Key',auto_error=False)
    slots=threading.BoundedSemaphore(conf.workers)

    def valid(key):
        return bool(key) and any(hmac.compare_digest(key.encode(),k.encode()) for k in conf.keys)

    class Admission:
        def __init__(self,app):
            self.app=app

        async def __call__(self,scope,receive,send):
            if scope['type']!='http' or scope['method']!='POST' or not scope['path'].startswith('/v1/'):
                return await self.app(scope,receive,send)
            headers=dict(scope.get('headers',[]))
            if not valid(headers.get(b'x-api-key',b'').decode('latin1')):
                return await JSONResponse({'detail':'Invalid API key.'},401)(scope,receive,send)
            limit=conf.upload_bytes+262144
            try:
                declared=int(headers.get(b'content-length',b'0'))
            except ValueError:
                return await JSONResponse({'detail':'Invalid Content-Length.'},400)(scope,receive,send)
            if not 0<=declared<=limit:
                return await JSONResponse({'detail':'Upload too big.'},413)(scope,receive,send)
            if not slots.acquire(blocking=False):
                return await JSONResponse({'detail':'Server busy.'},429,headers={'Retry-After':'3'})(scope,receive,send)
            seen=0

            async def receive_limited():
                nonlocal seen
                packet=await receive()
                seen+=len(packet.get('body',b''))
                if seen>limit:
                    raise HTTPException(status_code=413,detail='Upload too big.')
                return packet

            try:
                await self.app(scope,receive_limited,send)
            finally:
                slots.release()

    api.add_middleware(Admission)

    def perform(files,action,key,options=None,src='pdf',dst='pdf'):
        workspace=None
        sent=False
        try:
            if not valid(key):
                raise HTTPException(401,'Invalid API key.')
            workspace=tempfile.TemporaryDirectory(prefix='pdf-',dir=conf.data)
            converted=execute_job([f.file for f in files],Path(workspace.name),action,src,dst,options or {},conf)
            ext=converted.suffix.lstrip('.')
            reply=FileResponse(converted,filename='converted.'+ext,media_type=MIME.get(ext,'application/octet-stream'),
                               headers={'Cache-Control':'no-store','X-Content-Type-Options':'nosniff',
                                        'Content-Security-Policy':"sandbox; default-src 'none'"},
                               background=BackgroundTask(workspace.cleanup))
            sent=True
            return reply
        except HTTPException:
            raise
        except PdfProblem as err:
            raise HTTPException(422,str(err))
        except OverflowError as err:
            raise HTTPException(413,str(err))
        except TimeoutError as err:
            raise HTTPException(504,str(err))
        except Exception:
            raise HTTPException(500,'Unable to complete the PDF operation.')
        finally:
            for f in files:
                f.file.close()
            if workspace is not None and not sent:
                workspace.cleanup()

    @api.get('/')
    def home():
        return {'name':'Standalone PDF API','version':VERSION,'documentation':'/docs','formats':'/v1/formats','tools':'/v1/tools'}

    @api.get('/health')
    def health():
        return {'status':'ok','available_pairs':len(conversion_catalog()),'ocr':bool(program('tesseract'))}

    @api.get('/v1/formats')
    def formats(source:str=Query('',max_length=16)):
        chosen=extension(source)
        records=[{'source':a,'target':b,'result_format':ext,'note':note}
                 for (a,b),(ext,note) in sorted(conversion_catalog().items()) if not chosen or a==chosen]
        return {'count':len(records),'pairs':records,'max_upload_bytes':conf.upload_bytes,'max_output_bytes':conf.output_bytes,'max_pages':MAX_PAGES}

    @api.get('/v1/tools')
    def tools():
        return {'convert':'/v1/convert',**{name:'/v1/'+name for name in OPERATIONS},'ocr':'/v1/ocr' if program('tesseract') else None,'notes':{'password':'Encrypted PDFs require the correct password; use protect to encrypt an output.','compress':'Lossless retains page content. Raster mode can discard text, vectors, links and forms.','ocr':'Searchable PDF output is reconstructed from rendered pages.'}}

    @api.post('/v1/convert')
    def convert(file:UploadFile=File(...),target_format:str=Form(...,max_length=16),source_format:str=Form('',max_length=16),password:str=Form('',max_length=256),pages:str=Form('',max_length=4096),dpi:int=Form(150),quality:int=Form(90),key:str=Security(api_header)):
        src=extension(source_format) if source_format else extension(Path(file.filename or '').suffix)
        dst=extension(target_format)
        return perform([file],'convert',key,{'password':password,'pages':pages,'dpi':dpi,'quality':quality},src,dst)

    @api.post('/v1/merge')
    def merge(files:list[UploadFile]=File(...),password:str=Form('',max_length=256),key:str=Security(api_header)):
        return perform(files,'merge',key,{'password':password})

    @api.post('/v1/split')
    def split(file:UploadFile=File(...),pages:str=Form('',max_length=4096),password:str=Form('',max_length=256),key:str=Security(api_header)):
        return perform([file],'split',key,{'pages':pages,'password':password})

    @api.post('/v1/extract-pages')
    def extract_pages(file:UploadFile=File(...),pages:str=Form(...,max_length=4096),password:str=Form('',max_length=256),key:str=Security(api_header)):
        return perform([file],'extract-pages',key,{'pages':pages,'password':password})

    @api.post('/v1/rotate')
    def rotate(file:UploadFile=File(...),degrees:int=Form(90),pages:str=Form('',max_length=4096),password:str=Form('',max_length=256),key:str=Security(api_header)):
        return perform([file],'rotate',key,{'degrees':degrees,'pages':pages,'password':password})

    @api.post('/v1/compress')
    def compress(file:UploadFile=File(...),mode:str=Form('lossless',max_length=16),dpi:int=Form(120),quality:int=Form(65),password:str=Form('',max_length=256),key:str=Security(api_header)):
        return perform([file],'compress',key,{'mode':mode,'dpi':dpi,'quality':quality,'password':password})

    @api.post('/v1/watermark')
    def watermark(file:UploadFile=File(...),text:str=Form(...,max_length=200),opacity:float=Form(.2),pages:str=Form('',max_length=4096),password:str=Form('',max_length=256),key:str=Security(api_header)):
        return perform([file],'watermark',key,{'text':text,'opacity':opacity,'pages':pages,'password':password})

    @api.post('/v1/protect')
    def protect(file:UploadFile=File(...),new_password:str=Form(...,max_length=127),owner_password:str=Form('',max_length=127),password:str=Form('',max_length=256),key:str=Security(api_header)):
        return perform([file],'protect',key,{'new_password':new_password,'owner_password':owner_password,'password':password})

    @api.post('/v1/unlock')
    def unlock(file:UploadFile=File(...),password:str=Form(...,max_length=256),key:str=Security(api_header)):
        return perform([file],'unlock',key,{'password':password})

    @api.post('/v1/extract-images')
    def extract_images(file:UploadFile=File(...),pages:str=Form('',max_length=4096),password:str=Form('',max_length=256),key:str=Security(api_header)):
        return perform([file],'extract-images',key,{'pages':pages,'password':password})

    @api.post('/v1/info')
    def info(file:UploadFile=File(...),password:str=Form('',max_length=256),key:str=Security(api_header)):
        return perform([file],'info',key,{'password':password})

    @api.post('/v1/ocr')
    def ocr(file:UploadFile=File(...),language:str=Form('eng',max_length=80),output_format:str=Form('pdf',max_length=16),dpi:int=Form(200),pages:str=Form('',max_length=4096),password:str=Form('',max_length=256),key:str=Security(api_header)):
        return perform([file],'ocr',key,{'language':language,'output_format':output_format,'dpi':dpi,
                                         'pages':pages,'password':password})

    return api


def publish(file,destination):
    path=Path(destination)
    if path.exists():
        raise FileExistsError('Output already exists: '+str(path))
    part=path.with_name(path.name+'.'+secrets.token_hex(8)+'.part')
    try:
        with file.open('rb') as src,part.open('xb') as dst:
            shutil.copyfileobj(src,dst,1048576)
        os.link(part,path)
    finally:
        part.unlink(missing_ok=True)
    return path


def local_operation(action,paths,destination,options=None,source='pdf',target='pdf'):
    from contextlib import ExitStack
    conf=config()
    options=options or {}
    paths=[Path(p) for p in paths]
    if not paths:
        raise PdfProblem('No input files.')
    ext=job_extension(action,source,target,options)
    if destination is None:
        destination=paths[0].with_name(paths[0].stem+'.converted.'+ext)
    with ExitStack() as files:
        streams=[files.enter_context(path.open('rb')) for path in paths]
        job=files.enter_context(tempfile.TemporaryDirectory(prefix='pdf-',dir=conf.data))
        converted=execute_job(streams,Path(job),action,source,target,options,conf)
        return publish(converted,destination)


def request_conversion(filename,target,destination,url,wait,source=None,password=''):
    import httpx
    key=os.getenv('FILEAPI_CLIENT_KEY')
    if not key:
        raise ValueError('Set FILEAPI_CLIENT_KEY.')
    filename=Path(filename)
    destination=Path(destination)
    if destination.exists():
        raise FileExistsError('Output already exists: '+str(destination))
    part=destination.with_name(destination.name+'.'+secrets.token_hex(8)+'.part')
    try:
        with httpx.Client(timeout=wait,trust_env=False) as client,filename.open('rb') as fp:
            data={'target_format':target}
            if source:
                data['source_format']=source
            if password:
                data['password']=password
            with client.stream('POST',url.rstrip('/')+'/v1/convert',data=data, files={'file':(filename.name,fp)},headers={'X-API-Key':key}) as reply:
                if reply.status_code!=200:
                    reply.read()
                    try:
                        message=reply.json().get('detail','Request failed.')
                    except ValueError:
                        message='Request failed.'
                    raise RuntimeError(str(reply.status_code)+': '+str(message))
                with part.open('xb') as out:
                    for chunk in reply.iter_bytes():
                        out.write(chunk)
        os.link(part,destination)
    finally:
        part.unlink(missing_ok=True)
    return destination

def main(argv=None):
    if argv is None:
        argv=sys.argv[1:]
    if argv and argv[0]=='_worker':
        return worker(argv[1:])
    cli=argparse.ArgumentParser(description='Standalone PDF tools and conversion API')
    cli.add_argument('--version',action='version',version=VERSION)
    commands=cli.add_subparsers(dest='command')
    serve=commands.add_parser('serve')
    serve.add_argument('--host',default='127.0.0.1')
    serve.add_argument('--port',type=int,default=8000)
    commands.add_parser('key')
    commands.add_parser('doctor')
    inst=commands.add_parser('install')
    inst.add_argument('--upgrade',action='store_true')
    local=commands.add_parser('local',help='Convert a file to or from PDF')
    local.add_argument('filename',type=Path)
    local.add_argument('target')
    local.add_argument('destination',type=Path,nargs='?')
    local.add_argument('--from-format')
    local.add_argument('--ask-password',action='store_true')
    local.add_argument('--pages',default='')
    local.add_argument('--dpi',type=int,default=150)
    local.add_argument('--quality',type=int,default=90)
    remote=commands.add_parser('convert',help='Send a PDF conversion to the API')
    remote.add_argument('filename',type=Path)
    remote.add_argument('target')
    remote.add_argument('destination',type=Path)
    remote.add_argument('--from-format')
    remote.add_argument('--url',default='http://127.0.0.1:8000')
    remote.add_argument('--wait',type=int,default=300)
    remote.add_argument('--ask-password',action='store_true')
    edit=commands.add_parser('pdf',help='Run PDF editing tools locally')
    edit.add_argument('action',choices=tuple(OPERATIONS)+('ocr',))
    edit.add_argument('files',nargs='+',type=Path)
    edit.add_argument('--out',type=Path)
    edit.add_argument('--pages',default='')
    edit.add_argument('--degrees',type=int,default=90)
    edit.add_argument('--mode',choices=('lossless','raster'),default='lossless')
    edit.add_argument('--dpi',type=int)
    edit.add_argument('--quality',type=int,default=65)
    edit.add_argument('--text',default='')
    edit.add_argument('--opacity',type=float,default=.2)
    edit.add_argument('--language',default='eng')
    edit.add_argument('--output-format',choices=('pdf','txt'),default='pdf')
    edit.add_argument('--ask-password',action='store_true')
    args=cli.parse_args(argv or ['serve'])
    try:
        if args.command=='key':
            print(secrets.token_urlsafe(32))
        elif args.command=='install':
            packages=['fastapi>=0.115,<1','uvicorn>=0.30,<1','python-multipart>=0.0.20,<1',
                      'pillow>=11,<14','pypdf[crypto]>=6,<7','pypdfium2>=4.30,<6',
                      'reportlab>=4,<5','python-docx>=1.1,<2','python-pptx>=1,<2','lxml>=5,<7','httpx>=0.27,<1']
            return subprocess.run([sys.executable,'-m','pip','install']+
                                  (['--upgrade'] if args.upgrade else [])+packages).returncode
        elif args.command=='doctor':
            print('PDF API',VERSION)
            for (src,dst),(ext,note) in sorted(conversion_catalog().items()):
                print(f'{src:>7} -> {dst:<7} ({ext}) {note}')
            print('Editing:',', '.join(OPERATIONS))
            print('OCR:',program('tesseract') or 'Install Tesseract and language data for OCR.')
        elif args.command=='serve':
            import uvicorn
            uvicorn.run(create_app(),host=args.host,port=args.port,workers=1)
        elif args.command in ('local','convert','pdf'):
            import getpass
            password=getpass.getpass('PDF password: ') if args.ask_password or (args.command=='pdf' and args.action=='unlock') else ''
            if args.command=='local':
                src=extension(args.from_format or args.filename.suffix)
                dst=extension(args.target)
                print(local_operation('convert',[args.filename],args.destination,
                                      {'password':password,'pages':args.pages,'dpi':args.dpi,'quality':args.quality},src,dst))
            elif args.command=='convert':
                print(request_conversion(args.filename,args.target,args.destination,args.url,args.wait,args.from_format,password))
            else:
                params={'password':password,'pages':args.pages,'degrees':args.degrees,'mode':args.mode,
                        'dpi':args.dpi if args.dpi is not None else (200 if args.action=='ocr' else 120),
                        'quality':args.quality,'text':args.text,'opacity':args.opacity,
                        'language':args.language,'output_format':args.output_format}
                if args.action=='protect':
                    params['new_password']=getpass.getpass('New PDF password: ')
                    if params['new_password']!=getpass.getpass('Confirm password: '):
                        raise PdfProblem('Passwords do not match.')
                print(local_operation(args.action,args.files,args.out,params))
        else:
            cli.print_help()
            return 1
    except ModuleNotFoundError as err:
        print('Missing dependency:',err.name,'(run install first)',file=sys.stderr)
        return 1
    except (OSError,RuntimeError,ValueError,PdfProblem,OverflowError,TimeoutError,subprocess.SubprocessError) as err:
        print('Error:',str(err),file=sys.stderr)
        return 1
    return 0


if __name__=='__main__':
    sys.exit(main())
