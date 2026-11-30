import io, re, json
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from PIL import Image, ImageChops

def norm(s): return ' '.join(str(s or '').lstrip(':').split()).casefold()
def clean(s): return str(s or '').lstrip(':').strip()
def parse(raw):
    w=load_workbook(io.BytesIO(raw)); out=[]
    for s in w.worksheets:
        starts=[r for r in range(1,s.max_row+1) if norm(s.cell(r,1).value)=='nama']
        for i,r in enumerate(starts):
            end=starts[i+1] if i+1<len(starts) else s.max_row+1
            totals=[j for j in range(r+5,end) if norm(s.cell(j,1).value)=='total']
            if len(totals)!=1 or norm(s.cell(r+3,8).value)!='paraf': raise ValueError('Format tabel tidak sesuai pada baris '+str(r))
            t=totals[0]; entries=[]; targets=[]
            for j in range(r+5,t):
                v=s.cell(j,1).value
                if v is None: continue
                if not re.fullmatch(r'\d+',str(v)): raise ValueError('Nomor kegiatan tidak valid')
                merged=next((m for m in s.merged_cells.ranges if m.min_col==8 and m.max_col==8 and m.min_row==j),None)
                last=next((k-1 for k in range(j+1,t) if s.cell(k,1).value is not None),t-1)
                if merged and merged.max_row>last: raise ValueError('Rentang paraf tidak valid')
                if last>=t or any(s.cell(k,8).value is not None for k in range(j,last+1)): raise ValueError('Kolom paraf tidak kosong atau tidak valid')
                if any(getattr(im.anchor,'_from',None) and im.anchor._from.col==7 and j-1<=im.anchor._from.row<=last-1 for im in s._images): raise ValueError('Paraf sudah berisi gambar')
                targets.append([j,last]); entries.append({'no':str(v),'tanggal':clean(s.cell(j,2).value),'uraian':clean(s.cell(j,3).value),'mulai':' / '.join(clean(s.cell(k,4).value) for k in range(j,last+1)),'selesai':' / '.join(clean(s.cell(k,5).value) for k in range(j,last+1)),'jam':clean(s.cell(j,6).value),'pembulatan':clean(s.cell(j,7).value)})
            if not targets or not clean(s.cell(r,3).value): raise ValueError('Formulir kosong')
            out.append(dict(sheet=s.title,name=clean(s.cell(r,3).value),period=clean(s.cell(r-1,3).value),unit=clean(s.cell(r+1,3).value),targets=targets,entries=entries))
    if not out: raise ValueError('Tidak ditemukan formulir')
    if len({norm(x['name']) for x in out})!=len(out): raise ValueError('Nama ganda; perlu verifikasi manual')
    return out

def signature(raw):
    if not raw or len(raw)>2*1024*1024: raise ValueError('Gambar maksimum 2 MB')
    with Image.open(io.BytesIO(raw)) as im:
        if im.format not in ('PNG','JPEG') or im.width*im.height>8_000_000: raise ValueError('Gunakan PNG/JPG maksimum 8 megapiksel')
        im=im.convert('RGBA'); bg=Image.new('RGBA',im.size,'white'); bg.alpha_composite(im); rgb=bg.convert('RGB'); diff=ImageChops.difference(rgb,Image.new('RGB',rgb.size,'white')).convert('L').point(lambda x:255 if x>25 else 0); box=diff.getbbox()
        if not box or box[2]-box[0]<5 or box[3]-box[1]<3: raise ValueError('Tanda tangan kosong')
        rgb=rgb.crop(box); rgb.thumbnail((1000,500)); b=io.BytesIO(); rgb.save(b,'PNG'); return b.getvalue()

def export(raw, signed):
    w=load_workbook(io.BytesIO(raw))
    for form,png in signed:
        s=w[form['sheet']]
        targets=form['targets']
        start,end=targets[0][0],targets[-1][1]
        if any(a[1]+1!=b[0] for a,b in zip(targets,targets[1:])): raise ValueError('Baris paraf tidak berurutan')
        for m in list(s.merged_cells.ranges):
            if m.min_col<=8<=m.max_col and m.min_row<=end and m.max_row>=start:
                if m.min_col!=8 or m.max_col!=8 or m.min_row<start or m.max_row>end: raise ValueError('Sel gabungan bertumpang tindih')
                s.unmerge_cells(str(m))
        if start!=end: s.merge_cells(start_row=start,start_column=8,end_row=end,end_column=8)
        width=int(s.column_dimensions['H'].width*7+5); height=sum((s.row_dimensions[r].height or s.sheet_format.defaultRowHeight or 15)*96/72 for r in range(start,end+1))
        im=XLImage(io.BytesIO(png)); scale=min((width-6)/im.width,(height-4)/im.height); x=max(1,int(im.width*scale)); y=max(1,int(im.height*scale)); im.anchor=OneCellAnchor(_from=AnchorMarker(col=7,row=start-1,colOff=pixels_to_EMU(int((width-x)/2)),rowOff=pixels_to_EMU(int((height-y)/2))),ext=XDRPositiveSize2D(pixels_to_EMU(x),pixels_to_EMU(y))); s.add_image(im)
    b=io.BytesIO(); w.save(b); return b.getvalue()
