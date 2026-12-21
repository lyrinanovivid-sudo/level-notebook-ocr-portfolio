import io, json, re, base64, hashlib
from datetime import datetime
from decimal import Decimal
import pandas as pd
import fitz
from PIL import Image, ImageOps, ImageDraw, ImageFont
import xlsxwriter

MODE_LOOP='往復野帳（KBM1→KBM2→KBM1）'
MODE_DUAL='2系列の野帳（前回形式）'
MODE_RADIAL='測標水準（放射観測あり・SP標高比較）'
RADIAL_COLS=['No.','方向','点名','観測区分','B(m)','F(m)','S(原記載)','備考原文','備考誤差(m)','確認事項']
RADIAL_SAMPLE=[
('往路','KBM1','起点','1.000','','','架空データ'),
('往路','SP.1','放射点','','0.800','',''),
('折返し','KBM2','折返し点','1.000','1.200','',''),
('復路','SP.1','放射点','','0.600','',''),
('復路','KBM1','終点','','0.800','','')]

def radial_preset():
    return pd.DataFrame([dict(zip(RADIAL_COLS,[i,*row[:3],row[3],row[4],row[5],'',None,row[6]])) for i,row in enumerate(RADIAL_SAMPLE,1)],columns=RADIAL_COLS)

def calc_radial(df,starting_height=0.):
    rows=[];prev_hi=None;leg='往路';invalid=[]
    for idx,r in df.iterrows():
        name=str(r.get('点名') or '').strip(); direct=str(r.get('方向') or '').strip()
        if direct=='折返し':leg='往路'
        elif direct in ['往路','復路']:leg=direct
        b=numeric(r.get('B(m)'));f=numeric(r.get('F(m)'))
        if idx==0 and f is None:height=float(starting_height)
        elif f is not None and prev_hi is not None:height=round(prev_hi-f,3)
        else:height=None
        newhi=round(height+b,3) if height is not None and b is not None else None
        if b is not None:prev_hi=newhi  # B updates instrument height only if point height is known.
        status='計算OK' if height is not None else '要確認（器械高またはF不足）'
        if idx==0 and f is None:status='開始標高（仮定値）'
        rows.append({'No.':idx+1,'方向':leg,'点名':name,'観測区分':str(r.get('観測区分') or ''),'B(m)':b,'F(m)':f,'標高(m)':height,'更新器械高(m)':newhi,'確認事項':status})
    out=pd.DataFrame(rows)
    points=[]
    for name in dict.fromkeys(out['点名']):
        if not name:continue
        fw=out[(out['点名']==name)&(out['方向']=='往路')]['標高(m)'].tolist()
        bw=out[(out['点名']==name)&(out['方向']=='復路')]['標高(m)'].tolist()
        # pivot only one record: show separately, not as paired observation
        if name.strip().upper()=='KBM2':continue
        a=fw[0] if len(fw)==1 else None;c=bw[0] if len(bw)==1 else None
        delta=round(a-c,3) if a is not None and c is not None else None
        points.append({'点名':name,'往路標高(m)':a,'復路標高(m)':c,'往復標高差(m)':delta,'絶対差(m)':abs(delta) if delta is not None else None,'判定':'比較可（原本確認）' if delta is not None else '未確定・重複候補'})
    return out,pd.DataFrame(points)

LOOP_COLS=['No.','方向','測点名','B(m)','F(m)','S(原記載)','備考原文','備考誤差(m)','確認事項']
DUAL_COLS=['No.','測点名','往路B(m)','往路F(m)','復路B(m)','復路F(m)','往路高低差_野帳(m)','復路高低差_野帳(m)','S(原記載)','備考原文','備考誤差(m)','確認事項']
SAMPLE=[
('往路','KBM1','1.000','','','架空データ'),
('往路','P1','1.500','1.200','',''),
('折返し','KBM2','1.100','1.400','',''),
('復路','P1','1.200','1.200','',''),
('復路','KBM1','','1.000','','')]

def numeric(value):
    if value is None or str(value).strip() in ('','None','nan','—','-','<NA>'):return None
    try:return float(Decimal(str(value).strip().replace('＋','+').replace('－','-').replace(',','')))
    except Exception:return None

def fmt(v):
    n=numeric(v)
    return f'{n:.3f}' if n is not None else ''

def preset():
    rec=[]
    for i,(direction,point,b,f,s,note) in enumerate(SAMPLE,1):
        rec.append(dict(zip(LOOP_COLS,[i,direction,point,b,f,s,'',None,note])))
    return pd.DataFrame(rec,columns=LOOP_COLS)

def classify_loop(df):
    out=df.copy().fillna('')
    # Direction is assigned from KBM2 turning point only if it has been explicitly selected.
    pivot=next((i for i,x in enumerate(out['測点名']) if str(x).strip().upper().replace(' ','')=='KBM2'), None)
    if pivot is not None:
        for i in range(len(out)):
            if not str(out.iloc[i]['方向']).strip():out.at[out.index[i],'方向']=('往路' if i<pivot else '折返し' if i==pivot else '復路')
    return out

def validate(df, mode):
    issues=[]
    cols=['B(m)','F(m)'] if mode in (MODE_LOOP,MODE_RADIAL) else ['往路B(m)','往路F(m)','復路B(m)','復路F(m)']
    for i,r in df.iterrows():
        for c in cols:
            v=numeric(r.get(c))
            if v is not None and (v<0 or v>=10):issues.append(f'{i+1}行目 {c}={v:g}：距離欄の混入などを確認')
    return issues

def calc_loop(df):
    rows=[]; prev=None; split=None
    df=classify_loop(df)
    for i,r in df.iterrows():
        point=str(r.get('測点名','')).strip(); direction=str(r.get('方向','')).strip()
        if point.upper().replace(' ','')=='KBM2':split=i
        if prev is not None:
            pb=numeric(prev.get('B(m)')); ff=numeric(r.get('F(m)'))
            dh=round(pb-ff,3) if pb is not None and ff is not None else None
            if split is None or i<=split:leg='往路'
            else:leg='復路'
            note='';
            if dh is None:note='B/F不足・要確認'
            elif abs(dh)>5:note='高低差が大きい・要確認'
            rows.append({'区間':len(rows)+1,'方向':leg,'起点':str(prev.get('測点名','')),'終点':point,
                '起点B(m)':pb,'終点F(m)':ff,'区間高低差(m)':dh,'始点S(原記載)':str(prev.get('S(原記載)','')),
                '終点S(原記載)':str(r.get('S(原記載)','')),'確認事項':note})
        prev=r
    legs=pd.DataFrame(rows)
    if legs.empty:return legs,{}
    forward=legs.loc[legs['方向']=='往路','区間高低差(m)'].tolist()
    backward=legs.loc[legs['方向']=='復路','区間高低差(m)'].tolist()
    def total(seq):return round(sum(seq),3) if seq and all(pd.notna(v) for v in seq) else None
    f=total(forward);b=total(backward);closure=round(f+b,3) if f is not None and b is not None else None
    return legs,{'往路高低差合計(m)':f,'復路高低差合計(m)':b,'往復閉合差(m)':closure,'閉合差絶対値(m)':abs(closure) if closure is not None else None,'計算成立':closure is not None}

def calc_dual(df):
    rec=[]
    for _,r in df.iterrows():
        item={'No.':r.get('No.'),'測点名':r.get('測点名')}
        for direction in ['往路','復路']:
            b=numeric(r.get(f'{direction}B(m)'));f=numeric(r.get(f'{direction}F(m)'))
            orig=numeric(r.get(f'{direction}高低差_野帳(m)'))
            dh=round(b-f,3) if b is not None and f is not None else None
            diff=round(dh-orig,3) if dh is not None and orig is not None else None
            item[f'{direction}計算(m)']=dh;item[f'{direction}野帳(m)']=orig;item[f'{direction}差(m)']=diff
            item[f'{direction}判定']='未確認' if diff is None else '一致' if abs(diff)<0.0005 else '要確認'
        item['確認事項']=r.get('確認事項','')
        rec.append(item)
    return pd.DataFrame(rec)

def prompt_for(mode):
    common='''あなたは水準測量の手書き野帳を忠実に転記する担当です。画像内の列位置を必ず守る。左から測点名、B、F、Sまたは距離、備考の順。S列の4、5、6、7などの整数をF列に移さない。小数点・訂正跡を重視する。判読不能なら空文字にしてuncertainに理由を書く。数値を計算から推測して埋めない。上書き訂正は新しい数字のみ採用し、訂正跡をuncertainへ記録。JSONオブジェクトのみで返答。'''
    if mode==MODE_RADIAL:
        return common+'''これは測標水準。KBM1→KBM2→KBM1で折返し。B列にインクがない場所はbを必ず空文字とし、隣のF列に書かれた値をbへ移してはならない。SP.1・SP.2・SP.4はFのみの放射点。BとFが同じ行ならFは前の器械点、Bは次の器械点設定。JSON形式：{"rows":[{"point":"測点名","b":"B","f":"F","s":"S","direction":"往路/折返し/復路","role":"起点/放射点/中継点/折返し点/終点","memo_raw":"備考","memo_mm":"誤差mm","uncertain":"不明点"}]}。不明な数字は空欄、訂正跡はuncertainに記録。'''
    if mode==MODE_LOOP:
        return common+'''この画像はKBM1からKBM2へ進みKBM1へ戻る1系列の野帳。測点名が11行程度並び、KBM2が折返し。B,Fが同じ行にあっても区間計算の相手は隣の行：起点行B - 次行F。JSON形式：{"rows":[{"point":"測点","b":"Bの値または空文字","f":"Fの値または空文字","s":"S列の記載または空文字","direction":"往路・折返し・復路（不明なら空文字）","memo_raw":"備考原文","memo_mm":"備考がミリ誤差の明記の場合のみ整数mm、その他は空文字","uncertain":"不明点"}]}。測点名が繰り返される行を必ず別行として残す。'''
    return common+'''こちらは1箇所に2組のB/F値を記載する野帳（前回形式）。UIでは系列を往路・復路と呼ぶが、実際の観測方向は人が確認する。S列をB/Fへ混ぜない。JSON形式：{"rows":[{"point":"測点名","out_b":"1組目B","out_f":"1組目F","back_b":"2組目B","back_f":"2組目F","out_dh":"1組目の高低差（書いてある場合）","back_dh":"2組目の高低差（書いてある場合）","s":"S欄","memo_raw":"備考原文","memo_mm":"誤差の整数mm、明示ない場合空文字","uncertain":"不明点"}]}。'''

def normalize_ocr_radial(item, b_stations=('KBM1','SP.3','KBM2')):
    """Conservatively repair a *known F-only* radial row; never invent a reading.

    This uses an operator-configured instrument-station list, not AI guesses.
    A suspicious B is moved to F only if F is empty, and always flagged.
    """
    item = dict(item)
    point = str(item.get('point') or '').strip().replace(' ', '').upper()
    allowed = {str(x).strip().replace(' ', '').upper() for x in b_stations}
    b, f = str(item.get('b') or '').strip(), str(item.get('f') or '').strip()
    if point.startswith('SP.') and point not in allowed:
        if b:
            if not f:
                item['f'] = b
                note = 'B列に認識された値をF候補へ移動（原本確認必須）'
            else:
                note = f'Fのみの放射点にB候補={b}が検出されたため除外（原本確認必須）'
            item['uncertain'] = (str(item.get('uncertain') or '') + ' / ' + note).strip(' /')
            item['b'] = ''
        item['role'] = '放射点'
    return item

# Layout-aware image preparation. Explicit operator-supplied horizontal ranges
# are the sole source for each reconstructed column; no pixels from F enter B.
COLUMN_KEYS = [('point','点名'),('b','B'),('f','F'),('s','S')]


DEFAULT_COLS = {'point':(10,25),'b':(25,33),'f':(33,41),'s':(41,49)}

def column_layout(image, areas):
    """Return (labelled image, individual cropped columns). Percentages refer to the selected page crop."""
    if image.width < 30 or image.height < 30:raise ValueError('画像が小さすぎます')
    pieces = {}
    max_height=image.height
    for key, label in COLUMN_KEYS:
        lo,hi=areas[key]
        if not (0 <= lo < hi <= 100):raise ValueError(label+'の左右位置が不正です')
        x0=int(image.width*lo/100);x1=max(x0+1,int(image.width*hi/100))
        pieces[key]=image.crop((x0,0,x1,max_height))
    # Exactly one independent image strip for each field, bounded by strong vertical dividers.
    # Keep y coordinates unchanged and normalize each column to equal width.
    strip_w=max(170,min(380,round(image.width*.22)))
    topbar=58;gap=15
    canvas=Image.new('RGB',(strip_w*4+gap*5,max_height+topbar+22),'white')
    dr=ImageDraw.Draw(canvas)
    col_colors={'point':'#2563eb','b':'#c2410c','f':'#047857','s':'#7c3aed'}
    for k,(key,label) in enumerate(COLUMN_KEYS):
        x=gap+k*(strip_w+gap)
        part=pieces[key]
        # resize only X to preserve row alignment; keep height untouched
        part=part.resize((strip_w, max_height),Image.Resampling.BICUBIC)
        canvas.paste(part,(x,topbar))
        dr.rectangle((x-2,topbar-2,x+strip_w+1,topbar+max_height+1),outline=col_colors[key],width=4)
        dr.rectangle((x,2,x+strip_w,topbar-8),fill=col_colors[key])
        dr.text((x+10,14),{'point':'POINT','b':'B ONLY','f':'F ONLY','s':'S ONLY'}[key],fill='white')
    return canvas,pieces

def layout_overlay(image,areas):
    im=image.copy().convert('RGB');d=ImageDraw.Draw(im)
    palette={'point':'#2563eb','b':'#c2410c','f':'#047857','s':'#7c3aed'}
    for key,_ in COLUMN_KEYS:
        x0=int(image.width*areas[key][0]/100);x1=int(image.width*areas[key][1]/100)
        d.rectangle((x0,0,x1,image.height-1),outline=palette[key],width=max(2,image.width//250))
    return im


# v1.1: Rotate the actual pixel data before assigning horizontal row bands.
# Positive user angles mean clockwise rotation; PIL uses counterclockwise.
def deskew_image(image, clockwise_degrees):
    angle=float(clockwise_degrees)
    if not -15.0 <= angle <= 15.0:
        raise ValueError('補正角度は-15〜+15度にしてください')
    if abs(angle)<0.00001:
        return image.copy()
    return image.convert('RGB').rotate(-angle, resample=Image.Resampling.BICUBIC,
                                       expand=True, fillcolor=(255,255,255))

# v0.9: independent, hard-routed field OCR. The response to an F-only
# request is never parsed into the B field (or vice versa).
def row_bands(image, count, first_pct, last_pct):
    if count < 1 or count > 100 or not 0 <= first_pct < last_pct <= 100:
        raise ValueError('行数または行位置が正しくありません')
    h=image.height
    centers=[h*(first_pct+(last_pct-first_pct)*(i/(count-1) if count>1 else .5))/100 for i in range(count)]
    spacing=(centers[1]-centers[0]) if count>1 else h*.08
    half=max(5,spacing*.45)
    return [(max(0,int(y-half)),min(h,int(y+half))) for y in centers]

def custom_row_bands(image, positions):
    """Generate independent row crop bands for non-uniform handwritten row spacing.
    Positions are percentages of the *deskewed, cropped* image height.
    """
    vals=[float(v) for v in positions]
    if not vals or len(vals)>100 or any(not 0<=v<=100 for v in vals):
        raise ValueError('行位置は0〜100%の範囲で指定してください')
    if any(vals[i]>=vals[i+1] for i in range(len(vals)-1)):
        raise ValueError('行位置は上から下へ昇順にしてください。同じ位置も指定できません')
    height=image.height
    centers=[v*height/100 for v in vals]
    bands=[]
    for i,y in enumerate(centers):
        before=y-centers[i-1] if i else ((centers[1]-y) if len(centers)>1 else height*.07)
        after=centers[i+1]-y if i<len(centers)-1 else ((y-centers[i-1]) if len(centers)>1 else height*.07)
        top=max(0,round(y-0.46*before));bottom=min(height,round(y+0.46*after))
        bands.append((int(top),int(max(top+1,bottom))))
    return bands


def preview_thumbnail(img, max_width=850, max_height=640):
    view=img.copy()
    view.thumbnail((max_width,max_height),Image.Resampling.LANCZOS)
    return view

def make_cell_strip(image, area, bands, field):
    """Compact visual audit of rows; OCR itself uses small high-resolution batches."""
    return make_ocr_batch(image,area,bands,field,0,len(bands),audit=True)


def make_ocr_batch(image,area,bands,field,start,end,audit=False):
    """Crop only the requested field and rows, with safe margins and readable scaling.
    Each batch has at most four rows for the AI; this avoids 24-row vision downsampling.
    The numbered label lies outside the OCR cell in a separate grey band.
    """
    x0=round(image.width*area[0]/100);x1=round(image.width*area[1]/100)
    if not 0<=x0<x1<=image.width:raise ValueError(field+'の列範囲が不正です')
    count=end-start
    if count<1:raise ValueError('empty OCR batch')
    cell_h=150 if not audit else 100
    width=500 if not audit else 420
    canvas=Image.new('RGB',(width,54+count*cell_h),'white')
    d=ImageDraw.Draw(canvas)
    d.text((14,12),f'ONLY {field.upper()} / ROWS {start+1}-{end}',fill='#111111')
    for j,i in enumerate(range(start,end)):
        top,bottom=bands[i]
        cropped=image.crop((x0,top,x1,max(top+1,bottom))).convert('RGB')
        # Upscale small scan crops; preserve x-y proportions and do not invent characters.
        cropped.thumbnail((width-100,cell_h-14),Image.Resampling.LANCZOS)
        if cropped.width<170 and cropped.height<cell_h-18:
            factor=min((width-100)/max(1,cropped.width),(cell_h-14)/max(1,cropped.height))
            if factor>1:cropped=cropped.resize((int(cropped.width*factor),int(cropped.height*factor)),Image.Resampling.LANCZOS)
        yy=54+j*cell_h
        d.rectangle((0,yy,width-1,yy+cell_h-1),outline='#555555',width=2)
        d.rectangle((0,yy,62,yy+cell_h-1),fill='#e2e8f0')
        d.text((10,yy+cell_h//2-8),f'{i+1:02}',fill='#111111')
        canvas.paste(cropped,(76,yy+(cell_h-cropped.height)//2))
    return canvas


def read_ocr_batches(image,model,field,area,bands,batch_size=4,call=None):
    """Return field values in fixed row order. No inference or cross-column assignments."""
    if call is None:
        import requests
        call=requests.post
    values=['']*len(bands)
    for start in range(0,len(bands),batch_size):
        end=min(len(bands),start+batch_size)
        picture=make_ocr_batch(image,area,bands,field,start,end)
        out=io.BytesIO();picture.save(out,'PNG')
        prompt=(f'You are copying ONLY handwritten {field.upper()} values from a surveying notebook. '
                f'This small image has EXACTLY {end-start} rows, ROWS {start+1}-{end}. '
                'Copy what is visibly written inside each white row box. '
                'If no ink is present return empty string. Do NOT guess, calculate, repeat values, '
                'or read neighbouring rows or other columns. '
                'A column label and row numbers in grey are NOT data. '
                'Return JSON with values list: '
                '{"values":[{"row":1,"value":""}]}; use the printed absolute row numbers.')
        res=call('http://127.0.0.1:11434/api/chat',json={
            'model':model,'stream':False,'format':'json',
            'messages':[{'role':'user','content':prompt,'images':[base64.b64encode(out.getvalue()).decode('ascii')]}],
            'options':{'temperature':0}},timeout=900)
        res.raise_for_status()
        body=res.json().get('message',{}).get('content','')
        match=re.search(r'\{.*\}',body,re.S)
        parsed=json.loads(match.group(0) if match else body)
        arr=parsed.get('values',[])
        if not isinstance(arr,list):raise ValueError(f'{field}列の応答が不正です')
        seen=set()
        for item in arr:
            if not isinstance(item,dict):continue
            try:row=int(item.get('row',0))
            except (ValueError,TypeError):continue
            if start+1<=row<=end and row not in seen:
                val=item.get('value','')
                values[row-1]='' if val is None else str(val).strip()
                seen.add(row)
    return values


def independently_read_columns(image, mode, model, areas, row_count, first_pct, last_pct, turning_row=None, row_positions=None):
    bands=custom_row_bands(image,row_positions) if row_positions is not None else row_bands(image,row_count,first_pct,last_pct)
    values={field:read_ocr_batches(image,model,field,areas[field],bands) for field,_ in COLUMN_KEYS}
    # A suspect result is not silently accepted as clean survey data.
    suspects=[]
    for field,seq in values.items():
        nonempty=[v for v in seq if v]
        if len(nonempty)>=6 and len(set(nonempty))<=2:
            suspects.append(field.upper()+'列の読取値が不自然に反復しています。原本確認必須')
        if field=='point' and any(len(v)>25 for v in nonempty):
            suspects.append('点名の異常に長い文字列を検出。該当行を原本確認')
    pivot=turning_row-1 if turning_row is not None else None
    records=[]
    for i in range(row_count):
        point=values['point'][i];b=values['b'][i];f=values['f'][i];dist=values['s'][i]
        direction='折返し' if pivot is not None and i==pivot else ('復路' if pivot is not None and i>pivot else '往路')
        note='列別・4行以下の分割OCR：原本確認必須'
        if suspects:note+=' / '+'; '.join(suspects)
        if mode==MODE_RADIAL:
            role='折返し点' if i==pivot else '起点' if i==0 else '終点' if i==row_count-1 else '中継点' if b and f else 'バック点' if b else '放射点' if f else '要確認'
            records.append(dict(zip(RADIAL_COLS,[str(i+1),direction,point,role,b,f,dist,'','',note])))
        elif mode==MODE_LOOP:
            records.append(dict(zip(LOOP_COLS,[str(i+1),direction,point,b,f,dist,'','',note])))
        else:raise ValueError('2系列は別方式を使用してください')
    return pd.DataFrame(records,columns=RADIAL_COLS if mode==MODE_RADIAL else LOOP_COLS)

def band_overlay(image, areas, bands):
    canvas=layout_overlay(image,areas)
    d=ImageDraw.Draw(canvas)
    for i,(top,bottom) in enumerate(bands):
        center=(top+bottom)//2
        d.line((0,center,canvas.width,center),fill='#e11d48',width=2)
        d.text((1,max(0,center-15)),str(i+1),fill='#e11d48')
    return canvas

def editable_frame(df):
    """Use consistent text cells so Streamlit never locks mixed-type columns."""
    return df.fillna('').astype(str).replace({'None':'','nan':''})

def ensure_mode_columns(df, mode):
    """Keep all operator edits while supplying absent columns for the selected format."""
    expected=RADIAL_COLS if mode==MODE_RADIAL else LOOP_COLS if mode==MODE_LOOP else DUAL_COLS
    if not isinstance(df, pd.DataFrame):
        df=pd.DataFrame()
    out=df.copy()
    for name in expected:
        if name not in out.columns:
            out[name]=''
    return out.reindex(columns=expected).fillna('')

def classify_radial_values(df):
    """Derive role from B/F presence, not the point-name prefix (SP, T, TP, etc.)."""
    out=ensure_mode_columns(df, MODE_RADIAL)
    roles=[]
    for _, row in out.iterrows():
        b=numeric(row.get('B(m)')) is not None
        f=numeric(row.get('F(m)')) is not None
        recorded=str(row.get('観測区分') or '').strip()
        if recorded in ('起点','折返し点','終点'):
            role=recorded
        elif b and f:role='器械据替点'
        elif f:role='放射点'
        elif b:role='バック点'
        else:role='要確認'
        roles.append(role)
    out['観測区分']=roles
    return out

def commit_edit(previous, edited):
    """Pure commit function, used by UI and regression tests."""
    columns = list(previous.columns)
    if set(columns) != set(edited.columns):
        raise ValueError('編集表の列構成が変わっています')
    fixed = edited.reindex(columns=columns).copy()
    for col in fixed.columns:
        fixed[col] = fixed[col].fillna('').astype(str)
    fixed.reset_index(drop=True,inplace=True)
    if 'No.' in fixed.columns:fixed['No.'] = [str(i) for i in range(1,len(fixed)+1)]
    return fixed

def ollama(image,mode,model,b_stations=None,column_areas=None):
    if column_areas is not None:
        image,_parts=column_layout(image,column_areas)
        layout_rules="\n重要: 画像は利用者が元の野帳から列別に切り出して横に並べ直したものです。画面の「POINT」「B ONLY」「F ONLY」「S ONLY」は互いに完全に独立した領域です。BはB ONLY内の文字だけ、FはF ONLY内の文字だけを転記してください。横方向の隣列の文字を補ってはなりません。すべての列は同じ高さの位置が元野帳の同じ行に対応します。B ONLYが空欄の行はbを空文字にし、Fの値を絶対にbへ移さないでください。列境界が切れた文字は推測せず不明として報告。\n"
    else:layout_rules=''
    b=io.BytesIO();image.save(b,'JPEG',quality=93)
    raw=base64.b64encode(b.getvalue()).decode('ascii')
    import requests
    r=requests.post('http://127.0.0.1:11434/api/chat',json={'model':model,'stream':False,'format':'json','messages':[{'role':'user','content':prompt_for(mode)+layout_rules,'images':[raw]}],'options':{'temperature':0}},timeout=600)
    r.raise_for_status();body=r.json()['message']['content'];m=re.search(r'\{.*\}',body,re.S)
    obj=json.loads(m.group(0) if m else body)
    if not isinstance(obj.get('rows'),list):raise ValueError('AIが期待したJSON形式を返しませんでした。再試行してください。')
    records=[]
    for i,item in enumerate(obj['rows'],1):
        if not isinstance(item,dict):continue
        mm=numeric(item.get('memo_mm'));met=round(mm/1000,3) if mm is not None else None
        if mode==MODE_RADIAL:
            item=normalize_ocr_radial(item,b_stations or ('KBM1','SP.3','KBM2'))
            records.append(dict(zip(RADIAL_COLS,[i,str(item.get('direction') or ''),str(item.get('point') or ''),str(item.get('role') or ''),str(item.get('b') or ''),str(item.get('f') or ''),str(item.get('s') or ''),str(item.get('memo_raw') or ''),met,str(item.get('uncertain') or '')])))
        elif mode==MODE_LOOP:
            records.append(dict(zip(LOOP_COLS,[i,str(item.get('direction') or ''),str(item.get('point') or ''),str(item.get('b') or ''),str(item.get('f') or ''),str(item.get('s') or ''),str(item.get('memo_raw') or ''),met,str(item.get('uncertain') or '')])))
        else:
            records.append(dict(zip(DUAL_COLS,[i,str(item.get('point') or ''),str(item.get('out_b') or ''),str(item.get('out_f') or ''),str(item.get('back_b') or ''),str(item.get('back_f') or ''),str(item.get('out_dh') or ''),str(item.get('back_dh') or ''),str(item.get('s') or ''),str(item.get('memo_raw') or ''),met,str(item.get('uncertain') or '')])))
    result=pd.DataFrame(records,columns=RADIAL_COLS if mode==MODE_RADIAL else LOOP_COLS if mode==MODE_LOOP else DUAL_COLS)
    return classify_loop(result) if mode==MODE_LOOP else result

def upload_image(upload,page):
    data=upload.getvalue()
    if upload.name.lower().endswith('.pdf'):
        with fitz.open(stream=data,filetype='pdf') as doc:
            if doc.needs_pass:raise ValueError('パスワード付きPDFは未対応')
            pix=doc[page-1].get_pixmap(matrix=fitz.Matrix(2.4,2.4),alpha=False)
            img=Image.open(io.BytesIO(pix.tobytes('png'))).convert('RGB')
    else:img=ImageOps.exif_transpose(Image.open(io.BytesIO(data))).convert('RGB')
    img.thumbnail((2400,2400));return img

def xlsx_radial(df,starting_height):
    """Export five linked Excel worksheets; elevations always derive from editable source rows."""
    stream=io.BytesIO();wb=xlsxwriter.Workbook(stream,{'in_memory':True,'strings_to_formulas':False,'strings_to_urls':False});wb.set_calc_mode('auto')
    head=wb.add_format({'bold':1,'font_color':'white','bg_color':'#174668','border':1,'text_wrap':1})
    entry=wb.add_format({'bg_color':'#E9F4FF','border':1})
    entry_num=wb.add_format({'bg_color':'#E9F4FF','border':1,'num_format':'0.000'})
    calc=wb.add_format({'border':1,'num_format':'0.000'})
    signed=wb.add_format({'border':1,'num_format':'+0.000;-0.000;0.000'})
    plain=wb.add_format({'border':1});note=wb.add_format({'border':1,'text_wrap':1})
    title=wb.add_format({'bold':1,'font_size':15,'font_color':'#174668'})
    def sheet(name,headers,caption):
        w=wb.add_worksheet(name);w.merge_range(0,0,0,len(headers)-1,caption,title);w.freeze_panes(3,2);w.set_row(2,26)
        for i,v in enumerate(headers):
            w.write(2,i,v,head)
            w.set_column(i,i,27 if i in (2,3) else 19)
        return w
    src=sheet('野帳再現',RADIAL_COLS,'測標水準｜水色の入力値を修正すると標高と往復差が更新')
    n=len(df)
    for idx,(_,r) in enumerate(df.iterrows()):
        row=idx+3
        for c,k in enumerate(RADIAL_COLS):
            v=r.get(k)
            if c in (4,5,8) and numeric(v) is not None:src.write_number(row,c,numeric(v),entry_num)
            else:src.write(row,c,'' if v is None or pd.isna(v) else v,entry)
    src.write('L3','開始標高(m)',head);src.write_number('L4',float(starting_height),entry_num)
    src.write('L6','KBM1の標高が不明なら仮定0.000m。往復差は同じ基準を使う限り比較可。',note)
    if n:src.autofilter(2,0,n+2,len(RADIAL_COLS)-1)
    cols=['No.','方向','点名','観測区分','B(m)','F(m)','標高(m)','有効器械高(m)','新器械高(m)','確認事項']
    out=sheet('整理データ',cols,'Fはその時点の器械高から標高算出｜同一行のBは次の器械据付へ')
    for i in range(n):
        row=i+3;ex=row+1
        for c,ref in [(0,'A'),(1,'B'),(2,'C'),(3,'D')]:
            out.write_formula(row,c,f'=IF(野帳再現!{ref}{ex}="","",野帳再現!{ref}{ex})',plain)
        for c,ref in [(4,'E'),(5,'F')]:
            out.write_formula(row,c,f'=IF(ISNUMBER(野帳再現!{ref}{ex}),野帳再現!{ref}{ex},"")',calc)
        if i==0:
            # starting benchmark can contain F only when input is inconsistent: never mask it
            out.write_formula(row,6,f'=IF(AND(F{ex}="",ISNUMBER(野帳再現!$L$4)),野帳再現!$L$4,"")',calc)
            out.write_formula(row,8,f'=IF(AND(ISNUMBER(G{ex}),ISNUMBER(E{ex})),ROUND(G{ex}+E{ex},3),"")',calc)
            out.write_formula(row,7,f'=IF(E{ex}="","",I{ex})',calc)
        else:
            prev=ex-1
            out.write_formula(row,6,f'=IF(AND(ISNUMBER(H{prev}),ISNUMBER(F{ex})),ROUND(H{prev}-F{ex},3),"")',calc)
            out.write_formula(row,8,f'=IF(E{ex}="","",IF(ISNUMBER(G{ex}),ROUND(G{ex}+E{ex},3),""))',calc)
            out.write_formula(row,7,f'=IF(E{ex}="",IF(ISNUMBER(H{prev}),H{prev},""),I{ex})',calc)
        out.write_formula(row,9,f'=IF(C{ex}="","",IF(G{ex}="","標高未確定",IF(AND(E{ex}<>"",I{ex}=""),"器械高要確認","原本と照合")))',note)
    outlast=n+3
    names=[]
    for _,r in df.iterrows():
        val=str(r.get('点名') or '').strip()
        if val and val not in names:names.append(val)
    compare=sheet('点別標高比較',['点名','往路該当件数','往路標高(m)','復路該当件数','復路標高(m)','往路−復路(m)','差の絶対値(m)','判定'],'SPなど各点名の往路標高と復路標高を比較｜野帳修正に連動')
    for i,name in enumerate(names):
        rr=i+3;er=rr+1;compare.write(rr,0,name,entry)
        for t,direction in [(1,'往路'),(3,'復路')]:
            compare.write_formula(rr,t,f'=COUNTIFS(整理データ!$C$4:$C${outlast},$A{er},整理データ!$B$4:$B${outlast},"{direction}")',plain)
        for target,counter,direction in [(2,'B','往路'),(4,'D','復路')]:
            compare.write_formula(rr,target,f'=IF({counter}{er}<>1,"",IF(COUNTIFS(整理データ!$C$4:$C${outlast},$A{er},整理データ!$B$4:$B${outlast},"{direction}",整理データ!$G$4:$G${outlast},">=-1000000")=1,SUMIFS(整理データ!$G$4:$G${outlast},整理データ!$C$4:$C${outlast},$A{er},整理データ!$B$4:$B${outlast},"{direction}"),""))',calc)
        compare.write_formula(rr,5,f'=IF(AND(ISNUMBER(C{er}),ISNUMBER(E{er})),ROUND(C{er}-E{er},3),"")',signed)
        compare.write_formula(rr,6,f'=IF(ISNUMBER(F{er}),ABS(F{er}),"")',calc)
        compare.write_formula(rr,7,f'=IF(OR(B{er}<>1,D{er}<>1),"未対応・重複候補",IF(F{er}="","標高要確認",IF(ABS(F{er})<0.0005,"一致","標高差あり")))',note)
    sums=sheet('往復検算',['項目','計算値(m)','説明'],'往復閉合差｜折返しKBM2と帰着KBM1の標高を照合')
    last=n+3
    # Start/end reference the first station name in the editable source sheet.
    # Turning point is identified by user-confirmed direction, not by literal KBM2.
    formulas=[('開始標高','=IF(ISNUMBER(野帳再現!L4),野帳再現!L4,"")','野帳再現!L4を変更'),
        ('折返点標高',f'=IF(COUNTIF(整理データ!B4:B{last},"折返し")<>1,"",IF(COUNTIFS(整理データ!B4:B{last},"折返し",整理データ!G4:G{last},">=-1000000")=1,SUMIFS(整理データ!G4:G{last},整理データ!B4:B{last},"折返し"),""))','「方向」欄で折返しを指定した行'),
        ('復路帰着標高',f'=IF(AND(整理データ!C{last}=整理データ!C4,整理データ!B{last}="復路",ISNUMBER(整理データ!G{last})),整理データ!G{last},"")','最終行が開始点と同じである場合のみ'),
        ('往復閉合差','=IF(AND(ISNUMBER(B4),ISNUMBER(B6)),ROUND(B6-B4,3),"")','帰着−開始'),
        ('往復閉合差絶対値','=IF(ISNUMBER(B7),ABS(B7),"")','許容差適否は別判定')]
    for i,(label,formula,comment) in enumerate(formulas,3):
        sums.write(i,0,label,plain);sums.write_formula(i,1,formula,signed);sums.write(i,2,comment,note)
    sums.set_column(2,2,66)
    instructions=sheet('使い方と注意',['項目','説明'],'測標水準｜放射観測に対応した数式仕様')
    texts=[('3種の野帳選択','通常往復・二系列・測標水準を人が選択する。'),('測標水準の計算','FのみのSPは放射点。前の器械高−Fで標高計算し、次の点へ連鎖しない。'),('中継点','BとFの両方がある点は、Fで点標高を出した後にBを足して次の器械高を設定。'),('往復標高差','往路点標高−復路点標高。符号付き0.000m、絶対値も別表示。'),('開始標高','野帳再現!L4 が仮定0.000m。既知標高があれば修正する。'),('修正連動','野帳再現のB/Fや測点名・方向を変更すれば他のシートが再計算。行の追加・削除はアプリから再出力。'),('OCR注意','記載数値は暫定認識。訂正線と小数点、SP3やKBM2のB/Fは原本で必ず照合。'),('対応判定','同じ点名が同方向に複数ある場合は合算せず未確定。'),('閉合差','往復閉合差はKBM1帰着標高−開始標高。放射点の高低差を単純合計しない。'),('安全','業務データの私有PC持出し可否は所属組織のルールに従う。')]
    for i,(name,detail) in enumerate(texts,3):instructions.write(i,0,name,plain);instructions.write(i,1,detail,note)
    instructions.set_column(1,1,116)
    wb.close();return stream.getvalue()

def xlsx_bytes(df,mode,legs=None,summary=None):
    """All results are live Excel formulas referencing editable source sheet."""
    stream=io.BytesIO()
    wb=xlsxwriter.Workbook(stream,{'in_memory':True,'strings_to_formulas':False,'strings_to_urls':False})
    wb.set_calc_mode('auto')
    hdr=wb.add_format({'bold':True,'font_color':'white','bg_color':'#164B70','border':1,'text_wrap':True,'valign':'vcenter'})
    cell=wb.add_format({'border':1,'valign':'vcenter'})
    editable=wb.add_format({'border':1,'bg_color':'#E9F4FF','valign':'vcenter'})
    num=wb.add_format({'border':1,'num_format':'0.000'})
    signed=wb.add_format({'border':1,'num_format':'+0.000;-0.000;0.000'})
    warn=wb.add_format({'border':1,'bg_color':'#FFF2C7','text_wrap':True})
    title=wb.add_format({'bold':True,'font_size':15,'font_color':'#164B70'})
    subtitle=wb.add_format({'font_color':'#566573','italic':True})
    def make(name,cols,caption):
        w=wb.add_worksheet(name);w.freeze_panes(3,2)
        w.merge_range(0,0,0,max(1,len(cols)-1),caption,title)
        w.set_row(2,26)
        for j,col in enumerate(cols):
            w.write(2,j,col,hdr)
            width=28 if ('確認' in col or '備考' in col) else 20 if ('測点' in col or '起点' in col or '終点' in col) else 17
            w.set_column(j,j,width)
        return w
    def write_entry(w,row,col,v,colname):
        n=numeric(v) if ('(m)' in colname or colname in ('B(m)','F(m)')) else None
        if n is not None:w.write_number(row,col,n,editable if '(m)' not in colname else num)
        else:w.write(row,col,'' if v is None or pd.isna(v) else str(v),editable)
    raw=make('野帳再現',list(df.columns),'野帳再現｜水色の入力値を修正すると他シートが連動')
    for i,row in enumerate(df.itertuples(index=False,name=None),3):
        for j,v in enumerate(row):write_entry(raw,i,j,v,str(df.columns[j]))
    n=len(df)
    if n:raw.autofilter(2,0,n+2,len(df.columns)-1)
    raw.write(n+4,0,'編集時の注意',title)
    raw.write(n+5,0,'入力行の値・測点名・方向を編集すると他シートの計算値も変わります。行の挿入や削除はアプリから再出力してください。',subtitle)
    if mode==MODE_LOOP:
        cols=['区間No.','方向','起点','終点','起点B(m)','終点F(m)','区間高低差(m)','逆方向の対応区間数','逆方向高低差(m)','区間往復差(m)','判定']
        detail=make('整理データ',cols,'整理データ｜区間高低差と逆方向の往復差（野帳再現と連動）')
        # row 4 onward: previous row source and next row source
        for i in range(max(0,n-1)):
            row=i+3;er=row+1
            prev=4+i;cur=5+i  # Excel row indices on source sheet
            detail.write_formula(row,0,f'=IF(OR(野帳再現!C{prev}="",野帳再現!C{cur}=""),"",ROW()-3)',cell)
            detail.write_formula(row,1,f'=IF(野帳再現!B{cur}="折返し","往路",IF(野帳再現!B{cur}="","",野帳再現!B{cur}))',cell)
            detail.write_formula(row,2,f'=IF(野帳再現!C{prev}="","",野帳再現!C{prev})',cell)
            detail.write_formula(row,3,f'=IF(野帳再現!C{cur}="","",野帳再現!C{cur})',cell)
            for j,srccol,sourcerow in [(4,'D',prev),(5,'E',cur)]:
                detail.write_formula(row,j,f'=IF(ISNUMBER(野帳再現!{srccol}{sourcerow}),野帳再現!{srccol}{sourcerow},"")',num)
            detail.write_formula(row,6,f'=IF(AND(ISNUMBER(E{er}),ISNUMBER(F{er})),ROUND(E{er}-F{er},3),"")',signed)
        end=n+2 # last detail row when n>=2: row n+2
        for i in range(max(0,n-1)):
            row=i+3;er=row+1
            # count opposite-direction reverse match, guard against ambiguous repeats
            detail.write_formula(row,7,f'=IF(OR(B{er}="",C{er}="",D{er}=""),"",COUNTIFS($B$4:$B${end},IF(B{er}="往路","復路","往路"),$C$4:$C${end},D{er},$D$4:$D${end},C{er}))',cell)
            # SUMIFS reverse segment, only if exactly one AND target value numeric
            detail.write_formula(row,8,f'=IF(H{er}<>1,"",IF(COUNTIFS($B$4:$B${end},IF(B{er}="往路","復路","往路"),$C$4:$C${end},D{er},$D$4:$D${end},C{er},$G$4:$G${end},">=-1000000")=1,SUMIFS($G$4:$G${end},$B$4:$B${end},IF(B{er}="往路","復路","往路"),$C$4:$C${end},D{er},$D$4:$D${end},C{er}),""))',signed)
            detail.write_formula(row,9,f'=IF(AND(ISNUMBER(G{er}),ISNUMBER(I{er})),ROUND(G{er}+I{er},3),"")',signed)
            detail.write_formula(row,10,f'=IF(H{er}="","未入力",IF(H{er}=0,"対応なし",IF(H{er}>1,"複数候補",IF(J{er}="","高低差要確認",IF(ABS(J{er})<0.0005,"一致","往復差あり")))))',warn)
        if n>1:detail.autofilter(2,0,n+1,len(cols)-1)
        summary_ws=make('往復検算',['項目','値(m)','備考'],'往復検算｜元データ修正に連動した合計・閉合差')
        items=[('往路高低差合計',f'=IF(COUNTIFS(整理データ!B4:B{end},"往路")=COUNTIFS(整理データ!B4:B{end},"往路",整理データ!G4:G{end},">=-1000000"),SUMIF(整理データ!B4:B{end},"往路",整理データ!G4:G{end}),"")','往路の全区間が計算可能な場合のみ'),
            ('復路高低差合計',f'=IF(COUNTIFS(整理データ!B4:B{end},"復路")=COUNTIFS(整理データ!B4:B{end},"復路",整理データ!G4:G{end},">=-1000000"),SUMIF(整理データ!B4:B{end},"復路",整理データ!G4:G{end}),"")','復路の全区間が計算可能な場合のみ'),
            ('往復閉合差','=IF(AND(ISNUMBER(B4),ISNUMBER(B5)),ROUND(B4+B5,3),"")','往路合計＋復路合計'),
            ('閉合差絶対値','=IF(ISNUMBER(B6),ABS(B6),"")','許容差への適否判定は行いません')]
        for idx,(label,formula,note) in enumerate(items,3):
            summary_ws.write(idx,0,label,cell);summary_ws.write_formula(idx,1,formula,signed);summary_ws.write(idx,2,note,cell)
        pair=make('往復対応',['往路区間','往路始点','往路終点','往路高低差(m)','復路対応件数','復路高低差(m)','往復差(m)','判定'],'往復対応｜同一区間を逆方向で突き合わせ（数式連動）')
        for i in range(max(0,n-1)):
            row=i+3;er=row+1
            source=er
            pair.write_formula(row,0,f'=IF(整理データ!B{source}="往路",整理データ!A{source},"")',cell)
            for col,src in [(1,'C'),(2,'D'),(3,'G'),(4,'H'),(5,'I'),(6,'J')]:
                letter=chr(ord('A')+col)
                pair.write_formula(row,col,f'=IF($A{er}="","",整理データ!{src}{source})',signed if col in (3,5,6) else cell)
            pair.write_formula(row,7,f'=IF($A{er}="","",IF(E{er}=0,"復路なし",IF(E{er}>1,"複数候補",IF(G{er}="","確認必要",IF(ABS(G{er})<0.0005,"一致","往復差あり")))))',warn)
        if n>1:pair.autofilter(2,0,n+1,7)
    else:
        cols=['No.','測点名','往路B(m)','往路F(m)','往路高低差(m)','往路野帳高低差(m)','往路差(m)',
              '復路B(m)','復路F(m)','復路高低差(m)','復路野帳高低差(m)','復路差(m)','往復差(m)','確認事項']
        detail=make('整理データ',cols,'2系列｜野帳再現の往路・復路B/Fを参照して自動計算')
        for i in range(n):
            row=i+3;er=row+1;source=er
            for j,col in [(0,'A'),(1,'B'),(2,'C'),(3,'D'),(5,'G'),(7,'E'),(8,'F'),(10,'H'),(13,'L')]:
                detail.write_formula(row,j,f'=IF(野帳再現!{col}{source}="","",野帳再現!{col}{source})',num if j in (2,3,5,7,8,10) else cell)
            for target,bcol,fcol in [(4,'C','D'),(9,'H','I')]:
                detail.write_formula(row,target,f'=IF(AND(ISNUMBER({bcol}{er}),ISNUMBER({fcol}{er})),ROUND({bcol}{er}-{fcol}{er},3),"")',signed)
            detail.write_formula(row,6,f'=IF(AND(ISNUMBER(E{er}),ISNUMBER(F{er})),ROUND(E{er}-F{er},3),"")',signed)
            detail.write_formula(row,11,f'=IF(AND(ISNUMBER(J{er}),ISNUMBER(K{er})),ROUND(J{er}-K{er},3),"")',signed)
            detail.write_formula(row,12,f'=IF(AND(ISNUMBER(E{er}),ISNUMBER(J{er})),ROUND(E{er}+J{er},3),"")',signed)
        if n:detail.autofilter(2,0,n+2,len(cols)-1)
    info=make('使い方と注意',['項目','内容'],'Ver.0.5｜数式連動仕様と注意点')
    guidance=[('入力元','野帳再現シートの水色セルを修正。その他のシートは自動更新される。'),
      ('往復野帳','起点B−次行F＝区間高低差。折返し点への到着は往路、そこから出る区間は復路。'),
      ('区間往復差','往路 A→B と復路 B→A を照合。往路高低差＋復路高低差＝往復差。'),
      ('対応判定','対応候補なし、または重複候補がある場合は差を確定せず、確認を促す。'),
      ('2系列型','同じ行の往路B−往路F、復路B−復路F。往復差は両者の和（実方向は原本確認）。'),
      ('行編集','行の追加・削除が必要になったら、アプリ画面に戻ってExcelを再出力。既存行の値の修正は連動。'),
      ('単位','備考のmmの誤差はm換算、小数第3位表示。'),
      ('精度','OCRは検証前。測量成果には必ず原本との照合と別途適切な検算が必要。')]
    for i,(k,v) in enumerate(guidance,3):info.write(i,0,k,cell);info.write(i,1,v,cell)
    info.set_column(1,1,100)
    wb.close()
    return stream.getvalue()

