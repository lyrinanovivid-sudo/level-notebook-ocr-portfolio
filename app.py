import io, json, re, base64, hashlib
from datetime import datetime
from decimal import Decimal
import requests
import streamlit as st
import pandas as pd
import fitz
from PIL import Image, ImageOps, ImageDraw, ImageFont
import xlsxwriter
import streamlit.components.v1 as components

st.set_page_config(page_title='水準野帳OCR v1.6.2',page_icon='📐',layout='wide')
st.title('📐 水準野帳OCR ローカル版 v1.6.2')
st.caption('野帳形式を人が指定 → ローカルAIで転記 → 原本確認・修正 → Excel（野帳再現＋整理データ）')
st.warning('OCR結果は未確定の転記候補。測量成果への利用前に元の野帳と全数照合してください。')
from core import *
DRAG_COMPONENT = components.declare_component('notebook_drag_editor', path=str(__import__('pathlib').Path(__file__).parent / 'drag_editor'))

with st.sidebar:
    st.header('野帳の形式を選択')
    mode=st.radio('読取パターン',options=[MODE_LOOP,MODE_DUAL,MODE_RADIAL],index=0,help='画像の配置を人が判断してからOCRする。')
    st.caption('通常往復：各点を結ぶ。\n\n2系列：1点に2組のB/F。\n\n測標水準：SP等のFのみの放射点を含む。')
    model=st.text_input('Ollama画像対応モデル','gemma3:4b')
    if st.button('Ollama接続確認'):
        try:
            r=requests.get('http://127.0.0.1:11434/api/tags',timeout=5);r.raise_for_status();st.success('接続OK')
        except Exception as e:st.error(str(e))

if 'mode' not in st.session_state:st.session_state.mode=mode
if 'data' not in st.session_state:st.session_state.data=pd.DataFrame(columns=LOOP_COLS)
if st.session_state.mode!=mode:
    st.session_state.mode=mode;st.session_state.data=pd.DataFrame(columns=RADIAL_COLS if mode==MODE_RADIAL else LOOP_COLS if mode==MODE_LOOP else DUAL_COLS)
    st.session_state.edit_key=st.session_state.get('edit_key',0)+1

st.info('読み取り方式：'+('FのみのSPは放射観測。BとFを併記した点で器械高を更新し、各点の往復標高差を比較。' if mode==MODE_RADIAL else '1行のBと次の行のFから区間差を計算。' if mode==MODE_LOOP else '同じ測点のB/Fを2系列で認識。'))
if mode==MODE_LOOP:
    if st.button('📋 今回のKBM1往復野帳サンプルを表示'):
        st.session_state.data=preset();st.session_state.edit_key=st.session_state.get('edit_key',0)+1
        st.warning('サンプルの一部手書き数値・訂正値は暫定転記です。原本で必ず確認してください。')

if mode==MODE_RADIAL:
    if st.button('📋 測標水準サンプル（KBM1→KBM2→KBM1）を表示'):
        st.session_state.data=radial_preset();st.session_state.edit_key=st.session_state.get('edit_key',0)+1
        st.warning('手書き数字の暫定転記。特にSP.3とKBM2周辺を原本で確認してください。')
    station_text=st.text_input('B観測のある点名（旧方式でのみ使用）','',help='今回の記録ではSP.1 / SP.2 / SP.4はFのみ。別の野帳ではこの欄を変更してください。')
    b_stations=[x.strip() for x in station_text.replace('，',',').split(',') if x.strip()]
    start_height=st.number_input('KBM1開始標高(m)｜不明なら仮定0.000m',value=0.0,format='%.3f')
else:start_height=0.0
upload=st.file_uploader('野帳のPDF・JPG・PNGを選択',type=['pdf','png','jpg','jpeg'])
if upload is not None:
    pages=1
    if upload.name.lower().endswith('.pdf'):
        with fitz.open(stream=upload.getvalue(),filetype='pdf') as doc:pages=len(doc)
    page=st.number_input('PDFページ',min_value=1,max_value=max(1,pages),value=1) if pages>1 else 1
    img=upload_image(upload,int(page))
    st.markdown('### 🖱️ PDF上の線をドラッグして調整（Ver.1.5）')
    st.caption('横線は文字の中心に合わせてね。AIへは各列を4行以下に分けて送信します。原本との照合は必須です。')
    view_col, controls_col=st.columns([1.55,1], gap='medium')
    with controls_col:
        st.markdown('**① 元画像の切り抜きと回転**')
        c1,c2=st.columns(2)
        with c1:
            left=st.slider('左端 %',0,80,5,key='v15_crop_left')
            right=st.slider('右端 %',20,100,95,key='v15_crop_right')
        with c2:
            top=st.slider('上端 %',0,90,40,key='v15_crop_top')
            bottom=st.slider('下端 %',10,100,96,key='v15_crop_bottom')
        if left>=right or top>=bottom:
            st.error('切り抜き範囲が逆です。');st.stop()
        crop=img.crop((int(img.width*left/100),int(img.height*top/100),int(img.width*right/100),int(img.height*bottom/100)))
        tilt=st.slider('画像の回転角度（度）',-15.0,15.0,0.0,0.1,format='%.1f°',key='v15_deskew')
        crop=deskew_image(crop,tilt)
        st.markdown('**② 列の境界と行中心**')
        use_column=st.checkbox('列ごとに独立してOCR（推奨）',value=True,key='v15_use_column')
        independent=st.checkbox('セルを列別・行別にAI解析',value=(mode!=MODE_DUAL),disabled=(mode==MODE_DUAL or not use_column),key='v15_independent')
        count=int(st.number_input('読み取る行数',min_value=1,max_value=100,value=23 if mode==MODE_RADIAL else 11,step=1,key='v15_count'))
        turning_row=int(st.number_input('折返し行番号',min_value=1,max_value=count,value=min(12,count),key='v15_turn'))
        st.caption('ドラッグ確定後、列境界・行位置がこの欄に反映されます。調整値はAIの読み取りと共通です。')
        st.markdown('**操作方法**')
        st.caption('縦線を左右に移動／赤い線を上下に移動。線の端の丸い取っ手をつかむと操作しやすいよ。')
        if st.button('↩️ 線位置を初期配置に戻す',key='v15_reset'):
            st.session_state.pop('v15_geometry',None)
            st.session_state.pop('v15_sig',None)
            st.rerun()
    signature=(hashlib.sha256(upload.getvalue()).hexdigest()[:16],int(page),left,right,top,bottom,round(tilt,1),count)
    if st.session_state.get('v15_sig')!=signature:
        st.session_state.v15_sig=signature
        st.session_state.v15_geometry={'edges':[10.0,25.0,33.0,41.0,49.0],
            'rows':[round(10+80*i/max(1,count-1),3) for i in range(count)]}
    geometry=st.session_state.v15_geometry
    edges=[float(x) for x in geometry['edges']]
    positions=[float(y) for y in geometry['rows']]
    areas=dict(zip(('point','b','f','s'),[(edges[j],edges[j+1]) for j in range(4)]))
    boundaries_valid=all(edges[j]+0.5<edges[j+1] for j in range(4))
    bands=custom_row_bands(crop,positions)
    with view_col:
        st.markdown('**原本プレビュー：直接ドラッグ可能**')
        preview=preview_thumbnail(crop,max_width=1000,max_height=920)
        buff=io.BytesIO();preview.save(buff,format='PNG')
        img_b64=base64.b64encode(buff.getvalue()).decode('ascii')
        result=DRAG_COMPONENT(image=img_b64, edges=edges, rows=positions,
            width_px=preview.width,height_px=preview.height,
            key='drag_'+signature[0]+'_'+str(page), default=None)
        if isinstance(result,dict) and 'edges' in result and 'rows' in result:
            try:
                new_edges=[round(float(x),3) for x in result['edges']]
                new_rows=[round(float(x),3) for x in result['rows']]
                if len(new_edges)==5 and len(new_rows)==count and all(0<=v<=100 for v in new_edges+new_rows) and all(new_edges[i]+0.5<new_edges[i+1] for i in range(4)) and all(new_rows[i]<new_rows[i+1] for i in range(count-1)):
                    if any(abs(a-b)>0.005 for a,b in zip(edges,new_edges)) or any(abs(a-b)>0.005 for a,b in zip(positions,new_rows)):
                        st.session_state.v15_geometry={'edges':new_edges,'rows':new_rows}
                        st.rerun()
            except (ValueError,TypeError,KeyError):
                st.warning('線位置の更新値が不正なため、直前の配置を保持したよ。')
        st.caption('青：点名左／橙：点名・B境界／緑：B・F境界／紫：F・S境界・S右／赤：行中心')
    with controls_col:
        st.markdown('**現在の線位置（％）**')
        for name,value in zip(['点名の左端','点名／B','B／F','F／S','Sの右端'],edges):
            st.text(f'{name}: {value:.2f}%')
        with st.expander('行位置を数字で確認',expanded=False):
            st.dataframe(pd.DataFrame({'行':range(1,count+1),'中心位置(%)':positions}),hide_index=True,height=250)
        st.caption('PDFは縮小表示。OCRは原本画像を最大4行ずつ分割して読むため、画像全体の縮小による誤読を抑制します。')
    if use_column and boundaries_valid:
        with st.expander('AIへ送る列の切り出し画像を確認',expanded=False):
            splits=st.columns(4)
            for (field,label),holder in zip(COLUMN_KEYS,splits):
                with holder:
                    x0=round(crop.width*areas[field][0]/100);x1=round(crop.width*areas[field][1]/100)
                    st.caption(label)
                    st.image(preview_thumbnail(crop.crop((x0,0,max(x0+1,x1),crop.height)),max_width=160,max_height=270),use_container_width=True)
            if independent:
                chosen=st.selectbox('セル確認に使う列',[x[0] for x in COLUMN_KEYS],format_func=lambda x:dict(COLUMN_KEYS)[x])
                st.image(make_cell_strip(crop,areas[chosen],bands,chosen.upper()),width=350)
    if independent and use_column:
        st.info('位置調整後、プレビューで線が数値の中心と一致するか確認してから解析してね。Bが空欄の測点は空欄のまま扱う。')
    st.markdown('**認識開始**')
    st.write('人が選んだ形式：',mode)
    if not independent and mode==MODE_RADIAL:st.warning('この野帳では独立列OCRを推奨。全体OCRはB/Fを混同しやすいよ。')
    if st.button('🔎 指定した列からAIで読み取る',type='primary',disabled=bool(use_column and not boundaries_valid)):
        with st.spinner('ローカルAI解析中。PC環境により時間がかかる場合があります…'):
            try:
                if independent and use_column:
                    result=independently_read_columns(crop,mode,model,areas,int(count),positions[0],positions[-1],int(turning_row),row_positions=positions)
                else:
                    result=ollama(crop,mode,model,b_stations if mode==MODE_RADIAL else None,areas if use_column else None)
                st.session_state.data=editable_frame(result)
                st.session_state.edit_key=st.session_state.get('edit_key',0)+1
                st.success(f'{len(st.session_state.data)} 行を読み取りました。次に原本と照合してください。')
            except Exception as e:st.error('OCR処理エラー: '+str(e))

st.session_state.data=ensure_mode_columns(st.session_state.data, mode)
st.divider();st.subheader('📝 転記結果を確認・修正')
st.caption('入力したら必ず「✅ 修正を確定」を押してね。空欄のBは空欄のまま保存可能。確定後に検算とExcelが更新されるよ。')
if st.button('＋ 空白行を追加'):
    cols=RADIAL_COLS if mode==MODE_RADIAL else LOOP_COLS if mode==MODE_LOOP else DUAL_COLS
    new={x:'' for x in cols};new['No.']=str(len(st.session_state.data)+1)
    st.session_state.data=pd.concat([st.session_state.data,pd.DataFrame([new])],ignore_index=True)
    st.session_state.edit_key=st.session_state.get('edit_key',0)+1
# The editor is a form. No model rerun can overwrite unsubmitted edits.
with st.form(key=f"edit_form_{mode}_{st.session_state.get('edit_key',0)}"):
    edited=st.data_editor(editable_frame(st.session_state.data),num_rows='dynamic',hide_index=True,use_container_width=True,
        key=f"editor_{st.session_state.get('edit_key',0)}",
        disabled=['No.'],
        column_config={'備考誤差(m)':st.column_config.TextColumn('備考誤差(m)',help='m単位。1mm=0.001と入力'),
          '方向':st.column_config.SelectboxColumn('方向',options=['往路','折返し','復路'],required=False),
          '観測区分':st.column_config.SelectboxColumn('観測区分',options=['起点','バック点','放射点','中継点','折返し点','終点','要確認'],required=False)})
    saved=st.form_submit_button('✅ 修正を確定して再計算',type='primary')
if saved:
    st.session_state.data=commit_edit(st.session_state.data,edited)
    if mode==MODE_RADIAL:st.session_state.data=classify_radial_values(st.session_state.data)
    st.session_state.edit_key=st.session_state.get('edit_key',0)+1
    st.success('修正を保存したよ。下の検算とExcel出力に反映したよ。')
    st.rerun()
working=ensure_mode_columns(st.session_state.data,mode)
if mode==MODE_RADIAL:working=classify_radial_values(working)
if mode==MODE_RADIAL:
    st.caption('観測区分はB/Fの入力値から判定。Fのみ＝放射点、B/F両方＝器械据替点。点名の接頭辞には依存しません。')
issues=validate(working,mode)
for x in issues:st.warning(x)
if mode==MODE_LOOP:
    st.subheader('📏 往路・復路の区間計算')
    legs,summary=calc_loop(working)
    if legs.empty:st.info('観測データを2行以上入力すると区間検算が表示されるよ。')
    else:
        st.dataframe(legs,use_container_width=True,hide_index=True)
        x,y,z=st.columns(3)
        x.metric('往路高低差合計',fmt(summary.get('往路高低差合計(m)'))+' m' if summary.get('往路高低差合計(m)') is not None else '未確定')
        y.metric('復路高低差合計',fmt(summary.get('復路高低差合計(m)'))+' m' if summary.get('復路高低差合計(m)') is not None else '未確定')
        z.metric('往復閉合差',fmt(summary.get('往復閉合差(m)'))+' m' if summary.get('往復閉合差(m)') is not None else '未確定')
        if summary.get('往復閉合差(m)') is not None:
            st.info('閉合差は検算値。許容差への適否判定は観測級・路線長などの条件により異なるため自動判定しません。')
elif mode==MODE_RADIAL:
    legs=None;summary=None
    st.subheader('📐 測標水準：各点の往路・復路標高')
    heights,comp=calc_radial(working,start_height) if len(working) else (pd.DataFrame(columns=['点名','方向','標高(m)']),pd.DataFrame(columns=['点名','往路標高(m)','復路標高(m)','往復標高差(m)']))
    st.dataframe(heights,use_container_width=True,hide_index=True)
    st.subheader('🔁 同じSP等の点別標高差（往路−復路）')
    st.dataframe(comp,use_container_width=True,hide_index=True)
    first_name=str(heights.iloc[0]['点名']) if len(heights) else ''
    end=heights.loc[(heights['点名']==first_name)&(heights['方向']=='復路'),'標高(m)']
    closing=round(end.iloc[-1]-start_height,3) if len(end) and end.iloc[-1] is not None else None
    st.metric('起点帰着閉合差',f'{closing:+.3f} m' if closing is not None else '未確定')
    if closing is not None and abs(closing)>0.01:st.warning('閉合差が大きい候補。原本のB/Fの対応と手書き数値を確認してください。')
else:
    legs=None;summary=None
    st.subheader('📏 往路・復路の系列別検算')
    st.dataframe(calc_dual(working),use_container_width=True,hide_index=True)

st.divider()
if len(working):
    try:
        st.download_button('📥 Excelを保存（数式連動＋往復対応）',data=xlsx_radial(working,start_height) if mode==MODE_RADIAL else xlsx_bytes(working,mode,legs,summary),
             file_name='水準野帳OCR_測標水準_点別標高比較.xlsx' if mode==MODE_RADIAL else '水準野帳OCR_往復整理.xlsx' if mode==MODE_LOOP else '水準野帳OCR_2系列整理.xlsx',
             mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',type='primary')
    except Exception as ex:st.error('Excel作成エラー: '+str(ex))
else:st.info('サンプル表示またはAI読取を実行するとExcelを出力できるよ。')
