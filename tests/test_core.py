import io
import pandas as pd
import openpyxl
from core import *

def test_loop_closure():
    _, result = calc_loop(preset())
    assert result['往路高低差合計(m)'] == -0.1
    assert result['復路高低差合計(m)'] == 0.1
    assert result['往復閉合差(m)'] == 0

def test_radial():
    _, pairs = calc_radial(radial_preset(), 100)
    assert pairs.loc[pairs['点名']=='SP.1','往復標高差(m)'].iloc[0] == 0

def test_classify_roles():
    df = pd.DataFrame([{'点名':'T1','F(m)':'1.0'},{'点名':'SP2','B(m)':'1.0','F(m)':'2.0'}])
    assert classify_radial_values(df)['観測区分'].tolist() == ['放射点','器械据替点']

def test_commit_edit():
    old = preset()
    new = old.copy()
    new.loc[0,'B(m)']='1.001'
    assert commit_edit(old,new).loc[0,'B(m)']=='1.001'

def test_xlsx_loop():
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes(preset(),MODE_LOOP)))
    assert {'野帳再現','整理データ','往復検算'}.issubset(wb.sheetnames)
    assert any(c.data_type=='f' for row in wb['整理データ'] for c in row)

def test_xlsx_radial():
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_radial(radial_preset(),100)))
    assert {'野帳再現','整理データ','点別標高比較'}.issubset(wb.sheetnames)
    assert any(c.data_type=='f' for row in wb['整理データ'] for c in row)

def test_untrusted_cell_is_not_formula():
    df = preset()
    df.loc[1,'測点名']='=1+1'
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes(df,MODE_LOOP)))
    assert any(c.value=='=1+1' and c.data_type=='s' for row in wb['野帳再現'] for c in row)

def test_missing_observation_prevents_closure():
    df = preset()
    df.loc[1,'F(m)']=''
    _, result = calc_loop(df)
    assert result['計算成立'] is False
    assert result['往復閉合差(m)'] is None
