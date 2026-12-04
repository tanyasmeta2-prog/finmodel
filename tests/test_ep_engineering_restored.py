from io import BytesIO
import pandas as pd
from openpyxl import load_workbook
from test_methodology_v2 import app, check, set_rate
import methodology_v2 as m
import review_v3

def test_ep_details_and_mp_aggregate():
    at=app()
    b=at.session_state['blocks_df'].copy();b.loc[0,'S квартир, м2']=1000;at.session_state['blocks_df']=b
    tep=at.session_state['tep_store']['УБ 1'];tep['Кол-во квартир, шт']=10;tep['ИТП / котельная, комплектов на этап']=1
    set_rate(at,'block_rates','D.20.20',3);set_rate(at,'block_rates','D.30.20',2000)
    c=check(at)
    assert c['item']['D.20.20']==[3000] and c['item']['D.30.20']==[2000]
    assert 'D' not in c['item']
    wb=load_workbook(BytesIO(c['excel']))
    codes=[r[0] for r in wb['Бюджет по статьям'].iter_rows(values_only=True)]
    assert 'D.20.20' in codes and 'D.30.20' in codes and 'D' not in codes
    ws=wb['Экономика проекта']
    assert any(r[3].value=='Водоснабжение' for r in ws.iter_rows())
    at.session_state['design_stage']='МП';at.session_state['_stage_seg']='МП'
    set_rate(at,'block_mp_rates','D',4)
    c=check(at);assert c['item']['D']==[4000]
    assert not any(k.startswith('D.') for k in c['item'])

def test_recovery_and_aggregate_preservation():
    class State(dict):
        __getattr__=dict.__getitem__
        __setattr__=dict.__setitem__
    original=m.rates_frame([('D.20.20','Водоснабжение','D','руб/м²','NSA',0)])
    original.loc[0,m.RATE]=123
    current=m.rates_frame([('D','Инженерия','D','руб/м²','NSA',0)])
    current.loc[0,m.RATE]=999
    ss=State(tep_store={'УБ':{}},block_rates={'УБ':current},legacy_rates={'УБ':original},methodology_revision=4)
    catalog=m.stage_catalog([('D.20.20','Водоснабжение','D','руб/м²','NSA',0)])
    review_v3.prepare(ss,['УБ'],catalog)
    assert ss.block_rates['УБ'].set_index('Код').loc['D.20.20',m.RATE]==123
    assert ss.legacy_rates['УБ'].set_index('Код').loc['D',m.RATE]==999
    assert ss.block_mp_rates['УБ'].set_index('Код').loc['D',m.RATE]==0
    review_v3.prepare(ss,['УБ'],catalog)
    assert ss.block_rates['УБ'].set_index('Код').loc['D.20.20',m.RATE]==123
