from io import BytesIO
from openpyxl import load_workbook
from test_methodology_v2 import app, check
import methodology_v2 as m

def test_retaining_wall_grouped_and_code_format():
    at=app()
    for store, code, rate, qty in [('block_g_area','G.10.50',100,None),('block_g_length','G.10.50.01',10,3)]:
        df=at.session_state[store]['УБ 1'].copy()
        df.loc[df['Код']==code,m.RATE]=rate
        if qty is not None: df.loc[df['Код']==code,'Кол-во']=qty
        at.session_state[store]['УБ 1']=df
    b=at.session_state['blocks_df'].copy();b.loc[0,'Площадь участка блока, га']=2;at.session_state['blocks_df']=b
    result=check(at)
    assert result['g']==[230]
    wb=load_workbook(BytesIO(result['excel']),data_only=False)
    det=wb['G и Z — суммы статей']
    codes=[r[1] for r in det.iter_rows(values_only=True)]
    assert codes.index('G.10.50.01')==codes.index('G.10.50')+1
    budget=wb['Бюджет по статьям']
    codes2=[r[0] for r in budget.iter_rows(values_only=True)]
    assert codes2.index('G.10.50.01')==codes2.index('G.10.50')+1
    ws=wb['Экономика проекта']
    rows=[r for r in ws.iter_rows() if r[3].value=='Инженерная подготовка территории']
    assert len(rows)==1
    row=rows[0]
    assert row[1].value==10 and row[2].value==50
    assert row[1].number_format=='0' and row[2].number_format=='0'
    assert 'Подпорные стенки' not in [r[3].value for r in ws.iter_rows()]
    assert '+' in row[4].value and row[4].data_type=='f'
