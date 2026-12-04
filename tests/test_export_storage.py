from io import BytesIO
from openpyxl import load_workbook
from test_methodology_v2 import app, check, set_rate

def test_storage_in_a2020_on_economy_only():
    at=app()
    b=at.session_state['blocks_df'].copy();b.loc[0,'S кладовых, м2']=10;at.session_state['blocks_df']=b
    at.session_state['tep_store']['УБ 1']['Объем здания ниже 0, м3']=20
    set_rate(at,'block_rates','A.20.20',100);set_rate(at,'block_rates','A.—',50)
    data=check(at)
    assert data['item']['A.20.20']==[2000] and data['item']['A.—']==[500]
    wb=load_workbook(BytesIO(data['excel']))
    econ=wb['Экономика проекта']
    row=next(r for r in econ.iter_rows() if r[3].value=='Конструкции подземной части')
    assert row[4].data_type=='f' and '+' in row[4].value
    assert not any(r[3].value=='Кладовые (перегородки, отделка)' for r in econ.iter_rows())
    budget=wb['Бюджет по статьям']
    codes=[r[0] for r in budget.iter_rows(values_only=True)]
    assert 'A.20.20' in codes and 'A.—' in codes

def test_parking_only_report():
    at=app();b=at.session_state['blocks_df'].copy()
    b.loc[0,'Тип блока']='Наземный/Многоуровневый паркинг';b.loc[0,'Наземный/Многоуровневый паркинг, м/м']=100
    at.session_state['blocks_df']=b
    check(at)
