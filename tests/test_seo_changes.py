from test_methodology_v2 import app, check, set_rate
import methodology_v2 as m

def test_ep_doors_and_engineering():
    at=app()
    b=at.session_state['blocks_df'].copy(); b.loc[0,'S квартир, м2']=1000; at.session_state['blocks_df']=b
    at.session_state['tep_store']['УБ 1']['Кол-во квартир, шт']=10
    for code,rate in [('B.20.30',100),('B.20.30.04',2),('D',3)]: set_rate(at,'block_rates',code,rate)
    c=check(at)
    assert c['item']['B.20.30']==[1000]
    assert c['item']['B.20.30.04']==[2000]
    assert c['item']['D']==[3000]
    assert not any(x.startswith('D.') for x in c['item'])

def test_mp_networks_and_retaining_wall():
    at=app()
    at.session_state['design_stage']='МП';at.session_state['_stage_seg']='МП'
    b=at.session_state['blocks_df'].copy();b.loc[0,'S квартир, м2']=1000;b.loc[0,'Площадь участка блока, га']=2;at.session_state['blocks_df']=b
    df=at.session_state['block_g_mp']['УБ 1'].copy()
    df.loc[df['Код']=='G.30.10',m.RATE]=2
    df.loc[df['Код']=='G.10.50.01',m.RATE]=10
    df.loc[df['Код']=='G.10.50.01','Кол-во']=3
    at.session_state['block_g_mp']['УБ 1']=df
    set_rate(at,'block_mp_rates','B.20.30',4);set_rate(at,'block_mp_rates','D',3)
    c=check(at)
    assert c['g']==[40030]
    assert c['item']['B.20.30']==[4000]
    assert c['item']['D']==[3000]
    restored=at.session_state['_roundtrip']
    assert restored['block_g_mp']['УБ 1'].set_index('Код').loc['G.30.10',m.RATE]==2

def test_project_version_copy_and_save(tmp_path, monkeypatch):
    from streamlit.testing.v1 import AppTest
    import os
    at=AppTest.from_file(str(__import__('pathlib').Path(__file__).resolve().parents[1] / 'app.py'),default_timeout=40).run()
    at.text_input(key='user_name_input').set_value('Тест СЭО')
    at.text_input(key='project_name_input').set_value('Тест версий')
    at.run()
    assert not at.exception
    at.text_input(key='_new_version_name').set_value('Вариант 2').run()
    next(b for b in at.button if b.label=='Создать копию версии').click().run()
    assert not at.exception
    assert at.session_state['version_name_input']=='Вариант 2'
    assert len(at.session_state['version_id'])==32
    assert at.session_state['_confirmed_save_at']

def test_standalone_parking_quantity_reaches_cost_and_revenue():
    at=app()
    df=at.session_state['blocks_df'].copy()
    df.loc[0,'Тип блока']='Наземный/Многоуровневый паркинг'
    df.loc[0,'Наземный/Многоуровневый паркинг, м/м']=120
    at.session_state['blocks_df']=df
    at.run()
    assert not at.exception, [e.message for e in at.exception]
    assert at.session_state['blocks_df'].loc[0,'Наземный/Многоуровневый паркинг, м/м']==120
    assert any('Наземный/Многоуровневый паркинг' in str(x.value) for x in at.dataframe)

def test_sparse_import_has_mp_networks_and_wall():
    from test_configurator_v3 import make_input
    at=app()
    book=make_input(at, {'УБ 1': {('ТЭП','Площадь участка блока, га'):2,
       ('Объёмы','g_mp_wall_qty'):3,('Ставки','mp_G.10.50.01'):10,
       ('Ставки','mp_G.30.10'):2}})
    at.radio(key='_entry_mode').set_value('Загрузить исходные данные').run()
    at.file_uploader[0].upload('test.xlsx',book).run()
    assert not at.exception, [e.message for e in at.exception]
    at.button(key='apply_excel_0').click().run()
    assert not at.exception, [e.message for e in at.exception]
    f=at.session_state['block_g_mp']['УБ 1'].set_index('Код')
    assert f.loc['G.10.50.01','Кол-во']==3
    assert f.loc['G.10.50.01',m.RATE]==10
    assert f.loc['G.30.10',m.RATE]==2
