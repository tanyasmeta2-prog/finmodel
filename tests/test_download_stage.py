from io import BytesIO
from openpyxl import load_workbook
from test_methodology_v2 import app, check

def test_report_download_tracks_stage_and_displays_block_data():
    at=app()
    def verify(stage):
        at.radio(key='_stage_seg').set_value(stage)
        data=check(at)
        wb=load_workbook(BytesIO(data['excel']))
        assert (' · '+stage+' · ') in wb['Дашборд']['B8'].value
        for sheet in ['Бюджет по статьям','Блоки','Элементы B20.10','Косвенные','G и Z — суммы статей','Инфраструктура — состав']:
            assert (' · '+stage+' · ') in wb[sheet]['A2'].value, (sheet, wb[sheet]['A2'].value)
        codes=[r[0] for r in wb['Бюджет по статьям'].iter_rows(values_only=True)]
        if stage=='ЭП':
            assert 'D.20.20' in codes and 'D' not in codes
        else:
            assert 'D' in codes and 'D.20.20' not in codes
        for c in ['E','F','G','H']:
            d=wb['Бюджет по статьям'].column_dimensions[c]
            assert not d.hidden
        return next(x.proto.url for x in at.get('download_button') if x.proto.label=='Скачать отчёт по экономике')
    mp=verify('МП');ep=verify('ЭП');mp2=verify('МП')
    assert mp != ep and mp2 != ep
