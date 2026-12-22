from datetime import date
from comparar_metas import comparar, mes_del_informe


def test_mes_del_informe_el_1_es_el_mes_anterior():
    assert mes_del_informe(date(2027, 2, 1)) == date(2027, 1, 1)
    assert mes_del_informe(date(2027, 1, 15)) == date(2027, 1, 1)


def test_comparar_calza_no_calza_y_sin_meta():
    excel = {'M7': {'PROCESADO': 8000.0, 'VOLTEO': 9062.0, 'MADEREO': 8708.0, 'CLASIFICADO': 8000.0},
             'M9': {'PROCESADO': 5194.0, 'VOLTEO': 5773.0, 'MADEREO': 5580.0, 'CLASIFICADO': 5194.0}}
    cmms = {'M7': {'PROCESADO': 8000.0, 'VOLTEO': 9062.0, 'MADEREO': 8708.0, 'CLASIFICADO': 8000.0, '_version': 1},
            'M9': {'PROCESADO': 6000.0, 'VOLTEO': 5773.0, 'MADEREO': None, 'CLASIFICADO': 5194.0, '_version': 2}}
    l = {x.split(':')[0]: x for x in comparar(excel, cmms)}
    assert 'calza' in l['M7'] and 'NO CALZA' not in l['M7']
    assert 'procesado Excel 5194.0 / CMMS 6000.0' in l['M9']
    assert 'madereo' not in l['M9']  # volteo, madereo y clasificado no se comparan: los manda el Excel
    assert 'sin meta aprobada' in l['M5']
