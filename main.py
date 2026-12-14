# -*- coding: utf-8 -*-
"""ГСП-2: локальное формирование отчёта о численности. Python 3.10+."""
from __future__ import annotations
import argparse, collections, datetime as dt, re, os, tempfile, threading, queue, zipfile, csv, sys
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter, range_boundaries
from lxml import etree as ET

VERSION = '1.3'
# Согласованный пробный расчёт. Спорные коды показываются в контрольном файле.
ATTEND_CODES = set('ВВ ВМ ВМИ ВМК ВМО ДОВ ДП ДПЗ ДПО К КВМ М НБ ННВ НПВ ПМ РПВ СТН ТВМ Я'.split())
ATTEND_STATUSES = {'явка (выполнение трудовой функции)', 'прохождение инструктажей на вахте', 'контроль сварных соединений', 'время простоя на вахте', 'прочие неявки на вахте', 'в пути', 'вне вахты повышение квалификации', 'в явке, но не на линии', 'в явке но не на линии'}
DISPUTED = set('ДОВ ДП ДПЗ ДПО НБ ННВ ТВМ М СТН ПМ'.split())
# v1.1: правила только для собственных сил. АУТ остаётся по v1.0.
OWN_ROAD_CODES = {'ДП', 'ДПЗ', 'ДПО'}
OWN_OUTSIDE_CODES = {'АУТ', 'НН', 'ДО', 'ПМ'}
OWN_ONSITE_CODES = set('ВМ Я К КВМ ВМИ ВМК ВМО РПВ НПВ ТВМ ННВ ДОВ НБ ВВ'.split())
OWN_ONSITE_STATUSES = ATTEND_STATUSES - {'в пути', 'вне вахты повышение квалификации'}

def own_presence(d, code, status):
    if not d:
        return False, 'Нет записи в ежедневной выгрузке'
    st = key(status)
    if code in OWN_ROAD_CODES or st == 'в пути':
        return False, 'Дорога / заезд / выезд'
    if code in OWN_OUTSIDE_CODES or st.startswith('вне вахты'):
        return False, 'Вне объекта либо отсутствие подтверждённой явки'
    if st in {'ежегодный отпуск', 'межвахта', 'неявки по невыясненным причинам, прогулы и т.п.', 'аутстаффинг', 'прочие отсутствия'}:
        return False, 'Статус не подтверждает нахождение на объекте или явку'
    if st in OWN_ONSITE_STATUSES or code in OWN_ONSITE_CODES:
        return True, 'Явка / нахождение на вахте по статусу или коду'
    return False, 'Нет подтверждения явки или нахождения на объекте'

FIVE = {'Основное подразделение','ОП Новый Уренгой - Основное','ОП "ЦКО"','ОП "Учебный центр"','ОП Уфимское'}
CATEGORIES = ['Высшие менеджеры','Ведущие менеджеры','Менеджеры','Руководители','Специалисты','Линейные руководители','Основные','Водители','Машинисты','Вспомогательные']
GD = {'Основные рабочие':'Основные','Специалисты и служащие':'Специалисты','Линейные ИТР':'Линейные руководители','Работники складского хозяйства':'Вспомогательные','Охрана':'Специалисты','Работники РММ':'Вспомогательные','Работники лаборатории':'Специалисты'}
METRICS = ['СЧ','ЯЧ (сс)','ЯЧ (АУТ)']

def clean(x): return re.sub(r'\s+', ' ', str(x or '').replace('\xa0',' ')).strip()
def key(x): return clean(x).casefold().replace('ё','е')
def ident(x): return clean(x).upper().replace('C','С')
def op(x):
    s=clean(x).replace('«','"').replace('»','"').replace('–','-').replace('—','-').rstrip('*').strip()
    return {'оп "центр корпоративного обслуживания"':'ОП "ЦКО"','оп центр корпоративного обслуживания':'ОП "ЦКО"','оп цко':'ОП "ЦКО"','оп учебный центр':'ОП "Учебный центр"'}.get(key(s),s)
# v1.2: явка распределяется по проекту, СЧ — по кадровому ОП.
PROJECT_OP = {
    '153': 'ОП Харасавэйское', '154': 'ОП Харасавэйское', '276': 'ОП Харасавэйское',
    '363': 'ОП Бованенковское', '364': 'ОП Бованенковское', '313': 'ОП Бованенковское',
    '467': 'ОП Тамбейское', '457': 'ОП Тамбейское',
    '482': 'ОП Норильское', '533': 'ОП Норильское', '539': 'ОП Омское',
    '442': 'ОП Усть-Луга', '427': 'ОП Амурское',
    '186': 'ОП Новый Уренгой', '141': 'ОП Новый Уренгой',
    '151': 'ОП Новый Уренгой', '470': 'ОП Новый Уренгой',
}
OTHER_PROJECTS = {'24', '34', '39'}
UNALLOCATED = 'Объект не определён'
READY_PRESENT = {'явка', 'на объекте, но не на линии'}

def project_code(value):
    s = clean(value)
    if re.fullmatch(r'\d+(?:\.0+)?', s): return str(int(s.split('.')[0]))
    return s

def project_file():
    return Path(sys.executable if getattr(sys, 'frozen', False) else __file__).resolve().parent / 'projects.csv'

def project_mapping():
    result = PROJECT_OP.copy(); path = project_file()
    if path.exists():
        with path.open(encoding='utf-8-sig', newline='') as f:
            for row in csv.DictReader(f, delimiter=';'):
                code = project_code(row.get('Код проекта')); unit = op(row.get('ОП отчёта'))
                if not code or not unit: raise ValueError('В projects.csv пустой код или ОП.')
                result[code] = unit
    return result

def project_unit(d, fallback, mapping):
    code = project_code(d.get('project_code')); name = clean(d.get('project_label') or d.get('project'))
    if code in mapping: return mapping[code], 'По коду проекта ' + code
    if code in OTHER_PROJECTS and fallback: return fallback, 'Прочие проекты: по ОП'
    if not code and '0089' in name and 'новый уренгой' in key(name):
        return 'ОП Новый Уренгой', 'По названию объекта 0089'
    return UNALLOCATED, 'Неизвестный/пустой код проекта: объект не определён (проверить)'

def cat(x, fallback=False):
    s=clean(x)
    if s.startswith('Вспомогательные'): return 'Вспомогательные'
    return GD.get(s,s) if fallback else s

def read_table(path, names):
    wb=load_workbook(path, read_only=True, data_only=True)
    try:
        for ws in wb:
            it=iter(ws.values)
            for nr,row in enumerate(it,1):
                if nr>50: break
                cols={key(v):i for i,v in enumerate(row) if v is not None}
                if all(key(n) in cols for n in names.values()):
                    idx={k:cols[key(v)] for k,v in names.items()}
                    result=[]
                    for line,values in enumerate(it,nr+1):
                        d={k:values[i] if i<len(values) else None for k,i in idx.items()}
                        if any(d.values()): d['_row']=line; result.append(d)
                    return result
        raise ValueError(f'Не найдены обязательные заголовки в {Path(path).name}: '+', '.join(names.values()))
    finally: wb.close()

HR_HEADERS={'id':'Таб. номер','name':'Сотрудник','op':'Подразделение верхнего уровня (для отчетов) (Подразделения)','state':'Состояние','cat':'Должность по штатному расписанию.Подкатегория персонала','qty':'Количество'}
DAY_HEADERS={'id':'Таб номер','name':'Сотрудник','op':'ОП','org':'Организация - работодатель','cat':'Категория ГДЛР (Группировка)','code':'Буквенный код','status':'Статус по явке','desc':'Наименование вида времени','date':'Дата','project_code':'Код проекта репозитория','project':'Репозиторий (Проект)','construction':'Репозиторий (Стройка)','object_code':'Объект строительства код','ready':'Явка','ready_split':'Явка с выделением ДПЗ','project_label':'Проект с кодом'}

def own(org): return key(org).replace('"','').replace('«','').replace('»','') in {'гсп-2','ооо гсп-2','гсп-2 ооо'}

def aggregate(hr_path, day_path, codes=ATTEND_CODES):
    hr={}; day={}; other={}; dates=set(); notes=[]
    for r in read_table(hr_path,HR_HEADERS):
        i=ident(r['id'])
        if not i: raise ValueError(f'1С: нет табельного номера, строка {r["_row"]}.')
        if i in hr: raise ValueError(f'1С: повтор табельного номера, строки {hr[i]["_row"]} и {r["_row"]}. Проверьте выгрузку.')
        if r['qty']!=1: raise ValueError(f'1С: количество не равно 1 в строке {r["_row"]}.')
        hr[i]=r
    for r in read_table(day_path,DAY_HEADERS):
        i=ident(r['id']); org=clean(r['org'])
        if not i or not org: raise ValueError(f'Явка: нет табельного номера или работодателя, строка {r["_row"]}.')
        k=i if own(org) else (key(org),i); target=day if own(org) else other
        if k in target: raise ValueError(f'Явка: повтор работника, строки {target[k]["_row"]} и {r["_row"]}. Проверьте выгрузку.')
        target[k]=r; dates.add(clean(r['date']))
    if len(dates)!=1 or not next(iter(dates),''): raise ValueError('В ежедневной выгрузке должна быть одна отчётная дата.')
    if not hr or not day: raise ValueError('Пустая выгрузка или не найден работодатель ГСП-2.')
    sums=collections.Counter(); rows=[]; mapping=project_mapping()
    def add(h,d,external=False):
        n=[]; h=h or {}; d=d or {}; o1=op(h.get('op')); o2=op(d.get('op')); c1=cat(h.get('cat')); c2=cat(d.get('cat'),True); category=c1 or c2
        code=clean(d.get('code')).upper(); status=clean(d.get('status')); state=clean(h.get('state')); five=o1 in FIVE
        if five:
            present=key(state) in {'работа','командировка'}; n.append('Пятидневка: состояние 1С'); ao=o1; reason='Пятидневка: состояние 1С'
        else:
            present=bool(d) and key(d.get('ready_split')) in READY_PRESENT; ao=o2
            if not d: n.append('Нет в явочной выгрузке')
            elif not code: n.append('Нет буквенного кода')
            ready=clean(d.get('ready_split'))
            reason='Готовый столбец «Явка с выделением ДПЗ»: '+(ready or 'пусто')
            if d and not ready: n.append('Готовый статус явки не заполнен')
            if d and key(d.get('ready')) in READY_PRESENT and not present: n.append('Исключено по уточнённому статусу BB: '+(ready or 'пусто'))
        if five:
            allocation='Пятидневка: ОП из 1С'
        elif d:
            ao, allocation=project_unit(d,o2 or o1,mapping)
            if present and (ao!=o2 or 'проверить' in allocation): n.append('Распределение явки: '+allocation)
        else:
            allocation='Нет записи в ежедневной выгрузке'
        if d and not h and not external: n.append('Не найден в 1С')
        if d and not c1: n.append('Категория по ГДЛР')
        if h and d and o1!=o2: n.append('Разные ОП: СЧ по 1С, явка по проекту или резервному ОП')
        if h and d and key(h.get('name'))!=key(d.get('name')): n.append('ФИО отличаются при совпадении таб. номера')
        sc=int(bool(h)); ya=int(present and not external); au=int(present and external)
        for metric,unit,c,v in [('СЧ',o1,c1,sc),('ЯЧ (сс)',ao,category,ya),('ЯЧ (АУТ)',ao,category,au)]:
            if v: sums[unit,c,metric]+=v
        if au and ao in {'ОП ЯМАЛ','ОП АТУ ЯМАЛ'}: n.append('Нет графы АУТ в шаблоне: учтён в общем итоге')
        rows.append([clean(h.get('name') or d.get('name')),clean(h.get('id') or d.get('id')),clean(d.get('org') or 'ГСП-2'),o1,o2,category,clean(h.get('cat')),clean(d.get('cat')),state,code,status,clean(d.get('desc')),sc,ya,au,'; '.join(n),ao,h.get('_row'),d.get('_row'),reason,project_code(d.get('project_code')),clean(d.get('project')),clean(d.get('construction')),clean(d.get('object_code')),allocation,clean(d.get('ready')),clean(d.get('ready_split'))])
    for i,h in hr.items(): add(h,day.get(i))
    for i,d in day.items():
        if i not in hr: add(None,d)
    for d in other.values(): add(None,d,True)
    return sums,rows,next(iter(dates))

# Шаблон: координаты считываются по заголовкам, структура 2026 г. проверяется.
def layout(ws):
    blocks={}; summary={}
    for r in range(1,ws.max_row):
        if not key(ws.cell(r,1).value).startswith('подкатегория персонала'): continue
        end=next((z for z in range(r+2,ws.max_row+1) if key(ws.cell(z,1).value)=='итого'),None)
        if end is None: raise ValueError('В шаблоне нет строки Итого.')
        cats={clean(ws.cell(z,1).value):z for z in range(r+2,end) if clean(ws.cell(z,1).value)}
        for c in range(2,ws.max_column+1):
            title=clean(ws.cell(r,c).value); typ=key(ws.cell(r+1,c).value)
            if not title or typ not in {'яч','яч (сс)'}: continue
            headers=[key(ws.cell(r+1,c+i).value) for i in range(1,4)]
            if headers!=['сч','шч','вакансии']: raise ValueError('Неожиданные заголовки шаблона: '+title)
            aut=c+4 if key(ws.cell(r+1,c+4).value)=='яч (аут)' else None
            b={'cats':cats,'end':end,'cols':{'ЯЧ (сс)':c,'СЧ':c+1,'ШЧ':c+2,'Вакансии':c+3,'ЯЧ (АУТ)':aut}}
            if title.startswith('Итого по'): summary[title]=b
            else: blocks[op(title)]=b
    if not blocks or len(summary)!=3: raise ValueError('Не распознана структура отчёта: ожидаются три итоговых блока.')
    return blocks,summary

def group(o):
    if o in {'Основное подразделение','ОП Новый Уренгой - Основное'}: return 'ИА'
    if o in FIVE: return 'непроизводственные'
    return 'производственные'

def sum_expr(refs,extra=0): return '='+('+'.join(refs+([str(extra)] if extra else [])) or '0')

def coord(r,c): return f'{get_column_letter(c)}{r}'

def plan(template,sums,date):
    w=load_workbook(template, data_only=False); ws=w.active
    old=load_workbook(template,data_only=True); prev=old.active
    blocks,summary=layout(ws); edits={}; comparison=[]; exceptions=[]
    def put(r,c,v): edits[coord(r,c)]=v
    def value(o,ca,m): return sums[o,ca,m]
    def total(o,m): return sum(v for (u,ca,me),v in sums.items() if u==o and me==m)
    for (o,ca,m),v in sums.items():
        if o==UNALLOCATED and m in ('ЯЧ (сс)','ЯЧ (АУТ)'):
            exceptions.append((o,ca,m,v))
            comparison.append([o,ca,m,0,v,v,'Объект не определён; только в общем итоге'])
            continue
        if o not in blocks or ca not in blocks[o]['cats']: raise ValueError(f'В шаблоне нет строки: {o} / {ca} / {m} ({v} чел.). Проверьте контрольный файл или обновите шаблон.')
        if blocks[o]['cols'][m] is None: exceptions.append((o,ca,m,v))
    for o,b in blocks.items():
        for ca,r in b['cats'].items():
            for m in METRICS:
                c=b['cols'][m]; v=value(o,ca,m)
                if c: put(r,c,v)
                prior=prev.cell(r,c).value if c else 0
                prior=prior if isinstance(prior,(int,float)) else 0
                comparison.append([o,ca,m,prior,v,v-prior,'Нет графы в шаблоне' if c is None and v else ''])
            c=b['cols']; put(r,c['Вакансии'],f'={coord(r,c["ШЧ"])}-{coord(r,c["СЧ"])}')
        # Существующие формулы итогов не трогаем; шаблонные ШЧ не изменяем.
    for title,b in summary.items():
        g='ИА' if 'ИА' in title else 'непроизводственные' if 'не производственным' in title else 'производственные'
        for ca,r in b['cats'].items():
            for m in ['ЯЧ (сс)','СЧ','ШЧ','ЯЧ (АУТ)']:
                c=b['cols'][m]
                if not c: continue
                refs=[]; extra=0
                for o,ob in blocks.items():
                    if group(o)!=g or ca not in ob['cats']: continue
                    oc=ob['cols'][m]
                    if oc: refs.append(coord(ob['cats'][ca],oc))
                    elif m!='ШЧ': extra+=value(o,ca,m)
                if g=='производственные' and m in ('ЯЧ (сс)','ЯЧ (АУТ)'): extra+=value(UNALLOCATED,ca,m)
                # ШЧ в итогах пересчитывается из сохранённых штатных значений.
                put(r,c,sum_expr(refs,extra))
            c=b['cols']; put(r,c['Вакансии'],f'={coord(r,c["ШЧ"])}-{coord(r,c["СЧ"])}')
    for o,ca,m,v in exceptions:
        g=group(o)
        if o==UNALLOCATED and not any(('ИА' not in t and 'не производственным' not in t) and ca in b['cats'] and b['cols'][m] for t,b in summary.items()):
            raise ValueError(f'Нет итоговой графы для нераспределённой явки: {ca}, {m}, {v}.')
        if not any((('ИА' if 'ИА' in t else 'непроизводственные' if 'не производственным' in t else 'производственные')==g and b['cols'][m]) for t,b in summary.items()):
            raise ValueError(f'Нет графы {m} даже в итоговом блоке: {o}, {ca}, {v}.')
    # Примечания об отсутствии явки из прошлого отчёта могут устареть.
    if 'ОП ЯМАЛ' in blocks and 'ОП АТУ ЯМАЛ' in blocks and clean(ws['J35'].value).startswith('*'):
        y=total('ОП ЯМАЛ','ЯЧ (сс)'); a=total('ОП АТУ ЯМАЛ','ЯЧ (сс)')
        ya=total('ОП ЯМАЛ','ЯЧ (АУТ)'); aa=total('ОП АТУ ЯМАЛ','ЯЧ (АУТ)')
        put(35,10,f'* Явка: ОП ЯМАЛ — {y} чел., АТУ ЯМАЛ — {a} чел. АУТ: ЯМАЛ — {ya}, АТУ ЯМАЛ — {aa} (в общем итоге).')
    unknown_own=total(UNALLOCATED,'ЯЧ (сс)'); unknown_aut=total(UNALLOCATED,'ЯЧ (АУТ)')
    if unknown_own or unknown_aut:
        # Отдельная явка без назначения ОП учитывается только в сводном производственном итоге.
        # Подпись в существующей строке, без изменения геометрии шаблона.
        previous_note=edits.get('J35',clean(ws['J35'].value))
        put(35,10, f'Без объекта: СС {unknown_own}, АУТ {unknown_aut} (только в итоге). '+str(previous_note))
    if 'ОП Уфимское' in blocks and clean(ws['N53'].value).startswith('*'):
        put(53,14,f'* Явка в ОП Уфимское — {total("ОП Уфимское","ЯЧ (сс)")} чел. Причины отсутствия — см. проверочный список.')
    put(1,1,re.sub(r'\d{2}\.\d{2}\.\d{4}',date,str(ws['A1'].value),count=1))
    # Общие итоги ссылаются на итоговые блоки, а не на вручную введённые значения.
    put(2,10,'=J3+J4'); put(3,10,sum_expr([coord(b['end'],b['cols']['ЯЧ (сс)']) for b in summary.values()])); put(4,10,sum_expr([coord(b['end'],b['cols']['ЯЧ (АУТ)']) for b in summary.values() if b['cols']['ЯЧ (АУТ)']]))
    totals=[[m,sum(v for (o,ca,me),v in sums.items() if me==m)] for m in METRICS]
    # Вычисляем кеш формул, чтобы результат виден и до открытия в Excel.
    cache={}; busy=set()
    def calc(a):
        if a in cache: return cache[a]
        if a in busy: raise ValueError('Цикл формул: '+a)
        busy.add(a); v=edits.get(a,ws[a].value)
        if isinstance(v,str) and v.startswith('='):
            expression=v[1:].upper().replace('$','')
            def sum_range(match):
                c1,r1,c2,r2=range_boundaries(match.group(1)); return str(sum(calc(coord(r,c)) for r in range(r1,r2+1) for c in range(c1,c2+1)))
            expression=re.sub(r'SUM\(([A-Z]+\d+:[A-Z]+\d+)\)',sum_range,expression)
            expression=re.sub(r'\b[A-Z]+\d+\b',lambda m:str(calc(m.group())),expression)
            if not re.fullmatch(r'[0-9+\-(). ]+',expression): raise ValueError('Неподдерживаемая формула шаблона: '+v)
            # Только числа, сложение, вычитание, скобки после строгой проверки.
            v=eval(expression,{'__builtins__':{}},{})
        if v is None: v=0
        busy.remove(a); cache[a]=v; return v
    formulas={}
    for row in ws:
        for cell in row:
            v=edits.get(cell.coordinate,cell.value)
            if isinstance(v,str) and v.startswith('='): formulas[cell.coordinate]=calc(cell.coordinate)
    for a,m in [('B2','СЧ'),('J3','ЯЧ (сс)'),('J4','ЯЧ (АУТ)')]:
        expected=dict(totals)[m]
        if calc(a)!=expected: raise ValueError(f'Контроль итогов {m}: {calc(a)} вместо {expected}.')
    w.close(); old.close()
    return edits,formulas,comparison,exceptions,totals

# Прямое изменение XML только нужных ячеек. Не пересоздаём оформление, настройки печати и стили.
NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; Q=lambda s:f'{{{NS}}}{s}'
def patch_xlsx(template,output,edits,cache):
    with zipfile.ZipFile(template) as src, zipfile.ZipFile(output,'w',zipfile.ZIP_DEFLATED) as out:
        workbook=ET.fromstring(src.read('xl/workbook.xml'))
        # Для данного шаблона используется активный первый лист. Не допускаем ошибочной записи в иной лист.
        sheets=workbook.find(Q('sheets'))
        if len(sheets)!=1: raise ValueError('Шаблон должен содержать один лист отчёта.')
        rels=ET.fromstring(src.read('xl/_rels/workbook.xml.rels')); rid=sheets[0].get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
        target=next(e.get('Target') for e in rels if e.get('Id')==rid); target=target.lstrip('/') if target.startswith('/') else 'xl/'+target
        root=ET.fromstring(src.read(target)); sd=root.find(Q('sheetData')); cells={c.get('r'):c for c in sd.iter(Q('c'))}; rowmap={int(r.get('r')):r for r in sd}
        for a,v in edits.items():
            c=cells.get(a)
            if c is None:
                r=int(re.search(r'\d+',a).group()); parent=rowmap[r]; c=ET.Element(Q('c'),r=a)
                from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
                col=column_index_from_string(coordinate_from_string(a)[0]); pos=len(parent)
                for i,child in enumerate(parent):
                    if child.tag==Q('c') and column_index_from_string(coordinate_from_string(child.get('r'))[0])>col: pos=i; break
                parent.insert(pos,c); cells[a]=c
            for child in list(c):
                if child.tag in {Q('f'),Q('v'),Q('is')}: c.remove(child)
            c.attrib.pop('t',None)
            if isinstance(v,str) and v.startswith('='): ET.SubElement(c,Q('f')).text=v[1:]; ET.SubElement(c,Q('v')).text=str(cache[a])
            elif isinstance(v,str):
                c.set('t','inlineStr'); ET.SubElement(ET.SubElement(c,Q('is')),Q('t')).text=v
            else: ET.SubElement(c,Q('v')).text=str(v)
        for a,v in cache.items():
            c=cells[a]; elem=c.find(Q('v'))
            if elem is None: elem=ET.SubElement(c,Q('v'))
            elem.text=str(v)
        cp=workbook.find(Q('calcPr'))
        if cp is not None: cp.set('fullCalcOnLoad','1'); cp.set('calcMode','auto')
        ct=ET.fromstring(src.read('[Content_Types].xml'))
        for e in list(rels):
            if e.get('Type','').endswith('/calcChain'): rels.remove(e)
        for e in list(ct):
            if e.get('PartName')=='/xl/calcChain.xml': ct.remove(e)
        changed={target:root,'xl/workbook.xml':workbook,'xl/_rels/workbook.xml.rels':rels,'[Content_Types].xml':ct}
        for info in src.infolist():
            if info.filename=='xl/calcChain.xml': continue
            out.writestr(info,ET.tostring(changed[info.filename],encoding='UTF-8',xml_declaration=True,standalone=True) if info.filename in changed else src.read(info.filename))

AUDIT_HEADERS=['ФИО','Табельный номер','Работодатель','ОП по 1С','ОП по явке','Категория для отчёта','Категория 1С','Категория ГДЛР','Состояние 1С','Код времени','Статус по явке','Расшифровка времени','СЧ','ЯЧ (сс)','ЯЧ (АУТ)','Примечание','ОП для явки','Строка 1С','Строка явки','Основание расчёта явки','Код проекта','Проект','Стройка','Код объекта строительства','Основание распределения','Явка (AR)','Явка с выделением ДПЗ (BB)']
def table(w,name,headers,rows,widths):
    s=w.create_sheet(name); s.append(headers)
    for row_index, row in enumerate(rows, 2):
        s.append(row)
        for j,v in enumerate(row,1):
            if isinstance(v,str) and v.startswith('='): s.cell(row_index,j).data_type='s' # данные источника не исполняются как формулы
    for c in s[1]: c.fill=PatternFill('solid',fgColor='24465B'); c.font=Font(color='FFFFFF',bold=True); c.alignment=Alignment(wrap_text=True,vertical='center')
    s.row_dimensions[1].height=30; s.freeze_panes='B2'; s.auto_filter.ref=s.dimensions
    for i,width in enumerate(widths,1): s.column_dimensions[get_column_letter(i)].width=width
    return s

def write_audit(path,rows,sums,comparison,exceptions,totals,date,day_date):
    w=Workbook(); w.remove(w.active)
    table(w,'Список',AUDIT_HEADERS,rows,[38,17,26,32,32,25,35,30,25,12,38,40,10,12,12,65,32,13,13,55,16,40,50,28,55,35,40])
    table(w,'На проверку',AUDIT_HEADERS,[r for r in rows if r[15] and r[15]!='Пятидневка: состояние 1С'],[38,17,26,32,32,25,35,30,25,12,38,40,10,12,12,65,32,13,13,55,16,40,50,28,55,35,40])
    table(w,'Исключено по BB',AUDIT_HEADERS,[r for r in rows if 'Исключено по уточнённому статусу BB:' in r[15]],[38,17,26,32,32,25,35,30,25,12,38,40,10,12,12,65,32,13,13,55,16,40,50,28,55,35,40])
    table(w,'Объект не определён',AUDIT_HEADERS,[r for r in rows if (r[13] or r[14]) and r[16]==UNALLOCATED],[38,17,26,32,32,25,35,30,25,12,38,40,10,12,12,65,32,13,13,55,16,40,50,28,55,35,40])
    table(w,'По объектам',AUDIT_HEADERS,[r for r in rows if (r[13] or r[14]) and (r[16]!=r[4] or 'проверить' in r[24])],[38,17,26,32,32,25,35,30,25,12,38,40,10,12,12,65,32,13,13,55,16,40,50,28,55,35,40])
    table(w,'Сравнение с отчётом',['ОП','Категория','Показатель','Было','Стало','Разница','Примечание'],comparison,[38,28,18,14,14,14,35])
    op_rows=[]
    for o in sorted({o for o,ca,m in sums}|{r[0] for r in comparison}):
        old=[sum(r[3] for r in comparison if r[0]==o and r[2]==m) for m in METRICS]; new=[sum(v for (u,ca,me),v in sums.items() if u==o and me==m) for m in METRICS]
        op_rows.append([o,*[v for a,b in zip(old,new) for v in (a,b,b-a)]])
    if op_rows: op_rows.append(['ИТОГО',*[sum(r[i] for r in op_rows) for i in range(1,10)]])
    table(w,'Итоги по ОП',['ОП',*[f'{m}: {k}' for m in METRICS for k in ('было','стало','разница')]],op_rows,[40]+[19]*9)
    table(w,'Правила',['Правило','Описание'],[['Дата отчёта',date],['Дата явочной выгрузки',day_date],['СЧ','1С: одна строка на сотрудника; ОП и категория из 1С'],['ЯЧ','СС и АУТ: готовый столбец «Явка с выделением ДПЗ»; только Явка и На объекте, но не на линии'],['Пятидневка','Работа или Командировка по состоянию 1С'],['АУТ','Сторонний работодатель, категория из ГДЛР'],['Статусы явки','Явка; На объекте, но не на линии'],['День заезда','Исключён по BB; AR сохранён для контроля'],['ШЧ','Исходные значения по ОП сохранены; итоговые формулы пересчитаны'],['Несовпадающие ОП','СЧ по 1С, явка по проекту; прочие проекты 24/34/39 по ОП; неизвестные отдельно'],['Проект 276','БВУ III нитка — ОП Харасавэйское'],['Исключения','При отсутствии графы АУТ данные включены в итог своего блока; нераспределённая явка только в сводном производственном итоге, отдельно в списке'],['Персональные данные','Не публиковать этот файл и исходные выгрузки.'],*totals],[30,105])
    table(w,'Без графы в отчёте',['ОП','Категория','Показатель','Количество'],exceptions,[40,30,22,16])
    w.save(path)

def run(hr,day,template,outdir,date):
    date=dt.datetime.strptime(date,'%d.%m.%Y').strftime('%d.%m.%Y'); outdir=Path(outdir); outdir.mkdir(parents=True,exist_ok=True)
    sums,rows,day_date=aggregate(hr,day)
    report=outdir/f'Численность ГСП-2 {date}.xlsx'; audit=outdir/f'Список для проверки {date}.xlsx'
    # Не перезаписываем ни входы, ни предыдущие результаты.
    suffix=1
    while report.exists() or audit.exists() or report.resolve()==Path(template).resolve():
        suffix+=1; report=outdir/f'Численность ГСП-2 {date} ({suffix}).xlsx'; audit=outdir/f'Список для проверки {date} ({suffix}).xlsx'
    try: edits,cache,compare,exceptions,totals=plan(template,sums,date)
    except ValueError as exc:
        totals=[[m,sum(v for (o,ca,me),v in sums.items() if me==m)] for m in METRICS]
        write_audit(audit,rows,sums,[],[],totals,date,day_date)
        raise ValueError(f'{exc}\nПроверочный список сохранён: {audit}') from exc
    with tempfile.TemporaryDirectory(dir=outdir) as tmp:
        a=Path(tmp)/'audit.xlsx'; b=Path(tmp)/'report.xlsx'
        patch_xlsx(template,b,edits,cache); write_audit(a,rows,sums,compare,exceptions,totals,date,day_date)
        os.replace(a,audit); os.replace(b,report)
    return report,audit,dict(totals),exceptions

def gui():
    import tkinter as tk
    from tkinter import ttk,filedialog,messagebox
    root=tk.Tk(); root.title('ГСП-2 | Численность — '+VERSION); root.geometry('760x475'); root.minsize(650,450)
    f=ttk.Frame(root,padding=20); f.pack(fill='both',expand=True); f.columnconfigure(1,weight=1)
    ttk.Label(f,text='Отчёт по численности ГСП-2',font=('Segoe UI',18,'bold')).grid(row=0,column=0,columnspan=3,sticky='w',pady=(0,15))
    vars=[tk.StringVar() for _ in range(4)]; vars[3].set(str(Path.home()/'Documents'))
    labels=['1. Список 1С','2. Ежедневная явка','3. Предыдущий отчёт','4. Папка результатов']
    for i,(label,var) in enumerate(zip(labels,vars),1):
        ttk.Label(f,text=label).grid(row=i,column=0,sticky='w',pady=8,padx=(0,12)); ttk.Entry(f,textvariable=var).grid(row=i,column=1,sticky='ew',pady=8)
        def choose(i=i,var=var):
            p=filedialog.askdirectory() if i==4 else filedialog.askopenfilename(filetypes=[('Excel','*.xlsx')]);
            if p: var.set(p)
        ttk.Button(f,text='Обзор…',command=choose).grid(row=i,column=2,padx=(8,0))
    date=tk.StringVar(value=dt.date.today().strftime('%d.%m.%Y')); ttk.Label(f,text='Дата отчёта').grid(row=5,column=0,sticky='w',pady=8); ttk.Entry(f,textvariable=date,width=15).grid(row=5,column=1,sticky='w')
    ttk.Label(f,text='ШЧ и оформление сохраняются. Отдельно создаётся список для проверки.\nДанные обрабатываются только на вашем компьютере.',wraplength=650).grid(row=6,column=0,columnspan=3,sticky='w',pady=10)
    def edit_projects():
        try:
            path=project_file()
            if not path.exists():
                with path.open('w',encoding='utf-8-sig',newline='') as f:
                    writer=csv.writer(f,delimiter=';'); writer.writerow(['Код проекта','ОП отчёта']); writer.writerows(sorted(PROJECT_OP.items()))
            if os.name=='nt': os.startfile(str(path))
            else: messagebox.showinfo('Справочник',str(path))
        except Exception as exc: messagebox.showerror('Справочник',str(exc))
    ttk.Button(f,text='Справочник проектов',command=edit_projects).grid(row=5,column=2,sticky='e')
    status=tk.StringVar(value='Выберите три файла Excel.'); ttk.Label(f,textvariable=status,wraplength=660).grid(row=8,column=0,columnspan=3,sticky='w',pady=12)
    q=queue.Queue(); btn=ttk.Button(f,text='Сформировать отчёт'); btn.grid(row=7,column=0,columnspan=3,sticky='ew',ipady=8)
    def start():
        paths=[v.get().strip() for v in vars]; d=date.get().strip()
        if not all(paths) or not all(Path(p).is_file() for p in paths[:3]): messagebox.showerror('Проверка','Выберите три существующих файла Excel и папку результатов.'); return
        btn.state(['disabled']); status.set('Обработка файлов…')
        def work():
            try: q.put((True,run(*paths,d)))
            except Exception as e: q.put((False,str(e)))
        threading.Thread(target=work,daemon=True).start(); root.after(100,poll)
    def poll():
        try: ok,res=q.get_nowait()
        except queue.Empty: root.after(100,poll); return
        btn.state(['!disabled'])
        if ok:
            report,audit,totals,exceptions=res; msg=' | '.join(f'{m}: {n:,}'.replace(',',' ') for m,n in totals.items()); status.set(msg)
            messagebox.showinfo('Отчёт сформирован',f'{msg}\n\n{report}\n{audit}'+('\n\nЕсть показатели без отдельной графы: см. проверочный список.' if exceptions else ''))
        else: status.set('Ошибка формирования.'); messagebox.showerror('Ошибка',res)
    btn.configure(command=start); root.mainloop()

if __name__=='__main__':
    p=argparse.ArgumentParser(description='Формирование отчёта о численности ГСП-2'); p.add_argument('--hr'); p.add_argument('--day'); p.add_argument('--template'); p.add_argument('--out'); p.add_argument('--date')
    a=p.parse_args()
    if any(vars(a).values()):
        if not all(vars(a).values()): p.error('Для CLI укажите --hr --day --template --out --date.')
        print(run(a.hr,a.day,a.template,a.out,a.date))
    else: gui()
