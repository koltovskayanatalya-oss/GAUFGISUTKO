# -*- coding: utf-8 -*-
"""A1_compare_model_vs_official_by_mo.py  (вне QGIS, только чтение)
Сравнение модельной массы по МО (частоты этапов 1-4, Capacity_m3 из gpkg) с официальной
массой образования ТКО из реестра МО ФГИС УТКО. 'По заявкам' = 0 в базовом варианте."""
import sqlite3, sys, importlib.util, re
from collections import defaultdict
from pathlib import Path
import pandas as pd

_REPO = Path(__file__).resolve().parents[2]
if str(_REPO) not in sys.path:
    sys.path.insert(0, str(_REPO))
import config as cfg

sys.stdout.reconfigure(encoding='utf-8')
BASE = str(cfg.BASE_DIR)
def load(n, f):
    sp = importlib.util.spec_from_file_location(n, BASE + r"\GAUFGISUTKO_repo\scripts\pipeline\\" + f)
    m = importlib.util.module_from_spec(sp); sp.loader.exec_module(m); return m
m7 = load('m7', '07_fill_calendar_counts_stage2.py'); m8 = load('m8', '08_fill_ordinal_weeks_stage3.py'); m9 = load('m9', '09_fill_with_excluded_dates_stage4.py')
P = {'Для совместного накопления ТКО': ('СТКО', .75, .22), 'Для раздельного накопления ТКО': ('РТКО', .75, .22), 'Для крупногабаритных отходов': ('КГО', .60, .15)}
c = sqlite3.connect('file:' + BASE + r"\Слияние all резервная копия.gpkg?mode=ro", uri=True)
rows = c.execute('select "Муниципальное образование","_Тип контейнера (бункера)","Capacity_m3","_Вид графика вывоза отходов","_Периодичность вывоза","_Дни вывоза отходов","_Периодичность в рамках месяца","_Дата начала периода","_Дата окончания периода","_Исключенные даты" from _all_').fetchall()
model = defaultdict(float); cap = defaultdict(float)
for r in rows:
    mo, s, cp = r[0], r[1], r[2] or 0
    if s not in P: continue
    lab, k, rho = P[s]; sched = r[3]
    if sched in ('По заявкам',): n = None
    elif sched in ('Вывоз не осуществляется', 'Выбранные даты'): n = 0
    else:
        n = None
        for m in (m9, m7, m8):
            n, _ = m.calc_row(*r[3:])
            if n is not None: break
    cap[mo] += cp
    if n is not None: model[mo] += cp * n * k * rho
reg = pd.read_excel(BASE + r"\Данные ФГИС УТКО\Общее\Выгрузка реестра МО.xlsx", header=0, skiprows=[1, 2])
reg.columns = ['id', 'sub', 'mo', 'np', 'lat', 'lon', 'urb', 'rur', 'mass', 'hard']
reg['pop'] = reg.urb.fillna(0) + reg.rur.fillna(0)
off = reg.groupby('mo').agg(pop=('pop', 'sum'), mass=('mass', 'sum'))
def key(s): return re.sub(r'[^а-яa-z0-9]', '', str(s).lower().replace('ё', 'е'))
offk = {key(k): (k, v['pop'], v['mass']) for k, v in off.iterrows()}
out = []
for mo, mv in model.items():
    o = offk.get(key(mo))
    out.append((mo, mv, cap[mo], o[1] if o else None, o[2] if o else None))
df = pd.DataFrame(out, columns=['МО', 'модель_т', 'ёмкость_м3', 'население', 'официальная_масса_т'])
df['модель/офиц'] = df['модель_т'] / df['официальная_масса_т']
df['кг_на_чел_модель'] = df['модель_т'] * 1000 / df['население']
df['кг_на_чел_офиц'] = df['официальная_масса_т'] * 1000 / df['население']
df = df.sort_values('модель_т', ascending=False)
pd.set_option('display.width', 250); pd.set_option('display.max_rows', 100)
print(df.round(2).to_string(index=False))
m = df.dropna()
print('\nИтого сопоставлено МО:', len(m), 'из', len(df))
print('Модель т:', round(m.модель_т.sum()), ' Официальная т:', round(m.официальная_масса_т.sum()), ' Население:', round(m.население.sum()))
print('Всего официальная по реестру МО, т:', round(reg.mass.sum()), ' население:', round(reg['pop'].sum()))
df.to_csv(BASE + r"\GAUFGISUTKO_repo\scripts\analysis\A1_model_vs_official_by_mo.csv", index=False, encoding='utf-8-sig')

