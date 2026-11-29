# -*- coding: utf-8 -*-
"""A2_fit_mass_parameters.py (вне QGIS, только чтение)
Подбор параметров массы по эталону (реестр МО): M = c_поток * Capacity * F^alpha.
c = Kзап*плотность (т/м3 за вывоз), alpha<1 учитывает, что при частом вывозе контейнер заполняется не полностью.
Коряжма исключена из подбора (нехватка данных МНО). Сохраняет rows-таблицу для проверок."""
import sqlite3, sys, importlib.util, re, itertools
from pathlib import Path
import numpy as np, pandas as pd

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
S = {'Для совместного накопления ТКО': 'СТКО', 'Для раздельного накопления ТКО': 'РТКО', 'Для крупногабаритных отходов': 'КГО'}
c = sqlite3.connect('file:' + BASE + r"\Слияние all резервная копия.gpkg?mode=ro", uri=True)
rows = c.execute('select "Муниципальное образование","_Тип контейнера (бункера)","Capacity_m3","_Вид графика вывоза отходов","_Периодичность вывоза","_Дни вывоза отходов","_Периодичность в рамках месяца","_Дата начала периода","_Дата окончания периода","_Исключенные даты" from _all_').fetchall()
data = []
for r in rows:
    if r[1] not in S: continue
    sched = r[3]
    if sched == 'По заявкам': continue
    if sched in ('Вывоз не осуществляется', 'Выбранные даты'): n = 0
    else:
        n = None
        for m in (m9, m7, m8):
            n, _ = m.calc_row(*r[3:])
            if n is not None: break
    if n is None: continue
    data.append((r[0], S[r[1]], r[2] or 0, n))
df = pd.DataFrame(data, columns=['mo', 'stream', 'cap', 'F'])
reg = pd.read_excel(BASE + r"\Данные ФГИС УТКО\Общее\Выгрузка реестра МО.xlsx", header=0, skiprows=[1, 2])
reg.columns = ['id', 'sub', 'mo', 'np', 'lat', 'lon', 'urb', 'rur', 'mass', 'hard']
key = lambda s: re.sub(r'[^а-яa-z0-9]', '', str(s).lower().replace('ё', 'е'))
off = reg.groupby('mo')['mass'].sum(); offk = {key(k): v for k, v in off.items()}
df['off'] = df.mo.map(lambda x: offk.get(key(x)))
df['fit'] = ~df.mo.str.contains('Коряжма')
mos = df.mo.unique()
O = np.array([offk[key(m)] for m in mos]); fitmask = np.array(['Коряжма' not in m for m in mos])
def agg(alpha):
    # матрица: для каждого МО и потока сумма cap*F^alpha
    X = {}
    for s in ['СТКО', 'РТКО', 'КГО']:
        d = df[df.stream == s].assign(v=lambda t: t.cap * np.power(np.maximum(t.F, 0), alpha))
        X[s] = d.groupby('mo').v.sum().reindex(mos).fillna(0).values
    return X
def fit(alpha, tie_rtko=True):
    X = agg(alpha)
    A = np.column_stack([X['СТКО'] + (X['РТКО'] if tie_rtko else 0)] + ([] if tie_rtko else [X['РТКО']]) + [X['КГО']])
    # веса: относительная ошибка -> делим на офиц
    W = 1 / O
    nnls = lambda a, b: (np.maximum(np.linalg.lstsq(a, b, rcond=None)[0], 0), None)
    coef, _ = nnls((A * W[:, None])[fitmask], (O * W)[fitmask])
    pred = A @ coef
    err = np.abs(np.log(pred[fitmask] / O[fitmask]))
    return coef, pred, err
res = []
for alpha in [1.0, 0.9, 0.8, 0.7, 0.6, 0.5, 0.4, 0.3]:
    coef, pred, err = fit(alpha)
    ok = ((pred / O)[fitmask] > .8) & ((pred / O)[fitmask] < 1.25)
    res.append((alpha, coef[0], coef[-1], np.median(err), err.max(), ok.sum(), pred.sum()))
print(pd.DataFrame(res, columns=['alpha', 'c_СТКО+РТКО', 'c_КГО', 'мед|ln|', 'макс|ln|', 'МО в ±25% (из 22)', 'итого т']).round(4).to_string(index=False))
best = min(res, key=lambda r: r[3])
print('\nЛучший alpha:', best[0])

