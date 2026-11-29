# -*- coding: utf-8 -*-
"""A4_audit_facilities_and_dups.py (вне QGIS, только чтение)
1) Аудит 46 действующих объектов (infrastructure_active + реестр + балансы 2025 + Таблица А.20).
2) Аудит 176 повторяющихся групп (МО + Адрес + Поток) в Слияние_all.
"""
import sqlite3, struct, sys, re, math
from pathlib import Path
import pandas as pd

_REPO = Path(__file__).resolve().parents[2]
if str(_REPO) not in sys.path:
    sys.path.insert(0, str(_REPO))
import config as cfg

sys.stdout.reconfigure(encoding='utf-8')
BASE = str(cfg.BASE_DIR)

# 1. Чтение DBF infrastructure_active + XLSX реестра
oi_xlsx = pd.read_excel(BASE + r"\Данные ФГИС УТКО\Объекты инфораструктуры\Выгрузка реестра объектов (Действующие).xlsx", skiprows=[1])
oi_xlsx.columns = [re.sub(r'\s+', ' ', str(c)).strip() for c in oi_xlsx.columns]
print("=== 1. АУДИТ 46 ДЕЙСТВУЮЩИХ ОБЪЕКТОВ ИНФРАСТРУКТУРЫ ===")
print("Строк в XLSX:", len(oi_xlsx), "| уникальных Идентификатор:", oi_xlsx['Идентификатор'].nunique())
print("По типам:")
print(oi_xlsx['Тип объекта'].value_counts(dropna=False).to_string())

# координаты в XLSX (ЗУ_Широта / ЗУ_Долгота в unnamed 18/19)
lat_col, lon_col = 'Данные земельного участка', 'Unnamed: 18'
oi_xlsx['lat'] = pd.to_numeric(oi_xlsx[lat_col], errors='coerce')
oi_xlsx['lon'] = pd.to_numeric(oi_xlsx[lon_col], errors='coerce')
print("Координаты заполнены:", oi_xlsx[['lat','lon']].notna().all(axis=1).sum(), "из", len(oi_xlsx))
bad_box = oi_xlsx[(oi_xlsx['lat']<60)|(oi_xlsx['lat']>67)|(oi_xlsx['lon']<35)|(oi_xlsx['lon']>52)]
print("Координаты вне материковой рамки (60..67, 35..52):", len(bad_box))
if len(bad_box):
    print(bad_box[['Реестровый номер','Наименование объекта','Тип объекта','lat','lon']].to_string(index=False))

# совпадение координат у разных объектов
dup_xy = oi_xlsx[oi_xlsx.duplicated(['lat','lon'], keep=False)]
print("Объектов с одинаковыми координатами (в одной точке):", len(dup_xy))
if len(dup_xy):
    print(dup_xy[['Наименование объекта','Тип объекта','Муниципальное образование','lat','lon']].sort_values(['lat','lon']).to_string(index=False))

# мощности
pcol = [c for c in oi_xlsx.columns if 'Проектная' in c][0]
rcol = [c for c in oi_xlsx.columns if 'Остаточная' in c][0]
oi_xlsx['power_t'] = pd.to_numeric(oi_xlsx[pcol], errors='coerce')
oi_xlsx['rest_t'] = pd.to_numeric(oi_xlsx[rcol], errors='coerce')
print("\nМощность по типам (power_t заполн / сумма т/год; rest_t заполн / сумма т):")
print(oi_xlsx.groupby('Тип объекта').agg(
    шт=('Идентификатор','size'),
    power_cnt=('power_t','count'), power_sum=('power_t','sum'),
    rest_cnt=('rest_t','count'), rest_sum=('rest_t','sum')
).round(1).to_string())

# Балансы по объектам за 2025 год
bal = pd.read_excel(BASE + r"\Данные ФГИС УТКО\Балансовые показатели\Выгрузка балансовых показателей по объектам _годовые.xlsx")
bal25 = bal[bal['Год'].astype(str).str.contains('2025')].copy()
print("\nБалансовые показатели по объектам (всего строк / за 2025 г.):", len(bal), "/", len(bal25))
m = oi_xlsx.merge(bal25, left_on='Идентификатор', right_on='Идентификатор объекта', how='outer', indicator=True)
print("Сопоставление 46 ОИ и балансов 2025 по Идентификатор:", m['_merge'].value_counts().to_dict())
only_bal = m[m['_merge']=='right_only']
if len(only_bal):
    print("Есть в балансах 2025, но НЕТ среди 46 действующих (первые 15):")
    print(only_bal[['Наименование объекта_y','Тип объекта_y','Масса принятых ТКО, т']].head(15).to_string(index=False))

# Таблица А.20
a20 = pd.read_excel(BASE + r"\Данные ФГИС УТКО\ИЗ ЭЛЕКТРОННОЙ МОДЕЛИ\Prilozheniya A-E\Приложение А\Таблица А.20- Характеристика объектов обращения с отходами, рассматриваемых в ТСОО.xlsx", header=None)
print("\nТаблица А.20 форма:", a20.shape)
for i in range(min(5, len(a20))): print("  row", i, [str(x)[:35] for x in a20.iloc[i].tolist()[:8]])

# сохраним реестр 46 объектов для визуальной проверки
out_oi = oi_xlsx[['Идентификатор','Реестровый номер','Наименование объекта','Муниципальное образование','Адрес','Тип объекта','Вид деятельности, осуществляемый на объекте','power_t','rest_t','lat','lon']].copy()
out_oi['факт_принято_2025_т'] = out_oi['Идентификатор'].map(bal25.set_index('Идентификатор объекта')['Масса принятых ТКО, т'].to_dict())
out_oi.to_csv(BASE + r"\GAUFGISUTKO_repo\scripts\analysis\A4_facilities_46_audit.csv", index=False, encoding='utf-8-sig')

# 2. АУДИТ ДУБЛЕЙ (МО + Адрес + Поток)
print("\n=== 2. АУДИТ 176 ГРУПП (МО + АДРЕС + ПОТОК) ===")
c = sqlite3.connect('file:' + BASE + r"\Слияние all резервная копия.gpkg?mode=ro", uri=True)
rows = c.execute('select fid,"Идентификатор","Муниципальное образование","Населенный пункт","Адрес","_Тип контейнера (бункера)","Capacity_m3","_Вид графика вывоза отходов","CTKO_KOL","КГО_KOL","PTKO_KOL",geom from _all_').fetchall()
def get_xy(g):
    flags = g[3]; env = {0:0,1:32,2:48,3:48,4:64}[(flags>>1)&7]
    wkb = g[8+env:]
    return struct.unpack(('<' if wkb[0]==1 else '>') + 'dd', wkb[5:21])
recs = []
for r in rows:
    x, y = get_xy(r[11]) if r[11] else (None, None)
    recs.append((r[0], r[1], r[2], r[3], (r[4] or '').strip(), r[5], r[6] or 0.0, r[7], x, y))
df = pd.DataFrame(recs, columns=['fid','id','mo','np','addr','stream','cap','sched','x','y'])
g = df.groupby(['mo','addr','stream'])
dups = g.filter(lambda t: len(t)>1)
print("Всего строк в группах >1:", len(dups), "групп:", dups.groupby(['mo','addr','stream']).ngroups)
# Классификация групп: пустой адрес? одинаковые координаты (<10м) или разные дома/точки?
stats = {'пустой_адрес':0, 'одинак_коорд_разн_ID':0, 'разн_коорд_>15м':0, 'одинак_ID':0}
examples = []
for (mo, addr, st), sub in dups.groupby(['mo','addr','stream']):
    if not addr:
        stats['пустой_адрес'] += len(sub); continue
    if sub['id'].nunique() < len(sub):
        stats['одинак_ID'] += len(sub); continue
    dx = (sub['x'].max() - sub['x'].min()) * 111000 * math.cos(math.radians(63))
    dy = (sub['y'].max() - sub['y'].min()) * 111000
    dist = math.hypot(dx, dy)
    if dist < 15:
        stats['одинак_коорд_разн_ID'] += len(sub)
        if len(examples) < 10:
            examples.append((mo[:20], addr[:35], st[:15], len(sub), round(dist,1), list(sub['cap']), list(sub['sched'])))
    else:
        stats['разн_коорд_>15м'] += len(sub)
print("Классификация (по числу строк):", stats)
print("Примеры групп с разными ID в одной точке (<15м):")
for e in examples: print(" ", e)
