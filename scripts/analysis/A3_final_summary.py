# -*- coding: utf-8 -*-
"""A3_final_summary.py (вне QGIS, только чтение)

Воспроизводит итоговые числа пайплайна 06–11 на копии слоя (GeoPackage) и сохраняет таблицы
для технического отчёта:
  A3_final_by_mo.csv      — по МО: ёмкость, 4 варианта массы, эталон, коэффициенты
  A3_by_stream.csv        — по потокам: строки, ёмкость, 4 варианта массы
  A3_by_schedule.csv      — по видам графика: строки, ёмкость, число вывозов (среднее), массы
  A3_freq_status.csv      — статусы частоты (как в поле freq_status)
Запуск: python A3_final_summary.py   (нужны pandas; путь к gpkg — в BASE)
"""
import sqlite3, sys, importlib.util
from collections import defaultdict
from pathlib import Path
import pandas as pd

_REPO = Path(__file__).resolve().parents[2]
if str(_REPO) not in sys.path:
    sys.path.insert(0, str(_REPO))
import config as cfg

sys.stdout.reconfigure(encoding='utf-8')
BASE = str(cfg.BASE_DIR)
SCR = str(cfg.REPO_ROOT / "scripts")
GPKG = str(cfg.BACKUP_GPKG)


def load(name, rel):
    sp = importlib.util.spec_from_file_location(name, SCR + "\\" + rel)
    m = importlib.util.module_from_spec(sp)
    sp.loader.exec_module(m)
    return m


m7 = load("m7", r"pipeline\07_fill_calendar_counts_stage2.py")
m8 = load("m8", r"pipeline\08_fill_ordinal_weeks_stage3.py")
m9 = load("m9", r"pipeline\09_fill_with_excluded_dates_stage4.py")
m11 = load("m11", r"pipeline\11_fill_remaining_stage5.py")
m10 = load("m10", r"pipeline\10_calc_mass_scenarios.py")

c = sqlite3.connect("file:" + GPKG + "?mode=ro", uri=True)
cols = m11.FIELDS[:-1]
q = ('select fid,"Муниципальное образование","_Тип контейнера (бункера)","Capacity_m3",' +
     ",".join('"%s"' % x for x in cols) + " from _all_")
rows = c.execute(q).fetchall()

recs, meta = [], []
for r in rows:
    rec = dict(zip(cols, r[4:]))
    s = rec[m11.F_SCHED]
    status = None
    if s in m11.ZERO_SCHEDULES:
        n, status = 0, "ноль: подтверждён"
    else:
        n = None
        if s != "По заявкам":
            for m in (m9, m7, m8):
                n, _ = m.calc_row(s, rec[m11.F_PERIOD], rec[m11.F_DAYS], rec[m11.F_MONTHPER],
                                  rec[m11.F_START], rec[m11.F_END], rec[m11.F_EXCL])
                if n is not None:
                    status = "определена (календарь)"
                    break
        if n is None:
            n, status = m11.calc_row(rec)
    recs.append(dict(mo=r[1], stream=m10.STREAMS.get(r[2], r[2]), cap=r[3], sched=s, freq_text=str(n)))
    meta.append((r[1], m10.STREAMS.get(r[2], r[2]), r[3] or 0.0, s, n, status))

ref = m10.load_reference()
out, scale, mo_sum, scale2 = m10.compute(recs, ref)

df = pd.DataFrame(meta, columns=["МО", "поток", "ёмкость_м3", "график", "F", "freq_status"])
df[["mass_base_t", "mass_cal_t", "mass_cal_cap_t", "mass_model_t", "mass_scale_mo"]] = [o[1:] for o in out]

MC = ["mass_base_t", "mass_cal_t", "mass_cal_cap_t", "mass_model_t"]
g = df.groupby("МО").agg(строк=("F", "size"), ёмкость_м3=("ёмкость_м3", "sum"), **{k: (k, "sum") for k in MC})
g["эталон_реестр_МО_т"] = [ref.get(m10.key(m)) for m in g.index]
g["коэф_до_эталона"] = g["эталон_реестр_МО_т"] / g["mass_cal_t"]
g["коэф_потолок"] = [scale.get(m, 1.0) for m in g.index]
g.round(2).to_csv(SCR + r"\analysis\A3_final_by_mo.csv", encoding="utf-8-sig")

s = df.groupby("поток").agg(строк=("F", "size"), ёмкость_м3=("ёмкость_м3", "sum"), **{k: (k, "sum") for k in MC})
s.round(2).to_csv(SCR + r"\analysis\A3_by_stream.csv", encoding="utf-8-sig")

h = df.groupby("график").agg(строк=("F", "size"), ёмкость_м3=("ёмкость_м3", "sum"),
                             F_среднее=("F", "mean"), **{k: (k, "sum") for k in MC})
h.round(2).to_csv(SCR + r"\analysis\A3_by_schedule.csv", encoding="utf-8-sig")

st = df.groupby("freq_status").size().sort_values(ascending=False).rename("строк")
st.to_csv(SCR + r"\analysis\A3_freq_status.csv", encoding="utf-8-sig")

pd.set_option("display.width", 220)
print(s.round(0)); print(h.round(1)); print(st)
print("ИТОГО:", {k: round(df[k].sum()) for k in MC})
print("Эталон по сопоставленным МО:", round(sum(ref[m10.key(m)] for m in g.index)))
