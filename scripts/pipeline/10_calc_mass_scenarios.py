# -*- coding: utf-8 -*-
"""
10_calc_mass_scenarios.py

Расчёт массы в НОВЫХ полях слоя "Слияние_all". Поле "_Итоговое количество вывозов"
и старое "mno_mass_calculation" НЕ изменяются.

Добавляет/пересчитывает поля:
  freq_status      — статус частоты: "определена" | "ноль: подтверждён (нет вывоза / выбранные даты)" |
                     "неопределена: По заявкам" | "неопределена: прочее"
  mass_base_t      — прежний сценарий: Capacity * F * Kзап * ρ (СТКО/РТКО 0.75 x 0.22; КГО 0.60 x 0.15)
  mass_cal_t       — калиброванный сценарий (параметры блока PARAMS_CAL: ρ по нормативам ~0.14,
                     Kзап 0.60 для ТКО; подобраны так, что сумма по МО ≈ официальной массе)
  mass_cal_cap_t   — mass_cal_t с потолком по МО: если сумма МО > официальной массы образования
                     (reference_official_by_mo.csv), строки МО умножаются на official / сумма (≤ 1)

Строки с НЕОПРЕДЕЛЁННОЙ частотой (пустое "_Итоговое количество вывозов"):
  REQUEST_F = None -> масса NULL (исключены из расчёта);
  REQUEST_F = число (например 0, 6, 12) -> масса считается при таком условном числе вывозов,
  далее умножается на UNDEFINED_WEIGHT (0..1). Для "По заявкам" и "прочее" отдельно.

Параметры меняйте в блоке ниже и запускайте скрипт заново (производные поля пересчитываются).
Слой не должен быть в режиме редактирования.
"""
import csv
import os
import re
import sys
import traceback
from collections import defaultdict
from pathlib import Path


def _load_cfg():
    cands = []
    if "GAU_REPO_DIR" in os.environ:
        cands.append(Path(os.environ["GAU_REPO_DIR"]))
    try:
        cands.append(Path(__file__).resolve().parents[2])
    except NameError:
        pass
    try:
        from qgis.core import QgsProject
        hp = Path(QgsProject.instance().homePath())
        cands.extend([hp, hp.parent / "GAUFGISUTKO_repo", hp.parent.parent / "GAUFGISUTKO_repo"])
    except Exception:
        pass
    cands.extend([Path.cwd(), *[p.parent / "GAUFGISUTKO_repo" for p in Path.cwd().parents]])
    for p in cands:
        if (p / "config.py").exists():
            if str(p) not in sys.path:
                sys.path.insert(0, str(p))
            import config as cfg
            return cfg
    raise FileNotFoundError("Не найден config.py (задайте GAU_REPO_DIR или положите скрипт в GAUFGISUTKO_repo)")


_cfg = _load_cfg()

# ================== ПАРАМЕТРЫ ==================
LAYER_NAME = "Слияние_all"
REFERENCE_CSV = str(_cfg.ANALYSIS_DIR / "reference_official_by_mo.csv")

# поток -> (Kзап, ρ т/м3)
PARAMS_BASE = {"СТКО": (0.75, 0.22), "РТКО": (0.75, 0.22), "КГО": (0.60, 0.15)}
PARAMS_CAL = {"СТКО": (0.60, 0.14), "РТКО": (0.60, 0.14), "КГО": (0.60, 0.15)}

# Неопределённая частота: условное число вывозов и вес (доля). None -> исключить (масса NULL).
REQUEST_F = None          # "По заявкам"
REQUEST_WEIGHT = 1.0
OTHER_UNDEF_F = None      # прочие строки без частоты
OTHER_UNDEF_WEIGHT = 1.0

DRY_RUN = False
# ===============================================

STREAMS = {"Для совместного накопления ТКО": "СТКО",
           "Для раздельного накопления ТКО": "РТКО",
           "Для крупногабаритных отходов": "КГО"}
F_MO = "Муниципальное образование"
F_STREAM = "_Тип контейнера (бункера)"
F_CAP = "Capacity_m3"
F_SCHED = "_Вид графика вывоза отходов"
F_FREQ = "_Итоговое количество вывозов"
NEW_FIELDS = ["mass_base_t", "mass_cal_t", "mass_cal_cap_t", "mass_model_t", "mass_scale_mo"]
ZERO_SCHEDULES = ("Вывоз не осуществляется", "Выбранные даты")


def txt(v):
    if v is None:
        return ""
    try:
        if v.isNull():
            return ""
    except AttributeError:
        pass
    s = str(v).strip()
    return "" if s == "NULL" else s


def num(v):
    s = txt(v).replace(",", ".")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def key(s):
    return re.sub(r"[^а-яa-z0-9]", "", str(s).lower().replace("ё", "е"))


def load_reference():
    ref = {}
    with open(REFERENCE_CSV, encoding="utf-8") as fh:
        for r in csv.DictReader(fh):
            ref[key(r["МО"])] = float(r["official_t"])
    return ref


def compute(records, ref):
    """records: список dict(mo, stream, cap, sched, freq_text). Возвращает список результатов
    (status, mass_base, mass_cal, mass_cal_cap) и сводку."""
    out = []
    mo_sum_cal = defaultdict(float)
    for r in records:
        stream = r["stream"]
        cap = r["cap"] if r["cap"] is not None else 0.0
        f = num(r["freq_text"])
        sched = r["sched"]
        weight = 1.0
        if f is not None:
            status = "ноль: подтверждён (нет вывоза / выбранные даты)" if (f == 0 and sched in ZERO_SCHEDULES) \
                else "определена"
        elif sched == "По заявкам":
            status = "неопределена: По заявкам"
            f, weight = REQUEST_F, REQUEST_WEIGHT
        else:
            status = "неопределена: прочее"
            f, weight = OTHER_UNDEF_F, OTHER_UNDEF_WEIGHT
        if stream not in PARAMS_BASE or f is None:
            out.append([status, None, None, None, None, None])
            continue
        kb, rb = PARAMS_BASE[stream]
        kc, rc = PARAMS_CAL[stream]
        mb = cap * f * kb * rb * weight
        mc = cap * f * kc * rc * weight
        out.append([status, mb, mc, None, None, None])
        mo_sum_cal[r["mo"]] += mc
    scale, scale2 = {}, {}
    for mo, s in mo_sum_cal.items():
        off = ref.get(key(mo))
        scale[mo] = min(1.0, off / s) if (off and s > 0) else 1.0      # только вниз
        scale2[mo] = (off / s) if (off and s > 0) else 1.0             # в обе стороны (модельная масса)
    for rec, o in zip(records, out):
        if o[2] is not None:
            o[3] = o[2] * scale.get(rec["mo"], 1.0)
            o[4] = o[2] * scale2.get(rec["mo"], 1.0)
            o[5] = scale2.get(rec["mo"], 1.0)
    return out, scale, mo_sum_cal, scale2


def make_field(name, kind):
    from qgis.core import QgsField
    try:
        from qgis.PyQt.QtCore import QMetaType
        t = QMetaType.Type.Double if kind == "d" else QMetaType.Type.QString
        return QgsField(name, t)
    except Exception:
        from qgis.PyQt.QtCore import QVariant
        return QgsField(name, QVariant.Double if kind == "d" else QVariant.String)


def run_qgis():
    from qgis.core import QgsProject, QgsFeatureRequest
    layers = QgsProject.instance().mapLayersByName(LAYER_NAME)
    if len(layers) != 1:
        raise RuntimeError("Нужен ровно один слой '%s', найдено %d" % (LAYER_NAME, len(layers)))
    layer = layers[0]
    if layer.isEditable():
        raise RuntimeError("Слой в режиме редактирования. Сохраните/отмените правки и повторите.")
    need = [F_MO, F_STREAM, F_CAP, F_SCHED, F_FREQ]
    miss = [x for x in need if layer.fields().indexFromName(x) < 0]
    if miss:
        raise RuntimeError("Нет полей: " + ", ".join(miss))
    ref = load_reference()

    req = QgsFeatureRequest()
    req.setSubsetOfAttributes(need, layer.fields())
    req.setFlags(QgsFeatureRequest.NoGeometry)
    fids, records = [], []
    for f in layer.getFeatures(req):
        fids.append(f.id())
        records.append(dict(mo=txt(f[F_MO]), stream=STREAMS.get(txt(f[F_STREAM]), txt(f[F_STREAM])),
                            cap=num(f[F_CAP]), sched=txt(f[F_SCHED]), freq_text=txt(f[F_FREQ])))
    results, scale, mo_sum, scale2 = compute(records, ref)

    # сводка
    tot = defaultdict(float)
    by_status = defaultdict(int)
    for rec, o in zip(records, results):
        by_status[o[0]] += 1
        for i, nm in enumerate(("base", "cal", "cap", "model"), start=1):
            if o[i] is not None:
                tot[nm] += o[i]
    lines = ["=" * 72, "МАССА: СЦЕНАРИИ  (DRY_RUN=%s)" % DRY_RUN, "=" * 72,
             "REQUEST_F=%s (вес %s); OTHER_UNDEF_F=%s (вес %s)" % (REQUEST_F, REQUEST_WEIGHT, OTHER_UNDEF_F, OTHER_UNDEF_WEIGHT),
             "Статусы частоты:"]
    lines += ["  %6d | %s" % (v, k) for k, v in sorted(by_status.items(), key=lambda x: -x[1])]
    lines.append("Масса, т/год: прежний = %.0f; калиброванный = %.0f; с потолком по МО = %.0f; "
                 "МОДЕЛЬНАЯ (mass_model_t, сходится с официальной по каждому МО) = %.0f"
                 % (tot["base"], tot["cal"], tot["cap"], tot["model"]))
    lines.append("Коэффициенты МО (mass_scale_mo) вне 0.5..2: " + ", ".join(
        "%s=%.2f" % (m, s) for m, s in sorted(scale2.items()) if s < 0.5 or s > 2) or "нет")
    lines.append("Официальная масса по сопоставленным МО слоя: %.0f т" % sum(ref[key(m)] for m in scale if key(m) in ref))
    lines.append("МО, где сработал потолок (коэффициент < 1):")
    for mo, s in sorted(scale.items(), key=lambda x: x[1]):
        if s < 0.9999:
            lines.append("  %-42s масса_cal=%8.0f  офиц=%8.0f  коэф=%.2f" % (mo, mo_sum[mo], ref[key(mo)], s))

    if not DRY_RUN:
        pr = layer.dataProvider()
        add = [make_field(n, "s" if n == "freq_status" else "d") for n in NEW_FIELDS
               if layer.fields().indexFromName(n) < 0]
        if add:
            if not pr.addAttributes(add):
                raise RuntimeError("Не удалось добавить поля")
            layer.updateFields()
        idx = [layer.fields().indexFromName(n) for n in NEW_FIELDS]
        if not layer.startEditing():
            raise RuntimeError("Не удалось включить редактирование")
        try:
            for fid, o in zip(fids, results):
                for i, v in zip(idx, o[1:]):
                    if not layer.changeAttributeValue(fid, i, v):
                        raise RuntimeError("Не записан FID %s" % fid)
            if not layer.commitChanges():
                raise RuntimeError("commit: %s" % layer.commitErrors())
        except Exception:
            if layer.isEditable():
                layer.rollBack()
            raise
        s_cal = sum((f["mass_cal_t"] or 0) for f in layer.getFeatures() if f["mass_cal_t"] is not None)
        lines.append("ЗАПИСАНО: %d строк. Проверка: сумма mass_cal_t в слое = %.0f (ожидалось %.0f) -> %s"
                     % (len(fids), s_cal, tot["cal"], "УСПЕШНО" if abs(s_cal - tot["cal"]) < 1 else "ТРЕБУЕТ ВНИМАНИЯ"))
    else:
        lines.append("DRY_RUN: ничего не записано.")
    lines.append("Поля _Итоговое количество вывозов и mno_mass_calculation не изменялись.")
    lines.append("=" * 72)
    report = "\n".join(lines)
    print(report)
    try:
        with open(os.path.join(os.path.expanduser("~"), "10_mass_report.txt"), "w", encoding="utf-8") as fh:
            fh.write(report)
    except Exception:
        pass


try:
    import qgis  # noqa: F401
    _in_qgis = True
except ImportError:
    _in_qgis = False
if _in_qgis:
    try:
        run_qgis()
    except Exception as exc:
        print("=" * 72)
        print("ОШИБКА, ИЗМЕНЕНИЙ НЕТ (или откат): %s" % exc)
        print(traceback.format_exc())
        try:
            from qgis.utils import iface
            iface.messageBar().pushMessage("10", "ОШИБКА: %s" % exc, level=2, duration=0)
        except Exception:
            pass
