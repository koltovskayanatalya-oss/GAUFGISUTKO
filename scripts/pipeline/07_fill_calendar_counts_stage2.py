# -*- coding: utf-8 -*-
"""
07_fill_calendar_counts_stage2.py

ЭТАП 2 заполнения "_Итоговое количество вывозов" (этап 1 = скрипт 06: нули).
Заполняются ТОЛЬКО пустые значения и ТОЛЬКО там, где частота однозначно
считается по календарю 2026 года:

  A. "Ежедневно"                    -> число дней пересечения периода действия с 2026 г.
  B. "Периодически по дням недели"
     при "Каждую неделю"            -> число указанных дней недели в пересечении периода с 2026 г.
  C. "Периодически по дням месяца"
     при "Выбранные дни месяца"     -> число существующих дат (день месяца) в пересечении.

НЕ заполняется (остаётся пустым, попадает в отчёт для следующих шагов):
  "По заявкам", "Каждые n через m дней", порядковые недели месяца
  ("Каждый второй/четвёртый..."), "Четные дни", смешанные значения с ';',
  строки с непрочитанными датами / периодом вне 2026 / непустыми исключёнными датами,
  и любые строки, не подходящие под правила выше.

Правила 12/52 не используются. Ноль не подставляется.
Заполненные ранее значения не перезаписываются. Другие поля не меняются.
Поле строковое, пишется строка, например "365".

Режим: DRY_RUN = True  -> только отчёт, без записи.
       DRY_RUN = False -> запись + повторная проверка + файл со списком FID.
"""
import os
import traceback
from collections import Counter
from datetime import date, datetime, timedelta

DRY_RUN = False
YEAR = 2026
LAYER_NAME = "Слияние_all"

F_SCHED = "_Вид графика вывоза отходов"
F_PERIOD = "_Периодичность вывоза"
F_DAYS = "_Дни вывоза отходов"
F_MONTHPER = "_Периодичность в рамках месяца"
F_START = "_Дата начала периода"
F_END = "_Дата окончания периода"
F_EXCL = "_Исключенные даты"
F_RESULT = "_Итоговое количество вывозов"
FIELDS = [F_SCHED, F_PERIOD, F_DAYS, F_MONTHPER, F_START, F_END, F_EXCL, F_RESULT]

WEEKDAYS = {"понедельник": 0, "вторник": 1, "среда": 2, "четверг": 3,
            "пятница": 4, "суббота": 5, "воскресенье": 6}


def txt(v):
    if v is None:
        return ""
    s = str(v).strip()
    return "" if s == "NULL" else s


def parse_date(v):
    if v is None:
        return None
    if hasattr(v, "toPyDate"):
        try:
            return v.toPyDate()
        except Exception:
            return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = txt(v)
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def split_list(s):
    return [x.strip() for x in s.replace(";", ",").split(",") if x.strip()]


def calc_row(sched, period, days, monthper, start, end, excl):
    """Возвращает (число вывозов | None, причина пропуска)."""
    sched, period, days, monthper = txt(sched), txt(period), txt(days), txt(monthper)
    if sched not in ("Ежедневно", "Периодически по дням недели",
                     "Периодически по дням месяца"):
        return None, "вид графика не в этапе 2: " + (sched or "<пусто>")
    if txt(excl):
        return None, "есть исключённые даты"
    d1, d2 = parse_date(start), parse_date(end)
    if d1 is None or d2 is None or d2 < d1:
        return None, "некорректный период"
    lo, hi = max(d1, date(YEAR, 1, 1)), min(d2, date(YEAR, 12, 31))
    if hi < lo:
        return None, "период вне %d года" % YEAR
    all_days = [lo + timedelta(i) for i in range((hi - lo).days + 1)]

    if sched == "Ежедневно":
        if period or days or monthper:
            return None, "ежедневно с доп. условиями"
        return len(all_days), ""

    if sched == "Периодически по дням недели":
        if monthper != "Каждую неделю" or period:
            return None, "недели: порядковая/смешанная периодичность"
        names = split_list(days.lower())
        if not names or any(n not in WEEKDAYS for n in names):
            return None, "недели: нераспознанные дни"
        wd = {WEEKDAYS[n] for n in names}
        return sum(1 for d in all_days if d.weekday() in wd), ""

    # по дням месяца
    if period != "Выбранные дни месяца" or monthper:
        return None, "месяц: другая периодичность"
    try:
        nums = {int(x) for x in split_list(days)}
    except ValueError:
        return None, "месяц: нераспознанные числа"
    if not nums or any(n < 1 or n > 31 for n in nums):
        return None, "месяц: числа вне 1..31"
    return sum(1 for d in all_days if d.day in nums), ""


# ---------------------------------------------------------------- QGIS часть
def run_qgis():
    from qgis.core import QgsProject, QgsFeatureRequest
    layers = QgsProject.instance().mapLayersByName(LAYER_NAME)
    if len(layers) != 1:
        raise RuntimeError("Нужен ровно один слой '%s', найдено %d" % (LAYER_NAME, len(layers)))
    layer = layers[0]
    names = [f.name() for f in layer.fields()]
    miss = [x for x in FIELDS if x not in names]
    if miss:
        raise RuntimeError("Нет полей: " + ", ".join(miss))
    if layer.isEditable():
        raise RuntimeError("Слой в режиме редактирования. Сохраните/отмените правки и повторите.")
    tname = layer.fields().at(layer.fields().indexFromName(F_RESULT)).typeName().lower()
    if not any(t in tname for t in ("string", "text", "char")):
        raise RuntimeError("Поле результата не строковое (%s)" % tname)
    ridx = layer.fields().indexFromName(F_RESULT)

    req = QgsFeatureRequest()
    req.setSubsetOfAttributes(FIELDS, layer.fields())
    req.setFlags(QgsFeatureRequest.NoGeometry)

    to_write, skipped, already = {}, Counter(), Counter()
    by_sched = Counter()
    for f in layer.getFeatures(req):
        cur = txt(f[F_RESULT])
        sched = txt(f[F_SCHED]) or "<пусто>"
        if cur != "":
            already[sched] += 1
            continue
        n, why = calc_row(f[F_SCHED], f[F_PERIOD], f[F_DAYS], f[F_MONTHPER],
                          f[F_START], f[F_END], f[F_EXCL])
        if n is None:
            skipped[(sched, why)] += 1
        else:
            to_write[f.id()] = str(n)
            by_sched[sched] += 1

    lines = ["=" * 72, "ЭТАП 2: КАЛЕНДАРНЫЙ РАСЧЁТ  (DRY_RUN=%s)" % DRY_RUN, "=" * 72,
             "Уже заполнено ранее (не трогаем): %d" % sum(already.values())]
    lines += ["  %s: %d" % kv for kv in already.most_common()]
    lines.append("К заполнению сейчас: %d" % len(to_write))
    lines += ["  %s: %d" % kv for kv in by_sched.most_common()]
    lines.append("Остаются пустыми (для следующих шагов): %d" % sum(skipped.values()))
    lines += ["  %6d | %s | %s" % (v, k[0], k[1]) for k, v in skipped.most_common()]
    dist = Counter(to_write.values())
    lines.append("Частые значения: " + ", ".join("%s×%d" % kv for kv in dist.most_common(8)))

    if not DRY_RUN and to_write:
        if not layer.startEditing():
            raise RuntimeError("Не удалось включить редактирование")
        try:
            for fid, val in to_write.items():
                if not layer.changeAttributeValue(fid, ridx, val):
                    raise RuntimeError("Не записан FID %s" % fid)
            if not layer.commitChanges():
                raise RuntimeError("commit: %s" % layer.commitErrors())
        except Exception:
            if layer.isEditable():
                layer.rollBack()
            raise
        bad = 0
        for f in layer.getFeatures(req):
            if f.id() in to_write and txt(f[F_RESULT]) != to_write[f.id()]:
                bad += 1
        lines.append("ЗАПИСАНО: %d. Повторная проверка, несоответствий: %d" % (len(to_write), bad))
        lines.append("ПРОВЕРКА: " + ("УСПЕШНО" if bad == 0 else "ТРЕБУЕТ ВНИМАНИЯ"))
        try:
            p = os.path.join(os.path.expanduser("~"), "07_stage2_written_fids.txt")
            with open(p, "w", encoding="utf-8") as fh:
                fh.write("\n".join("%s\t%s" % kv for kv in to_write.items()))
            lines.append("Список FID и значений: " + p + " (для отката)")
        except Exception:
            pass
    elif DRY_RUN:
        lines.append("DRY_RUN: ничего не записано.")
    lines.append("Другие поля не изменялись.")
    lines.append("=" * 72)
    report = "\n".join(lines)
    print(report)
    try:
        with open(os.path.join(os.path.expanduser("~"), "07_stage2_report.txt"), "w", encoding="utf-8") as fh:
            fh.write(report)
    except Exception:
        pass
    try:
        from qgis.utils import iface
        iface.messageBar().pushMessage("07 этап 2", "К заполнению/записано: %d" % len(to_write), level=3, duration=15)
    except Exception:
        pass


if True:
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
                iface.messageBar().pushMessage("07", "ОШИБКА: %s" % exc, level=2, duration=0)
            except Exception:
                pass
