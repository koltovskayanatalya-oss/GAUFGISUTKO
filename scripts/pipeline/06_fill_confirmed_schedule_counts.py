# -*- coding: utf-8 -*-
"""
06_fill_confirmed_schedule_counts.py

Заполняет поле "_Итоговое количество вывозов" только для двух
однозначно подтверждённых вариантов расписания за 2026 год:

- "Вывоз не осуществляется" -> "0" (ожидается 54 записи);
- "Выбранные даты" -> "0" (ожидается 155 записей; пользователь подтвердил,
  что выбранные даты фактически не заданы).

Все остальные записи остаются без изменений. Скрипт не меняет другие поля
и не перезаписывает уже заполненные значения.

Запускать в QGIS Python Console на слое "Слияние_all".
"""

from qgis.core import QgsProject, QgsWkbTypes

LAYER_NAME = "Слияние_all"
SCHEDULE_FIELD = "_Вид графика вывоза отходов"
RESULT_FIELD = "_Итоговое количество вывозов"

# Контрольные количества из последней диагностики.
EXPECTED_COUNTS = {
    "Вывоз не осуществляется": 54,
    "Выбранные даты": 155,
}

VALUE_TO_WRITE = "0"


def is_empty(value):
    """Считает пустыми NULL, None и строки из пробелов."""
    # QGIS NULL (QVariant) при str() даёт "NULL" — тоже считаем пустым
    if value is None:
        return True
    try:
        if value.isNull():
            return True
    except AttributeError:
        pass
    return str(value).strip() in ("", "NULL")


def main():
    project = QgsProject.instance()
    layers = project.mapLayersByName(LAYER_NAME)

    if len(layers) != 1:
        raise RuntimeError(
            "Ожидался ровно один слой '{}', найдено: {}."
            .format(LAYER_NAME, len(layers))
        )

    layer = layers[0]

    if not layer.isValid():
        raise RuntimeError("Слой '{}' недействителен.".format(LAYER_NAME))

    if layer.isEditable():
        raise RuntimeError(
            "Слой уже находится в режиме редактирования. "
            "Сначала сохраните или отмените текущие правки, "
            "затем запустите скрипт снова. Скрипт не должен "
            "случайно сохранить посторонние изменения."
        )

    field_names = [field.name() for field in layer.fields()]
    for required_field in (SCHEDULE_FIELD, RESULT_FIELD):
        if required_field not in field_names:
            raise RuntimeError(
                "В слое отсутствует обязательное поле: {}"
                .format(required_field)
            )

    schedule_idx = layer.fields().indexFromName(SCHEDULE_FIELD)
    result_idx = layer.fields().indexFromName(RESULT_FIELD)

    result_field = layer.fields().at(result_idx)
    type_name = result_field.typeName().lower()

    # В текущем слое поле подтверждено как строковое.
    if not any(token in type_name for token in ("string", "text", "char")):
        raise RuntimeError(
            "Поле '{}' имеет тип '{}', а скрипт рассчитан на строковое поле. "
            "Изменения не внесены."
            .format(RESULT_FIELD, result_field.typeName())
        )

    # Сначала полная проверка количества записей по типам расписания.
    actual_counts = {name: 0 for name in EXPECTED_COUNTS}
    empty_candidates = {name: [] for name in EXPECTED_COUNTS}
    already_filled = {name: 0 for name in EXPECTED_COUNTS}

    total_features = 0

    for feature in layer.getFeatures():
        total_features += 1
        schedule_type = feature[schedule_idx]

        if schedule_type not in EXPECTED_COUNTS:
            continue

        actual_counts[schedule_type] += 1

        current_value = feature[result_idx]
        if is_empty(current_value):
            empty_candidates[schedule_type].append(feature.id())
        else:
            already_filled[schedule_type] += 1

    print("=" * 72)
    print("ПРОВЕРКА ПЕРЕД ЗАПОЛНЕНИЕМ")
    print("Слой: {}".format(LAYER_NAME))
    print("Всего записей: {}".format(total_features))

    for schedule_type, expected in EXPECTED_COUNTS.items():
        actual = actual_counts[schedule_type]
        print(
            "{}: найдено {}, ожидалось {}, пустых {}, уже заполнено {}"
            .format(
                schedule_type,
                actual,
                expected,
                len(empty_candidates[schedule_type]),
                already_filled[schedule_type],
            )
        )

        if actual != expected:
            raise RuntimeError(
                "Количество записей типа '{}' не совпадает с контрольным: "
                "найдено {}, ожидалось {}. Изменения не внесены."
                .format(schedule_type, actual, expected)
            )

    total_to_write = sum(len(ids) for ids in empty_candidates.values())

    if total_to_write == 0:
        print("Заполнять нечего: все подходящие записи уже заполнены.")
        print("=" * 72)
        return

    print("Будет заполнено пустых значений: {}".format(total_to_write))
    print("Другие типы расписаний и непустые значения не затрагиваются.")

    # Начинаем редактирование только после завершения всех проверок.
    if not layer.startEditing():
        raise RuntimeError(
            "Не удалось включить режим редактирования. Изменения не внесены."
        )

    written_by_type = {name: 0 for name in EXPECTED_COUNTS}

    try:
        for schedule_type, feature_ids in empty_candidates.items():
            for fid in feature_ids:
                if not layer.changeAttributeValue(
                    fid, result_idx, VALUE_TO_WRITE
                ):
                    raise RuntimeError(
                        "Не удалось изменить запись FID {}.".format(fid)
                    )
                written_by_type[schedule_type] += 1

        if not layer.commitChanges():
            errors = layer.commitErrors()
            raise RuntimeError(
                "Не удалось сохранить изменения:\n{}".format(
                    "\n".join(errors) if errors else "Причина не указана."
                )
            )

    except Exception:
        if layer.isEditable():
            layer.rollBack()
        raise

    # Повторная проверка уже сохранённых значений.
    verified_by_type = {name: 0 for name in EXPECTED_COUNTS}
    wrong_by_type = {name: 0 for name in EXPECTED_COUNTS}

    for feature in layer.getFeatures():
        schedule_type = feature[schedule_idx]
        if schedule_type not in EXPECTED_COUNTS:
            continue

        if str(feature[result_idx]).strip() == VALUE_TO_WRITE:
            verified_by_type[schedule_type] += 1
        elif is_empty(feature[result_idx]):
            wrong_by_type[schedule_type] += 1

    print("=" * 72)
    print("РЕЗУЛЬТАТ")
    for schedule_type in EXPECTED_COUNTS:
        print(
            "{}: записано {}, теперь со значением 0 — {}, пустых осталось {}"
            .format(
                schedule_type,
                written_by_type[schedule_type],
                verified_by_type[schedule_type],
                wrong_by_type[schedule_type],
            )
        )

    print("Всего записано: {}".format(sum(written_by_type.values())))
    print(
        "Проверка: {}".format(
            "УСПЕШНО"
            if all(wrong_by_type[name] == 0 for name in EXPECTED_COUNTS)
            else "ТРЕБУЕТ ВНИМАНИЯ"
        )
    )
    print("Другие поля не изменялись.")
    print("=" * 72)


import traceback

try:
    main()
except Exception as exc:
    print("=" * 72)
    print("ОШИБКА, ИЗМЕНЕНИЙ НЕТ (или выполнен откат): {}".format(exc))
    print(traceback.format_exc())
    try:
        from qgis.utils import iface
        iface.messageBar().pushMessage(
            "06_fill", "ОШИБКА: {}".format(exc), level=2, duration=0
        )
    except Exception:
        pass
