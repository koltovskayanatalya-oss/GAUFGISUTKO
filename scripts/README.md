# Скрипты проекта

Подробное описание пайплайна — [00_Общее/Пайплайн_расчёта.md](../00_Общее/Пайплайн_расчёта.md); поля и варианты массы — [00_Общее/Словарь_полей_и_варианты_массы.md](../00_Общее/Словарь_полей_и_варианты_массы.md).

```
scripts/
├── diagnostics/   диагностика (только чтение), QGIS Python Console
├── pipeline/      заполнение частоты и расчёт массы (пишет в слой), QGIS Python Console
├── analysis/      анализ и эталон, запускаются вне QGIS (python)
└── report/        сборка технического отчёта DOCX, вне QGIS
```

## Порядок запуска

| № | Скрипт | Назначение | Пишет в слой |
|---|---|---|---|
| 1 | `diagnostics/01_structure_capacity_audit.py` | Структура, ключ, контейнеры, `Capacity_m3` | нет |
| 2 | `diagnostics/02_schedule_frequency_audit.py` | Частоты, статусы, периоды | нет |
| 3 | `diagnostics/03_interval_calendar_2026_audit.py` | Проверка гипотезы цикла «n + m» | нет |
| 4 | `diagnostics/05_schedule_value_profile.py` | Профиль значений расписаний | нет |
| 5 | `pipeline/06_fill_confirmed_schedule_counts.py` | Нули: 54 + 155 = 209 | `_Итоговое количество вывозов` |
| 6 | `pipeline/07_fill_calendar_counts_stage2.py` | Календарь: 9 806 | то же |
| 7 | `pipeline/08_fill_ordinal_weeks_stage3.py` | Порядковые недели: 354 | то же |
| 8 | `pipeline/09_fill_with_excluded_dates_stage4.py` | Исключённые даты: 182 | то же |
| 9 | `pipeline/11_fill_remaining_stage5.py` | Остаток: 2 459; статус частоты | то же, `freq_status` |
| 10 | `pipeline/10_calc_mass_scenarios.py` | Массы (4 варианта), коэффициенты МО | `mass_base_t`, `mass_cal_t`, `mass_cal_cap_t`, `mass_model_t`, `mass_scale_mo` |
| 11 | `pipeline/12_aggregate_by_settlement.py` | Агрегация по городам и НП (до графа дорог) | `np_clean`, `np_type`, `np_oktmo`, `np_match_method`; `analysis/np_mass_model.csv`, `np_mass_cities.csv` |
| 12 | `pipeline/13_create_settlement_points_layer.py` | Точечные слои городов и НП для визуализации в QGIS | `settlement_mass_points.gpkg` (`cities_mass_points`, `np_mass_points`) |
| 13 | `pipeline/14_build_stage1_routing_gpkg.py` | Сборка рабочей базы `stage1_routing.gpkg` (шаги 3–4) | `mno_demand`, `mno_points`, `infrastructure_active`, `infrastructure_excluded`, границы |
| 14 | `pipeline/15_finalize_facilities_and_flows.py` | Фиксация статусов 46 ОИ (Североонежск, Савинский, Верхняя Тойма) | обновляет `infrastructure_active` и стиль карты |
| 15 | `pipeline/16_prepare_road_graph.py` | Топологическая очистка (`noding`), WGS 84 длины, компоненты связности графа | `stage1_road_graph.gpkg` (`road_edges`, `road_nodes`) |
| 16 | `pipeline/17_snap_and_od_matrix.py` | Двухпроходная привязка и матрица расстояний `od_matrix` (`SciPy Dijkstra`) | `snapped_demand`, `snapped_facilities`, `od_matrix` |
| 17 | `pipeline/18_calc_scenarios_S0_S4.py` | Сценарии `S0–S4` по 3 массам и потокам + 6 перекрёстных проверок | таблицы в `stage1_routing.gpkg` + `analysis/*.csv` |
| 18 | `pipeline/19_prepare_stage1_maps_layers.py` | Картографические слои потоков/нагрузок и 5 PNG-карт `Э1-К01`–`Э1-К05` | слои в `stage1_routing.gpkg` + `maps/E1_K0*.png` |
| 19 | `pipeline/20_load_flow_layers_in_qgis.py` | Загрузка и оформление слоёв потоков S0–S4 и перегрузов в QGIS | QGIS (визуальная приёмка) |
| 20 | `analysis/A1…A4` | Анализ, подбор параметров, итоговые таблицы, аудит 46 ОИ | нет (вне QGIS) |
| 21 | `analysis/A5_scientific_validation_and_milp.py` | Hold-out CV (15/8), 2×2 ANOVA (`S1_cap`), LP (`S5_opt`, `S5_opt_2leg_free`, `S5_opt_2leg_sort`), 2-реж. МК + ΔW, время/CO₂/чувствительность ставок | `analysis/A5_*.csv` |
| 22 | `report/build_technical_report.py` | Двухпроходная сборка отчёта ГОСТ 7.32-2017 (OMML + PAGEREF + PDF из Word COM) | `Отчет_НИР_Этап_1_ГОСТ_7_32_2017.docx/.pdf` |

> Централизованные пути задаются во всех скриптах через [`config.py`](../config.py) (`config.example.yaml` или переменные `GAU_WORK_DIR`, `GAU_REPO_DIR`). Зависимости: [`requirements.txt`](../requirements.txt), [`environment.yml`](../environment.yml). Автотесты: `python -m unittest tests/test_totals.py`. Контрольные суммы: [`CHECKSUMS.sha256`](../CHECKSUMS.sha256) (и [`CHECKSUMS_LOCAL_GPKG.sha256`](../CHECKSUMS_LOCAL_GPKG.sha256) для локальных `.gpkg`).

> Номера файлов 10 и 11 исторические: по смыслу скрипт 11 (заполнение остатка) выполняется **перед** 10 (массы).

## Общие правила

- Слой не в режиме редактирования; перед запуском сохранить правки; рекомендуется копия GeoPackage.
- Скрипты записи заполняют только пустые значения (кроме пересчитываемых полей массы), после записи проверяют результат и сохраняют список FID в домашней папке.
- Правила прежних сценариев «12 вывозов» и «ограничение 52» не применяются. Исключение — **условное** допущение 12 вывозов для «По заявкам» (параметр `REQUEST_F` в скрипте 11; помечено `freq_status`).
- Поле `mno_mass_calculation` — старое, скриптами не изменяется.
