# -*- coding: utf-8 -*-
"""Централизованная конфигурация путей проекта GAUFGISUTKO.

Позволяет запускать пайплайн на другой машине через переменные окружения
или локальный config.yaml без правки скриптов.
"""
import os
from pathlib import Path

try:
    import yaml  # опционально
except ImportError:
    yaml = None

REPO_ROOT = Path(os.environ.get("GAU_REPO_DIR", Path(__file__).resolve().parent))
BASE_DIR = REPO_ROOT.parent
_cfg = {}
_yaml_path = REPO_ROOT / "config.yaml"
if yaml is not None and _yaml_path.exists():
    with open(_yaml_path, encoding="utf-8") as _f:
        _cfg = yaml.safe_load(_f) or {}

WORK_DIR = Path(os.environ.get("GAU_WORK_DIR", _cfg.get("work_dir", str(BASE_DIR / "WORK" / "FGISUTKO_24_11_2026"))))
WORK_LEGACY_DIR = Path(os.environ.get("GAU_WORK_LEGACY_DIR", _cfg.get("work_legacy_dir", str(BASE_DIR / "WORK"))))
DATA_DIR = Path(os.environ.get("GAU_DATA_DIR", _cfg.get("data_dir", str(BASE_DIR / "Данные ФГИС УТКО"))))
ROAD_DIR = Path(os.environ.get("GAU_ROAD_DIR", _cfg.get("road_dir", str(BASE_DIR / "Дорожная сеть"))))

ROUTING_GPKG = WORK_DIR / "stage1_routing.gpkg"
GRAPH_GPKG = WORK_DIR / "stage1_road_graph.gpkg"
SETTL_GPKG = Path(os.environ.get("GAU_SETTL_GPKG", _cfg.get("settl_gpkg", str(WORK_DIR / "settlement_mass_points.gpkg"))))
BACKUP_GPKG = Path(os.environ.get("GAU_BACKUP_GPKG", _cfg.get("backup_gpkg", str(BASE_DIR / "Слияние all резервная копия.gpkg"))))
ROAD_SHP = Path(os.environ.get("GAU_ROAD_SHP", _cfg.get("road_shp", str(ROAD_DIR / "Граф дорог c Геопортала" / "lines_Граф дорог.shp"))))
NP_GEOJSON = Path(os.environ.get(
    "GAU_NP_GEOJSON",
    _cfg.get("np_geojson", str(WORK_LEGACY_DIR / "FGISUTKO_24_11" / "Готовые нас.пункты, граница АО, мун. деление 1 и 2 Geojson" / "naselennye_punkty_AO_11072026.geojson")),
))
ECO29_GPKG = Path(os.environ.get(
    "GAU_ECO29_GPKG",
    _cfg.get("eco29_gpkg", str(WORK_LEGACY_DIR / "FGISUTKO_24_11" / "Выгрузка реестра мест накопления отходов" / "Инфраструктурные_объекты_ЭКО_29.gpkg")),
))
BOUNDARY_DIR = Path(os.environ.get(
    "GAU_BOUNDARY_DIR",
    _cfg.get("boundary_dir", str(WORK_LEGACY_DIR / "FGISUTKO_27_11" / "FGISUTKO" / "LAYERS" / "Boundaries")),
))

ANALYSIS_DIR = REPO_ROOT / "scripts" / "analysis"
MAPS_DIR = REPO_ROOT / "01_Этап_1_Сценарная_логистика" / "maps"
