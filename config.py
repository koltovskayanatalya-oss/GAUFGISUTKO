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
_cfg = {}
_yaml_path = REPO_ROOT / "config.yaml"
if yaml is not None and _yaml_path.exists():
    with open(_yaml_path, encoding="utf-8") as _f:
        _cfg = yaml.safe_load(_f) or {}

WORK_DIR = Path(os.environ.get("GAU_WORK_DIR", _cfg.get("work_dir", str(REPO_ROOT.parent / "WORK" / "FGISUTKO_24_11_2026"))))
DATA_DIR = Path(os.environ.get("GAU_DATA_DIR", _cfg.get("data_dir", str(REPO_ROOT.parent / "Данные ФГИС УТКО"))))
ROAD_DIR = Path(os.environ.get("GAU_ROAD_DIR", _cfg.get("road_dir", str(REPO_ROOT.parent / "Дорожная сеть"))))

ROUTING_GPKG = WORK_DIR / "stage1_routing.gpkg"
GRAPH_GPKG = WORK_DIR / "stage1_road_graph.gpkg"
SETTL_GPKG = WORK_DIR / "settlement_mass_points.gpkg"
ANALYSIS_DIR = REPO_ROOT / "scripts" / "analysis"
MAPS_DIR = REPO_ROOT / "01_Этап_1_Сценарная_логистика" / "maps"
