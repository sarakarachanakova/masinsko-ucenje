"""Вчитување на податоците за тешки метали во почва и пресметка на индекси на загадување.

Податоци: Zhou et al. (2022), Applied Sciences 12(18), 9345,
Mendeley Data doi:10.17632/zrz3g2s8rm.1 (Гуангжу: паркови, депонија Likeng, индустриска зона Huangpu).
"""
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
DATA_FILE = ROOT / "data" / "guangzhou_heavy_metals.xlsx"

METALS = ["Cu", "Zn", "Ni", "Pb", "Cr", "Cd", "As", "Hg"]

# Позадински (природни) вредности за почви во провинција Гуангдонг, mg/kg (CNEMC, 1990)
BACKGROUND = {"Cu": 17.0, "Zn": 47.3, "Ni": 14.4, "Pb": 36.0,
              "Cr": 50.5, "Cd": 0.056, "As": 8.9, "Hg": 0.078}

# Фактори на токсичен одговор (Hakanson, 1980; Xu et al., 2008 за Zn и Ni)
TOXIC_FACTOR = {"Cu": 5, "Zn": 1, "Ni": 5, "Pb": 5,
                "Cr": 2, "Cd": 30, "As": 10, "Hg": 40}

SITES = {"City park": "Парк", "Likeng landfill": "Депонија", "Huanpu Industrial": "Индустриска зона"}

# Класи на потенцијален еколошки ризик (RI) според Hakanson
RISK_BINS = [0, 150, 300, 600, np.inf]
RISK_LABELS = ["Низок", "Умерен", "Значителен", "Многу висок"]

# Редови со збирна статистика на дното на секој лист во Excel датотеката
_SUMMARY_ROWS = {"ave", "std", "cv", "min", "max"}


def load_raw() -> pd.DataFrame:
    sheets = pd.read_excel(DATA_FILE, sheet_name=None)
    frames = []
    for sheet, df in sheets.items():
        df = df.rename(columns=lambda c: "id" if c == "Sample ID" else c.split()[0])
        df = df[~df["id"].astype(str).str.strip().str.lower().isin(_SUMMARY_ROWS)].copy()
        df["site"] = SITES[sheet]
        frames.append(df)
    data = pd.concat(frames, ignore_index=True)
    data[METALS] = data[METALS].astype(float)
    # Вредности под границата на детекција (запишани како 1e-5) се заменуваат со половина
    # од најмалата измерена вредност за тој метал (вообичаена DL/2 замена)
    for m in METALS:
        below = data[m] < 1e-4
        data.loc[below, m] = data.loc[~below, m].min() / 2
    return data


def pollution_indices(data: pd.DataFrame) -> pd.DataFrame:
    """Додава индекси: PI (единечен), NIPI (Немеров), Igeo (геоакумулациски), Er (еколошки) и RI."""
    out = data.copy()
    bg = pd.Series(BACKGROUND)
    pi = out[METALS].div(bg)
    for m in METALS:
        out[f"PI_{m}"] = pi[m]
        out[f"Igeo_{m}"] = np.log2(out[m] / (1.5 * bg[m]))
        out[f"Er_{m}"] = TOXIC_FACTOR[m] * pi[m]
    out["NIPI"] = np.sqrt((pi.mean(axis=1) ** 2 + pi.max(axis=1) ** 2) / 2)
    out["RI"] = out[[f"Er_{m}" for m in METALS]].sum(axis=1)
    out["risk"] = pd.cut(out["RI"], RISK_BINS, labels=RISK_LABELS, right=False)
    return out


def load_dataset() -> pd.DataFrame:
    return pollution_indices(load_raw())


def features(data: pd.DataFrame) -> np.ndarray:
    """Концентрациите се лог-нормално распределени, па се користи log10."""
    return np.log10(data[METALS].to_numpy())


def task_labels(data: pd.DataFrame, task: str) -> tuple[np.ndarray, list[str]]:
    """Задача 'risk': ниво на еколошки ризик (4 класи); задача 'source': тип на локација (3 класи)."""
    if task == "risk":
        names = RISK_LABELS
        y = data["risk"].cat.codes.to_numpy()
    elif task == "source":
        names = list(SITES.values())
        y = data["site"].map({n: i for i, n in enumerate(names)}).to_numpy()
    else:
        raise ValueError(task)
    return y.astype(int), names
