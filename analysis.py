# -*- coding: utf-8 -*-
"""Кластеризация Dry Bean: расчёты и рисунки для расчётно-графической работы."""

from __future__ import annotations

import json
import time
import warnings
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
from scipy import stats
from scipy.cluster.hierarchy import dendrogram, fcluster, linkage
from scipy.optimize import linear_sum_assignment
from scipy.spatial.distance import cdist, pdist
from sklearn.cluster import AgglomerativeClustering, KMeans
from sklearn.decomposition import PCA
from sklearn.metrics import (
    adjusted_rand_score,
    calinski_harabasz_score,
    completeness_score,
    davies_bouldin_score,
    homogeneity_score,
    normalized_mutual_info_score,
    silhouette_samples,
    silhouette_score,
)
from sklearn.preprocessing import StandardScaler

warnings.filterwarnings("ignore", category=FutureWarning)

ROOT = Path(__file__).resolve().parent
FIG = ROOT / "figures"
RES = ROOT / "results"
DATA = ROOT / "data"
for folder in (FIG, RES, DATA):
    folder.mkdir(parents=True, exist_ok=True)

RANDOM_STATE = 42
K_RANGE = range(2, 11)
SIL_SAMPLE = 3000
HIER_SAMPLE = 2000
SCATTER_SAMPLE = 700
ALPHA = 0.05
CORR_THRESHOLD = 0.90
PAIR_THRESHOLD = 0.85

# Предпочтение при отборе: сначала понятные измерения, потом производные.
PREFERENCE = [
    "Area",
    "AspectRation",
    "roundness",
    "Compactness",
    "Extent",
    "Solidity",
    "MinorAxisLength",
    "MajorAxisLength",
    "Eccentricity",
    "ShapeFactor4",
    "Perimeter",
    "EquivDiameter",
    "ConvexArea",
    "ShapeFactor1",
    "ShapeFactor2",
    "ShapeFactor3",
]

RU = {
    "Area": "Площадь",
    "Perimeter": "Периметр",
    "MajorAxisLength": "Главная ось",
    "MinorAxisLength": "Малая ось",
    "AspectRatio": "Отношение осей",
    "Eccentricity": "Эксцентриситет",
    "ConvexArea": "Выпуклая площадь",
    "EquivDiameter": "Эквив. диаметр",
    "Extent": "Заполненность",
    "Solidity": "Солидность",
    "Roundness": "Округлость",
    "Compactness": "Компактность",
    "ShapeFactor1": "Форм-фактор 1",
    "ShapeFactor2": "Форм-фактор 2",
    "ShapeFactor3": "Форм-фактор 3",
    "ShapeFactor4": "Форм-фактор 4",
}

CLASS_RU = {
    "BOMBAY": "Бомбей",
    "SEKER": "Шекер",
    "HOROZ": "Хороз",
    "CALI": "Кали",
    "BARBUNYA": "Барбунья",
    "DERMASON": "Дермасон",
    "SIRA": "Сира",
}

RU_LONG = {
    "Area": "площадь зерна, пиксели",
    "Perimeter": "периметр, пиксели",
    "MajorAxisLength": "длина главной оси, пиксели",
    "MinorAxisLength": "длина малой оси, пиксели",
    "AspectRatio": "отношение главной оси к малой",
    "Eccentricity": "эксцентриситет эквивалентного эллипса",
    "ConvexArea": "площадь выпуклой оболочки, пиксели",
    "EquivDiameter": "диаметр круга той же площади, пиксели",
    "Extent": "доля площади зерна в ограничивающем прямоугольнике",
    "Solidity": "отношение площади зерна к площади выпуклой оболочки",
    "Roundness": "округлость, 4πS / P²",
    "Compactness": "компактность, эквивалентный диаметр / главная ось",
    "ShapeFactor1": "форм-фактор 1, главная ось / площадь",
    "ShapeFactor2": "форм-фактор 2, малая ось / площадь",
    "ShapeFactor3": "форм-фактор 3, квадрат компактности",
    "ShapeFactor4": "форм-фактор 4",
}


def setup_plots() -> None:
    plt.rcParams.update(
        {
            "font.family": "Times New Roman",
            "font.size": 12,
            "axes.titlesize": 13,
            "axes.labelsize": 12,
            "xtick.labelsize": 10,
            "ytick.labelsize": 10,
            "legend.fontsize": 10,
            "figure.dpi": 140,
            "savefig.dpi": 150,
            "axes.spines.top": False,
            "axes.spines.right": False,
            "axes.grid": True,
            "grid.alpha": 0.25,
            "grid.linestyle": "--",
        }
    )


def json_ready(obj):
    if isinstance(obj, dict):
        return {str(k): json_ready(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [json_ready(v) for v in obj]
    if isinstance(obj, (np.integer,)):
        return int(obj)
    if isinstance(obj, (np.floating,)):
        value = float(obj)
        if np.isnan(value) or np.isinf(value):
            return None
        return value
    if isinstance(obj, np.ndarray):
        return json_ready(obj.tolist())
    if isinstance(obj, pd.Timestamp):
        return str(obj)
    return obj


def save_json(name: str, payload) -> None:
    path = RES / name
    path.write_text(
        json.dumps(json_ready(payload), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def load_data() -> pd.DataFrame:
    cache = DATA / "dry_bean.csv"
    if cache.exists():
        df = pd.read_csv(cache)
    else:
        from ucimlrepo import fetch_ucirepo

        dataset = fetch_ucirepo(id=602)
        features = dataset.data.features.copy()
        target = dataset.data.targets.copy()
        target.columns = ["Class"]
        df = pd.concat([features, target], axis=1)
        df.to_csv(cache, index=False)
    return df


def sturges_bins(n: int) -> int:
    return int(round(1 + 3.322 * np.log10(n)))


def select_features(frame: pd.DataFrame) -> tuple[list[str], list[dict]]:
    names = [name for name in PREFERENCE if name in frame.columns]
    extra = [c for c in frame.columns if c not in names]
    names.extend(extra)
    corr = frame[names].corr().abs()
    kept: list[str] = []
    dropped: list[dict] = []
    for feature in names:
        if not kept:
            kept.append(feature)
            continue
        partner = max(kept, key=lambda other: corr.loc[feature, other])
        relation = float(corr.loc[feature, partner])
        if relation >= CORR_THRESHOLD:
            dropped.append(
                {
                    "feature": feature,
                    "partner": partner,
                    "abs_corr": relation,
                }
            )
        else:
            kept.append(feature)
    return kept, dropped


def knee_k(ks: list[int], values: list[float]) -> int:
    x = np.array(ks, dtype=float)
    y = np.array(values, dtype=float)
    x_n = (x - x.min()) / (x.max() - x.min())
    y_n = (y - y.min()) / (y.max() - y.min() + 1e-12)
    start = np.array([x_n[0], y_n[0]])
    end = np.array([x_n[-1], y_n[-1]])
    chord = end - start
    chord = chord / np.linalg.norm(chord)
    distances = []
    for point in np.column_stack([x_n, y_n]):
        distances.append(np.linalg.norm(point - start - np.dot(point - start, chord) * chord))
    return int(ks[int(np.argmax(distances))])


def choose_k(scan: list[dict]) -> dict:
    best = max(scan, key=lambda row: row["silhouette"])
    knee = knee_k([row["k"] for row in scan], [row["inertia"] for row in scan])
    # Силуэт часто максимален при k=2, если одна группа далеко от остальных.
    # Тогда берём лучший силуэт среди k>=3, если он почти не хуже глобального
    # и согласуется с изломом инерции.
    chosen = best["k"]
    reason = "максимум среднего силуэта"
    if best["k"] == 2:
        rest = [row for row in scan if row["k"] >= 3]
        second = max(rest, key=lambda row: row["silhouette"])
        gap = best["silhouette"] - second["silhouette"]
        if gap <= 0.05:
            near = [
                row
                for row in rest
                if best["silhouette"] - row["silhouette"] <= 0.05
            ]
            near.sort(key=lambda row: (abs(row["k"] - knee), -row["silhouette"]))
            chosen = near[0]["k"]
            reason = (
                "глобальный максимум силуэта при k=2 отражает отделение "
                "самых крупных зёрен; для содержательного разбиения взято k "
                "с силуэтом не более чем на 0,05 ниже максимума и ближайшее "
                "к излому графика инерции"
            )
    return {"k": chosen, "knee_k": knee, "best_silhouette_k": best["k"], "reason": reason}


def relabel_by_area(labels: np.ndarray, area: pd.Series) -> tuple[np.ndarray, dict]:
    order = (
        pd.DataFrame({"label": labels, "area": area.to_numpy()})
        .groupby("label")["area"]
        .median()
        .sort_values(ascending=False)
    )
    mapping = {int(old): new for new, old in enumerate(order.index, start=1)}
    relabeled = np.array([mapping[int(value)] for value in labels])
    return relabeled, mapping


def match_labels(reference: np.ndarray, other: np.ndarray) -> np.ndarray:
    ref_ids = np.unique(reference)
    other_ids = np.unique(other)
    cost = np.zeros((len(ref_ids), len(other_ids)))
    for i, left in enumerate(ref_ids):
        for j, right in enumerate(other_ids):
            cost[i, j] = -np.sum((reference == left) & (other == right))
    row_ind, col_ind = linear_sum_assignment(cost)
    mapping = {int(other_ids[j]): int(ref_ids[i]) for i, j in zip(row_ind, col_ind)}
    used = set(mapping.values())
    spare = [int(v) for v in ref_ids if int(v) not in used]
    for value in other_ids:
        if int(value) not in mapping:
            mapping[int(value)] = spare.pop(0) if spare else int(value)
    return np.array([mapping[int(value)] for value in other])


def centroid_distance_matrix(data: np.ndarray, labels: np.ndarray) -> pd.DataFrame:
    ids = sorted(np.unique(labels))
    centers = np.vstack([data[labels == item].mean(axis=0) for item in ids])
    distance = np.linalg.norm(centers[:, None, :] - centers[None, :, :], axis=2)
    index = [f"Кластер {item}" for item in ids]
    return pd.DataFrame(distance, index=index, columns=index)


def cluster_compactness(data: np.ndarray, labels: np.ndarray) -> list[dict]:
    rows = []
    for item in sorted(np.unique(labels)):
        block = data[labels == item]
        center = block.mean(axis=0)
        dist = np.linalg.norm(block - center, axis=1)
        rows.append(
            {
                "cluster": int(item),
                "n": int(len(block)),
                "share": float(len(block) / len(labels)),
                "mean_distance_to_center": float(dist.mean()),
                "median_distance_to_center": float(np.median(dist)),
                "max_distance_to_center": float(dist.max()),
            }
        )
    return rows


def kruskal_table(frame: pd.DataFrame, labels: np.ndarray) -> list[dict]:
    rows = []
    n = len(labels)
    groups = [frame.columns.tolist(), labels]
    for feature in frame.columns:
        samples = [frame.loc[labels == item, feature].to_numpy() for item in sorted(np.unique(labels))]
        stat, pvalue = stats.kruskal(*samples)
        epsilon = float(stat / (n - 1))
        rows.append(
            {
                "feature": feature,
                "H": float(stat),
                "p_value": float(pvalue),
                "epsilon_squared": epsilon,
                "significant_bonferroni": bool(pvalue < ALPHA / frame.shape[1]),
            }
        )
    rows.sort(key=lambda row: row["epsilon_squared"], reverse=True)
    return rows


def variance_inflation(frame: pd.DataFrame) -> dict[str, float]:
    """VIF = 1 / (1 - R²) регрессии признака на остальные, со свободным членом."""
    matrix = frame.to_numpy(dtype=float)
    matrix = (matrix - matrix.mean(axis=0)) / matrix.std(axis=0, ddof=0)
    vifs: dict[str, float] = {}
    for j, feature in enumerate(frame.columns):
        y = matrix[:, j]
        others = np.delete(matrix, j, axis=1)
        design = np.column_stack([np.ones(len(y)), others])
        beta, *_ = np.linalg.lstsq(design, y, rcond=None)
        fitted = design @ beta
        ss_res = float(((y - fitted) ** 2).sum())
        ss_tot = float(((y - y.mean()) ** 2).sum())
        r2 = 1.0 - ss_res / ss_tot if ss_tot else 0.0
        r2 = min(max(r2, 0.0), 0.999999)
        vifs[str(feature)] = float(1.0 / (1.0 - r2))
    return vifs


def dunn_index(data: np.ndarray, labels: np.ndarray) -> float:
    """Индекс Данна: минимальный зазор между кластерами / максимальный диаметр."""
    ids = [int(item) for item in np.unique(labels)]
    blocks = {item: data[labels == item] for item in ids}
    diameters = []
    for block in blocks.values():
        if len(block) < 2:
            diameters.append(0.0)
        else:
            diameters.append(float(pdist(block).max()))
    max_diameter = max(diameters) if diameters else 0.0
    min_gap = np.inf
    for i, left in enumerate(ids):
        for right in ids[i + 1 :]:
            gap = float(cdist(blocks[left], blocks[right]).min())
            if gap < min_gap:
                min_gap = gap
    if max_diameter <= 0 or not np.isfinite(min_gap):
        return float("nan")
    return float(min_gap / max_diameter)


def save_cluster_boxplots(path: Path, frame: pd.DataFrame, labels: np.ndarray, title: str) -> None:
    features = list(frame.columns)
    ncols = 4
    nrows = int(np.ceil(len(features) / ncols))
    fig, axes = plt.subplots(nrows, ncols, figsize=(14.6, 3.35 * nrows))
    axes = np.atleast_1d(axes).ravel()
    plot_df = frame.copy()
    plot_df["Кластер"] = labels.astype(int)
    for ax, feature in zip(axes, features):
        sns.boxplot(
            data=plot_df,
            x="Кластер",
            y=feature,
            hue="Кластер",
            ax=ax,
            palette="tab10",
            fliersize=1,
            linewidth=0.6,
            legend=False,
        )
        ax.set_title(RU.get(feature, feature))
        ax.set_xlabel("")
        ax.set_ylabel("")
    for ax in axes[len(features) :]:
        ax.axis("off")
    fig.suptitle(title, y=1.02)
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


def save_class_distribution(
    path: Path,
    composition_km: list[dict],
    composition_hier: list[dict],
    class_order: list[str],
) -> None:
    fig, axes = plt.subplots(1, 2, figsize=(12.4, 5.3), sharey=True)
    colors = sns.color_palette("tab10", n_colors=len(class_order))

    def draw(ax, composition: list[dict], title: str) -> None:
        clusters = [row["cluster"] for row in composition]
        by_cluster = {row["cluster"]: row for row in composition}
        bottom = np.zeros(len(clusters))
        x_pos = np.arange(len(clusters))
        for color, name in zip(colors, class_order):
            values = np.array(
                [100 * by_cluster[item]["shares"].get(name, 0.0) for item in clusters]
            )
            ax.bar(
                x_pos,
                values,
                bottom=bottom,
                color=color,
                width=0.72,
                label=CLASS_RU.get(name, name),
            )
            bottom += values
        ax.set_xticks(x_pos, [str(item) for item in clusters])
        ax.set_ylim(0, 100)
        ax.set_xlabel("Кластер")
        ax.set_title(title)

    draw(axes[0], composition_km, "k-средних, вся выборка")
    draw(axes[1], composition_hier, "Уорд, 2 000 зёрен")
    axes[0].set_ylabel("Доля сорта, %")
    handles, labels = axes[0].get_legend_handles_labels()
    fig.legend(
        handles,
        labels,
        loc="lower center",
        ncol=4,
        frameon=False,
        bbox_to_anchor=(0.5, -0.02),
    )
    fig.suptitle("Распределение сорта по кластерам", y=0.98)
    fig.tight_layout(rect=(0, 0.08, 1, 0.94))
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


def save_elbow(path: Path, scan: list[dict], knee: int, chosen: int) -> None:
    ks = np.array([row["k"] for row in scan], dtype=float)
    wss = np.array([row["inertia"] for row in scan], dtype=float)
    fig, ax = plt.subplots(figsize=(8.4, 5.2))
    ax.plot(ks, wss, marker="o", color="#4C78A8", label="сумма квадратов")
    ax.plot(
        [ks[0], ks[-1]],
        [wss[0], wss[-1]],
        linestyle="--",
        color="#9D9D9D",
        label="хорда между концами кривой",
    )
    knee_y = float(wss[list(ks).index(knee)])
    ax.scatter(
        [knee],
        [knee_y],
        s=90,
        color="#E45756",
        zorder=5,
        label=f"наибольшая кривизна, k = {knee}",
    )
    if chosen != knee:
        ax.axvline(
            chosen,
            color="#54A24B",
            linestyle=":",
            linewidth=1.5,
            label=f"принято k = {chosen}",
        )
    ax.set_xticks(ks)
    ax.set_xlabel("Число кластеров k")
    ax.set_ylabel("Сумма квадратов расстояний до центра (WSS)")
    ax.set_title("Диаграмма локтя для метода k-средних")
    ax.legend(frameon=False, fontsize=9)
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


def save_ward_k_figure(path: Path, rows: list[dict], chosen: int) -> None:
    ks = [row["k"] for row in rows]
    panels = [
        ("silhouette", "Силуэт", "больше лучше"),
        ("mean_distance_to_center", "Среднее расстояние до центра", "меньше плотнее"),
        ("min_centroid_distance", "Мин. расстояние между центрами", "больше дальше"),
        ("dunn", "Индекс Данна", "больше лучше"),
        ("ari", "ARI с меткой сорта", "внешняя метрика"),
    ]
    fig, axes = plt.subplots(2, 3, figsize=(12.4, 7.2))
    flat = axes.ravel()
    for ax, (key, title, note) in zip(flat, panels):
        ax.plot(ks, [row[key] for row in rows], marker="o", color="#4C78A8")
        ax.axvline(chosen, color="#E45756", linestyle="--", linewidth=1, label=f"принято k = {chosen}")
        ax.set_xticks(ks)
        ax.set_xlabel("k")
        ax.set_title(title)
        ax.text(
            0.98,
            0.95,
            note,
            transform=ax.transAxes,
            fontsize=8,
            color="#555555",
            ha="right",
            va="top",
        )
        ax.legend(frameon=False, fontsize=8, loc="best")
    flat[-1].axis("off")
    fig.suptitle("Влияние числа кластеров на качество разбиения, метод Уорда", y=1.02)
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)


def fit_kmeans(data: np.ndarray, k: int, seed: int = RANDOM_STATE) -> KMeans:
    model = KMeans(n_clusters=k, n_init=10, max_iter=300, random_state=seed, init="k-means++")
    model.fit(data)
    return model


def effect_label(eta: float) -> str:
    if eta < 0.06:
        return "слабый"
    if eta < 0.14:
        return "средний"
    return "сильный"


def strong_pairs(frame: pd.DataFrame, threshold: float = PAIR_THRESHOLD) -> list[dict]:
    pearson = frame.corr(method="pearson")
    spearman = frame.corr(method="spearman")
    names = list(frame.columns)
    pairs = []
    for i, left in enumerate(names):
        for right in names[i + 1 :]:
            r_p = float(pearson.loc[left, right])
            r_s = float(spearman.loc[left, right])
            if abs(r_p) >= threshold or abs(r_s) >= threshold:
                pairs.append(
                    {
                        "feature_1": left,
                        "feature_2": right,
                        "pearson": r_p,
                        "spearman": r_s,
                    }
                )
    pairs.sort(key=lambda row: abs(row["spearman"]), reverse=True)
    return pairs


def anova_by_class(frame: pd.DataFrame, classes: pd.Series) -> list[dict]:
    rows = []
    for feature in frame.columns:
        series = frame[feature]
        groups = [series.loc[classes == name].to_numpy() for name in classes.unique()]
        _, levene_p = stats.levene(*groups)
        f_stat, _ = stats.f_oneway(*groups)
        h_stat, h_p = stats.kruskal(*groups)
        grand = float(series.mean())
        ss_total = float(((series - grand) ** 2).sum())
        ss_between = 0.0
        for name in classes.unique():
            part = series.loc[classes == name]
            ss_between += len(part) * (float(part.mean()) - grand) ** 2
        eta = ss_between / ss_total if ss_total else 0.0
        rows.append(
            {
                "feature": feature,
                "levene_p": float(levene_p),
                "F": float(f_stat),
                "H": float(h_stat),
                "kruskal_p": float(h_p),
                "eta2": float(eta),
                "effect": effect_label(eta),
            }
        )
    rows.sort(key=lambda row: row["eta2"], reverse=True)
    return rows


def outlier_by_class(frame: pd.DataFrame, classes: pd.Series) -> dict:
    flagged = pd.Series(False, index=frame.index)
    for feature in frame.columns:
        series = frame[feature]
        q1 = series.quantile(0.25)
        q3 = series.quantile(0.75)
        iqr = q3 - q1
        flagged = flagged | (series < q1 - 1.5 * iqr) | (series > q3 + 1.5 * iqr)
    rows = []
    for name, part in flagged.groupby(classes):
        rows.append(
            {
                "class": str(name),
                "n": int(len(part)),
                "n_outlier": int(part.sum()),
                "share_outlier": float(part.mean()),
                "share_clean": float(1 - part.mean()),
            }
        )
    rows.sort(key=lambda row: row["share_outlier"], reverse=True)
    return {
        "rule": "Tukey 1.5 IQR",
        "n_any": int(flagged.sum()),
        "share_any": float(flagged.mean()),
        "by_class": rows,
    }


def save_silhouette_figure(path: Path, panels: list[tuple[str, np.ndarray, np.ndarray]]) -> dict:
    colors = {1: "#4C78A8", 2: "#F58518", 3: "#54A24B"}
    fig, axes = plt.subplots(1, len(panels), figsize=(6.4 * len(panels), 7.2))
    if len(panels) == 1:
        axes = [axes]
    summary = {}
    for ax, (title, data, labels) in zip(axes, panels):
        values = silhouette_samples(data, labels)
        y_lower = 8
        for cluster in sorted(np.unique(labels)):
            cluster_values = np.sort(values[labels == cluster])
            y_upper = y_lower + len(cluster_values)
            ax.fill_betweenx(
                np.arange(y_lower, y_upper),
                0,
                cluster_values,
                facecolor=colors.get(int(cluster), "#72B7B2"),
                edgecolor="none",
            )
            ax.text(
                -0.02,
                (y_lower + y_upper) / 2,
                str(int(cluster)),
                va="center",
                ha="right",
                fontsize=10,
            )
            y_lower = y_upper + max(12, int(0.01 * len(values)))
        mean_value = float(values.mean())
        ax.axvline(mean_value, color="#E45756", linestyle="--", linewidth=1.1)
        ax.set_xlim(-0.45, 1.0)
        ax.set_xlabel("Силуэт объекта")
        ax.set_ylabel("Объекты, упорядоченные внутри кластера")
        ax.set_yticks([])
        ax.set_title(f"{title}\nсредний силуэт {mean_value:.3f}")
        summary[title] = {
            "mean": mean_value,
            "negative_share": float((values < 0).mean()),
            "n": int(len(values)),
        }
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)
    return summary


def subsample_silhouette(data: np.ndarray, labels: np.ndarray, idx: np.ndarray) -> float:
    part = labels[idx]
    if len(np.unique(part)) < 2:
        return float("nan")
    return float(silhouette_score(data[idx], part))


def main() -> None:
    setup_plots()
    rng = np.random.default_rng(RANDOM_STATE)
    raw = load_data()
    feature_names = [c for c in raw.columns if c != "Class"]
    n_duplicates = int(raw[feature_names].duplicated().sum())
    df = raw.drop_duplicates(subset=feature_names).reset_index(drop=True)
    n = len(df)
    classes = df["Class"].value_counts().rename_axis("class").reset_index(name="n")
    classes["share"] = classes["n"] / n

    desc_rows = []
    normality_rows = []
    bins = sturges_bins(n)
    shapiro_n = 500
    shapiro_idx = rng.choice(n, size=shapiro_n, replace=False)
    for feature in feature_names:
        series = df[feature]
        jb_stat, jb_p = stats.jarque_bera(series)
        shapiro_stat, shapiro_p = stats.shapiro(series.iloc[shapiro_idx])
        desc_rows.append(
            {
                "feature": feature,
                "n": n,
                "mean": float(series.mean()),
                "std": float(series.std(ddof=1)),
                "min": float(series.min()),
                "q1": float(series.quantile(0.25)),
                "median": float(series.median()),
                "q3": float(series.quantile(0.75)),
                "max": float(series.max()),
                "skew": float(stats.skew(series, bias=False)),
                "kurtosis_excess": float(stats.kurtosis(series, fisher=True, bias=False)),
            }
        )
        iqr = series.quantile(0.75) - series.quantile(0.25)
        fences = (series < series.quantile(0.25) - 1.5 * iqr) | (
            series > series.quantile(0.75) + 1.5 * iqr
        )
        normality_rows.append(
            {
                "feature": feature,
                "skew": desc_rows[-1]["skew"],
                "kurtosis_excess": desc_rows[-1]["kurtosis_excess"],
                "jarque_bera": float(jb_stat),
                "jarque_bera_p": float(jb_p),
                "shapiro_n": shapiro_n,
                "shapiro_w": float(shapiro_stat),
                "shapiro_p": float(shapiro_p),
                "normal_jb": bool(jb_p >= ALPHA),
                "normal_shapiro": bool(shapiro_p >= ALPHA),
                "iqr_outliers": int(fences.sum()),
                "iqr_outlier_share": float(fences.mean()),
            }
        )
        values = series.to_numpy(dtype=float)
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            shapiro_w_full, shapiro_p_full = stats.shapiro(values)
        dagostino_k2, dagostino_p = stats.normaltest(values)
        normality_rows[-1].update(
            {
                "shapiro_w_full": float(shapiro_w_full),
                "shapiro_p_full": float(shapiro_p_full),
                "dagostino_k2": float(dagostino_k2),
                "dagostino_p": float(dagostino_p),
                "normal_shapiro_full": bool(shapiro_p_full >= ALPHA),
                "normal_dagostino": bool(dagostino_p >= ALPHA),
            }
        )

    kept, dropped = select_features(df[feature_names])
    scaler = StandardScaler()
    scaled_all = pd.DataFrame(
        scaler.fit_transform(df[feature_names]),
        columns=feature_names,
    )
    scaled = scaled_all[kept]
    x = scaled.to_numpy()

    corr_full = df[feature_names].corr()
    corr_spearman = df[feature_names].corr(method="spearman")
    corr_pairs = strong_pairs(df[feature_names])
    corr_kept = df[kept].corr()

    # --- рисунки дескриптивного анализа ---
    grid_n = int(np.ceil(np.sqrt(len(feature_names))))
    fig, axes = plt.subplots(grid_n, grid_n, figsize=(14, 12))
    for ax, feature in zip(axes.ravel(), feature_names):
        ax.hist(df[feature], bins=bins, color="#4C78A8", edgecolor="white", linewidth=0.4)
        ax.set_title(RU.get(feature, feature), fontsize=11)
        ax.tick_params(labelsize=8)
    for ax in axes.ravel()[len(feature_names) :]:
        ax.axis("off")
    fig.suptitle(f"Гистограммы признаков, интервалов по Стерджессу: {bins}", y=1.01)
    fig.tight_layout()
    fig.savefig(FIG / "01_histograms.png", bbox_inches="tight")
    plt.close(fig)

    fig, axes = plt.subplots(grid_n, grid_n, figsize=(14, 12))
    for ax, feature in zip(axes.ravel(), feature_names):
        stats.probplot(df[feature], dist="norm", plot=ax)
        ax.set_title(RU.get(feature, feature), fontsize=11)
        ax.set_xlabel("")
        ax.set_ylabel("")
        ax.tick_params(labelsize=8)
        ax.get_lines()[0].set_markersize(3)
        ax.get_lines()[0].set_markerfacecolor("#4C78A8")
        ax.get_lines()[0].set_markeredgecolor("#4C78A8")
        ax.get_lines()[1].set_color("#E45756")
    for ax in axes.ravel()[len(feature_names) :]:
        ax.axis("off")
    fig.suptitle("Квантильные диаграммы относительно нормального закона", y=1.01)
    fig.tight_layout()
    fig.savefig(FIG / "02_qq.png", bbox_inches="tight")
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(12, 5.5))
    order = scaled_all.median().sort_values().index.tolist()
    sns.boxplot(
        data=scaled_all[order],
        orient="h",
        color="#72B7B2",
        fliersize=1.5,
        linewidth=0.6,
        ax=ax,
    )
    ax.set_yticks(range(len(order)))
    ax.set_yticklabels([RU.get(name, name) for name in order])
    ax.set_xlabel("Стандартизованное значение")
    ax.set_title("Разброс признаков после стандартизации")
    fig.tight_layout()
    fig.savefig(FIG / "03_boxplots.png", bbox_inches="tight")
    plt.close(fig)

    fig, axes = plt.subplots(1, 2, figsize=(16, 7.2))
    for ax, matrix, title in (
        (axes[0], corr_full, "Пирсон"),
        (axes[1], corr_spearman, "Спирмен"),
    ):
        sns.heatmap(
            matrix,
            cmap="RdBu_r",
            center=0,
            vmin=-1,
            vmax=1,
            square=True,
            ax=ax,
            cbar_kws={"shrink": 0.7},
            xticklabels=[RU.get(c, c) for c in matrix.columns],
            yticklabels=[RU.get(c, c) for c in matrix.columns],
        )
        ax.tick_params(axis="x", labelrotation=55, labelsize=7)
        ax.tick_params(axis="y", labelrotation=0, labelsize=7)
        ax.set_title(title)
    fig.suptitle("Корреляции исходных признаков", y=1.02)
    fig.tight_layout()
    fig.savefig(FIG / "04_corr_full.png", bbox_inches="tight")
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(8, 6.5))
    sns.heatmap(
        corr_kept,
        cmap="RdBu_r",
        center=0,
        vmin=-1,
        vmax=1,
        annot=True,
        fmt=".2f",
        square=True,
        ax=ax,
        cbar_kws={"shrink": 0.8},
        xticklabels=[RU.get(c, c) for c in corr_kept.columns],
        yticklabels=[RU.get(c, c) for c in corr_kept.columns],
    )
    ax.tick_params(axis="x", labelrotation=40, labelsize=10)
    ax.tick_params(axis="y", labelrotation=0, labelsize=10)
    ax.set_title("Корреляции отобранных признаков")
    fig.tight_layout()
    fig.savefig(FIG / "05_corr_selected.png", bbox_inches="tight")
    plt.close(fig)

    # Диаграммы рассеивания до кластеризации
    scatter_idx = np.sort(rng.choice(n, size=min(SCATTER_SAMPLE, n), replace=False))
    scatter_df = df.iloc[scatter_idx][kept].copy()
    scatter_df.columns = [RU.get(c, c) for c in kept]
    grid = sns.pairplot(
        scatter_df,
        corner=True,
        diag_kind="hist",
        plot_kws={"s": 10, "alpha": 0.45, "color": "#4C78A8", "edgecolor": "none"},
        diag_kws={"color": "#4C78A8", "bins": 20},
    )
    grid.fig.set_size_inches(11, 10)
    grid.fig.suptitle(
        f"Составная диаграмма рассеивания, случайные {len(scatter_idx)} зёрен",
        y=1.02,
    )
    grid.fig.savefig(FIG / "06_scatter_matrix.png", bbox_inches="tight")
    plt.close(grid.fig)

    pca_full = PCA(random_state=RANDOM_STATE)
    pca_scores = pca_full.fit_transform(x)
    pca_var = pca_full.explained_variance_ratio_
    plot_idx = np.sort(rng.choice(n, size=min(2500, n), replace=False))
    fig, ax = plt.subplots(figsize=(8, 6))
    ax.scatter(
        pca_scores[plot_idx, 0],
        pca_scores[plot_idx, 1],
        s=12,
        alpha=0.45,
        c="#4C78A8",
        edgecolors="none",
    )
    ax.set_xlabel(f"Главная компонента 1 ({pca_var[0] * 100:.1f}% дисперсии)")
    ax.set_ylabel(f"Главная компонента 2 ({pca_var[1] * 100:.1f}% дисперсии)")
    ax.set_title("Проекция отобранных признаков на две компоненты")
    fig.tight_layout()
    fig.savefig(FIG / "07_pca.png", bbox_inches="tight")
    plt.close(fig)

    loadings = pd.DataFrame(
        pca_full.components_[:2].T,
        index=[RU.get(c, c) for c in kept],
        columns=["ГК1", "ГК2"],
    )
    fig, ax = plt.subplots(figsize=(8, 5))
    loadings.plot(kind="barh", ax=ax, color=["#4C78A8", "#F58518"])
    ax.set_xlabel("Нагрузка")
    ax.set_title("Нагрузки признаков на первые две компоненты")
    ax.legend(frameon=False)
    fig.tight_layout()
    fig.savefig(FIG / "08_pca_loadings.png", bbox_inches="tight")
    plt.close(fig)

    area_tertile = pd.qcut(df["Area"], 3, labels=["Малая площадь", "Средняя площадь", "Большая площадь"])
    cat_feature_x = "Roundness" if "Roundness" in kept else kept[0]
    cat_feature_y = "Compactness" if "Compactness" in kept else kept[1]
    cat_df = pd.DataFrame(
        {
            RU[cat_feature_x]: df[cat_feature_x],
            RU[cat_feature_y]: df[cat_feature_y],
            "Группа площади": area_tertile,
        }
    ).iloc[scatter_idx]
    cat_grid = sns.relplot(
        data=cat_df,
        x=RU[cat_feature_x],
        y=RU[cat_feature_y],
        col="Группа площади",
        kind="scatter",
        s=16,
        alpha=0.5,
        color="#4C78A8",
        edgecolor="none",
        height=4.2,
        aspect=0.95,
    )
    cat_grid.fig.suptitle("Категоризованная диаграмма: форма зерна по терциям площади", y=1.03)
    cat_grid.fig.savefig(FIG / "09_categorized_scatter.png", bbox_inches="tight")
    plt.close(cat_grid.fig)

    # Подбор k
    sil_idx = np.sort(rng.choice(n, size=min(SIL_SAMPLE, n), replace=False))
    scan = []
    models = {}
    for k in K_RANGE:
        model = fit_kmeans(x, k)
        labels = model.labels_
        scan.append(
            {
                "k": k,
                "inertia": float(model.inertia_),
                "silhouette": subsample_silhouette(x, labels, sil_idx),
                "davies_bouldin": float(davies_bouldin_score(x, labels)),
                "calinski_harabasz": float(calinski_harabasz_score(x, labels)),
                "ari": float(adjusted_rand_score(df["Class"].to_numpy(), labels)),
            }
        )
        models[k] = model
        print(
            f"k={k}: inertia={scan[-1]['inertia']:.1f}, "
            f"sil={scan[-1]['silhouette']:.4f}, "
            f"DB={scan[-1]['davies_bouldin']:.3f}, "
            f"CH={scan[-1]['calinski_harabasz']:.1f}, "
            f"ARI={scan[-1]['ari']:.3f}"
        )
    selection = choose_k(scan)
    k = int(selection["k"])
    print("Chosen k:", selection)

    km = models[k]
    km_labels, _ = relabel_by_area(km.labels_, df["Area"])

    # Иерархия на случайной подвыборке: полная матрица Уорда на 13 тыс. строк
    # слишком велика для наглядной дендрограммы и для ноутбука.
    hier_idx = np.sort(rng.choice(n, size=min(HIER_SAMPLE, n), replace=False))
    x_hier = x[hier_idx]
    started = time.perf_counter()
    linkage_matrix = linkage(x_hier, method="ward")
    hier_seconds = time.perf_counter() - started
    hier_model = AgglomerativeClustering(n_clusters=k, linkage="ward")
    hier_raw = hier_model.fit_predict(x_hier)
    hier_matched = match_labels(km_labels[hier_idx], hier_raw)
    y_hier = df.iloc[hier_idx]["Class"].to_numpy()
    ward_k_scan = []
    for ward_k in K_RANGE:
        ward_labels = fcluster(linkage_matrix, t=ward_k, criterion="maxclust")
        compact_rows = cluster_compactness(x_hier, ward_labels)
        distances = centroid_distance_matrix(x_hier, ward_labels).to_numpy()
        off = distances.copy()
        np.fill_diagonal(off, np.nan)
        ward_k_scan.append(
            {
                "k": int(ward_k),
                "silhouette": float(silhouette_score(x_hier, ward_labels)),
                "mean_distance_to_center": float(
                    np.average(
                        [row["mean_distance_to_center"] for row in compact_rows],
                        weights=[row["n"] for row in compact_rows],
                    )
                ),
                "min_centroid_distance": float(np.nanmin(off)),
                "dunn": float(dunn_index(x_hier, ward_labels)),
                "ari": float(adjusted_rand_score(y_hier, ward_labels)),
            }
        )
        print(
            f"ward k={ward_k}: sil={ward_k_scan[-1]['silhouette']:.4f}, "
            f"dunn={ward_k_scan[-1]['dunn']:.3f}, ARI={ward_k_scan[-1]['ari']:.3f}"
        )

    fig, ax = plt.subplots(figsize=(11, 5.5))
    # Порог цвета — между слиянием 4→3 и 3→2, чтобы на дереве читались три группы.
    color_threshold = float((linkage_matrix[-3, 2] + linkage_matrix[-2, 2]) / 2)
    dendrogram(
        linkage_matrix,
        truncate_mode="lastp",
        p=20,
        leaf_rotation=0,
        color_threshold=color_threshold,
        above_threshold_color="#4C78A8",
        ax=ax,
    )
    ax.set_ylabel("Расстояние Уорда")
    ax.set_xlabel("Слитые группы (на дендрограмме оставлены последние 20 объединений)")
    ax.set_title(f"Дендрограмма Уорда, случайная подвыборка {len(hier_idx)} зёрен")
    fig.tight_layout()
    fig.savefig(FIG / "10_dendrogram.png", bbox_inches="tight")
    plt.close(fig)

    def paint_pca(labels_full: np.ndarray, title: str, path: Path, idx=None) -> None:
        fig, ax = plt.subplots(figsize=(8.2, 6.2))
        use = plot_idx if idx is None else np.intersect1d(plot_idx, idx)
        labels_use = labels_full if idx is None else labels_full
        # labels_full is aligned with `use` only when idx is None.
        if idx is None:
            points = pca_scores[use]
            labs = labels_full[use]
        else:
            points = pca_scores[idx]
            labs = labels_full
        palette = sns.color_palette("tab10", n_colors=max(int(labs.max()), k))
        for item in sorted(np.unique(labs)):
            mask = labs == item
            ax.scatter(
                points[mask, 0],
                points[mask, 1],
                s=14,
                alpha=0.65,
                color=palette[int(item) - 1],
                edgecolors="none",
                label=f"Кластер {int(item)}",
            )
        ax.set_xlabel(f"Главная компонента 1 ({pca_var[0] * 100:.1f}%)")
        ax.set_ylabel(f"Главная компонента 2 ({pca_var[1] * 100:.1f}%)")
        ax.set_title(title)
        ax.legend(frameon=False, loc="best")
        fig.tight_layout()
        fig.savefig(path, bbox_inches="tight")
        plt.close(fig)

    paint_pca(km_labels, f"k-средних, k = {k}", FIG / "11_pca_kmeans.png")
    paint_pca(
        hier_matched,
        f"Иерархический метод Уорда, k = {k}, подвыборка",
        FIG / "12_pca_ward.png",
        idx=hier_idx,
    )

    # Категоризованные диаграммы по кластерам k-средних
    panel = pd.DataFrame(
        {
            "ГК1": pca_scores[:, 0],
            "ГК2": pca_scores[:, 1],
            "Кластер": [f"Кластер {int(v)}" for v in km_labels],
        }
    ).iloc[plot_idx]
    panel_grid = sns.relplot(
        data=panel,
        x="ГК1",
        y="ГК2",
        col="Кластер",
        col_wrap=min(4, k),
        kind="scatter",
        s=12,
        alpha=0.55,
        color="#4C78A8",
        edgecolor="none",
        height=3.3,
        aspect=1,
        facet_kws={"sharex": True, "sharey": True},
    )
    panel_grid.fig.suptitle("Категоризованная диаграмма рассеивания по кластерам k-средних", y=1.03)
    panel_grid.fig.savefig(FIG / "13_categorized_by_cluster.png", bbox_inches="tight")
    plt.close(panel_grid.fig)

    # Метрики k-средних на полной выборке
    sil_values = silhouette_samples(x[sil_idx], km_labels[sil_idx])
    sil_by_cluster = []
    for item in sorted(np.unique(km_labels)):
        mask = km_labels[sil_idx] == item
        sil_by_cluster.append(
            {
                "cluster": int(item),
                "silhouette": float(sil_values[mask].mean()) if mask.any() else None,
                "n_in_silhouette_sample": int(mask.sum()),
            }
        )
    km_compact = cluster_compactness(x, km_labels)
    km_distances = centroid_distance_matrix(x, km_labels)
    positive = km_distances.to_numpy().copy()
    np.fill_diagonal(positive, np.nan)

    # Метрики иерархии и k-средних на одной подвыборке
    km_on_hier = km_labels[hier_idx]
    hier_compact = cluster_compactness(x_hier, hier_matched)
    hier_distances = centroid_distance_matrix(x_hier, hier_matched)
    hier_positive = hier_distances.to_numpy().copy()
    np.fill_diagonal(hier_positive, np.nan)
    km_sub_compact = cluster_compactness(x_hier, km_on_hier)
    km_sub_distances = centroid_distance_matrix(x_hier, km_on_hier)

    def quality_block(data, labels, dist_matrix, compact_rows, sil_idx_local=None):
        off = dist_matrix.to_numpy().copy()
        np.fill_diagonal(off, np.nan)
        block = {
            "n": int(len(labels)),
            "silhouette": None,
            "davies_bouldin": float(davies_bouldin_score(data, labels)),
            "calinski_harabasz": float(calinski_harabasz_score(data, labels)),
            "mean_compactness": float(np.average(
                [row["mean_distance_to_center"] for row in compact_rows],
                weights=[row["n"] for row in compact_rows],
            )),
            "min_centroid_distance": float(np.nanmin(off)),
            "mean_centroid_distance": float(np.nanmean(off)),
        }
        if sil_idx_local is not None:
            block["silhouette"] = subsample_silhouette(data, labels, sil_idx_local)
        else:
            sample_n = min(1500, len(labels))
            local_idx = rng.choice(len(labels), size=sample_n, replace=False)
            block["silhouette"] = subsample_silhouette(data, labels, local_idx)
            block["silhouette_sample_n"] = sample_n
        return block

    # силуэт k-средних на той же подвыборке, что и кривая подбора
    same_hier = np.arange(len(hier_idx))
    km_quality = quality_block(x, km_labels, km_distances, km_compact, sil_idx)
    hier_quality = quality_block(x_hier, hier_matched, hier_distances, hier_compact, same_hier)
    km_sub_quality = quality_block(x_hier, km_on_hier, km_sub_distances, km_sub_compact, same_hier)

    centers_std = (
        pd.DataFrame(x, columns=kept)
        .assign(cluster=km_labels)
        .groupby("cluster")
        .mean()
    )
    centers_raw = (
        df[kept]
        .assign(cluster=km_labels)
        .groupby("cluster")
        .mean()
    )
    hier_centers_raw = (
        df.iloc[hier_idx][kept]
        .assign(cluster=hier_matched)
        .groupby("cluster")
        .mean()
    )

    fig, ax = plt.subplots(figsize=(9, 4.8))
    heat = centers_std.copy()
    heat.index = [f"Кластер {i}" for i in heat.index]
    heat.columns = [RU.get(c, c) for c in heat.columns]
    sns.heatmap(heat, cmap="RdBu_r", center=0, annot=True, fmt=".2f", ax=ax)
    ax.set_title("Центры кластеров k-средних в стандартизованном масштабе")
    ax.set_ylabel("")
    fig.tight_layout()
    fig.savefig(FIG / "14_centers_heatmap.png", bbox_inches="tight")
    plt.close(fig)

    save_cluster_boxplots(
        FIG / "15_box_by_cluster.png",
        df[kept],
        km_labels,
        "Ящики с усами по кластерам k-средних, исходные единицы",
    )
    save_cluster_boxplots(
        FIG / "23_box_ward.png",
        df.iloc[hier_idx][kept].reset_index(drop=True),
        hier_matched,
        "Ящики с усами по кластерам метода Уорда, исходные единицы",
    )

    significance = kruskal_table(df[kept], km_labels)
    significance_all = kruskal_table(df[feature_names], km_labels)

    # Внешние метрики. Метка сорта не участвовала в обучении.
    external = {
        "kmeans_full": {
            "ari": float(adjusted_rand_score(df["Class"], km_labels)),
            "nmi": float(normalized_mutual_info_score(df["Class"], km_labels)),
            "homogeneity": float(homogeneity_score(df["Class"], km_labels)),
            "completeness": float(completeness_score(df["Class"], km_labels)),
        },
        "kmeans_on_hier_sample": {
            "ari": float(adjusted_rand_score(df.iloc[hier_idx]["Class"], km_on_hier)),
            "nmi": float(normalized_mutual_info_score(df.iloc[hier_idx]["Class"], km_on_hier)),
            "homogeneity": float(homogeneity_score(df.iloc[hier_idx]["Class"], km_on_hier)),
            "completeness": float(completeness_score(df.iloc[hier_idx]["Class"], km_on_hier)),
        },
        "ward_sample": {
            "ari": float(adjusted_rand_score(df.iloc[hier_idx]["Class"], hier_matched)),
            "nmi": float(normalized_mutual_info_score(df.iloc[hier_idx]["Class"], hier_matched)),
            "homogeneity": float(homogeneity_score(df.iloc[hier_idx]["Class"], hier_matched)),
            "completeness": float(completeness_score(df.iloc[hier_idx]["Class"], hier_matched)),
        },
        "between_methods_on_sample": {
            "ari": float(adjusted_rand_score(km_on_hier, hier_matched)),
            "nmi": float(normalized_mutual_info_score(km_on_hier, hier_matched)),
        },
    }

    def composition(class_series, labels) -> list[dict]:
        table = pd.crosstab(pd.Series(labels, name="cluster"), class_series.reset_index(drop=True))
        rows = []
        for cluster, row in table.iterrows():
            total = int(row.sum())
            dominant = row.idxmax()
            rows.append(
                {
                    "cluster": int(cluster),
                    "n": total,
                    "dominant_class": str(dominant),
                    "dominant_share": float(row.max() / total),
                    "shares": {str(col): float(row[col] / total) for col in table.columns},
                    "counts": {str(col): int(row[col]) for col in table.columns},
                }
            )
        return rows

    composition_km = composition(df["Class"], km_labels)
    composition_hier = composition(df.iloc[hier_idx]["Class"].reset_index(drop=True), hier_matched)

    outliers = outlier_by_class(df[feature_names], df["Class"])
    anova_rows = anova_by_class(df[feature_names], df["Class"])
    anova_by_feature = {row["feature"]: row for row in anova_rows}
    desc_by_feature = {row["feature"]: row for row in desc_rows}
    vif_by_feature = variance_inflation(df[kept])
    selected_profile = [
        {
            "feature": feature,
            "vif": vif_by_feature[feature],
            "eta2": anova_by_feature[feature]["eta2"],
            "skew": desc_by_feature[feature]["skew"],
        }
        for feature in kept
    ]
    selected_profile.sort(key=lambda row: row["eta2"], reverse=True)
    medians_raw = (
        df[kept]
        .assign(cluster=km_labels)
        .groupby("cluster")
        .median()
    )
    silhouette_diagrams = save_silhouette_figure(
        FIG / "19_silhouette.png",
        [
            (f"k-средних, n = {len(sil_idx)}", x[sil_idx], km_labels[sil_idx]),
            (f"Уорд, n = {len(hier_idx)}", x_hier, hier_matched),
        ],
    )
    agreement = pd.crosstab(
        pd.Series(km_on_hier, name="k-средних"),
        pd.Series(hier_matched, name="Уорд"),
    )
    share_frame = pd.DataFrame(
        [row["shares"] for row in composition_km],
        index=[row["cluster"] for row in composition_km],
    )
    fig, axes = plt.subplots(1, 2, figsize=(12.5, 5.2))
    sns.heatmap(agreement, annot=True, fmt="d", cmap="Blues", ax=axes[0])
    axes[0].set_title("Сопряжённость кластеров, 2 000 зёрен")
    axes[0].set_xlabel("Уорд")
    axes[0].set_ylabel("k-средних")
    share_plot = share_frame * 100
    share_plot.columns = [CLASS_RU.get(col, col) for col in share_plot.columns]
    share_plot.plot(kind="bar", stacked=True, ax=axes[1], width=0.8, colormap="tab20")
    axes[1].set_xlabel("Кластер k-средних")
    axes[1].set_ylabel("Доля сорта, %")
    axes[1].set_title("Состав кластеров по сортам")
    axes[1].legend(frameon=False, fontsize=8, ncol=2)
    axes[1].set_xticklabels(axes[1].get_xticklabels(), rotation=0)
    fig.tight_layout()
    fig.savefig(FIG / "20_agreement.png", bbox_inches="tight")
    plt.close(fig)

    crosstab = pd.crosstab(df["Class"], pd.Series(km_labels, name="Кластер"))
    crosstab.to_csv(RES / "crosstab_kmeans.csv", encoding="utf-8-sig")
    pd.crosstab(
        df.iloc[hier_idx]["Class"].reset_index(drop=True),
        pd.Series(hier_matched, name="Кластер"),
    ).to_csv(RES / "crosstab_ward.csv", encoding="utf-8-sig")

    # Влияние k уже в scan. Устойчивость к начальному приближению.
    stability = []
    base_labels = km_labels
    for seed in range(10):
        labels_seed, _ = relabel_by_area(fit_kmeans(x, k, seed=seed).labels_, df["Area"])
        # relabel_by_area меняет номера по площади, ARI от номеров не зависит
        stability.append(
            {
                "seed": seed,
                "ari_with_seed_42": float(adjusted_rand_score(base_labels, labels_seed)),
                "inertia": float(fit_kmeans(x, k, seed=seed).inertia_),
            }
        )
    # повторный fit в цикле лишний; оставим, выборка небольшая по времени, но
    # пересчитаем одним проходом ниже, если успеет. Уже посчитано.

    # Стандартизация как условие: то же k на нестандартизованных данных
    raw_x = df[kept].to_numpy()
    raw_model = fit_kmeans(raw_x, k)
    raw_labels, _ = relabel_by_area(raw_model.labels_, df["Area"])
    scale_effect = {
        "ari_with_standardized": float(adjusted_rand_score(km_labels, raw_labels)),
        "silhouette_standardized": km_quality["silhouette"],
        "silhouette_raw": subsample_silhouette(StandardScaler().fit_transform(raw_x), raw_labels, sil_idx),
        "inertia_raw": float(raw_model.inertia_),
    }
    # силуэт сырых данных в их собственном масштабе бессмысленно сравнивать.
    # Считаем силуэт нестандартизованного решения после приведения к z-шкале,
    # чтобы метрика была в одном пространстве.
    scale_effect["silhouette_raw_solution_in_z"] = subsample_silhouette(x, raw_labels, sil_idx)

    fig, axes = plt.subplots(2, 2, figsize=(10, 7.5))
    ks = [row["k"] for row in scan]
    series = [
        ("inertia", "Сумма квадратов до центров", "чем меньше, тем плотнее"),
        ("silhouette", "Средний силуэт", "чем больше, тем лучше"),
        ("davies_bouldin", "Индекс Дэвиса–Болдина", "чем меньше, тем лучше"),
        ("calinski_harabasz", "Индекс Калински–Харабаша", "чем больше, тем лучше"),
    ]
    for ax, (key, title, note) in zip(axes.ravel(), series):
        values = [row[key] for row in scan]
        ax.plot(ks, values, marker="o", color="#4C78A8")
        ax.axvline(k, color="#E45756", linestyle="--", linewidth=1, label=f"выбрано k={k}")
        ax.set_xticks(ks)
        ax.set_xlabel("k")
        ax.set_title(title)
        ax.text(0.02, 0.02, note, transform=ax.transAxes, fontsize=8, color="#555555")
        ax.legend(frameon=False, fontsize=8)
    fig.suptitle("Влияние числа кластеров в методе k-средних", y=1.02)
    fig.tight_layout()
    fig.savefig(FIG / "16_k_influence.png", bbox_inches="tight")
    plt.close(fig)
    save_elbow(FIG / "21_elbow.png", scan, int(selection["knee_k"]), k)
    save_ward_k_figure(FIG / "25_ward_k.png", ward_k_scan, k)

    fig, ax = plt.subplots(figsize=(7.5, 4.4))
    ax.bar(
        [row["seed"] for row in stability],
        [row["ari_with_seed_42"] for row in stability],
        color="#72B7B2",
    )
    ax.set_ylim(0, 1.05)
    ax.set_xlabel("Начальное приближение (random_state)")
    ax.set_ylabel("ARI с решением при random_state = 42")
    ax.set_title(f"Устойчивость k-средних при k = {k}")
    fig.tight_layout()
    fig.savefig(FIG / "17_stability.png", bbox_inches="tight")
    plt.close(fig)

    # Внешняя категоризованная диаграмма по сорту, только для проверки
    class_df = pd.DataFrame(
        {
            "ГК1": pca_scores[plot_idx, 0],
            "ГК2": pca_scores[plot_idx, 1],
            "Сорт": df.iloc[plot_idx]["Class"].to_numpy(),
        }
    )
    class_grid = sns.relplot(
        data=class_df,
        x="ГК1",
        y="ГК2",
        col="Сорт",
        col_wrap=4,
        kind="scatter",
        s=12,
        alpha=0.55,
        color="#E45756",
        edgecolor="none",
        height=3.1,
        aspect=1,
    )
    class_grid.fig.suptitle(
        "Категоризованная диаграмма по сорту (метка не использовалась в кластеризации)",
        y=1.03,
    )
    class_grid.fig.savefig(FIG / "18_categorized_by_class.png", bbox_inches="tight")
    plt.close(class_grid.fig)
    save_class_distribution(
        FIG / "24_class_by_cluster.png",
        composition_km,
        composition_hier,
        [row["class"] for row in classes.to_dict(orient="records")],
    )

    scaler_info = [
        {"feature": feature, "mean": float(mu), "std": float(sigma)}
        for feature, mu, sigma in zip(kept, scaler.mean_[[feature_names.index(f) for f in kept]], scaler.scale_[[feature_names.index(f) for f in kept]])
    ]
    # StandardScaler.scale_ is std with ddof=0. Пересчитаем явно по отобранным.
    scaler_selected = StandardScaler().fit(df[kept])
    scaler_info = [
        {"feature": feature, "mean": float(mu), "std": float(sigma)}
        for feature, mu, sigma in zip(kept, scaler_selected.mean_, scaler_selected.scale_)
    ]
    # Проверка: x уже посчитан по scaler, обученному на всех признаках.
    # mean/std в scaler_info должны относиться к тем же колонкам.
    # fit на подматрице совпадает с колонками полного scaler.

    payload = {
        "n_raw": int(len(raw)),
        "n": n,
        "n_duplicates_removed": n_duplicates,
        "n_features_raw": len(feature_names),
        "features_raw": feature_names,
        "missing": int(raw.isna().sum().sum()),
        "classes": classes.to_dict(orient="records"),
        "sturges_bins": bins,
        "alpha": ALPHA,
        "descriptive": desc_rows,
        "normality": normality_rows,
        "outliers": outliers,
        "anova": anova_rows,
        "corr_threshold": CORR_THRESHOLD,
        "corr_pair_threshold": PAIR_THRESHOLD,
        "corr_pairs_total": len(corr_pairs),
        "corr_pairs": corr_pairs[:16],
        "kept": kept,
        "dropped": dropped,
        "selected_profile": selected_profile,
        "kept_ru": {feature: RU_LONG.get(feature, feature) for feature in kept},
        "scaler": scaler_info,
        "pca_variance_ratio": [float(v) for v in pca_var],
        "pca_loadings": loadings.reset_index().rename(columns={"index": "feature"}).to_dict(orient="records"),
        "categorized_axes": {"x": cat_feature_x, "y": cat_feature_y},
        "k_scan": scan,
        "ward_k_scan": ward_k_scan,
        "k_selection": selection,
        "k": k,
        "silhouette_sample_n": int(len(sil_idx)),
        "hier_sample_n": int(len(hier_idx)),
        "hier_seconds": hier_seconds,
        "km_quality": km_quality,
        "km_sub_quality": km_sub_quality,
        "hier_quality": hier_quality,
        "km_compact": km_compact,
        "hier_compact": hier_compact,
        "km_centroid_distances": km_distances.round(4).to_dict(),
        "hier_centroid_distances": hier_distances.round(4).to_dict(),
        "sil_by_cluster": sil_by_cluster,
        "centers_std": centers_std.reset_index().to_dict(orient="records"),
        "centers_raw": centers_raw.reset_index().to_dict(orient="records"),
        "medians_raw": medians_raw.reset_index().to_dict(orient="records"),
        "silhouette_diagrams": silhouette_diagrams,
        "hier_centers_raw": hier_centers_raw.reset_index().to_dict(orient="records"),
        "significance": significance,
        "significance_all_top": significance_all[:8],
        "external": external,
        "composition_km": composition_km,
        "composition_hier": composition_hier,
        "stability": stability,
        "stability_ari_min": float(min(row["ari_with_seed_42"] for row in stability)),
        "stability_ari_mean": float(np.mean([row["ari_with_seed_42"] for row in stability])),
        "scale_effect": scale_effect,
        "global_median": {feature: float(df[feature].median()) for feature in kept},
        "global_mean": {feature: float(df[feature].mean()) for feature in kept},
    }
    save_json("summary.json", payload)
    centers_raw.round(4).to_csv(RES / "centers_kmeans_raw.csv", encoding="utf-8-sig")
    centers_std.round(4).to_csv(RES / "centers_kmeans_std.csv", encoding="utf-8-sig")
    pd.DataFrame(scan).to_csv(RES / "k_scan.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(ward_k_scan).to_csv(RES / "ward_k_scan.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(desc_rows).to_csv(RES / "descriptive.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(normality_rows).to_csv(RES / "normality.csv", index=False, encoding="utf-8-sig")
    print("Saved", RES / "summary.json")
    print("Kept:", kept)
    print("Dropped:", dropped)
    print("External:", external)


if __name__ == "__main__":
    main()
