"""Целосен експеримент: откривање обрасци, DRL класификација и објаснување (XAI).

Стартување:  .venv/bin/python src/run_all.py
Резултати:   results/figures/*.png, results/tables/*.csv, results/metrics.json
"""
import json
import sys
import time
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
import shap
from scipy.cluster.hierarchy import dendrogram, linkage
from scipy.spatial.distance import squareform
from scipy.stats import spearmanr
from sklearn.cluster import KMeans
from sklearn.decomposition import PCA
from sklearn.dummy import DummyClassifier
from sklearn.ensemble import RandomForestClassifier
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import (accuracy_score, balanced_accuracy_score, classification_report,
                             confusion_matrix, f1_score, adjusted_rand_score)
from sklearn.model_selection import StratifiedKFold, train_test_split
from sklearn.neural_network import MLPClassifier
from sklearn.preprocessing import StandardScaler
from sklearn.svm import SVC
from sklearn.tree import plot_tree

sys.path.insert(0, str(Path(__file__).resolve().parent))
from data import METALS, BACKGROUND, ROOT, load_dataset, features, task_labels  # noqa: E402
from dqn import DQNAgent, DQNConfig  # noqa: E402
from rl_env import SoilClassificationEnv  # noqa: E402
from xai import permutation_importance, shap_values, surrogate_tree, tree_rules_mgkg  # noqa: E402

FIG = ROOT / "results" / "figures"
TAB = ROOT / "results" / "tables"
FIG.mkdir(parents=True, exist_ok=True)
TAB.mkdir(parents=True, exist_ok=True)

SEED = 42
DQN_EPISODES = 300
TASKS = {"risk": "Ниво на еколошки ризик (RI)", "source": "Извор / тип на локација"}
SITE_COLORS = {"Парк": "#2a9d8f", "Депонија": "#e9c46a", "Индустриска зона": "#e76f51"}

sns.set_theme(style="whitegrid", font="DejaVu Sans")
metrics: dict = {}


def save(fig, name):
    fig.tight_layout()
    fig.savefig(FIG / name, dpi=200, bbox_inches="tight")
    plt.close(fig)


# ----------------------------------------------------------------------------- 1. Обрасци во податоците
def explore(d: pd.DataFrame):
    site_order = list(SITE_COLORS)

    stats = d.groupby("site")[METALS].agg(["mean", "median", "max"]).T.unstack()
    stats.to_csv(TAB / "descriptive_by_site.csv", float_format="%.3f")
    exceed = (d[[f"PI_{m}" for m in METALS]] > 1).groupby(d["site"]).mean() * 100
    exceed.columns = METALS
    exceed.to_csv(TAB / "exceedance_pct_by_site.csv", float_format="%.1f")
    metrics["n_samples"] = int(len(d))
    metrics["samples_per_site"] = d["site"].value_counts().to_dict()
    metrics["risk_distribution"] = d["risk"].value_counts().reindex(d["risk"].cat.categories).to_dict()

    # Сл. 1: однос концентрација / позадинска вредност (PI)
    long = d.melt(id_vars="site", value_vars=[f"PI_{m}" for m in METALS], var_name="metal", value_name="PI")
    long["metal"] = long["metal"].str[3:]
    fig, ax = plt.subplots(figsize=(11, 5))
    sns.boxplot(long, x="metal", y="PI", hue="site", hue_order=site_order, palette=SITE_COLORS,
                fliersize=2, ax=ax, log_scale=True)
    ax.axhline(1, color="k", ls="--", lw=1, label="Позадинска вредност")
    ax.set(xlabel="Метал", ylabel="PI = C / C_позадина (лог. скала)",
           title="Концентрации во однос на природната позадина во Гуангдонг")
    ax.legend(title="")
    save(fig, "01_pi_boxplot.png")

    # Сл. 2: корелации меѓу метали
    rho = d[METALS].corr(method="spearman")
    fig, ax = plt.subplots(figsize=(6.5, 5.5))
    sns.heatmap(rho, annot=True, fmt=".2f", cmap="RdBu_r", vmin=-1, vmax=1, square=True, ax=ax)
    ax.set_title("Спирманова корелација меѓу металите")
    save(fig, "02_correlation.png")
    rho.to_csv(TAB / "spearman_correlation.csv", float_format="%.3f")

    # Сл. 3: хиерархиско групирање на металите (растојание 1 - rho)
    dist = squareform(1 - rho.to_numpy(), checks=False)
    fig, ax = plt.subplots(figsize=(6, 4))
    dendrogram(linkage(dist, "average"), labels=METALS, ax=ax, color_threshold=0.6)
    ax.set(title="Групирање на метали според заедничко потекло", ylabel="1 − ρ")
    save(fig, "03_metal_dendrogram.png")

    # Сл. 4: PCA биплот (анализа на извори)
    Z = StandardScaler().fit_transform(features(d))
    pca = PCA().fit(Z)
    scores = pca.transform(Z)
    load = pd.DataFrame(pca.components_[:3].T, index=METALS, columns=["PC1", "PC2", "PC3"])
    load.to_csv(TAB / "pca_loadings.csv", float_format="%.3f")
    metrics["pca_explained_variance"] = pca.explained_variance_ratio_[:4].round(4).tolist()
    fig, ax = plt.subplots(figsize=(7.5, 6))
    for site, c in SITE_COLORS.items():
        m = d["site"].to_numpy() == site
        ax.scatter(scores[m, 0], scores[m, 1], s=18, alpha=0.7, color=c, label=site)
    scale = np.abs(scores[:, :2]).max() * 0.8
    for metal, (x, y) in load[["PC1", "PC2"]].iterrows():
        ax.arrow(0, 0, x * scale, y * scale, color="k", width=0.01, head_width=0.12)
        ax.text(x * scale * 1.12, y * scale * 1.12, metal, fontsize=10, weight="bold")
    ev = pca.explained_variance_ratio_
    ax.margins(0.1)
    ax.set(xlabel=f"PC1 ({ev[0]:.0%})", ylabel=f"PC2 ({ev[1]:.0%})", title="PCA биплот на log-концентрации")
    ax.legend()
    save(fig, "04_pca_biplot.png")

    # Кластерирање без надзор: дали металите сами ги откриваат локациите?
    km = KMeans(3, n_init=20, random_state=SEED).fit(Z)
    metrics["kmeans_ari_vs_site"] = round(float(adjusted_rand_score(d["site"], km.labels_)), 4)
    ct = pd.crosstab(d["site"], km.labels_)
    ct.to_csv(TAB / "kmeans_vs_site.csv")

    # Сл. 5: удел на секој метал во RI по локација
    er = d.groupby("site")[[f"Er_{m}" for m in METALS]].mean().reindex(site_order)
    er.columns = METALS
    share = er.div(er.sum(axis=1), axis=0) * 100
    share.to_csv(TAB / "er_share_by_site.csv", float_format="%.1f")
    fig, ax = plt.subplots(figsize=(9, 4))
    share.plot.barh(stacked=True, ax=ax, colormap="tab10", width=0.7)
    ax.set(xlabel="Удел во RI (%)", ylabel="", title="Кој метал го носи еколошкиот ризик?")
    ax.legend(ncol=8, loc="upper center", bbox_to_anchor=(0.5, -0.22), frameon=False)
    save(fig, "05_er_share.png")
    metrics["er_share_overall"] = (d[[f"Er_{m}" for m in METALS]].mean() / d["RI"].mean() * 100) \
        .rename(lambda c: c[3:]).round(2).to_dict()


# ----------------------------------------------------------------------------- 2. Модели
def dqn_factory(seed, episodes=DQN_EPISODES):
    return DQNConfig(episodes=episodes, seed=seed)


def fit_dqn(Xtr, ytr, n_classes, seed, eval_fn=None):
    env = SoilClassificationEnv(Xtr, ytr, n_classes, seed=seed)
    agent = DQNAgent(env.state_dim, n_classes, dqn_factory(seed))
    history = agent.train(env, eval_fn=eval_fn, eval_every=10)
    return agent, history


def baselines(seed):
    return {
        "Мнозинска класа": DummyClassifier(strategy="most_frequent"),
        "Логистичка регресија": LogisticRegression(max_iter=2000, class_weight="balanced"),
        "SVM (RBF)": SVC(class_weight="balanced", random_state=seed),
        "Random Forest": RandomForestClassifier(500, class_weight="balanced", random_state=seed),
        "MLP (надгледувано)": MLPClassifier((64, 64), max_iter=2000, random_state=seed),
    }


def scores(y, p):
    return {"accuracy": accuracy_score(y, p), "balanced_accuracy": balanced_accuracy_score(y, p),
            "macro_f1": f1_score(y, p, average="macro")}


def cross_validate(X, y, n_classes, task):
    rows = []
    for fold, (tr, te) in enumerate(StratifiedKFold(5, shuffle=True, random_state=SEED).split(X, y)):
        sc = StandardScaler().fit(X[tr])
        Xtr, Xte = sc.transform(X[tr]), sc.transform(X[te])
        t0 = time.time()
        agent, _ = fit_dqn(Xtr, y[tr], n_classes, seed=fold)
        rows.append({"model": "DQN агент (наш)", "fold": fold, **scores(y[te], agent.predict(Xte)),
                     "time_s": time.time() - t0})
        for name, model in baselines(fold).items():
            t0 = time.time()
            model.fit(Xtr, y[tr])
            rows.append({"model": name, "fold": fold, **scores(y[te], model.predict(Xte)),
                         "time_s": time.time() - t0})
        print(f"  [{task}] fold {fold + 1}/5 готов")
    df = pd.DataFrame(rows)
    df.to_csv(TAB / f"cv_folds_{task}.csv", index=False, float_format="%.4f")
    summary = df.groupby("model", sort=False)[["accuracy", "balanced_accuracy", "macro_f1", "time_s"]] \
        .agg(["mean", "std"])
    summary.to_csv(TAB / f"cv_summary_{task}.csv", float_format="%.4f")
    return df, summary


# ----------------------------------------------------------------------------- 3. Финален агент + XAI
def explain_task(d, task):
    X_raw = d[METALS].to_numpy()
    X = features(d)
    y, names = task_labels(d, task)
    k = len(names)
    m = metrics.setdefault(task, {"title": TASKS[task], "classes": names})

    print(f"[{task}] 5-кратна крос-валидација ...")
    folds, summary = cross_validate(X, y, k, task)
    m["cv"] = {model: {met: [round(summary.loc[model, (met, "mean")], 4),
                             round(summary.loc[model, (met, "std")], 4)]
                       for met in ["accuracy", "balanced_accuracy", "macro_f1"]}
               for model in summary.index}

    fig, ax = plt.subplots(figsize=(8, 4))
    order = summary[("macro_f1", "mean")].sort_values().index
    sns.barplot(folds, y="model", x="macro_f1", order=order, errorbar="sd", ax=ax,
                palette=["#e76f51" if o.startswith("DQN") else "#8ab17d" for o in order], hue="model",
                legend=False)
    ax.set(xlabel="Macro-F1 (5-кратна CV, средина ± ст. девијација)", ylabel="", xlim=(0, 1),
           title=f"Споредба на модели – {TASKS[task]}")
    save(fig, f"{task}_06_model_comparison.png")

    idx = np.arange(len(y))
    tr, te = train_test_split(idx, test_size=0.2, stratify=y, random_state=SEED)
    sc = StandardScaler().fit(X[tr])
    Xtr, Xte = sc.transform(X[tr]), sc.transform(X[te])

    print(f"[{task}] тренирање на финален агент ...")
    agent, hist = fit_dqn(Xtr, y[tr], k, seed=SEED,
                          eval_fn=lambda a: f1_score(y[te], a.predict(Xte), average="macro"))
    pred = agent.predict(Xte)
    m["test"] = {key: round(v, 4) for key, v in scores(y[te], pred).items()}
    m["test"]["report"] = classification_report(y[te], pred, labels=range(k), target_names=names,
                                                output_dict=True, zero_division=0)

    fig, ax1 = plt.subplots(figsize=(8, 4))
    ax1.plot(hist["episode"], hist["reward"], color="#264653", label="Вкупна награда во епизода")
    ax1.set(xlabel="Епизода", ylabel="Награда")
    ax2 = ax1.twinx()
    ax2.plot(hist["episode"], hist["eval"], color="#e76f51", label="Macro-F1 (тест)")
    ax2.set(ylabel="Macro-F1", ylim=(0, 1))
    ax2.grid(False)
    fig.legend(loc="lower right", bbox_to_anchor=(0.88, 0.2))
    ax1.set_title(f"Крива на учење на DQN агентот – {TASKS[task]}")
    save(fig, f"{task}_07_learning_curve.png")

    cm = confusion_matrix(y[te], pred, labels=range(k))
    fig, ax = plt.subplots(figsize=(5.5, 4.5))
    sns.heatmap(cm, annot=True, fmt="d", cmap="Blues", xticklabels=names, yticklabels=names, ax=ax, cbar=False)
    ax.set(xlabel="Акција на агентот (предвидено)", ylabel="Вистинска класа", title="Матрица на конфузија")
    ax.tick_params(axis="x", rotation=20)
    save(fig, f"{task}_08_confusion.png")

    # --- SHAP врз Q-вредностите
    print(f"[{task}] SHAP ...")
    sv, base = shap_values(agent, Xtr, Xte, seed=SEED)
    mean_abs = pd.DataFrame(np.abs(sv).mean(axis=0), index=METALS, columns=names)
    mean_abs.to_csv(TAB / f"{task}_shap_mean_abs.csv", float_format="%.4f")
    total = mean_abs.sum(axis=1).sort_values()
    fig, ax = plt.subplots(figsize=(8, 4.5))
    mean_abs.loc[total.index].plot.barh(stacked=True, ax=ax, colormap="viridis", width=0.75)
    ax.set(xlabel="Средна |SHAP| вредност врз Q(s, a)", ylabel="", title="Глобална важност на металите (SHAP)")
    ax.legend(title="Акција / класа", loc="lower right")
    save(fig, f"{task}_09_shap_global.png")

    focus = k - 1 if task == "risk" else names.index("Индустриска зона")
    expl = shap.Explanation(values=sv[:, :, focus], base_values=np.full(len(te), base[focus]),
                            data=Xte, feature_names=METALS)
    plt.figure()
    shap.plots.beeswarm(expl, show=False, max_display=8, color_bar_label="Концентрација (стандард. log)")
    plt.title(f"SHAP за Q(s, „{names[focus]}“)")
    plt.xlabel("SHAP вредност (влијание врз Q-вредноста)")
    save(plt.gcf(), f"{task}_10_shap_beeswarm.png")

    # Локално објаснување за еден примерок од класата во фокус што агентот точно го препознал
    hits = np.where((pred == focus) & (y[te] == focus))[0]
    i = int(hits[0]) if len(hits) else 0
    local = shap.Explanation(values=sv[i, :, pred[i]], base_values=base[pred[i]],
                             data=X_raw[te][i], feature_names=[f"{mt} (mg/kg)" for mt in METALS])
    plt.figure()
    shap.plots.waterfall(local, show=False, max_display=8)
    plt.title(f"Примерок {d['id'].iloc[te[i]]}: агентот избира „{names[pred[i]]}“")
    save(plt.gcf(), f"{task}_11_shap_waterfall.png")
    m["waterfall_sample"] = {"id": str(d["id"].iloc[te[i]]), "site": d["site"].iloc[te[i]],
                             "true": names[y[te][i]], "pred": names[pred[i]],
                             "RI": round(float(d["RI"].iloc[te[i]]), 1),
                             "values_mgkg": dict(zip(METALS, X_raw[te][i].round(3).tolist())),
                             "shap": dict(zip(METALS, sv[i, :, pred[i]].round(4).tolist()))}

    # --- Пермутациска важност
    drops = permutation_importance(agent.predict, Xte, y[te], seed=SEED)
    perm = pd.DataFrame(drops.T, columns=METALS)
    perm.describe().T.to_csv(TAB / f"{task}_permutation.csv", float_format="%.4f")
    order = perm.mean().sort_values(ascending=False).index
    fig, ax = plt.subplots(figsize=(8, 4))
    sns.boxplot(perm[order], orient="h", color="#a8dadc", ax=ax, fliersize=2)
    ax.axvline(0, color="k", lw=1)
    ax.set(xlabel="Пад на Macro-F1 при мешање на металот", title="Пермутациска важност (30 повторувања)")
    save(fig, f"{task}_12_permutation.png")

    # --- Споредба на објаснувањата: DQN-SHAP vs Random Forest TreeSHAP (+ домен за RI)
    rf = RandomForestClassifier(500, class_weight="balanced", random_state=SEED).fit(Xtr, y[tr])
    rf_sv = shap.TreeExplainer(rf).shap_values(Xte)
    rf_sv = np.stack(rf_sv, axis=-1) if isinstance(rf_sv, list) else rf_sv
    comp = pd.DataFrame({"DQN агент (Kernel SHAP)": np.abs(sv).mean(axis=(0, 2)),
                         "Random Forest (Tree SHAP)": np.abs(rf_sv).mean(axis=(0, 2)),
                         "Пермутациска важност (DQN)": np.clip(perm.mean().to_numpy(), 0, None)},
                        index=METALS)
    if task == "risk":
        comp["Удел во RI (домен)"] = pd.Series(metrics["er_share_overall"])
    comp = comp / comp.sum()
    comp.to_csv(TAB / f"{task}_importance_comparison.csv", float_format="%.4f")
    m["importance_rank_spearman"] = {
        col: round(float(spearmanr(comp.iloc[:, 0], comp[col]).statistic), 3) for col in comp.columns[1:]}
    m["importance_top3"] = {col: comp[col].sort_values(ascending=False).index[:3].tolist() for col in comp.columns}
    fig, ax = plt.subplots(figsize=(9, 4.5))
    comp.sort_values(comp.columns[0], ascending=False).plot.bar(ax=ax, width=0.8, colormap="Set2")
    ax.set(ylabel="Нормализирана важност", xlabel="", title="Дали различни методи го објаснуваат истото?")
    ax.tick_params(axis="x", rotation=0)
    save(fig, f"{task}_13_importance_comparison.png")

    # --- Дрво-сурогат на политиката
    depth = 4 if task == "risk" else 3
    tree, fidelity = surrogate_tree(agent, Xtr, Xte, max_depth=depth, seed=SEED)
    m["surrogate_depth"] = depth
    m["surrogate_fidelity_test"] = round(fidelity, 4)
    m["surrogate_accuracy_test"] = round(float((tree.predict(Xte) == y[te]).mean()), 4)
    rules = tree_rules_mgkg(tree, sc, METALS, names)
    (TAB / f"{task}_surrogate_rules.txt").write_text(rules, encoding="utf-8")
    fig, ax = plt.subplots(figsize=(22 if depth == 4 else 16, 8))
    plot_tree(tree, feature_names=[f"{mt} (std. log)" for mt in METALS],
              class_names=[names[c] for c in tree.classes_], filled=True, rounded=True, fontsize=9,
              impurity=False, ax=ax)
    ax.set_title(f"Дрво-сурогат на политиката на агентот (верност на тест множество: {fidelity:.0%})")
    save(fig, f"{task}_14_surrogate_tree.png")
    print(f"[{task}] готово: test macro-F1 = {m['test']['macro_f1']:.3f}, сурогат верност = {fidelity:.2f}")


def main():
    t0 = time.time()
    d = load_dataset()
    d.to_csv(TAB / "dataset_with_indices.csv", index=False, float_format="%.4f")
    explore(d)
    for task in TASKS:
        explain_task(d, task)
    metrics["background_mgkg"] = BACKGROUND
    metrics["dqn_config"] = vars(dqn_factory(SEED))
    metrics["runtime_s"] = round(time.time() - t0, 1)
    (ROOT / "results" / "metrics.json").write_text(
        json.dumps(metrics, ensure_ascii=False, indent=2, default=lambda o: o.item() if hasattr(o, "item") else str(o)),
        encoding="utf-8")
    print(f"Вкупно време: {metrics['runtime_s']} s")


if __name__ == "__main__":
    main()
