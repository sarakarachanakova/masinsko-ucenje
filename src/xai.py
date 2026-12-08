"""Објаснување на одлуките на DQN агентот (Explainable AI).

1. SHAP (KernelExplainer) врз Q-вредностите на агентот - локални и глобални објаснувања.
2. Пермутациска важност - колку опаѓа macro-F1 кога ќе се измеша еден метал.
3. Дрво-сурогат (policy distillation) - плитко дрво на одлуки што ја имитира политиката
   на агентот; праговите се враќаат во mg/kg за да се читаат како правила.
"""
import numpy as np
import shap
from sklearn.metrics import f1_score
from sklearn.tree import DecisionTreeClassifier


def shap_values(agent, X_background: np.ndarray, X_explain: np.ndarray, seed: int = 0) -> np.ndarray:
    """Враќа SHAP вредности со облик (примероци, метали, класи) за Q-вредностите."""
    np.random.seed(seed)
    background = shap.kmeans(X_background, 10)
    explainer = shap.KernelExplainer(agent.q_values, background)
    values = explainer.shap_values(X_explain, nsamples=400, silent=True)
    if isinstance(values, list):
        values = np.stack(values, axis=-1)
    return values, explainer.expected_value


def permutation_importance(predict, X: np.ndarray, y: np.ndarray, n_repeats: int = 30, seed: int = 0):
    rng = np.random.default_rng(seed)
    base = f1_score(y, predict(X), average="macro")
    drops = np.zeros((X.shape[1], n_repeats))
    for j in range(X.shape[1]):
        for k in range(n_repeats):
            Xp = X.copy()
            Xp[:, j] = rng.permutation(Xp[:, j])
            drops[j, k] = base - f1_score(y, predict(Xp), average="macro")
    return drops


def surrogate_tree(agent, X_train, X_test, max_depth: int = 3, seed: int = 0):
    """Дрво кое ги учи акциите на агентот (не вистинските класи); fidelity = согласност со агентот."""
    tree = DecisionTreeClassifier(max_depth=max_depth, random_state=seed)
    tree.fit(X_train, agent.predict(X_train))
    fidelity = float((tree.predict(X_test) == agent.predict(X_test)).mean())
    return tree, fidelity


def tree_rules_mgkg(tree, scaler, feature_names, class_names) -> str:
    """Ги претвора праговите од стандардизиран log10 простор назад во mg/kg."""
    t = tree.tree_
    thresholds = t.threshold.copy()
    for node in range(t.node_count):
        f = t.feature[node]
        if f >= 0:
            log_value = thresholds[node] * scaler.scale_[f] + scaler.mean_[f]
            thresholds[node] = 10 ** log_value
    lines = []

    def walk(node, depth):
        indent = "|   " * depth
        f = t.feature[node]
        if f < 0:
            counts = t.value[node][0]
            cls = class_names[tree.classes_[counts.argmax()]]
            lines.append(f"{indent}=> {cls}  (n={int(t.n_node_samples[node])})")
            return
        name = feature_names[f]
        lines.append(f"{indent}{name} <= {thresholds[node]:.3g} mg/kg")
        walk(t.children_left[node], depth + 1)
        lines.append(f"{indent}{name} >  {thresholds[node]:.3g} mg/kg")
        walk(t.children_right[node], depth + 1)

    walk(0, 0)
    return "\n".join(lines)

