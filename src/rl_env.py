"""Класификацијата како Марковски процес на одлучување (Lin, Chen & Qi, 2020).

- Состојба s_t: вектор на концентрации на метали за еден примерок почва.
- Акција a_t: класа што агентот ја доделува на примерокот.
- Награда r_t: +w_c ако класата е точна, -w_c ако е погрешна; w_c е обратно
  пропорционална на зачестеноста на класата c, па ретките класи носат поголема награда/казна.
- Епизода: еден поминок низ (измешаните) примероци за тренирање.
"""
import numpy as np


class SoilClassificationEnv:
    def __init__(self, X: np.ndarray, y: np.ndarray, n_classes: int, seed: int = 0):
        self.X, self.y, self.n_actions = X, y, n_classes
        counts = np.bincount(y, minlength=n_classes).astype(float)
        self.class_weight = counts[counts > 0].min() / np.maximum(counts, 1)
        self.rng = np.random.default_rng(seed)
        self.order, self.t = None, 0

    @property
    def state_dim(self) -> int:
        return self.X.shape[1]

    def reset(self) -> np.ndarray:
        self.order = self.rng.permutation(len(self.y))
        self.t = 0
        return self.X[self.order[0]]

    def step(self, action: int):
        label = self.y[self.order[self.t]]
        w = self.class_weight[label]
        reward = w if action == label else -w
        self.t += 1
        done = self.t >= len(self.order)
        next_state = self.X[self.order[min(self.t, len(self.order) - 1)]]
        return next_state, reward, done, {"label": label}
