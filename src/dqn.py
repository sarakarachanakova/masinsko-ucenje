"""Double DQN агент имплементиран во NumPy (Mnih et al., 2015; van Hasselt et al., 2016).

Q-мрежата е повеќеслоен перцептрон (ReLU) трениран со Adam и Huber загуба.
Користи меморија за повторување (experience replay) и целна мрежа (target network).
"""
from dataclasses import dataclass

import numpy as np


class MLP:
    def __init__(self, sizes: list[int], rng: np.random.Generator):
        self.W = [rng.normal(0, np.sqrt(2 / m), (m, n)) for m, n in zip(sizes[:-1], sizes[1:])]
        self.b = [np.zeros(n) for n in sizes[1:]]

    def forward(self, x: np.ndarray, keep: bool = False):
        acts = [x]
        for i, (W, b) in enumerate(zip(self.W, self.b)):
            x = x @ W + b
            if i < len(self.W) - 1:
                x = np.maximum(x, 0)
            acts.append(x)
        return (x, acts) if keep else x

    def backward(self, acts: list[np.ndarray], grad_out: np.ndarray):
        grads_W, grads_b = [], []
        g = grad_out
        for i in reversed(range(len(self.W))):
            grads_W.insert(0, acts[i].T @ g)
            grads_b.insert(0, g.sum(axis=0))
            if i > 0:
                g = (g @ self.W[i].T) * (acts[i] > 0)
        return grads_W, grads_b

    def params(self):
        return self.W + self.b

    def copy_from(self, other: "MLP"):
        self.W = [w.copy() for w in other.W]
        self.b = [b.copy() for b in other.b]


class Adam:
    def __init__(self, params: list[np.ndarray], lr: float, b1=0.9, b2=0.999, eps=1e-8):
        self.lr, self.b1, self.b2, self.eps, self.t = lr, b1, b2, eps, 0
        self.m = [np.zeros_like(p) for p in params]
        self.v = [np.zeros_like(p) for p in params]

    def step(self, params: list[np.ndarray], grads: list[np.ndarray]):
        self.t += 1
        for p, g, m, v in zip(params, grads, self.m, self.v):
            m *= self.b1
            m += (1 - self.b1) * g
            v *= self.b2
            v += (1 - self.b2) * g * g
            m_hat = m / (1 - self.b1 ** self.t)
            v_hat = v / (1 - self.b2 ** self.t)
            p -= self.lr * m_hat / (np.sqrt(v_hat) + self.eps)


class ReplayBuffer:
    def __init__(self, capacity: int, state_dim: int, rng: np.random.Generator):
        self.s = np.zeros((capacity, state_dim))
        self.s2 = np.zeros((capacity, state_dim))
        self.a = np.zeros(capacity, dtype=int)
        self.r = np.zeros(capacity)
        self.d = np.zeros(capacity)
        self.capacity, self.size, self.pos, self.rng = capacity, 0, 0, rng

    def add(self, s, a, r, s2, done):
        i = self.pos
        self.s[i], self.a[i], self.r[i], self.s2[i], self.d[i] = s, a, r, s2, float(done)
        self.pos = (self.pos + 1) % self.capacity
        self.size = min(self.size + 1, self.capacity)

    def sample(self, n: int):
        idx = self.rng.integers(0, self.size, n)
        return self.s[idx], self.a[idx], self.r[idx], self.s2[idx], self.d[idx]


@dataclass
class DQNConfig:
    hidden: tuple[int, ...] = (64, 64)
    lr: float = 1e-3
    gamma: float = 0.1
    batch_size: int = 64
    buffer_size: int = 20_000
    episodes: int = 250
    eps_start: float = 1.0
    eps_end: float = 0.05
    eps_decay_frac: float = 0.6
    target_update: int = 500
    huber_delta: float = 1.0
    seed: int = 0


class DQNAgent:
    def __init__(self, state_dim: int, n_actions: int, cfg: DQNConfig = DQNConfig()):
        self.cfg, self.n_actions = cfg, n_actions
        self.rng = np.random.default_rng(cfg.seed)
        sizes = [state_dim, *cfg.hidden, n_actions]
        self.q = MLP(sizes, self.rng)
        self.q_target = MLP(sizes, self.rng)
        self.q_target.copy_from(self.q)
        self.opt = Adam(self.q.params(), cfg.lr)
        self.buffer = ReplayBuffer(cfg.buffer_size, state_dim, self.rng)
        self.steps = 0

    def q_values(self, X: np.ndarray) -> np.ndarray:
        return self.q.forward(np.atleast_2d(X))

    def predict(self, X: np.ndarray) -> np.ndarray:
        return self.q_values(X).argmax(axis=1)

    def act(self, s: np.ndarray, eps: float) -> int:
        if self.rng.random() < eps:
            return int(self.rng.integers(self.n_actions))
        return int(self.q_values(s)[0].argmax())

    def _learn(self):
        c = self.cfg
        s, a, r, s2, d = self.buffer.sample(c.batch_size)
        # Double DQN: онлајн мрежата ја избира акцијата, целната мрежа ја проценува
        a2 = self.q.forward(s2).argmax(axis=1)
        q_next = self.q_target.forward(s2)[np.arange(len(a2)), a2]
        target = r + c.gamma * (1 - d) * q_next

        q, acts = self.q.forward(s, keep=True)
        idx = np.arange(len(a))
        err = q[idx, a] - target
        grad_q = np.zeros_like(q)
        grad_q[idx, a] = np.clip(err, -c.huber_delta, c.huber_delta) / len(a)
        gW, gb = self.q.backward(acts, grad_q)
        self.opt.step(self.q.params(), gW + gb)

    def train(self, env, eval_fn=None, eval_every: int = 10) -> dict:
        c = self.cfg
        steps_per_ep = len(env.y)
        decay_steps = c.eps_decay_frac * c.episodes * steps_per_ep
        history = {"episode": [], "reward": [], "eval": []}
        for ep in range(c.episodes):
            s, done, total = env.reset(), False, 0.0
            while not done:
                eps = max(c.eps_end, c.eps_start - (c.eps_start - c.eps_end) * self.steps / decay_steps)
                a = self.act(s, eps)
                s2, r, done, _ = env.step(a)
                self.buffer.add(s, a, r, s2, done)
                s, total = s2, total + r
                self.steps += 1
                if self.buffer.size >= c.batch_size:
                    self._learn()
                if self.steps % c.target_update == 0:
                    self.q_target.copy_from(self.q)
            if eval_fn is not None and (ep + 1) % eval_every == 0:
                history["episode"].append(ep + 1)
                history["reward"].append(total)
                history["eval"].append(eval_fn(self))
        return history
