# Детекција на загадување на почвата со длабоко принудно учење и објаснувачка ВИ

Проект по предметот **Машинско учење и препознавање на облици** (втор циклус, ФИКТ Битола).

DQN агент (Double DQN, имплементиран во NumPy) учи да класифицира примероци почва според
концентрациите на 8 тешки метали, а одлуките му се објаснуваат со SHAP, пермутациска важност
и дрво-сурогат на политиката.

## Податоци

`data/guangzhou_heavy_metals.xlsx`: 229 примероци површинска почва од Гуангжу, Кина
(132 паркови, 41 околина на депонијата Likeng, 56 индустриската зона Huangpu).
Измерени се Cu, Zn, Ni, Pb, Cr, Cd, As, Hg во mg/kg.

> Zhou, Ouyang, Guo, Peng, He, Zhu (2022). *Assessment of Soil Heavy Metal Pollution and Its
> Ecological Risk for City Parks, Vicinity of a Landfill, and an Industrial Area within Guangzhou,
> South China.* Applied Sciences 12(18), 9345. Податоци: Mendeley Data, doi:10.17632/zrz3g2s8rm.1

## Задачи

| Задача | Цел | Класи |
|---|---|---|
| `risk` | Детекција на нивото на потенцијален еколошки ризик (RI, Hakanson 1980) | Низок / Умерен / Значителен / Многу висок |
| `source` | Препознавање на изворот на загадување од „отпечатокот“ на металите | Парк / Депонија / Индустриска зона |

## Класификацијата како MDP (Lin et al., 2020)

- **состојба** = log10 концентрации на 8-те метали (стандардизирани)
- **акција** = класа што агентот ја доделува
- **награда** = ±w_c, каде w_c е обратно пропорционално на бројот примероци во класата c
- **епизода** = еден поминок низ измешаното множество за тренирање

## Стартување

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python src/run_all.py
```

Трае околу 10 минути на CPU. Резултатите се запишуваат во `results/`:
`figures/` (слики за документацијата), `tables/` (CSV табели, правила на дрвото-сурогат), `metrics.json`.

## Структура

```
src/data.py      вчитување, позадински вредности, индекси PI / NIPI / Igeo / Er / RI
src/rl_env.py    околина: класификација како MDP
src/dqn.py       Double DQN: MLP, Adam, experience replay, target network
src/xai.py       SHAP, пермутациска важност, дрво-сурогат
src/run_all.py   целиот експеримент: обрасци → крос-валидација → финален агент → XAI
src/diagrams.py  шематски дијаграми (MDP, архитектура)
docs/            документација по шаблонот на ФИКТ (.docx и .pdf) и скрипта што ја генерира
```

Документацијата се генерира повторно (по нов `run_all.py`) со:

```bash
.venv/bin/python docs/build_doc.py . docs/shablon_FIKT.docx docs/Dokumentacija_proekt_DRL_XAI_pocva.docx docs/pages.json
```

`pages.json` (броеви на страници за содржината) се добива со `docs/find_pages.py` од PDF рендерот на документот.
