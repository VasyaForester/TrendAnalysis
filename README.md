# Trend Analysis

Агент квартального обзора трендов **кибербезопасности AI**. По выгрузкам за период собирает карту тем, квадранты (динамика × прикладной/теоретический уровень), треки с фактами и рекомендации. TrendWatcher — один из источников, не этот агент.

Репозиторий: [https://github.com/VasyaForester/TrendAnalysis](https://github.com/VasyaForester/TrendAnalysis)

## Что делает агент

- формулирует тренд как атаку или контроль, а не как «интересный продукт»;
- опирается на первичные источники; новости — только след к первоисточнику;
- отделяет реальные атаки от лабораторных демонстраций;
- не даёт прогнозов;
- собирает презентацию в корпоративном шаблоне (локально).

Методика — в скилле [`.cursor/skills/ai-security-trends-analysis/SKILL.md`](.cursor/skills/ai-security-trends-analysis/SKILL.md).

## Источники квартала

Два корпуса, одно число в отчёте:

- оперативный слой — выгрузка TI Scout (`Данные/`);
- исследовательский слой — архив [TrendWatcher](https://github.com/VasyaForester/trendwatcher).

Шаблоны, сырые выгрузки и готовые PPTX/PDF в git не входят: репозиторий публичный.

## Локальный запуск сборки слайдов

Положите шаблон СКБ в `Шаблоны/` и при необходимости выгрузку в `Данные/`.

```powershell
python -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt
.venv\Scripts\python build_trend_analysis_q3.py
```

На Windows PDF экспортируется через установленный PowerPoint.

## Скилл в Cursor

Скилл уже лежит в репозитории (`.cursor/skills/`). Чтобы поставить его как пользовательский:

```powershell
Copy-Item -Recurse .cursor\skills\ai-security-trends-analysis $HOME\.cursor\skills\
```
