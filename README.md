# Generic Interactive Org Chart

> 🇧🇷 *[Leia em português](README.pt-br.md)*

An interactive org chart tool built with **Python (Dash + Cytoscape)** that reads any Excel/CSV spreadsheet following a simple data contract — with zero company-specific code. It started as a one-off script to visualize company hierarchy during an internship, and was redesigned from scratch into a generic, reusable tool for any organization.

## Why this project exists

Most corporate org charts end up as a static image (PowerPoint, Canva) that goes stale within weeks. This project treats the org chart as a **living view of people data**: swap the spreadsheet, and the structure, metrics, and navigation update themselves.

## Features

- **Truly generic** — works with any Excel/CSV following the minimal data contract (4 required columns)
- **In-app upload** — no need to touch code to switch datasets
- **Two view modes**:
  - **Focus (drill-down)** — navigate level by level, with a clickable breadcrumb
  - **Full tree** — see everything at once, with per-node collapse/expand
- **Automatic hierarchical layout** (via `dagre`, no manual positioning)
- **Automatic color-coding by department**
- **Employee detail panel**: role, department, tenure, hierarchy level, direct and total reports (*span of control*)
- **Dual reporting** (matrix structure) — shown as a "shadow" node with a dotted line, without affecting the main hierarchy tree
- **Search** by name/role
- **Expand/collapse all**

## The data contract

The system only requires 4 columns. Any optional column present automatically activates a related feature.

| Column | Required? | What it enables |
|---|---|---|
| `ID` | Yes | Unique employee identifier |
| `Nome` (Name) | Yes | Name shown on the node |
| `Cargo` (Role) | Yes | Role shown on the node |
| `ID_Gestor` (Manager ID) | Yes | Defines the hierarchy (empty = top) |
| `Departamento` (Department) | No | Automatic color-coding by area |
| `Email` | No | Shown in the detail panel |
| `Localidade` (Location) | No | Shown in the detail panel |
| `Data_Admissao` (Hire date) | No | Tenure calculation |
| `ID_Gestor_Secundario` (Secondary manager ID) | No | Dual reporting (dotted line) |

A fictional 80-employee dataset (`organograma_modelo_80_colaboradores.xlsx`) is included as a sample — it has multiple departments, 5 hierarchy levels, and dual-reporting examples.

## Running locally

```bash
# 1. Clone the repository
git clone https://github.com/YOUR_USERNAME/organograma-interativo.git
cd organograma-interativo

# 2. (Recommended) create a virtual environment
python -m venv venv
source venv/bin/activate      # Windows: venv\Scripts\activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. Run the app
python organograma_app.py
```

Open `http://127.0.0.1:8050` in your browser. If no spreadsheet is found in the folder, the app opens empty with an upload button.

## Tech stack

- **[Dash](https://dash.plotly.com/)** — Python web framework
- **[Dash Cytoscape](https://dash.plotly.com/cytoscape)** — graph visualization, with automatic hierarchical `dagre` layout
- **[Pandas](https://pandas.pydata.org/)** — data manipulation
- **[OpenPyXL](https://openpyxl.readthedocs.io/)** — Excel reading

## Roadmap

- [ ] Save/load visualization state
- [ ] Image/PDF export
- [ ] Custom visual identity (designed in Figma)
- [ ] Frontend migration to React (keeping the Python backend as an API)

## About

Built by [Lucas Medeiros de Araujo Cunha](https://www.linkedin.com/) as part of my Data Analysis and Python portfolio, evolving from an internal People Analytics script into a generic open-source tool.

## License

This project is licensed under the MIT License — see the [LICENSE](LICENSE) file for details.
