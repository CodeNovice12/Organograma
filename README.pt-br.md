# Organograma Interativo Genérico

> 🇬🇧 *[Read this in English](README.md)*

Uma ferramenta de organograma interativo construída em **Python (Dash + Cytoscape)** que lê qualquer planilha Excel/CSV seguindo um contrato de dados simples — sem nenhum código específico de empresa. Nasceu como um script pontual para visualizar a hierarquia de uma empresa durante um estágio, e foi redesenhada do zero como uma ferramenta genérica, reutilizável por qualquer organização.

## Por que esse projeto existe

A maioria dos organogramas corporativos vira uma imagem estática (PowerPoint, Canva) que fica desatualizada em semanas. Esse projeto trata o organograma como uma **visão viva dos dados de pessoas**: basta trocar a planilha, e a estrutura, as métricas e a navegação se atualizam sozinhas.

## Funcionalidades

- **Genérico de verdade** — funciona com qualquer Excel/CSV que siga o contrato de dados mínimo (4 colunas obrigatórias)
- **Upload pela própria interface** — sem precisar editar código pra trocar de dataset
- **Dois modos de visualização**:
  - **Foco (drill-down)** — navega nível a nível, com breadcrumb clicável
  - **Árvore completa** — mostra tudo de uma vez, com colapsar/expandir por nó
- **Layout hierárquico automático** (via `dagre`, sem posicionamento manual)
- **Cores automáticas por departamento**
- **Painel de detalhes** por colaborador: cargo, departamento, tempo de casa, nível hierárquico, subordinados diretos e totais (*span of control*)
- **Dupla subordinação** (estrutura matricial) — representada com nó "sombra" e linha pontilhada, sem afetar a árvore hierárquica principal
- **Busca** por nome/cargo
- **Expandir/colapsar tudo**

## O contrato de dados

O sistema só exige 4 colunas. Qualquer coluna opcional presente ativa automaticamente um recurso relacionado.

| Coluna | Obrigatória? | O que ativa |
|---|---|---|
| `ID` | Sim | Identificador único do colaborador |
| `Nome` | Sim | Nome exibido no nó |
| `Cargo` | Sim | Cargo exibido no nó |
| `ID_Gestor` | Sim | Define a hierarquia (vazio = topo) |
| `Departamento` | Não | Cores automáticas por área |
| `Email` | Não | Exibido no painel de detalhes |
| `Localidade` | Não | Exibido no painel de detalhes |
| `Data_Admissao` | Não | Cálculo de tempo de casa |
| `ID_Gestor_Secundario` | Não | Dupla subordinação (linha pontilhada) |

Um dataset fictício com 80 colaboradores (`organograma_modelo_80_colaboradores.xlsx`) está incluído como exemplo — inclui múltiplos departamentos, 5 níveis hierárquicos e exemplos de dupla subordinação.

## Como rodar localmente

```bash
# 1. Clone o repositório
git clone https://github.com/SEU_USUARIO/organograma-interativo.git
cd organograma-interativo

# 2. (Recomendado) crie um ambiente virtual
python -m venv venv
source venv/bin/activate      # Windows: venv\Scripts\activate

# 3. Instale as dependências
pip install -r requirements.txt

# 4. Rode o app
python organograma_app.py
```

Abra `http://127.0.0.1:8050` no navegador. Se nenhuma planilha for encontrada na pasta, o app abre vazio com um botão de upload.

## Stack técnica

- **[Dash](https://dash.plotly.com/)** — framework web em Python
- **[Dash Cytoscape](https://dash.plotly.com/cytoscape)** — visualização de grafos, com layout `dagre` (hierárquico automático)
- **[Pandas](https://pandas.pydata.org/)** — manipulação de dados
- **[OpenPyXL](https://openpyxl.readthedocs.io/)** — leitura de Excel

## Roadmap

- [ ] Salvar/carregar estado da visualização
- [ ] Exportação em imagem/PDF
- [ ] Identidade visual própria (Figma)
- [ ] Migração de frontend para React (mantendo o backend Python como API)

## Sobre

Projeto desenvolvido por [Lucas Medeiros de Araujo Cunha](https://www.linkedin.com/) como parte do meu portfólio em Análise de Dados e Python, evoluindo de um script interno de People Analytics para uma ferramenta open-source genérica.

## Licença

Este projeto está sob a licença MIT — veja o arquivo [LICENSE](LICENSE) para mais detalhes.
