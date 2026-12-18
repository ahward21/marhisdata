# MarHisData — Maritime Historical Deeds & Knowledge Graph

Local tool for searching, reviewing and cross-referencing 17th–18th century Amsterdam
notarial deeds (Stadsarchief Amsterdam, archive 5075) with a focus on shipping,
skippers, cargo and shipwrecks.

- **Notaries:** every project in `projecten/`. With Appie's December data: 24 (Cornelisz), 41 (Bredan), 54 (Schaef), 55 (Bruijningh), 59 (Capoen), 85 (Loosdrecht), 119 (Swanenburgh)
- **Contents (7 notaries):** 75,822 deeds; 121,091 people, 11,748 skippers and 6,967 ships after name matching; ~741,000 graph relationships
- **Interface:** web viewer in your browser (EN / NL) with an interactive Kùzu knowledge graph, probabilistic name matching tab, and command-line menu

Everything runs locally on your own computer. Nothing is uploaded anywhere.

---

## Requirements

| What | Needed? | Notes |
|---|---|---|
| **Windows 10/11** | Required | The launcher and installer are `.bat` files. |
| **Python 3.10 – 3.13 (64-bit)** | Required | 3.12 recommended. **3.14 and newer do not work**: `kuzu` has no Windows package for them. They can stay installed next to 3.12. <https://www.python.org/downloads/> — tick **"Add python.exe to PATH"** during install. The installer can also install it via `winget`. |
| **Python packages** | Required | `openpyxl`, `Pillow`, `kuzu==0.11.3` — installed automatically by `INSTALL.bat`. |
| **Project databases** | Required | ~1.7 GB, not in git. Downloaded by the installer from this repo's GitHub release (see below). |
| **GitHub CLI (`gh`)** | Recommended | Only used to download the databases from the private release. <https://cli.github.com/> then run `gh auth login` once. |
| **GlotLID V3 language model** | Optional | ~1.7 GB, only for the *Taalanalyse* (language detection) feature. The installer asks whether to download it. |
| **LM Studio** | Optional | Only for AI deed analysis with a local model (default `http://127.0.0.1:1234/v1`). |
| **DeepSeek API key** | Optional | Only for AI deed analysis via DeepSeek. Set environment variable `DEEPSEEK_API_KEY`. Never commit a key. |
| **Original scans (JPG / PAGE XML)** | Optional | The archive scans are not included. Without them the viewer still shows all deed text and data, just not the page images. |

## Installation

1. Open the **latest release** on GitHub (Releases, right-hand side), download **Source code (zip)** and unzip it
   anywhere, for example `Documents\MarHisData`. (Or `gh repo clone ahward21/marhisdata`.)
2. Double-click **`INSTALL.bat`**. It will:
   1. check for Python (and offer to install it),
   2. create a private environment in `.venv\` and install the packages,
   3. optionally download the GlotLID language model,
   4. **look for notary databases already on this computer** (an older MarHisData install, Appie's
      Akteherkenning folders, copies in Downloads, Documents, Desktop, OneDrive or on another drive) and link
      them into `projecten\` without copying, so nothing is downloaded twice,
   5. download from the `data-v1` release only the notaries that are still missing,
   6. build name matching and the knowledge graph, only when the data changed (about 15 minutes for all notaries).
3. Double-click **`START_MARITIME_SYSTEM.bat`** and choose **[1]** to open the web application.

You can run `INSTALL.bat` again at any time, for example after a new release: it keeps your data and skips
whatever is already installed.

### Getting the data without `gh`

Download the `*.zip` files from the **Releases → data-v1** page of this repository and
unzip them into the `projecten\` folder so you get e.g.
`projecten\55_frans_bruijningh\project.db`. Then run `INSTALL.bat` again to build the graph.

## Using it

`START_MARITIME_SYSTEM.bat` menu:

| Option | Action |
|---|---|
| 1 | Start the web application (viewer, visual knowledge graph, and name matching). Opens your browser; stop with `Ctrl+C`. |
| 2 | Knowledge graph summary statistics |
| 3 | List shipwreck dossiers |
| 4 / 5 | Search for a ship / a skipper |
| 6 | Run a custom Cypher query |
| 7 | Rebuild the knowledge graph from all notary projects in `projecten/` (~20s) |
| 8 | Run probabilistic name matching & triangulation across all notaries (~15 min for 7 notaries) |

### Name matching with Appie's canonical names

Akteherkenning (v29.712+) can give every person mention a canonical name within its notary
(*Patch > Canonieke namen en rollabels berekenen*). Name matching (option 8) and the knowledge graph (option 7) use
those names when a project has them:

- Within one notary, Appie's canonical name decides which mentions are the same person. Skippers use his link to a
  canonical person when its status is *Gekoppeld*. Links he rates *Laag* (low) keep their own spelling.
- Our matching then links canonical names **across** notaries. A group may hold at most one of Appie's canonical
  names per notary; links that would break that go to the review list instead of merging.
- The original spelling stays on every deed link in the graph, so searching an old spelling still finds the person.
- Re-run Appie's patch in Akteherkenning after re-analysing or splitting deeds, then options 8 and 7.
- `MARHIS_IGNORE_APPIE_CANONICAL=1` runs both on raw spellings only, for comparison.
- When two folders hold the same notary (e.g. `119_vincent_swanenburgh` and `119_vincent_swanenburghsplit`), the one
  with the newest `project.db` is used.

### Visual Journey

Open a project in the web application and click **Visual Journey**. Every deed whose AI analysis has a route
(`deed_ai_analysis.reisroute`) or a ship incident is drawn on a 3D sea chart: a ship sails the route, numbered pins
mark the ports, wrecks get a red ✕, and the panel on the right lists the ports, cargo and the route as written in the
deed. **Open deed** jumps to the deed's scans.

- Charter parties (*bevrachting*) are drawn dotted: they record the voyage as agreed, not proof it was sailed.
- Places are matched with a hand-made gazetteer of historic names (`Akteherkenning_app/journeys/gazetteer.py`).
  Add missing names or correct coordinates there; regions such as *Lijfland* are shown as approximate.
- Ships follow precomputed sea lanes. After adding places or waypoints, rebuild them with
  `journeys/tools/build_static.py` (needs `shapely`; instructions in the file). The app itself needs no extra packages.

### AI review of the name-matching list

The **AI-controle** button on the Naamkoppeling screen (or `python ai_review.py`) lets DeepSeek judge the pairs on the
"Controle gewenst" list. Each pair is sent with its evidence; DeepSeek answers *same*, *different* or *unsure* with a
confidence and a reason.

- Only answers of 90% confidence or more are applied, as normal approve / reject decisions marked "AI".
  **AI ongedaan maken** (or `python ai_review.py --undo`) removes all of them at once.
- Pairs that a safeguard holds (Appie's canonical names in one notary, or a link that would chain unlike groups)
  can be kept apart by the AI but are never merged by it.
- Every answer is stored in `entity_resolution.sqlite` (table `er_ai_reviews`), so no pair is sent twice.
- Start with 500 pairs (the default), check the result in the list, then run the rest.
- It uses the DeepSeek key the app already has (AI API settings, `DEEPSEEK_API_KEY`, or
  `Akteherkenning_app/apikeydeepseek.txt`). That file is in `.gitignore` and must never be committed.

## Folder layout

```
INSTALL.bat                  one-time setup
START_MARITIME_SYSTEM.bat    launcher menu
requirements.txt             Python packages
Akteherkenning_app/          web application (app.py, viewer.html, analysis.py, patronen/)
Akteherkenning_app/journeys/ Visual Journey: voyages from the deeds on a 3D sea chart
entity_resolution.py         probabilistic name matching & graph triangulation engine
projects.py                  finds the notary projects; reads Appie's canonical names
ingest_kuzu_graph.py         builds maritime_knowledge_graph.kuzu from projecten/*/project.db
query_graph.py               command-line graph queries
projecten/                   project databases (not in git)
docs/knowledge_graph/        shareable schema diagram and small example dataset
SYSTEM_GUIDE_AND_ROADMAP.md  system guide and roadmap
Notion_Project_Update.md     human-readable project summary
```

## Troubleshooting

- **`python` is not recognized** — reinstall Python with "Add to PATH" ticked, then rerun `INSTALL.bat`.
- **`Failed building wheel for kuzu`** — Python is too new (3.14+). Get the latest `INSTALL.bat` and run it again; it offers to install Python 3.12 and recreates `.venv`.
- **Browser doesn't open** — the app picks a free port starting at 9282; check the console window for the address and open it manually.
- **"GlotLID V3 model ontbreekt"** — rerun `INSTALL.bat` and answer `Y` to language analysis.
- **Knowledge graph errors after updating `kuzu`** — keep `kuzu==0.11.3`, or delete `maritime_knowledge_graph.kuzu` and use menu option 7 to rebuild.
