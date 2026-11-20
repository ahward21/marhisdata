# Maritime Deeds System Guide & Roadmap

## 1. Where Things Stand

We are working with the Amsterdam notarial archives (`Stadsarchief Amsterdam, archive 5075`) to turn photographed 17th- and 18th-century handwritten protocol books into searchable digital records and shipwreck dossiers (`Wrak Dossiers`) for MarHisData.

Previously, each notary lived in its own isolated SQLite database, the interface was only in Dutch, and one of the four notary folders on the drive (`55 Frans Bruijningh`) had not been processed yet. Over the last few sessions, we completed the missing fourth notary, added an English language toggle, linked all four databases into a single Kùzu knowledge graph, and built an interactive visual network explorer directly inside the web viewer.

---

## 2. What Changed

### 2.1. Finished the missing 4th notary (55 Frans Bruijningh)
The raw archive folder on the drive had four completed notaries (`55`, `59`, `85`, and `119`), but the `projecten` folder only had three databases built. Notary 55 (Frans Bruijningh) was missing.
- Imported all 2,963 XML/JPG scan pairs (5,849 physical pages and 196,716 handwritten text lines) into `project.db`.
- Ran the deed splitter across inventories `1407–1418`, identifying 2,030 individual deeds.
- All four notaries are now online in the app, bringing the total to 90,139 pages and 40,411 deeds.

| Notary | Inventories | Pages | Text Lines | Deeds | Current Data |
| :--- | :--- | :--- | :--- | :--- | :--- |
| 55 Frans Bruijningh | 12 (`1407–1418`) | 5,849 | 196,716 | 2,030 | HTR text + regex extraction |
| 59 Pieter Capoen | 28 (`1566–1590`) | 21,941 | 798,335 | 6,965 | HTR text + regex extraction |
| 85 Jacob van Loosdrecht | 68 (`1971–2021`) | 44,863 | 1,436,577 | 22,839 | HTR text + regex extraction |
| 119 Vincent Swanenburgh | 22 (`2708–2727`) | 17,486 | 560,077 | 8,577 | HTR text + full DeepSeek AI |
| **Total** | **130 volumes** | **90,139** | **2,991,705** | **40,411** | **Connected in Kùzu graph** |

### 2.2. Added an English / Dutch language toggle (`EN | NL`)
- Added an `EN | NL` button in the top bar of `viewer.html`.
- Clicking it switches menus, buttons, search bars, and maritime filter labels between Dutch and English without reloading the page, and remembers the choice in browser storage.

### 2.3. Built a cross-notary knowledge graph (Kùzu)
- Set up an embedded Kùzu graph database (`maritime_knowledge_graph.kuzu`) that sits directly on the drive alongside the SQLite files—no external server or Docker container needed.
- Using `ingest_kuzu_graph.py`, we pulled all 40,411 deeds across the four notaries into a single network of ships (2,452), skippers (1,722), people/merchants (39,990), ports and places (5,470), and cargo types (6,880).
- For Notary 119, it uses the existing DeepSeek AI tables. For Notaries 55, 59, and 85 (which have not had a full AI run yet), it uses historical Dutch keyword and regex rules on the opening lines so their ships, skippers, and wreck mentions are included right away.

### 2.4. Added an interactive Knowledge Graph view inside the web app
- Added a `Knowledge Graph` (`Kennisgraaf`) button in the top bar of `viewer.html`, backed by read-only Kùzu API endpoints in `app.py`.
- Opens an interactive network canvas where you can search for a ship, skipper, port, or cargo item across all four notaries at once, or load 1-click presets (`Shipwrecks`, `Top Ships`, `Skipper - Ship`, `Cargo & Ports`).
- Double-clicking any node expands its connected records on the canvas, and checking `Merge canvas` lets you layer multiple searches together to spot shared skippers or merchants.
- Clicking any deed node lets you open the original handwritten `.jpg` scan side-by-side with the HTR transcription and AI summary, regardless of which notary recorded it.

### 2.5. Fixed USB drive-letter paths and added a simple launcher
- Older `project.json` files had hardcoded `D:\` and `F:\` paths from earlier USB mounts, which broke scan loading when Windows mounted the drive as `E:\`.
- `app.py` and the graph scripts now detect the current drive letter automatically.
- Added `START_MARITIME_SYSTEM.bat` in the main folder so you can start the web viewer, query/rebuild the graph, or run name matching from one menu.

### 2.6. Built Probabilistic Name Matching & Graph Triangulation
- Created `entity_resolution.py` and `entity_resolution.sqlite` covering all 49,551 unique Ships, Skippers, Places, and Persons across the 4 notaries in ~23–41 seconds.
- **Automated rule**: Pairs scoring **>= 80%** (stripping prefixes like `te `/`tot `/`de rede van `, articles `de`/`het`/`'t`, and Old -> Modern Dutch folds) **OR** backed by **>= 3 independent triangulated data points** (shared skipper/ship, same +/-3 yr window, shared port/cargo/merchant, cross-notary corroboration) with no conflict are **Auto-Confirmed** (25,952 pairs, collapsing **12,746 duplicate spelling variants** without losing raw spellings on deed edges).
- **Targeted review queue**: Ambiguous edge cases (`55–79%` or conflicting years `> 25 yrs` apart) are clearly flagged as **Could Use Human Review** inside the new **`Name Matching`** (`Naamkoppeling`) tab of `viewer.html`, complete with 1-click Approve/Keep Separate buttons and side-by-side archival `.jpg` scan proof.
- Applying the confirmed merges deduplicated Kùzu nodes cleanly: Ships `2,452 -> 1,024`, Skippers `1,722 -> 1,352`, Places `5,470 -> 4,434`, Persons `39,990 -> 30,078`.

---

## 3. How This Improves on the Previous Setup

- **Searching across all four notaries at once**: Previously, each notary was walled off in its own SQLite database. If a ship or captain appeared in Notary 85 and later in Notary 119, you had to open each project separately and search twice. Now, one search pulls results from all 40,411 deeds at once.
- **Viewing scans without switching project sessions**: The main workbench locks to one notary per session to protect the database during edits. The new Knowledge Graph view bypasses that limitation for reading—you can open scans and transcriptions from Notary 55, 59, 85, and 119 in the same window.
- **Faster multi-step lookups**: In SQLite, finding how a skipper, ship, cargo, and merchant connect across thousands of deeds requires joining multiple text tables across four files. In the graph, those links are pre-connected, so expanding a ship's network takes under 100 milliseconds.
- **Easier to share with non-Dutch speakers**: Having the `EN | NL` toggle makes it much easier to demo the tool or work with collaborators who do not read Dutch interface labels.
- **No broken paths when moving the hard drive**: Plugging the external drive into a different laptop or USB port no longer breaks the `.jpg` scan links.

---

## 4. How the System Works (5 Stages)

1. **Archival Scans (`.jpg`)**: High-resolution photos of notary books from `Stadsarchief Amsterdam` (`5075 Notarissen`).
2. **Handwriting Recognition (`Loghi HTR` `.xml`)**: Reads 17th-century handwriting line-by-line and stores exact pixel bounding boxes on each page.
3. **Deed Splitter (`analysis.py` & `app.py`)**: Detects opening formulas (*"Op huijden"*, *"Compareerde"*) and closing signatures (*"Quod attestor"*) to slice continuous books into individual deeds in SQLite (`project.db`) and normalize historical dates.
4. **AI Translation & Extraction**: DeepSeek AI (plus regex rules) generates modern Dutch translations, summaries, shipwreck flags, and lists of ships, skippers, people, ports, and cargo.
5. **Kùzu Knowledge Graph & Web Viewer**: Unifies all four notary databases into `maritime_knowledge_graph.kuzu` and serves both the single-notary workbench and the cross-notary visual graph in `viewer.html`.

---

## 5. How to Start and Use It

1. Double-click **`START_MARITIME_SYSTEM.bat`** in `E:\test akte herkenning\` and press **`1`** to start the web server and open your browser.
2. Click **`EN | NL`** in the top-right corner to switch between Dutch and English.
3. Click **`Knowledge Graph`** in the top bar to search across all four notaries, click presets (`Shipwrecks`, `Top Ships`, `Skipper - Ship`, `Cargo & Ports`), double-click nodes to expand connections, or open a deed's `.jpg` scan.
4. Click **`Name Matching`** (`Naamkoppeling`) in the top bar to review flagged uncertain matches (`Could Use Human Review`), inspect rule and triangulation proof against the original scans, and apply approved merges to the Knowledge Graph.
5. Or click **`Projects`** to open a single notary (`55`, `59`, `85`, or `119`) in the page-by-page workbench.

To run matching, query, or rebuild the graph from PowerShell:
```powershell
python "E:\test akte herkenning\entity_resolution.py"
python "E:\test akte herkenning\ingest_kuzu_graph.py"
python "E:\test akte herkenning\query_graph.py" --stats
python "E:\test akte herkenning\query_graph.py" --wrecks --limit 30
python "E:\test akte herkenning\query_graph.py" --ship "Liefde"
```

---

## 6. Next Steps (Roadmap)

### Completed Step 1. Clean up 17th-century spelling variants (Entity Resolution)
Built and live across all 4 notaries in `entity_resolution.py`, `ingest_kuzu_graph.py`, and the `Name Matching` tab of `viewer.html`. Optional next refinement here is linking the 1,024 canonical Ship nodes to MarHisData's external master `shipid` table and matching the 4,434 Places to GeoNames coordinates.

### Step 2. Run targeted AI extraction on the maritime deeds in Notaries 55, 59, and 85
Notary 119 has rich AI-extracted summaries, modern Dutch translations, and structured merchant/cargo lists, while Notaries 55, 59, and 85 (31,834 deeds) only have raw HTR text and basic regex matches. Running AI across all 31,834 deeds would waste time and API credits on non-maritime wills and house sales. Instead, we can filter those three notaries using the maritime and shipwreck keyword lists first, and run DeepSeek or local LLM extraction only on the ~3,000 to 5,000 relevant maritime deeds.

### Step 3. Group related deeds into candidate Shipwreck Dossiers
A single shipwreck often generates several deeds over a few months—for example, a crew attestation after returning to port, a power of attorney from Amsterdam merchants to recover salvaged goods, and an insurance settlement. Once spelling normalization is in place, we can automatically group deeds that mention the same wrecked ship within a close time window into a single candidate "Wrak Dossier" and sync those dossiers to Elasticsearch.

### Step 4. Add a timeline filter and port map view
The network canvas is great for seeing who is connected to what, but it does not show geography or time progression well. Adding a simple year slider (`1600–1750`) and a map view that plots the ports mentioned in the deeds would make trade routes and wreck locations much clearer during presentations.

### Step 5. Optional local SSD cache for faster USB performance
Because the databases live on a mechanical USB hard drive, the first query after the drive spins down can take a second or two. Since the four SQLite databases and the Kùzu graph together are only about 3.3 GB (while the `.jpg` scans are 125 GB), we can add an optional script that copies just the 3.3 GB of database files onto the laptop's internal SSD while reading the heavy `.jpg` scans from the USB drive.
