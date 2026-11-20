# Maritime Deeds Project — Update, Changes, and Next Steps

## Where Things Stand

We have been working on the Amsterdam notarial deeds pipeline (`Stadsarchief Amsterdam, archive 5075`) to make the handwritten 17th- and 18th-century records easier to search, cross-reference, and turn into shipwreck dossiers for MarHisData.

Up to now, each notary lived in its own separate SQLite database, the interface was only in Dutch, and one of the four notary folders on the drive had not been processed yet. Over the last few sessions, we finished the missing fourth notary, added an English language option, connected all four databases into a single knowledge graph, and built a visual network view directly inside the web viewer.

---

## What Changed

### 1. Finished the missing 4th notary (55 Frans Bruijningh)
The raw archive folder on the drive had four completed notaries (`55`, `59`, `85`, and `119`), but the `projecten` folder only had three databases built. Notary 55 (Frans Bruijningh) was missing.
- We imported all 2,963 XML/JPG scan pairs (5,849 physical pages and 196,716 handwritten text lines) into `55_frans_bruijningh/project.db`.
- We ran the deed splitter across inventories `1407–1418`, which identified 2,030 individual deeds.
- All four notaries are now online in the app, bringing the total to 90,139 pages and 40,411 deeds.

| Notary | Inventories | Pages | Text Lines | Deeds | Current Data |
| :--- | :--- | :--- | :--- | :--- | :--- |
| 55 Frans Bruijningh | 12 (1407–1418) | 5,849 | 196,716 | 2,030 | HTR text + regex extraction |
| 59 Pieter Capoen | 28 (1566–1590) | 21,941 | 798,335 | 6,965 | HTR text + regex extraction |
| 85 Jacob van Loosdrecht | 68 (1971–2021) | 44,863 | 1,436,577 | 22,839 | HTR text + regex extraction |
| 119 Vincent Swanenburgh | 22 (2708–2727) | 17,486 | 560,077 | 8,577 | HTR text + full DeepSeek AI |
| Total | 130 volumes | 90,139 | 2,991,705 | 40,411 | Connected in Kùzu graph |

### 2. Added an English / Dutch language toggle
- We added an `EN | NL` button in the top bar of `viewer.html`.
- Clicking it switches the menus, buttons, search bars, and maritime filter labels between Dutch and English without reloading the page, and remembers the choice in the browser.

### 3. Built a cross-notary knowledge graph (Kùzu)
- We set up an embedded Kùzu graph database (`maritime_knowledge_graph.kuzu`) that sits directly on the drive alongside the SQLite files—no external database server or Docker container needed.
- Using `ingest_kuzu_graph.py`, we pulled all 40,411 deeds across the four notaries into a single network of ships (2,452), skippers (1,722), people/merchants (39,990), ports and places (5,470), and cargo types (6,880).
- For Notary 119, it uses the existing DeepSeek AI tables. For Notaries 55, 59, and 85 (which haven't had a full AI run yet), it uses historical Dutch keyword and regex rules on the opening lines so their ships, skippers, and wreck mentions are still included.

### 4. Added an interactive Knowledge Graph view inside the web app
- Instead of only querying the graph from the command line, we added a `Knowledge Graph` button directly in the top bar of the web viewer.
- It opens an interactive network canvas where you can search for a ship, skipper, port, or cargo item across all four notaries at once.
- Double-clicking any node expands its connected records on the canvas, and checking `Merge canvas` lets you layer multiple searches together to spot shared skippers or merchants.
- Clicking any deed node lets you open the original handwritten `.jpg` scan side-by-side with the HTR transcription and AI summary, regardless of which notary recorded it.

### 5. Fixed USB drive-letter paths and added a simple launcher
- Some of the older project config files had hardcoded `D:\` and `F:\` paths from earlier USB mounts, which broke scan loading when Windows mounted the drive as `E:\`.
- `app.py` and the graph scripts now detect the current drive letter automatically.
- We also added `START_MARITIME_SYSTEM.bat` in the main folder so you can start the web viewer, run name matching, or rebuild the graph from a simple menu.

### 6. Built Probabilistic Name Matching & Graph Triangulation
- Built `entity_resolution.py` and added a `Name Matching` (`Naamkoppeling`) tab directly inside `viewer.html`.
- Automatically confirms high-certainty matches scoring **>= 80%** (after stripping prefixes like `te `, `tot `, `de rede van `, articles `de`/`het`/`'t`, and Old -> Modern Dutch folds) **OR** backed by **>= 3 independent triangulated data points** (shared skipper/ship, same +/-3 yr window, shared port/cargo/merchant, cross-notary corroboration) with no conflict — resolving **12,746 duplicate spelling variants** across 25,952 pairs.
- Clearly flags uncertain edge cases (`55–79%` or `>25` year conflicts) as **Could Use Human Review** with 1-click Approve / Keep Separate buttons and clickable archival `.jpg` scan proof, so researchers only spot-check genuine ambiguities.
- Applying those merges to Kùzu cleanly reduced Ships (`2,452 -> 1,024`), Skippers (`1,722 -> 1,352`), Places (`5,470 -> 4,434`), and Persons (`39,990 -> 30,078`) while keeping original raw spellings on deed links.

---

## How This Improves on the Previous Setup

- **Deduplicating 17th-century spelling variants without manual grunt work**: Variants like `'t Wapen van Hamburg` vs `Het Wapen van Hamburg` or `Den Hen` vs `Te Den Hen` now merge automatically under one node, while uncertain typos go to a focused review queue with proof.
- **Searching across all four notaries at once**: Previously, each notary was walled off in its own SQLite database. If a ship or captain appeared in Notary 85 and later in Notary 119, you had to open each project separately and search twice. Now, one search pulls results from all 40,411 deeds at once.
- **Viewing scans without switching project sessions**: The main workbench locks to one notary per session to protect the database during edits. The new Knowledge Graph view bypasses that limitation for reading—you can open scans and transcriptions from Notary 55, 59, 85, and 119 in the same window.
- **Faster multi-step lookups**: In SQLite, finding how a skipper, ship, cargo, and merchant connect across thousands of deeds requires joining multiple text tables across four files. In the graph, those links are pre-connected, so expanding a ship's network takes less than a tenth of a second.
- **Easier to share with non-Dutch speakers**: Having the `EN | NL` toggle makes it much easier to demo the tool or work with international collaborators who don't read Dutch interface labels.
- **No broken paths when moving the hard drive**: Plugging the external drive into a different laptop or USB port no longer breaks the `.jpg` scan links.

---

## Next Steps

### Completed: 17th-century spelling normalization & triangulation
Finished in `entity_resolution.py`, `ingest_kuzu_graph.py`, and the `Name Matching` tab in `viewer.html`. An optional next refinement here is linking the 1,024 deduplicated ships to MarHisData's external master `shipid` list and the 4,434 places to GeoNames coordinates.

### 1. Run targeted AI extraction on the maritime deeds in Notaries 55, 59, and 85
Notary 119 has rich AI-extracted summaries, modern Dutch translations, and structured merchant/cargo lists, while Notaries 55, 59, and 85 (31,834 deeds) only have raw HTR text and basic regex matches. Running AI across all 31,834 deeds would waste time and API credits on non-maritime wills and house sales. Instead, we can filter those three notaries using the maritime and shipwreck keyword lists first, and run DeepSeek or local LLM extraction only on the ~3,000 to 5,000 relevant maritime deeds.

### 2. Group related deeds into candidate Shipwreck Dossiers
A single shipwreck often generates several deeds over a few months—for example, a crew attestation after returning to port, a power of attorney from Amsterdam merchants to recover salvaged goods, and an insurance settlement. Now that spelling variants are merged, we can automatically group deeds that mention the same wrecked ship within a close time window into a single candidate "Wrak Dossier" and sync those dossiers to Elasticsearch.

### 3. Add a timeline filter and port map view
The network canvas is great for seeing who is connected to what, but it doesn't show geography or time progression well. Adding a simple year slider (`1600–1750`) and a map view that plots the ports mentioned in the deeds would make trade routes and wreck locations much clearer during presentations.

### 4. Optional local SSD cache for faster USB performance
Because the databases live on a mechanical USB hard drive, the first query after the drive spins down can take a second or two. Since the four SQLite databases and the Kùzu graph together are only about 3.3 GB (while the `.jpg` scans are 125 GB), we can add an optional script that copies just the 3.3 GB of database files onto the laptop's internal SSD while reading the heavy `.jpg` scans from the USB drive.
