# Knowledge graph: schema and example data

A small, shareable slice of the MarHisData knowledge graph. It needs none of the 1.7 GB project data.

Open **`knowledge_graph.html`** in a browser for the schema diagram, a walk-through of one deed, and an interactive explorer of the example sets.

## Schema

Every relationship runs through a **Deed**, the evidence, except `COMMANDED`.

```mermaid
graph LR
  Deed -- RECORDED_BY --> Notary
  Deed -- "MENTIONS_SHIP (raw_name)" --> Ship
  Deed -- "MENTIONS_SKIPPER (raw_name)" --> Skipper
  Skipper -. COMMANDED .-> Ship
  Deed -- "MENTIONS_PERSON (role)" --> Person
  Deed -- INVOLVES_LOCATION --> Location
  Deed -- CARRIED_CARGO --> Cargo
```

| Node | Key | Properties | Count (full graph) |
|---|---|---|---|
| Deed | `id` (`AMS_5075_<inventory>_<deed>`) | notary_no, inventory_id, deed_no, work_date, year, summary, is_wreck, first_text | 40,411 |
| Notary | `number` | name | 4 |
| Ship | `name` | | 2,452 |
| Skipper | `name` | | 1,722 |
| Person | `name` | role (last role seen) | 39,990 |
| Location | `name` | | 5,470 |
| Cargo | `name` | | 6,880 |

## Example sets

| Set | What it shows | Nodes | Relationships |
|---|---|---|---|
| `wreck_juffrouw_dina` | One wreck deed (1659) and everything it mentions | 24 | 23 |
| `ship_pietas` | A ship across 8 deeds (1661–1663), 2 of them wreck deeds | 131 | 171 |
| `skipper_rijckman` | Every deed naming skipper Hendrick Rijckman | 85 | 116 |

## Files

| File | Use |
|---|---|
| `example_data/nodes.csv`, `edges.csv` | Open in Excel. One row per node or relationship, with a `set` column. |
| `example_data/examples.json` | The same data grouped per set, for code. |
| `example_data/kuzu/*.csv` | The full graph's table layout. Load with `load_examples.py`. |
| `load_examples.py` | `pip install kuzu==0.11.3`, then `python load_examples.py`. Builds a mini-graph and runs demo queries. |
| `export_examples.py` | Regenerates the example data from the full graph. Edit `SETS` to choose other deeds, ships or skippers. |
| `build_page.py` | Rebuilds `knowledge_graph.html` from `page_template.html` and `examples.json`. |

## Known quirks

- Name variants are separate nodes (for example *Andries Crava* and *Andries de Crava*).
- Some extraction mistakes: ships sometimes end up as Cargo, and generic phrases sometimes become Ship nodes.
- Person is keyed on name only, so people with the same name merge. The role in a specific deed is stored on the `MENTIONS_PERSON` edge.
- `COMMANDED` has no date or source deed.
- `is_wreck` is broad: an AI wreck flag *or* a wreck term anywhere in the text.
