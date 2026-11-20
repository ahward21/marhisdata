"""Inject example_data/examples.json into page_template.html -> knowledge_graph.html."""
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
data = json.load(open(os.path.join(HERE, "example_data", "examples.json"), encoding="utf-8"))
tpl = open(os.path.join(HERE, "page_template.html"), encoding="utf-8").read()
payload = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
out = tpl.replace("__DATA__", payload, 1)
open(os.path.join(HERE, "knowledge_graph.html"), "w", encoding="utf-8").write(out)
print(f"knowledge_graph.html written ({len(out) // 1024} KB)")
