"""AI review of the name-matching queue ("Controle gewenst").

Every pair still waiting for review is shown to DeepSeek together with its evidence: the two spellings, how often
each occurs, the rules that fired and the deed-based evidence. DeepSeek answers per pair: same, different or unsure,
with a confidence and a short reason.

* All answers are stored in er_ai_reviews (entity_resolution.sqlite), so a pair is never sent twice.
* Only confident answers (>= 0.90 by default) are applied, as ordinary approve / reject decisions whose note starts
  with "[AI". They survive re-runs of the matcher like manual decisions, and --undo removes all of them at once.
* Pairs that a safeguard holds back (Appie's canonical names within one notary, or a link that would chain unlike
  groups) can be rejected by the AI but never approved.
* The DeepSeek key is the one the app already uses: DEEPSEEK_API_KEY, or Akteherkenning_app/apikeydeepseek.txt.

    python ai_review.py                 review everything still waiting (asks before starting)
    python ai_review.py --limit 500     try it on the first 500 pairs (highest score first)
    python ai_review.py --type Location only places (Ship, Skipper, Location, Person)
    python ai_review.py --apply-only    apply stored answers again, without calling the AI
    python ai_review.py --undo          remove every AI decision
"""
import argparse
import concurrent.futures as cf
import datetime
import json
import os
import threading
import time
import urllib.error
import urllib.request
from pathlib import Path

import entity_resolution as er

BASE_DIR = Path(__file__).resolve().parent
KEY_FILE = BASE_DIR / "Akteherkenning_app" / "apikeydeepseek.txt"
API_URL = "https://api.deepseek.com/chat/completions"
MODELS = ("deepseek-flash", "deepseek-v4-pro")
BATCH = 25
WORKERS = 6
THRESHOLD = 0.90
AI_TAG = "[AI"
HELD_MARKERS = ("APPIE GUARD", "held for review", "would chain")

TYPE_HINT = {
    "Person": "a person's name (first name + patronymic or surname)",
    "Skipper": "a ship's master (schipper)",
    "Ship": "a ship's name",
    "Location": "a place: town, port, country, region, street, canal, building or house name",
}

PROMPT = """You check spelling variants in 17th-century Amsterdam notarial deeds (Dutch, handwritten, read by
handwriting recognition). Decide for each pair whether the two names are the SAME name or entity written differently,
or DIFFERENT ones.

Count as the same: old and modern spellings (ij/y/ii, ae/aa, gh/g, ck/k, dt/t, th/t), patronymic forms
(Jansz = Janssen = Jansen = Janszoon), Latin, French or German forms of the same name (Jean = Jan only for the
same person), recognition errors that change one or two letters (m/n/rn, u/n, e/c, l/t), a missing article or
preposition ("de Swaen" ~ "Swaen", "in de Nes" ~ "Nes"), an added house number or country ("Calais in Frankrijk"
~ "Calais").
Count as different: another first name (Pieter vs Dirck), another surname or patronymic (Jansz vs Pietersz),
another real place even if spelled alike (Westende vs West-Indië, Naarden vs noorden, Bremen vs Bergen), another kind
of place (Brouwerssteeg vs Brouwersstraat, Haarlemmerpoort vs Haarlemmerstraat), another ship name (de Hoop vs de
Hoogkasper), an adjective or inhabitant word vs the place (Schotlander vs Schotland).
A very frequent name next to a spelling seen once or twice is often a recognition error of it, but only if the
letters really fit. Shared skippers, deeds or years support "same" but never outweigh clearly different names.
Say "unsure" when you cannot tell.

Answer with JSON only: {"r": [{"id": <id>, "v": "same" | "different" | "unsure", "c": <confidence 0.0-1.0>,
"why": "<max 12 words, English>"}]} with exactly one entry per pair.

Pairs:
"""


# ---------------------------------------------------------------------------- key and API
def api_key():
    env = (os.environ.get("DEEPSEEK_API_KEY") or "").strip()
    if env:
        return env
    try:
        txt = KEY_FILE.read_text(encoding="utf-8-sig").strip()
    except OSError:
        return ""
    if "=" in txt and txt.split("=", 1)[0].strip().upper() == "DEEPSEEK_API_KEY":
        txt = txt.split("=", 1)[1].strip().strip('"').strip("'")
    return txt.splitlines()[0].strip() if txt else ""


def _content(data):
    msg = (data.get("choices") or [{}])[0].get("message") or {}
    c = msg.get("content") or ""
    if isinstance(c, list):
        c = "".join(str(p.get("text") or "") if isinstance(p, dict) else str(p) for p in c)
    return c


def ask(pairs, key, model):
    """Send one batch; returns ({id: (verdict, confidence, reason)}, usage)."""
    lines = []
    for p in pairs:
        ev = [e[:170] for e in p["evidence"][:4]]
        lines.append(json.dumps({
            "id": p["pair_id"], "kind": TYPE_HINT.get(p["entity_type"], p["entity_type"]),
            "a": p["name_a"], "a_seen": p["mentions_a"], "b": p["name_b"], "b_seen": p["mentions_b"],
            "rules": p["rules"][:6], "evidence": ev}, ensure_ascii=False))
    payload = {"model": model, "messages": [{"role": "user", "content": PROMPT + "\n".join(lines)}],
               "temperature": 0.0, "max_tokens": 60 + 45 * len(pairs), "stream": False,
               "thinking": {"type": "disabled"}, "response_format": {"type": "json_object"}}
    req = urllib.request.Request(API_URL, method="POST", data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
                                 headers={"Content-Type": "application/json", "Authorization": "Bearer " + key})
    with urllib.request.urlopen(req, timeout=120) as r:
        data = json.loads(r.read().decode("utf-8"))
    raw = _content(data)
    obj, _ = json.JSONDecoder().raw_decode(raw[raw.find("{"):])
    out = {}
    for x in obj.get("r") or []:
        try:
            v = str(x.get("v") or "").lower().strip()
            if v not in ("same", "different", "unsure"):
                v = "unsure"
            out[int(x["id"])] = (v, max(0.0, min(1.0, float(x.get("c") or 0))), str(x.get("why") or "")[:160])
        except (KeyError, ValueError, TypeError):
            pass
    return out, data.get("usage") or {}


def ask_with_retry(pairs, key, models=MODELS, tries=4):
    last = None
    for attempt in range(tries):
        model = models[min(attempt // 2, len(models) - 1)]
        try:
            res, usage = ask(pairs, key, model)
            if res:
                return res, usage, model
            last = RuntimeError("empty answer")
        except urllib.error.HTTPError as e:
            last = e
            if e.code in (401, 403):
                raise RuntimeError("DeepSeek refused the key (HTTP %s). Check the key in the app's AI API settings." % e.code)
            if e.code == 402:
                raise RuntimeError("DeepSeek account has no balance left (HTTP 402).")
        except Exception as e:  # network hiccup, bad JSON: retry
            last = e
        time.sleep(2 * (attempt + 1))
    raise RuntimeError(f"batch failed after {tries} tries: {last}")


# ---------------------------------------------------------------------------- database
def _conn():
    c = er._open_er_conn(BASE_DIR, read_only=False)
    if c is None:
        raise RuntimeError("entity_resolution.sqlite not found: run name matching first.")
    c.execute("""CREATE TABLE IF NOT EXISTS er_ai_reviews(
        pair_key TEXT PRIMARY KEY, entity_type TEXT, name_a TEXT, name_b TEXT, verdict TEXT, confidence REAL,
        reason TEXT, model TEXT, created_at TEXT, applied TEXT DEFAULT '')""")
    return c


def pending(c, limit=None, etype=None):
    sql = """SELECT p.pair_id, p.pair_key, p.entity_type, p.name_a, p.name_b, p.mentions_a, p.mentions_b,
                    p.total_score, p.rules_json, p.evidence_json
             FROM er_pairs p LEFT JOIN er_ai_reviews a ON a.pair_key = p.pair_key
             WHERE p.status = 'pending_review' AND a.pair_key IS NULL"""
    args = []
    if etype:
        sql += " AND p.entity_type = ?"
        args.append(etype)
    sql += " ORDER BY p.total_score DESC, (p.mentions_a + p.mentions_b) DESC"
    if limit:
        sql += " LIMIT ?"
        args.append(int(limit))
    rows = c.execute(sql, args).fetchall()
    return [{"pair_id": r["pair_id"], "pair_key": r["pair_key"], "entity_type": r["entity_type"],
             "name_a": r["name_a"], "name_b": r["name_b"], "mentions_a": r["mentions_a"], "mentions_b": r["mentions_b"],
             "score": r["total_score"], "rules": json.loads(r["rules_json"] or "[]"),
             "evidence": json.loads(r["evidence_json"] or "[]")} for r in rows]


def apply_reviews(c, threshold=THRESHOLD):
    """Turn confident stored answers into approve / reject decisions. Returns counts."""
    now = datetime.datetime.now().isoformat(timespec="seconds")
    rows = c.execute("""SELECT a.pair_key, a.verdict, a.confidence, a.reason, a.model, p.pair_id, p.entity_type,
                               p.name_a, p.name_b, p.evidence_json
                        FROM er_ai_reviews a JOIN er_pairs p ON p.pair_key = a.pair_key
                        LEFT JOIN er_decisions d ON d.pair_key = a.pair_key
                        WHERE p.status = 'pending_review' AND d.pair_key IS NULL AND a.verdict IN ('same','different')
                          AND a.confidence >= ?""", (threshold,)).fetchall()
    n = {"approved": 0, "rejected": 0, "held": 0}
    for r in rows:
        evidence = " ".join(json.loads(r["evidence_json"] or "[]"))
        if r["verdict"] == "same" and any(m in evidence for m in HELD_MARKERS):
            c.execute("UPDATE er_ai_reviews SET applied='held' WHERE pair_key=?", (r["pair_key"],))
            n["held"] += 1
            continue
        dec = "approved" if r["verdict"] == "same" else "rejected"
        note = f"{AI_TAG} {r['model']} {r['confidence']:.2f}] {r['reason']}"
        c.execute("""INSERT INTO er_decisions(pair_key, entity_type, name_a, name_b, decision, note, updated_at)
                     VALUES (?,?,?,?,?,?,?) ON CONFLICT(pair_key) DO NOTHING""",
                  (r["pair_key"], r["entity_type"], r["name_a"], r["name_b"], dec, note, now))
        c.execute("UPDATE er_pairs SET status=?, updated_at=? WHERE pair_key=?", (dec, now, r["pair_key"]))
        c.execute("UPDATE er_ai_reviews SET applied=? WHERE pair_key=?", (dec, r["pair_key"]))
        n[dec] += 1
    if n["approved"] or n["rejected"]:
        er.rebuild_aliases(c)
    c.commit()
    return n


def undo(c):
    keys = [r[0] for r in c.execute("SELECT pair_key FROM er_decisions WHERE note LIKE ?", (AI_TAG + "%",))]
    now = datetime.datetime.now().isoformat(timespec="seconds")
    for k in keys:
        c.execute("DELETE FROM er_decisions WHERE pair_key=?", (k,))
        c.execute("""UPDATE er_pairs SET updated_at=?, status = CASE tier WHEN 'auto_confirmed' THEN 'auto_merged'
                     WHEN 'needs_review' THEN 'pending_review' ELSE 'kept_separate' END WHERE pair_key=?""", (now, k))
    c.execute("UPDATE er_ai_reviews SET applied='' WHERE applied IN ('approved','rejected')")
    if keys:
        er.rebuild_aliases(c)
    c.commit()
    return len(keys)


# ---------------------------------------------------------------------------- the run
class Job:
    """Shared state, so the app can show progress and stop the run."""
    def __init__(self):
        self.lock = threading.Lock()
        self.reset()

    def reset(self):
        self.running, self.stop, self.total, self.done, self.errors = False, False, 0, 0, 0
        self.counts = {"same": 0, "different": 0, "unsure": 0}
        self.tokens_in = self.tokens_out = 0
        self.applied, self.message, self.started = {}, "", None

    def snapshot(self):
        with self.lock:
            return {"running": self.running, "total": self.total, "done": self.done, "errors": self.errors,
                    "counts": dict(self.counts), "tokens_in": self.tokens_in, "tokens_out": self.tokens_out,
                    "applied": dict(self.applied), "message": self.message,
                    "seconds": int(time.time() - self.started) if self.started else 0}


JOB = Job()


def run(limit=None, etype=None, threshold=THRESHOLD, workers=WORKERS, job=JOB, log=print, key=None, apply_lock=None):
    key = key or api_key()
    if not key:
        raise RuntimeError(f"No DeepSeek key found. Set it in the app (AI API) or put it in {KEY_FILE}.")
    with job.lock:
        job.reset()
        job.running, job.started = True, time.time()
    try:
        c = _conn()
        todo = pending(c, limit, etype)
        with job.lock:
            job.total = len(todo)
        log(f"{len(todo):,} pairs to review" + (f" ({etype})" if etype else ""))
        batches = [todo[i:i + BATCH] for i in range(0, len(todo), BATCH)]
        def one(batch):
            """Runs in a worker: only talks to DeepSeek, never to the database."""
            if job.stop:
                return batch, None, {}, ""
            try:
                res, usage, model = ask_with_retry(batch, key)
                return batch, res, usage, model
            except RuntimeError as e:
                if "refused the key" in str(e) or "no balance" in str(e):
                    job.stop = True
                    with job.lock:
                        job.message = str(e)
                log(f"  ! {e}")
                return batch, None, {}, ""

        with cf.ThreadPoolExecutor(max_workers=workers) as pool:
            futures = [pool.submit(one, b) for b in batches]
            last, failed_in_a_row = time.time(), 0
            for fut in cf.as_completed(futures):
                if fut.cancelled():
                    continue
                batch, res, usage, model = fut.result()
                if res is None:
                    with job.lock:
                        job.errors += len(batch)
                    failed_in_a_row += 1
                    if failed_in_a_row >= 3 and not job.stop:      # offline or blocked: stop instead of retrying for hours
                        job.stop = True
                        with job.lock:
                            job.message = job.message or "DeepSeek could not be reached (3 batches in a row failed). Check the internet connection and try again."
                        for f in futures:
                            f.cancel()
                    continue
                failed_in_a_row = 0
                now = datetime.datetime.now().isoformat(timespec="seconds")
                for p in batch:                      # the database is only touched here, in this thread
                    if p["pair_id"] not in res:
                        continue
                    v, conf, why = res[p["pair_id"]]
                    c.execute("""INSERT OR REPLACE INTO er_ai_reviews(pair_key, entity_type, name_a, name_b, verdict,
                                 confidence, reason, model, created_at, applied) VALUES (?,?,?,?,?,?,?,?,?,'')""",
                              (p["pair_key"], p["entity_type"], p["name_a"], p["name_b"], v, conf, why, model, now))
                    with job.lock:
                        job.counts[v] += 1
                c.commit()
                with job.lock:
                    job.done += len(batch)
                    job.tokens_in += int(usage.get("prompt_tokens") or 0)
                    job.tokens_out += int(usage.get("completion_tokens") or 0)
                if time.time() - last > 10:
                    s = job.snapshot()
                    log(f"  {s['done']:,}/{s['total']:,} reviewed · same {s['counts']['same']:,} · different "
                        f"{s['counts']['different']:,} · unsure {s['counts']['unsure']:,} · tokens {s['tokens_in'] + s['tokens_out']:,}")
                    last = time.time()
        if apply_lock is not None:
            with apply_lock:
                applied = apply_reviews(c, threshold)
        else:
            applied = apply_reviews(c, threshold)
        c.close()
        with job.lock:
            job.applied = applied
            if not job.message and job.errors:
                job.message = f"{job.errors:,} pairs could not be checked this time; run it again to retry them."
            job.message = job.message or ("Stopped." if job.stop else "Done.")
        log(f"Applied: {applied['approved']:,} merged, {applied['rejected']:,} kept apart, "
            f"{applied['held']:,} 'same' answers not applied because a safeguard holds the pair.")
        return job.snapshot()
    finally:
        with job.lock:
            job.running = False


def summary(base_dir=None):
    """Counts for the app: what is waiting, what the AI said, what was applied."""
    c = _conn()
    try:
        waiting = c.execute("""SELECT COUNT(*) FROM er_pairs p LEFT JOIN er_ai_reviews a ON a.pair_key=p.pair_key
                               WHERE p.status='pending_review' AND a.pair_key IS NULL""").fetchone()[0]
        said = dict(c.execute("SELECT verdict, COUNT(*) FROM er_ai_reviews GROUP BY verdict").fetchall())
        applied = c.execute("SELECT COUNT(*) FROM er_decisions WHERE note LIKE ?", (AI_TAG + "%",)).fetchone()[0]
        return {"waiting": waiting, "said": said, "applied": applied, "key": bool(api_key())}
    finally:
        c.close()


def main():
    ap = argparse.ArgumentParser(description="AI review of the name-matching queue")
    ap.add_argument("--limit", type=int)
    ap.add_argument("--type", choices=["Ship", "Skipper", "Location", "Person"])
    ap.add_argument("--threshold", type=float, default=THRESHOLD)
    ap.add_argument("--apply-only", action="store_true")
    ap.add_argument("--undo", action="store_true")
    ap.add_argument("--yes", action="store_true")
    a = ap.parse_args()
    if a.undo:
        c = _conn()
        print(f"Removed {undo(c):,} AI decisions.")
        return
    if a.apply_only:
        c = _conn()
        print(apply_reviews(c, a.threshold))
        return
    c = _conn()
    n = len(pending(c, a.limit, a.type))
    c.close()
    if not n:
        print("Nothing left to review.")
        return
    print(f"{n:,} pairs will be sent to DeepSeek in batches of {BATCH} (about {n * 150 // 1000:,}k tokens).")
    if not a.yes and input("Start? [Y/N]: ").strip().lower() != "y":
        return
    run(a.limit, a.type, a.threshold)


if __name__ == "__main__":
    main()
