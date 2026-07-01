"""app.py — FACTORY-PREP web service. Make.com POSTs here; it pulls the 4 source files
and the 10 factory workbooks from OneDrive, surgically writes the pending / sales_working
tabs in each, pushes them back, and emails Dmitry (cc Dejan).

Sequencing: reads OneDrive's cloud copies, so fire the webhook only after the Processing
+ pending files are saved and synced. Formulas inside the factory files recompute when a
person opens them in Excel (that's why the old flow's reopen-resave pass is unnecessary)."""
from __future__ import annotations
import logging
import threading
import traceback
from pathlib import Path
from tempfile import TemporaryDirectory

from flask import Flask, request, jsonify

import config
import factory_harvest as fh
import notifier
from graph_client import Graph

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s %(message)s")
log = logging.getLogger("app")
app = Flask(__name__)
_run_lock = threading.Lock()


def _worker():
    g = Graph()
    try:
        notifier.send(g, "Factory Automation has STARTED", "")
        with TemporaryDirectory() as td:
            wd = Path(td)

            # 1. download the 4 source files
            srcs = {}
            for key, rel in [("pending_usa", config.PENDING_USA), ("pending_can", config.PENDING_CAN),
                             ("proc_usa", config.PROC_USA), ("proc_can", config.PROC_CAN)]:
                p = wd / Path(rel).name
                p.write_bytes(g.download(f"{config.BASE_PATH}/{rel}"))
                srcs[key] = p
            log.info("downloaded sources")

            # 2. read sources -> the write spec (done once, applied to every factory file)
            updates, summary = fh.build_updates(srcs["pending_usa"], srcs["pending_can"],
                                                srcs["proc_usa"], srcs["proc_can"])
            log.info("source rows: pending=%(pending)d USA_skus=%(usa_skus)d CA_skus=%(ca_skus)d", summary)

            # 3. for each factory file: download, surgically write, upload back (same name)
            done = []
            for name in fh.FACTORY_FILES:
                remote = f"{config.BASE_PATH}/{config.FACTORY_DIR}/{name}"
                local_in = wd / name
                local_in.write_bytes(g.download(remote))
                local_out = wd / f"out_{name}"
                tabs = fh.write_factory(local_in, local_out, updates)
                g.upload(f"{config.BASE_PATH}/{config.FACTORY_DIR}", name, local_out.read_bytes())
                done.append((name, tabs))
                local_in.unlink(); local_out.unlink()      # free disk between files
                log.info("[%s] updated %s tabs and uploaded", name, len(tabs))

        body = (f"Factory files updated with the latest inventory.\n\n"
                f"Sources: {summary['pending']} pending rows, "
                f"{summary['usa_skus']} USA SKUs, {summary['ca_skus']} CA SKUs.\n"
                f"Files updated: {len(done)}\n" + "\n".join(f"  {n}" for n, _ in done))
        notifier.send(g, "Factory files are READY with inventory update", body,
                      cc=config.MAIL_CC_FINISHED)
        log.info("run complete: %d factory files", len(done))
    except Exception:
        tb = traceback.format_exc()
        log.error("run failed:\n%s", tb)
        notifier.send(g, "Factory Automation FAILED", tb)
    finally:
        _run_lock.release()


@app.get("/healthz")
def healthz():
    return jsonify(status="ok", busy=_run_lock.locked())


@app.post("/webhook/factory-prep")
def webhook():
    if request.headers.get("X-Webhook-Token") != config.WEBHOOK_TOKEN:
        return jsonify(error="unauthorized"), 401
    if not _run_lock.acquire(blocking=False):
        return jsonify(status="already_running"), 409
    threading.Thread(target=_worker, daemon=True).start()
    return jsonify(status="accepted"), 202


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8000)
