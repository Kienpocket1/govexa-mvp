"""Chạy kỹ năng nền và ghi tiến độ từng bước vào DB để UI polling."""
import threading

from . import config, db
from .skills import get_skill


class Ctx:
    def __init__(self, run_id, files):
        self.run_id, self.files, self.steps = run_id, files, []

    def step(self, name, fn, detail=None):
        entry = {"name": name, "state": "run", "detail": ""}
        self.steps.append(entry)
        db.set_steps(self.run_id, self.steps)
        try:
            result = fn()
        except Exception:
            entry["state"] = "error"
            db.set_steps(self.run_id, self.steps)
            raise
        entry["state"] = "done"
        entry["detail"] = detail(result) if detail else ""
        db.set_steps(self.run_id, self.steps)
        return result


def _work(run_id, skill):
    try:
        db.set_status(run_id, "running")
        get_skill(skill).run(Ctx(run_id, db.list_files(run_id)))
        db.set_status(run_id, "cho_duyet")
    except Exception as e:
        db.set_status(run_id, "error", f"{type(e).__name__}: {e}")


def start(run_id, skill):
    def guard():
        worker = threading.Thread(target=_work, args=(run_id, skill), daemon=True)
        worker.start()
        worker.join(config.RUN_TIMEOUT)
        if worker.is_alive():
            # ponytail: thread không dừng cưỡng bức được; lên bản nhận tệp thật thì chạy subprocess có kill.
            db.set_status(run_id, "error", f"Quá thời gian {config.RUN_TIMEOUT} giây.")

    threading.Thread(target=guard, daemon=True).start()
