"""Worker lifetime management shared by the application modules."""
import logging
from PySide6.QtCore import QThread
from PySide6.QtWidgets import QApplication
import shiboken6

_active_workers = set()
_hooked_app = None

def retain_worker(worker):
    global _hooked_app
    worker.setParent(None)
    _active_workers.add(worker)
    worker.finished.connect(lambda w=worker: _active_workers.discard(w))
    app = QApplication.instance()
    if app is not None and _hooked_app is not app:
        app.aboutToQuit.connect(finish_workers)
        _hooked_app = app


def finish_workers():
    workers = [w for w in list(_active_workers) if shiboken6.isValid(w)]
    for worker in workers:
        if hasattr(worker, "cancel"):
            try:
                worker.cancel()
            except Exception:
                logging.getLogger(__name__).exception("Worker cancellation failed")
        worker.requestInterruption()
        worker.quit()
    for worker in workers:
        if worker.isRunning() and QThread.currentThread() is not worker:
            # No forced thread termination: wait for bounded I/O to return.
            worker.wait()
    _active_workers.clear()
