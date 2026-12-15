"""A thread pool that never keeps the program running after the user quits.

concurrent.futures.ThreadPoolExecutor joins its threads at interpreter exit, so closing the
app (or pressing Ctrl+C) while a slow local model is reading a photo left the program
running until that read finished - up to the 15-minute timeout. These threads are daemons:
an unfinished read is simply abandoned when the program exits.
"""
import queue
import threading
from concurrent.futures import Future


class DaemonPool:
    def __init__(self, max_workers: int, name: str = "reader"):
        self._tasks: queue.SimpleQueue = queue.SimpleQueue()
        self._shutdown = False
        self._count = max(1, max_workers)
        for i in range(self._count):
            threading.Thread(target=self._work, name=f"{name}-{i}", daemon=True).start()

    def submit(self, fn, *args, **kwargs) -> Future:
        if self._shutdown:
            raise RuntimeError("pool is shut down")
        future: Future = Future()
        self._tasks.put((future, fn, args, kwargs))
        return future

    def _work(self) -> None:
        while True:
            item = self._tasks.get()
            if item is None:
                return
            future, fn, args, kwargs = item
            if not future.set_running_or_notify_cancel():  # cancelled while queued
                continue
            try:
                future.set_result(fn(*args, **kwargs))
            except BaseException as e:  # reported through the future, like ThreadPoolExecutor
                future.set_exception(e)

    def shutdown(self, cancel_futures: bool = True) -> None:
        """Stop taking work; cancel anything not started. Never waits for running tasks."""
        self._shutdown = True
        if cancel_futures:
            while True:
                try:
                    item = self._tasks.get_nowait()
                except queue.Empty:
                    break
                if item is not None:
                    item[0].cancel()
        for _ in range(self._count):
            self._tasks.put(None)
