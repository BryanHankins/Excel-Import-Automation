import subprocess
import sys
import textwrap
import time

from drugtest_import.workers import DaemonPool


def test_results_errors_and_cancel():
    pool = DaemonPool(1)
    blocker = pool.submit(time.sleep, 0.2)
    queued = pool.submit(lambda: "never")
    assert queued.cancel()
    assert pool.submit(lambda x: x * 2, 21).result(timeout=5) == 42
    failing = pool.submit(lambda: 1 / 0)
    assert isinstance(failing.exception(timeout=5), ZeroDivisionError)
    blocker.result(timeout=5)
    pool.shutdown()


def test_program_exits_while_a_slow_read_is_running():
    script = textwrap.dedent("""
        import time
        from drugtest_import.workers import DaemonPool
        pool = DaemonPool(1)
        pool.submit(time.sleep, 60)
        time.sleep(0.2)
        pool.shutdown()
    """)
    started = time.monotonic()
    subprocess.run([sys.executable, "-c", script], check=True, timeout=30)
    assert time.monotonic() - started < 10  # ThreadPoolExecutor would wait the full 60 s
