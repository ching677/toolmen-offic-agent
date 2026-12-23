from __future__ import annotations

import asyncio
import contextvars
import gc
import queue
import sys
import threading
import time
import traceback
from concurrent.futures import Future
from typing import Any, Callable, TypeVar

if sys.platform == "win32":
    try:
        import pythoncom
        import pywintypes
    except ImportError:
        pythoncom = None  # type: ignore[assignment]
        pywintypes = None  # type: ignore[assignment]
else:
    pythoncom = None  # type: ignore[assignment]
    pywintypes = None  # type: ignore[assignment]

T = TypeVar("T")

RPC_E_CALL_REJECTED = -2147418111
RPC_E_SERVERCALL_RETRYLATER = -2147417846
_TRANSIENT_HRESULTS = {RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER}


def _extract_hresult(exc: Exception) -> int | None:
    if pywintypes is not None and isinstance(exc, pywintypes.com_error) and exc.args:
        hr = exc.args[0]
        if isinstance(hr, int):
            return hr
    return None


# The object's file or program is gone: RPC server unavailable, call failed, disconnected, not connected.
_GONE_HRESULTS = {-2147023174, -2147023170, -2147417848, -2147220995}
_OBJECT_REQUIRED = -2146827864


def _gone(exc: BaseException) -> bool:
    if isinstance(exc, AttributeError):
        # pywin32 reports any failed lookup this way, also when the program has just quit.
        return str(exc).startswith("<unknown>.")
    if pywintypes is None or not isinstance(exc, pywintypes.com_error):
        return False
    info = exc.excepinfo or ()
    return (
        exc.hresult in _GONE_HRESULTS
        or (len(info) > 5 and info[5] == _OBJECT_REQUIRED)
        or (len(info) > 2 and "Object does not exist" in str(info[2]))
    )


class ComWorker:
    def __init__(self) -> None:
        self._queue: queue.Queue[
            tuple[Callable[..., Any], tuple[Any, ...], dict[str, Any], Future[Any]] | None
        ] = queue.Queue()
        self._thread: threading.Thread | None = None
        self._lock = threading.Lock()

    def _ensure_started(self) -> None:
        if pythoncom is None:
            raise RuntimeError(
                "Windows COM is only available on Windows; use driver_mode='officejs' on macOS."
            )
        with self._lock:
            if self._thread is not None and self._thread.is_alive():
                return
            self._thread = threading.Thread(
                target=self._loop,
                name="office-com-sta-worker",
                daemon=True,
            )
            self._thread.start()

    def _loop(self) -> None:
        pythoncom.CoInitialize()
        try:
            while True:
                item = self._queue.get()
                if item is None:
                    break
                fn, args, kwargs, future = item
                if future.set_running_or_notify_cancel():
                    try:
                        result = self._execute_with_retry(fn, args, kwargs)
                    except BaseException as exc:
                        if _gone(exc):
                            lost = RuntimeError(
                                "The file was closed, or the Office app quit, while this was running. Another program may be using "
                                "Office too, such as a script that ends with Quit(). See what is open now, open the file again if "
                                f"needed, and retry. ({exc})"
                            )
                            lost.__cause__, exc = exc, lost
                        # Office objects must be let go on this thread, not wherever the error ends up.
                        link: BaseException | None = exc
                        while link:
                            traceback.clear_frames(link.__traceback__)
                            link = link.__cause__ or link.__context__
                        gc.collect(1)
                        future.set_exception(exc)
                    else:
                        gc.collect(1)
                        future.set_result(result)
                self._queue.task_done()
        finally:
            pythoncom.CoUninitialize()

    @staticmethod
    def _execute_with_retry(
        fn: Callable[..., Any],
        args: tuple[Any, ...],
        kwargs: dict[str, Any],
        max_attempts: int = 4,
    ) -> Any:
        for attempt in range(1, max_attempts + 1):
            try:
                return fn(*args, **kwargs)
            except Exception as exc:
                if pywintypes is not None and isinstance(exc, pywintypes.com_error):
                    hr = _extract_hresult(exc)
                    if hr in _TRANSIENT_HRESULTS and attempt < max_attempts:
                        time.sleep(0.3 * attempt)
                        continue
                raise

    def submit(
        self,
        fn: Callable[..., T],
        *args: Any,
        timeout: float = 120.0,
        **kwargs: Any,
    ) -> T:
        self._ensure_started()
        future: Future[T] = Future()
        self._queue.put((contextvars.copy_context().run, (fn, *args), kwargs, future))
        return future.result(timeout=timeout)

    async def arun(
        self,
        fn: Callable[..., T],
        *args: Any,
        timeout: float = 120.0,
        **kwargs: Any,
    ) -> T:
        self._ensure_started()
        future: Future[T] = Future()
        self._queue.put((contextvars.copy_context().run, (fn, *args), kwargs, future))
        wrapped = asyncio.wrap_future(future)
        return await asyncio.wait_for(wrapped, timeout=timeout)


_worker = ComWorker()


def run_com(
    fn: Callable[..., T],
    *args: Any,
    timeout: float = 120.0,
    **kwargs: Any,
) -> T:
    return _worker.submit(fn, *args, timeout=timeout, **kwargs)


async def arun_com(
    fn: Callable[..., T],
    *args: Any,
    timeout: float = 120.0,
    **kwargs: Any,
) -> T:
    return await _worker.arun(fn, *args, timeout=timeout, **kwargs)
