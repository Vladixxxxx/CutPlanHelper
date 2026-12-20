"""Thread-safe delivery of worker results to the Tk main thread.

Tkinter may only be touched from the thread that created the window. Worker
threads therefore push plain callables into a queue; a single main-thread
``after`` loop drains it. A failed or closed window never executes callbacks in
the calling worker.
"""
import collections
import logging
import threading


def in_main_thread():
    return threading.current_thread() is threading.main_thread()


class _Dispatcher:
    def __init__(self):
        self.lock = threading.Lock()
        self.queue = collections.deque()
        self.widget = None
        self.closed = False

    def bind(self, widget):
        with self.lock:
            if not self.closed:
                self.widget = widget

    def stop(self):
        with self.lock:
            self.closed = True
            self.widget = None
            self.queue.clear()

    def push(self, func, args):
        with self.lock:
            if self.closed or self.widget is None:
                return False
            self.queue.append((func, args))
        # The existing main-thread timer drains this queue. Even after(0, ...)
        # is a Tcl call and must never be made by a worker.
        if in_main_thread():
            _drain()
        return True


_dispatcher = _Dispatcher()


def ui_call(widget, func, *args):
    """Schedule a UI callback; never runs it in a non-main thread."""
    if not in_main_thread():
        if _dispatcher.push(func, args):
            return True
        logging.warning('ui_call: окно закрыто или очередь интерфейса недоступна')
        return False
    try:
        if widget is not None and not widget.winfo_exists():
            return False
        func(*args)
        return True
    except Exception as error:
        logging.error('ui_call %s: %s', getattr(func, '__name__', func), error)
        return False


def bind_window(widget):
    """Attach the main-thread window without delivering queued worker results.

    Bind before constructing panels that can start workers, then drain only
    after the complete interface is ready. Never touch Tk from a worker.
    """
    if not in_main_thread():
        raise RuntimeError('The UI dispatcher must be bound from the main thread.')
    _dispatcher.bind(widget)


def drain_pending(widget):
    """Deliver queued worker results from the main thread loop."""
    bind_window(widget)
    _drain()


def _drain():
    while True:
        with _dispatcher.lock:
            if _dispatcher.queue:
                func, args = _dispatcher.queue.popleft()
            else:
                return
        try:
            func(*args)
        except Exception as error:
            logging.error('ui_call delivery %s: %s', getattr(func, '__name__', func), error)
