import os
import threading


class StopRequested(Exception):
    """The user requested a safe stop before publishing the document."""


class StopController:
    def __init__(self):
        self.event = threading.Event()
        self.lock = threading.Lock()
        self.committed = False

    def request(self):
        with self.lock:
            if self.committed:
                return False
            self.event.set()
            return True

    def check(self):
        if self.event.is_set():
            raise StopRequested("Capture stopped by user.")

    def publish(self, source, destination):
        with self.lock:
            self.check()
            os.replace(source, destination)
            self.committed = True


def check_stop(stop):
    if stop is not None:
        stop.check()
