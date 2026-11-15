import os
import shutil
import signal
import subprocess
import threading


class StreamManager:
    def __init__(self, logger=None):
        self.streams = {}
        self.lock = threading.RLock()
        self.logger = logger

    def log(self, message):
        if self.logger:
            self.logger(message)

    def start_stream(self, url, port):
        url = url.strip()
        port = int(port)

        if not url:
            raise ValueError("A stream URL is required.")

        if not 1 <= port <= 65535:
            raise ValueError("Invalid HTTP port.")

        executable = shutil.which("streamlink")
        if not executable:
            raise RuntimeError(
                "Streamlink executable not found on PATH."
            )

        with self.lock:
            if port in self.streams:
                raise ValueError(
                    f"Port {port} is already managed."
                )

            stop_event = threading.Event()

            self.streams[port] = {
                "url": url,
                "status": "Starting",
                "stop_event": stop_event,
                "process": None
            }

            worker = threading.Thread(
                target=self._worker,
                args=(executable, url, port, stop_event),
                daemon=True
            )
            self.streams[port]["thread"] = worker
            worker.start()

        self.log(f"Starting stream on port {port}")

    def _worker(self, executable, url, port, stop_event):
        cmd = [
            executable,
            "--player-external-http",
            "--player-external-http-port",
            str(port),
            "--retry-streams",
            "5",
            url,
            "best"
        ]

        try:
            while not stop_event.is_set():
                process = None

                try:
                    options = {
                        "stdin": subprocess.DEVNULL,
                        "stdout": subprocess.DEVNULL,
                        "stderr": subprocess.DEVNULL
                    }

                    if os.name == "nt":
                        options["creationflags"] = (
                            subprocess.CREATE_NEW_PROCESS_GROUP
                        )
                    else:
                        options["start_new_session"] = True

                    process = subprocess.Popen(cmd, **options)

                    with self.lock:
                        entry = self.streams.get(port)
                        if entry:
                            entry["process"] = process
                            entry["status"] = (
                                "Stopping"
                                if stop_event.is_set()
                                else "Running"
                            )

                    if stop_event.is_set():
                        self._terminate_process(process)

                    self.log(
                        f"Streamlink process started on port {port}"
                    )

                    process.wait()

                except OSError as exc:
                    self.log(f"Stream {port} error: {exc}")

                finally:
                    with self.lock:
                        entry = self.streams.get(port)
                        if entry:
                            entry["process"] = None

                if stop_event.is_set():
                    break

                with self.lock:
                    entry = self.streams.get(port)
                    if entry:
                        entry["status"] = "Reconnecting"

                self.log(
                    f"Stream {port} disconnected; retrying..."
                )
                stop_event.wait(3)

        finally:
            with self.lock:
                entry = self.streams.get(port)
                if entry and entry["stop_event"] is stop_event:
                    self.streams.pop(port, None)

            self.log(f"Stream {port} stopped")

    @staticmethod
    def _terminate_process(process):
        if process.poll() is not None:
            return

        try:
            if os.name == "nt":
                subprocess.run(
                    [
                        "taskkill", "/PID", str(process.pid),
                        "/T", "/F"
                    ],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    timeout=5
                )
            else:
                os.killpg(process.pid, signal.SIGTERM)

        except (OSError, subprocess.TimeoutExpired):
            try:
                process.kill()
            except OSError:
                pass

    def stop_stream(self, port):
        port = int(port)

        with self.lock:
            entry = self.streams.get(port)
            if not entry:
                return

            entry["stop_event"].set()
            entry["status"] = "Stopping"
            process = entry["process"]

        # Don't block Tkinter while terminating the process.
        if process is not None:
            threading.Thread(
                target=self._terminate_process,
                args=(process,),
                daemon=True
            ).start()

        self.log(f"Stopping stream {port}")

    def stop_all(self):
        with self.lock:
            ports = list(self.streams)

        for port in ports:
            self.stop_stream(port)

    def get_streams(self):
        with self.lock:
            return {
                port: {
                    "url": entry["url"],
                    "status": entry["status"],
                    "local_url": f"http://127.0.0.1:{port}"
                }
                for port, entry in self.streams.items()
            }
