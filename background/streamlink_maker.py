import subprocess
import threading
import time

STREAMS = [
    ("https://youtube.com/watch?v=mhJRzQsLZGg", "8080"),
]


def run_stream(url, port):
    cmd = [
        "streamlink",
        "--player-external-http",
        "--player-external-http-port",
        port,
        "--retry-streams",
        "5",
        url,
        "best",
    ]
    while True:
        print(f"Starting ad-free feed for {url} on http://127.0.0.1:{port} ...")
        subprocess.run(cmd)
        print(f"Stream {url} stopped or disconnected. Restarting in 3 seconds...")
        time.sleep(3)


def main():
    ports = [port for _, port in STREAMS]
    if len(ports) != len(set(ports)):
        raise ValueError("Each stream must use a unique HTTP port.")

    workers = [
        threading.Thread(target=run_stream, args=(url, port))
        for url, port in STREAMS
    ]
    for worker in workers:
        worker.start()
    for worker in workers:
        worker.join()


if __name__ == "__main__":
    main()
