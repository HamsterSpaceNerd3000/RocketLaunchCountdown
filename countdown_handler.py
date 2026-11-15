"""GUI-independent, monotonic launch countdown engine."""
import math
import time
from dataclasses import dataclass
from datetime import datetime, timezone
import socket
import struct

def parse_duration(value):
    parts=str(value).strip().split(':')
    if len(parts)!=3 or any(not p.isdigit() for p in parts):
        raise ValueError('Enter a duration in HH:MM:SS format.')
    h,m,s=map(int,parts)
    if m>=60 or s>=60: raise ValueError('Minutes and seconds must be below 60.')
    return h*3600+m*60+s

def format_duration(seconds):
    seconds=max(0,int(seconds))
    return f'{seconds//3600:02}:{seconds%3600//60:02}:{seconds%60:02}'

def get_network_utc():
    """
    Get UTC time from an NTP server, independently of the PC clock.

    Returns a timezone-aware datetime.
    Raises an error if synchronization fails.
    """
    servers = [
        "time.cloudflare.com",
        "time.google.com",
        "pool.ntp.org"
    ]

    for server in servers:
        try:
            packet = b"\x1b" + 47 * b"\0"

            with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sock:
                sock.settimeout(2.0)

                sock.sendto(packet, (server, 123))
                data, _ = sock.recvfrom(48)

            if len(data) < 48:
                continue

            seconds = struct.unpack("!I", data[40:44])[0]
            fraction = struct.unpack("!I", data[44:48])[0]

            unix_time = (
                seconds - 2208988800
                + fraction / 2**32
            )

            return datetime.fromtimestamp(
                unix_time,
                tz=timezone.utc
            )

        except (OSError, ValueError, OverflowError):
            continue

    raise ConnectionError(
        "Unable to synchronize UTC time with an NTP server."
    )

@dataclass
class Countdown:
    deadline:float|None=None
    running:bool=False
    holding:bool=False
    scrubbed:bool=False
    scrub_label:str='SCRUB'
    hold_started:float|None=None
    auto_hold_armed:bool=False
    auto_hold_at:int=120
    minimum_reset:int=40

    def start(self, duration, auto_hold=False):
        seconds=parse_duration(duration)
        self.deadline=time.monotonic()+seconds
        self.running=True; self.holding=False; self.scrubbed=False
        self.hold_started=None; self.auto_hold_armed=bool(auto_hold)

    def start_utc(self, target, current_utc, auto_hold=False):
        """
        Start a countdown to an absolute UTC timestamp.

        target: YYYY-MM-DD HH:MM:SS
        current_utc: synchronized UTC datetime
        """
        try:
            launch_time = datetime.strptime(
                target.strip(),
                "%Y-%m-%d %H:%M:%S"
            ).replace(tzinfo=timezone.utc)

        except ValueError:
            raise ValueError(
                "Enter UTC time as YYYY-MM-DD HH:MM:SS."
            )

        seconds = (
            launch_time - current_utc
        ).total_seconds()

        if seconds <= 0:
            raise ValueError(
                "The specified UTC launch time has already passed."
            )

        self.deadline = time.monotonic() + seconds

        self.running = True
        self.holding = False
        self.scrubbed = False
        self.hold_started = None
        self.auto_hold_armed = bool(auto_hold)

    def remaining(self,now=None):
        if self.deadline is None: return None
        now=time.monotonic() if now is None else now
        return self.deadline-(self.hold_started if self.holding else now)

    def toggle_hold(self):
        if not self.running or self.scrubbed: return False
        now=time.monotonic()
        if self.holding:
            self.deadline+=now-self.hold_started
            self.hold_started=None; self.holding=False
        else:
            if self.remaining(now)<=0: return False
            if self.remaining(now)<self.minimum_reset:
                self.deadline=now+self.minimum_reset
            self.hold_started=now; self.holding=True
        return True

    def tick(self):
        if not self.running or self.holding or self.scrubbed:
            return False

        if not self.auto_hold_armed:
            return False

        remaining = self.remaining()

        if remaining is None:
            return False

        if 0 < remaining <= self.auto_hold_at:
            if self.toggle_hold():
                self.auto_hold_armed = False
                return True

        return False

    def scrub(self):
        remaining=self.remaining()
        self.scrub_label='RUD' if remaining is not None and remaining<=0 else 'SCRUB'
        self.scrubbed=True; self.running=False; self.holding=False

    def reset(self):
        self.deadline=None; self.running=False; self.holding=False
        self.scrubbed=False; self.hold_started=None; self.auto_hold_armed=False

    def display(self,prefix='T-'):
        if self.scrubbed: return '',self.scrub_label
        if self.holding:
            return 'H+',format_duration(time.monotonic()-self.hold_started)
        if not self.running or self.deadline is None: return prefix,'00:00:00'
        remaining=self.remaining()
        if remaining<=0: return 'T+',format_duration(math.floor(-remaining))
        return prefix,format_duration(math.ceil(remaining))
