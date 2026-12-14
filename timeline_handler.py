"""RocketLaunchCountdown timeline parser and display."""

import customtkinter as ctk
import tkinter as tk
import tkinter.font as tkfont


MAX_VISIBLE_EVENTS = 30


# ============================================================
# SPREADSHEET PARSER
# ============================================================
def parse_timeline(grid):

    def cell(row, col):
        try:
            return str(grid[row - 1][col - 1]).strip()
        except IndexError:
            return ""

    def checked(value):
        return str(value).strip().lower() in (
            "true",
            "1",
            "yes",
            "checked",
            "x"
        )

    mission = cell(3, 4)
    date = cell(4, 4)
    vehicles = cell(5, 4)

    events = []

    for row in range(6, len(grid) + 1):

        name = cell(row, 4)
        timestamp = cell(row, 5)

        hidden = (
            checked(cell(row, 3))
            or cell(row, 3).lower() == "hidden"
        )

        if not name or hidden:
            continue

        failed = checked(cell(row, 7))
        ready = checked(cell(row, 8))
        complete = checked(cell(row, 9))

        if failed:
            status = "failed"

        elif complete:
            status = "complete"

        elif ready:
            status = "ready"

        else:
            status = "pending"

        events.append((
            row,
            name,
            timestamp,
            status
        ))

    # ========================================================
    # AUTOMATIC READY STATUS
    # ========================================================

    for index, event in enumerate(events):

        row, name, timestamp, status = event

        # Never override completed or failed events.
        if status in ("complete", "failed"):
            continue

        # The first event is ready by default.
        if index == 0:
            status = "ready"

        # If the previous event has concluded,
        # automatically mark this event as ready.
        elif events[index - 1][3] in (
            "complete",
            "failed"
        ):
            status = "ready"

        events[index] = (
            row,
            name,
            timestamp,
            status
        )

    return (
        mission,
        date,
        vehicles,
        tuple(events)
    )


# ============================================================
# TIMELINE DISPLAY
# ============================================================

class TimelineDisplay(ctk.CTkToplevel):

    kind = "timeline"

    def __init__(self, app):

        super().__init__(app)

        self.app = app

        self.title("Launch Timeline")

        # Narrow vertical window.
        self.geometry("480x900")
        self.minsize(280, 350)

        self._borderless = True
        self._last_layout = None
        self._previous_data = None

        self._offset = None
        self._drag = None

        self._fonts = []

        self.overrideredirect(True)

        self.attributes("-topmost", False)

        self.app.apply_window_icon(self)

        self.protocol(
            "WM_DELETE_WINDOW",
            self.close
        )

        self.canvas = tk.Canvas(
            self,
            highlightthickness=0,
            borderwidth=0,
            background="#3B3B3B"
        )

        self.canvas.pack(
            fill="both",
            expand=True
        )

        # Window controls.
        self.canvas.bind(
            "<ButtonPress-1>",
            self.start_move
        )

        self.canvas.bind(
            "<B1-Motion>",
            self.do_move
        )

        self.canvas.bind(
            "<Double-Button-1>",
            self.toggle_borderless
        )

        self.canvas.bind(
            "<MouseWheel>",
            self.scroll
        )

        self.canvas.bind(
            "<Button-4>",
            self.scroll
        )

        self.canvas.bind(
            "<Button-5>",
            self.scroll
        )

        self.bind(
            "<Escape>",
            lambda event: self.close()
        )

        self.bind(
            "<Home>",
            self.follow
        )

        self.canvas.bind(
            "<Configure>",
            self.on_resize
        )

        self.after(100, self.refresh)

    # ========================================================
    # WINDOW CONTROLS
    # ========================================================

    def toggle_borderless(self, event=None):

        self._borderless = not self._borderless

        self.overrideredirect(
            self._borderless
        )

        self.canvas.focus_set()

    def start_move(self, event):

        self.canvas.focus_set()

        self._drag = (
            event.x_root - self.winfo_x(),
            event.y_root - self.winfo_y()
        )

    def do_move(self, event):

        if not self._borderless:
            return

        if self._drag is None:
            return

        x = event.x_root - self._drag[0]
        y = event.y_root - self._drag[1]

        self.geometry(
            f"{x:+d}{y:+d}"
        )

    def on_resize(self, event=None):

        self._last_layout = None

        self.refresh()

    # ========================================================
    # TIMELINE POSITION
    # ========================================================

    def count(self):

        return MAX_VISIBLE_EVENTS

    def start_index(self, events):

        maximum = max(
            0,
            len(events) - MAX_VISIBLE_EVENTS
        )

        # Manual scrolling.
        if self._offset is not None:

            return max(
                0,
                min(maximum, self._offset)
            )

        # Find the first unresolved event.
        first_pending = next(
            (
                index
                for index, event in enumerate(events)
                if event[3] not in (
                    "complete",
                    "failed"
                )
            ),
            len(events)
        )

        # Do not scroll until the first 30 events
        # have been completed.
        offset = max(
            0,
            first_pending - MAX_VISIBLE_EVENTS + 1
        )

        return min(
            maximum,
            offset
        )

    def scroll(self, event):

        data = self.app.timeline_data

        if not data:
            return "break"

        events = data[3]

        if len(events) <= MAX_VISIBLE_EVENTS:
            return "break"

        current = self.start_index(events)

        if (
            getattr(event, "num", 0) == 4
            or getattr(event, "delta", 0) > 0
        ):
            direction = -1

        else:
            direction = 1

        maximum = max(
            0,
            len(events) - MAX_VISIBLE_EVENTS
        )

        self._offset = max(
            0,
            min(
                maximum,
                current + direction
            )
        )

        self._last_layout = None

        self.refresh()

        return "break"

    def follow(self, event=None):

        self._offset = None
        self._last_layout = None

        self.refresh()

    # ========================================================
    # FONT HANDLING
    # ========================================================

    def fit_font(
        self,
        texts,
        width,
        height,
        max_size=60,
        weight="bold"
    ):

        family = (
            getattr(self.app, "font_family", None)
            or "Consolas"
        )

        scale = self.app.cfg.get(
            "popout_font_scales", {}
        ).get(
            "timeline", 1.0
        )

        if isinstance(texts, str):
            texts = [texts]

        texts = [
            str(text or " ")
            for text in texts
        ]

        width = max(1, width)
        height = max(1, height)

        low = 4
        high = max_size
        best = 4

        test_font = tkfont.Font(
            root=self,
            family=family,
            size=-4,
            weight=weight
        )

        while low <= high:

            middle = (low + high) // 2

            test_font.configure(
                size=-middle
            )

            text_width = max(
                test_font.measure(text)
                for text in texts
            )

            text_height = test_font.metrics(
                "linespace"
            )

            if (
                text_width <= width
                and text_height <= height
            ):

                best = middle
                low = middle + 1

            else:

                high = middle - 1

        size = max(
            4,
            round(best * scale)
        )

        font = tkfont.Font(
            root=self,
            family=family,
            size=-size,
            weight=weight
        )

        # Retain the font while the canvas uses it.
        self._fonts.append(font)

        return font

    # ========================================================
    # CANVAS DRAWING
    # ========================================================

    def rounded_rectangle(
        self,
        x1,
        y1,
        x2,
        y2,
        radius,
        color
    ):

        radius = max(
            0,
            min(
                radius,
                (x2 - x1) / 2,
                (y2 - y1) / 2
            )
        )

        if radius == 0:

            return self.canvas.create_rectangle(
                x1,
                y1,
                x2,
                y2,
                fill=color,
                outline=""
            )

        points = [
            x1 + radius, y1,
            x2 - radius, y1,

            x2, y1,
            x2, y1 + radius,

            x2, y2 - radius,
            x2, y2,

            x2 - radius, y2,
            x1 + radius, y2,

            x1, y2,
            x1, y2 - radius,

            x1, y1 + radius,
            x1, y1
        ]

        return self.canvas.create_polygon(
            points,
            smooth=True,
            splinesteps=24,
            fill=color,
            outline=""
        )

    # ========================================================
    # THEME AND REFRESH
    # ========================================================

    def apply_theme(self):

        self._last_layout = None

        self.refresh()

    def resize_content(self):

        self._last_layout = None

        self.refresh()

    def refresh(self):

        if not self.winfo_exists():
            return

        data = self.app.timeline_data

        if not data:

            data = (
                "WAITING FOR TIMELINE",
                "",
                "",
                ()
            )

        mission, date, vehicles, events = data

        # Reset manual scrolling when the mission changes.
        if (
            self._previous_data is not None
            and data[:3] != self._previous_data[:3]
        ):

            self._offset = None

        self._previous_data = data

        start = self.start_index(events)

        visible = events[
            start:start + MAX_VISIBLE_EVENTS
        ]

        width = self.canvas.winfo_width()
        height = self.canvas.winfo_height()

        if width <= 1 or height <= 1:
            return

        theme = self.app.cfg["theme"]

        background = theme.get(
            "timeline_bg",
            "#3B3B3B"
        )

        text_color = theme.get(
            "timeline_text",
            "#FFFFFF"
        )

        colors = {
            "complete": theme.get(
                "timeline_complete", "#006600"
            ),

            "ready": theme.get(
                "timeline_ready", "#9C7800"
            ),

            "failed": theme.get(
                "timeline_failed", "#C00000"
            ),

            "pending": theme.get(
                "timeline_pending", "#505050"
            )
        }

        radius = self.app.cfg.get(
            "timeline_corner_radius", 24
        )

        # Redraw only when something actually changes.
        layout = (
            width,
            height,
            mission,
            date,
            vehicles,
            visible,
            background,
            text_color,
            tuple(colors.items()),
            radius,
            getattr(self.app, "font_family", None),
            self.app.cfg.get(
                "popout_font_scales", {}
            ).get("timeline", 1.0)
        )

        if layout == self._last_layout:
            return

        self.canvas.delete("all")

        self._fonts.clear()

        self.canvas.configure(
            background=background
        )

        # ====================================================
        # HEADER
        # ====================================================

        margin = 10

        header_height = min(
            110,
            max(65, height * 0.12)
        )

        mission_font = self.fit_font(
            mission,
            width - margin * 2,
            header_height * 0.36,
            max_size=48
        )

        date_font = self.fit_font(
            date,
            width - margin * 2,
            header_height * 0.23,
            max_size=24
        )

        vehicle_font = self.fit_font(
            vehicles,
            width - margin * 2,
            header_height * 0.23,
            max_size=24
        )

        self.canvas.create_text(
            width / 2,
            header_height * 0.24,
            text=mission,
            fill=text_color,
            font=mission_font
        )

        self.canvas.create_text(
            width / 2,
            header_height * 0.55,
            text=date,
            fill=text_color,
            font=date_font
        )

        self.canvas.create_text(
            width / 2,
            header_height * 0.80,
            text=vehicles,
            fill=text_color,
            font=vehicle_font
        )

        # ====================================================
        # EVENT CARDS
        # ====================================================

        if not visible:

            self._last_layout = layout

            return

        count = len(visible)

        gap = 3 if count > 15 else 6

        available_height = (
            height
            - header_height
            - margin
        )

        row_height = (
            available_height
            - gap * (count - 1)
        ) / count

        row_height = max(
            1,
            row_height
        )

        # Avoid enormous cards for short timelines.
        row_height = min(
            65,
            row_height
        )

        card_width = width - margin * 2

        # 65% for the event name, 35% for the time.
        name_width = card_width * 0.65 - 16
        time_width = card_width * 0.35 - 12

        name_font = self.fit_font(
            [event[1] for event in visible],
            name_width,
            row_height * 0.80,
            max_size=28
        )

        time_font = self.fit_font(
            [event[2] for event in visible],
            time_width,
            row_height * 0.80,
            max_size=28
        )

        for index, event in enumerate(visible):

            _, name, timestamp, status = event

            x1 = margin
            x2 = width - margin

            y1 = (
                header_height
                + index * (row_height + gap)
            )

            y2 = y1 + row_height

            card_radius = min(
                radius,
                row_height / 2
            )

            self.rounded_rectangle(
                x1,
                y1,
                x2,
                y2,
                card_radius,
                colors.get(
                    status,
                    colors["pending"]
                )
            )

            center_y = (
                y1 + y2
            ) / 2

            # Event name, aligned left.
            self.canvas.create_text(
                x1 + 10,
                center_y,
                text=name,
                fill=text_color,
                font=name_font,
                anchor="w"
            )

            # Timestamp, aligned right.
            self.canvas.create_text(
                x2 - 10,
                center_y,
                text=timestamp,
                fill=text_color,
                font=time_font,
                anchor="e"
            )

        self._last_layout = layout

    # ========================================================
    # CLOSE WINDOW
    # ========================================================

    def close(self):

        self.app.displays.pop(
            self.kind,
            None
        )

        self.destroy()