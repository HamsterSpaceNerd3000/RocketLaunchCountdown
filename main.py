from pathlib import Path
import queue
import re
import threading
from copy import deepcopy
from datetime import datetime
import tkinter as tk
from tkinter import messagebox, colorchooser, filedialog
import customtkinter as ctk

import time

import tkinter.font as tkfont

import settings as config_store
from countdown_handler import Countdown, parse_duration, get_network_utc
from spreadsheet_handler import load_sheet_data
from font_manager import load_google_font, parse_font_url
from export_import_handler import export_rlc, import_rlc, RLCError
from stream_handler import StreamManager
from timeline_handler import TimelineDisplay

ctk.set_appearance_mode('dark')
ctk.set_default_color_theme('blue')
VERSION='1.1.0'
KEYS=('WEATHER','RANGE','VEHICLE')
LABELS=('NO-GO','GO','N/A')
COLORS=('#ef4444','#22c55e','#9ca3af')


def color_hex(value,fallback):
    try:
        vals=list(value)[:3]
        if max(vals)<=1: vals=[round(float(v)*255) for v in vals]
        return '#'+''.join(f'{max(0,min(255,int(v))):02x}' for v in vals)
    except (ValueError,TypeError,IndexError): return fallback

class Display(ctk.CTkToplevel):
    """Resizable, themed OBS display window."""

    def __init__(self, app, kind):
        super().__init__(app)

        app.apply_window_icon(self)

        self.app = app
        self.kind = kind

        self._last_layout = None

        titles = {
            "countdown": "Countdown Clock",
            "status": "Status Display",
            "concerns": "Major Concerns"
        }

        sizes = {
            "countdown": "900x260",
            "status": "900x260",
            "concerns": "900x320"
        }

        self.title(titles[kind])
        self.geometry(sizes[kind])
        self.minsize(300, 120)

        self.bind("<Escape>", lambda event: self.close())

        # Remove the Windows title bar and borders
        self.overrideredirect(True)

        self.protocol("WM_DELETE_WINDOW", self.close)
        self.attributes("-topmost", False)

        self.bind("<Double-Button-1>", self.toggle_borderless)
        
        self._build()

        # Drag the borderless window with the left mouse button
        self.bind("<ButtonPress-1>", self.start_move)
        self.bind("<B1-Motion>", self.do_move)

        self.bind("<Configure>", self._on_resize)

        self.apply_theme()
        self.refresh()

        self.after(100, self.resize_content)

    def _build(self):
        if self.kind == "countdown":

            self.container = ctk.CTkFrame(
                self,
                corner_radius=0
            )
            self.container.pack(
                fill="both",
                expand=True
            )

            self.container.grid_columnconfigure(0, weight=1)
            self.container.grid_rowconfigure(0, weight=1)
            self.container.grid_rowconfigure(1, weight=4)

            self.mission = ctk.CTkLabel(
                self.container,
                text="",
                font=("Consolas", 28, "bold"),
                anchor="center"
            )
            self.mission.grid(
                row=0,
                column=0,
                sticky="nsew"
            )

            self.clock = ctk.CTkLabel(
                self.container,
                text="T- 00:00:00",
                font=("Consolas", 80, "bold"),
                anchor="center"
            )
            self.clock.grid(
                row=1,
                column=0,
                sticky="nsew"
            )

        elif self.kind == "status":

            self.container = ctk.CTkFrame(
                self,
                corner_radius=0
            )
            self.container.pack(
                fill="both",
                expand=True
            )

            self.labels = {}
            self.status_titles = {}
            self.cards = {}

            for i, key in enumerate(KEYS):
                self.container.grid_columnconfigure(
                    i,
                    weight=1,
                    uniform="status"
                )

                card = ctk.CTkFrame(
                    self.container,
                    corner_radius=0
                )
                card.grid(
                    row=0,
                    column=i,
                    sticky="nsew",
                    padx=3,
                    pady=3
                )

                self.cards[key] = card

                card.grid_columnconfigure(0, weight=1)
                card.grid_rowconfigure(0, weight=1)
                card.grid_rowconfigure(1, weight=2)

                title = ctk.CTkLabel(
                    card,
                    text=key,
                    font=("Arial", 24, "bold"),
                    anchor="center"
                )
                title.grid(
                    row=0,
                    column=0,
                    sticky="nsew"
                )

                value = ctk.CTkLabel(
                    card,
                    text="N/A",
                    font=("Consolas", 38, "bold"),
                    anchor="center"
                )
                value.grid(
                    row=1,
                    column=0,
                    sticky="nsew"
                )

                self.status_titles[key] = title
                self.labels[key] = value

            self.container.grid_rowconfigure(0, weight=1)

        else:
            self.container = ctk.CTkFrame(
                self,
                corner_radius=0
            )
            self.container.pack(
                fill="both",
                expand=True
            )

            self.container.grid_columnconfigure(0, weight=1)
            self.container.grid_rowconfigure(0, weight=1)

            self.concerns = ctk.CTkLabel(
                self.container,
                text="",
                font=("Consolas", 36, "bold"),
                justify="center",
                anchor="center",
                wraplength=800
            )
            self.concerns.grid(
                row=0,
                column=0,
                sticky="nsew",
                padx=12,
                pady=8
            )

        if getattr(self.app, "font_family", None):
            self.app.apply_global_font()

    def _on_resize(self, event):
        if event.widget is self:
            self.resize_content()

    def start_move(self, event):
        self._drag_x = event.x_root - self.winfo_x()
        self._drag_y = event.y_root - self.winfo_y()


    def do_move(self, event):
        x = event.x_root - self._drag_x
        y = event.y_root - self._drag_y

        self.geometry(f"+{x}+{y}")

    def toggle_borderless(self, event=None):
        self._borderless = not getattr(self, "_borderless", True)

        self.overrideredirect(self._borderless)

    def _fit_font(self, text, width, height,
                  max_size=250, min_size=8,
                  family="Consolas", weight="bold"):

        family = self.app.font_family or family

        text = str(text or " ")
        lines = text.splitlines() or [" "]

        width = max(20, int(width))
        height = max(20, int(height))

        # Binary search for the largest font that fits.
        low = min_size
        high = max_size
        best = min_size

        while low <= high:
            mid = (low + high) // 2

            font = tkfont.Font(
                family=family,
                size=mid,
                weight=weight
            )

            text_width = max(
                font.measure(line or " ")
                for line in lines
            )

            text_height = (
                font.metrics("linespace") * len(lines)
            )

            if text_width <= width and text_height <= height:
                best = mid
                low = mid + 1
            else:
                high = mid - 1

        # Get the font scale for this specific popout.
        font_scales = self.app.cfg.get(
            "popout_font_scales", {}
        )

        scale = float(
            font_scales.get(self.kind, 1.0)
        )

        scaled_size = max(
            min_size,
            round(best * scale)
        )

        return (family, scaled_size, weight)

    def resize_content(self):
        width = max(self.winfo_width(), 300)
        height = max(self.winfo_height(), 120)

        layout = (
            width,
            height,
            self.kind,
            self.app.cfg["show_mission"],
            self.app.cfg["mission_name"],
            self.app.clock_text if self.kind == "countdown" else "",
            tuple(
                self.labels[k].cget("text") for k in KEYS
            ) if self.kind == "status" else (),
            self.concerns.cget("text") if self.kind == "concerns" else ""
        )

        if layout == self._last_layout:
            return

        self._last_layout = layout

        if self.kind == "countdown":
            show_mission = self.app.cfg["show_mission"]

            mission_height = int(height * 0.22) if show_mission else 0
            clock_height = height - mission_height

            self.container.grid_rowconfigure(
                0,
                weight=1 if show_mission else 0,
                minsize=mission_height
            )
            self.container.grid_rowconfigure(
                1,
                weight=4 if show_mission else 1
            )

            if show_mission:
                self.mission.grid()
                self.mission.configure(
                    font=self._fit_font(
                        self.mission.cget("text"),
                        width * 0.94,
                        mission_height * 0.85,
                        max_size=90
                    )
                )
            else:
                self.mission.grid_remove()

            self.clock.configure(
                font=self._fit_font(
                    self.clock.cget("text"),
                    width * 0.96,
                    clock_height * 0.88,
                    max_size=350
                )
            )

        elif self.kind == "status":
            card_width = (width - 18) / 3

            for key in KEYS:
                self.status_titles[key].configure(
                    font=self._fit_font(
                        key,
                        card_width * 0.9,
                        height * 0.25,
                        max_size=90,
                        family="Arial"
                    )
                )

                self.labels[key].configure(
                    font=self._fit_font(
                        self.labels[key].cget("text"),
                        card_width * 0.92,
                        height * 0.55,
                        max_size=180
                    )
                )

        else:
            text = self.concerns.cget("text")

            # Preserve existing lines when fitting text.
            # This prevents long concern lists from overflowing.
            self.concerns.configure(
                wraplength=width * 0.92,
                font=self._fit_font(
                    text,
                    width * 0.88,
                    height * 0.85,
                    max_size=150
                )
            )

    def apply_theme(self):
        t = self.app.cfg["theme"]

        self.configure(fg_color=t["popout_bg"])

        self.container.configure(
            fg_color=t["popout_bg"]
        )

        if self.kind == "countdown":
            self.mission.configure(
                text_color=t["secondary_text"]
            )

            self.clock.configure(
                text_color=(
                    t["scrub"]
                    if self.app.timer.scrubbed
                    else t["hold"]
                    if self.app.timer.holding
                    else t["primary_text"]
                )
            )

        elif self.kind == "status":
            for key in KEYS:
                self.cards[key].configure(
                    fg_color=t["secondary_bg"]
                )

                self.status_titles[key].configure(
                    text_color=t["secondary_text"]
                )

                _, color = self.app.status_display(key)
                self.labels[key].configure(
                    text_color=color
                )

        else:
            self.concerns.configure(
                text_color=t["primary_text"]
            )

    def refresh(self):
        app = self.app

        if self.kind == "countdown":
            self.mission.configure(
                text=(
                    app.cfg["mission_name"]
                    if app.cfg["show_mission"]
                    else ""
                )
            )

            self.clock.configure(
                text=app.clock_text
            )

        elif self.kind == "status":
            for key in KEYS:
                label, color = app.status_display(key)

                self.labels[key].configure(
                    text=label,
                    text_color=color
                )

        else:
            self.concerns.configure(
                text=app.concerns_text
            )

        self.apply_theme()
        self.resize_content()

    def close(self):
        self.app.displays.pop(self.kind, None)
        self.destroy()

class App(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.apply_window_icon(self)

        self.cfg=config_store.load()
        self.timer=Countdown()
        self.displays={}
        self.timeline_data = None
        self.statuses={k:2 for k in KEYS}
        self.status_values={k:'N/A' for k in KEYS}
        self.concerns_text=str(self.cfg['manual_concerns'])
        self.clock_text='T- 00:00:00'
        self.messages=queue.Queue()
        self.sync_busy=False
        self.sync_interval_ms=3000
        self.last_render=None
        self.logs=[]
        self.title(f'RocketLaunchCountdown v{VERSION}')
        self.geometry('1060x780');self.minsize(790,660)
        self.configure(fg_color='#0b1020')
        self.protocol('WM_DELETE_WINDOW',self.close)

        self.stream_manager = StreamManager(
            logger=lambda message: self.messages.put(
                {"stream_log": message}
            )
        )

        self._build()
        self.apply_timing()
        self.apply_theme()
        self.apply_touch_mode()

        self.font_family = None
        try:
            self.set_global_font(self.cfg.get("font_url", ""))
        except Exception as e:
            self.font_family = None
            self.log(f"Failed to load global font: {e}")

        self.after(100,self.tick)
        self.after(100,self.poll_messages)
        self.after(1000,self.sync_loop)
        self.log('System ready.')


    def apply_window_icon(self, window):
        """Apply the RLC logo to a window."""

        icon_path = (
            Path(__file__).resolve().parent
            / "database"
            / "RLCLogo.ico"
        )

        if not icon_path.exists():
            return

        def set_icon():
            try:
                if window.winfo_exists():
                    window.iconbitmap(str(icon_path))
            except tk.TclError:
                pass

        # Delay slightly so Windows has time to create the window.
        window.after(200, set_icon)


    def _build(self):
        header=ctk.CTkFrame(self,fg_color='transparent')
        header.pack(fill='x',padx=22,pady=(18,10))
        ctk.CTkLabel(header,text='ROCKET LAUNCH COUNTDOWN',font=('Arial',23,'bold')).pack(side='left')
        ctk.CTkButton(header,text='Settings',width=110,command=self.open_settings).pack(side='right',padx=(8,0))
        ctk.CTkButton(
            header,
            text="Streams",
            width=110,
            command=self.open_stream_manager
        ).pack(
            side="right",
            padx=(8, 0)
        )
        ctk.CTkButton(header,text='Spreadsheet',width=110,command=self.open_sheet_settings).pack(side='right')
        main=ctk.CTkScrollableFrame(self,fg_color='transparent')
        main.pack(fill='both',expand=True,padx=20,pady=(0,15))
        top=ctk.CTkFrame(main,corner_radius=14,fg_color='#151c2a');top.pack(fill='x',pady=6)
        self.mission_var=tk.StringVar(value=self.cfg['mission_name'])
        self.mission_var.trace_add('write',lambda *_:self.update_mission())
        line=ctk.CTkFrame(top,fg_color='transparent');line.pack(fill='x',padx=18,pady=(14,0))
        ctk.CTkLabel(line,text='Mission',width=70,anchor='w').pack(side='left')
        ctk.CTkEntry(line,textvariable=self.mission_var).pack(side='left',fill='x',expand=True,padx=6)
        self.show_mission=tk.BooleanVar(value=self.cfg['show_mission'])
        ctk.CTkCheckBox(line,text='Show name',variable=self.show_mission,command=self.update_mission).pack(side='left',padx=10)
        ctk.CTkButton(line,text='T- / L-',width=78,command=self.toggle_prefix).pack(side='right')
        self.mission_label=ctk.CTkLabel(top,text='',font=('Arial',22,'bold'))
        self.mission_label.pack(pady=(16,0))
        self.clock_label=ctk.CTkLabel(top,text=self.clock_text,font=('Consolas',58,'bold'))
        self.clock_label.pack(pady=(0,10))
        self.state_label=ctk.CTkLabel(top,text='READY',text_color='#9ca3af',font=('Arial',15,'bold'))
        self.state_label.pack(pady=(0,14))
        self.update_mission()

        controls=ctk.CTkFrame(main,fg_color='#151c2a');controls.pack(fill='x',pady=6)
        ctk.CTkLabel(controls,text='COUNTDOWN CONTROLS',font=('Arial',17,'bold')).pack(anchor='w',padx=18,pady=(13,6))
        self.countdown_mode = tk.StringVar(value="duration")

        self.mode_selector = ctk.CTkSegmentedButton(
            controls,
            values=["Duration", "UTC Launch Time"],
            command=self.change_countdown_mode
        )

        self.mode_selector.set("Duration")
        self.mode_selector.pack(
            fill="x",
            padx=18,
            pady=(0, 10)
        )

        self.target = ctk.CTkEntry(
            controls,
            placeholder_text="HH:MM:SS",
            height=38
        )

        self.target.pack(
            fill="x",
            padx=18,
            pady=(0, 10)
        )
        buttons=ctk.CTkFrame(controls,fg_color='transparent');buttons.pack(fill='x',padx=13,pady=(0,14))
        t = self.cfg["theme"]

        button_configs = (
            ("START", self.start, "go"),
            ("HOLD / RESUME", self.hold, "hold"),
            ("SCRUB / RUD", self.scrub, "scrub"),
            ("RESET", self.reset, "secondary_accent"),
        )

        self.control_buttons = {}

        for i, (label, command, color_key) in enumerate(button_configs):
            button = ctk.CTkButton(
                buttons,
                text=label,
                command=command,
                fg_color=t[color_key],
                hover_color=t["secondary_accent"],
                text_color=t["primary_text"],
                height=42
            )

            button.grid(
                row=0,
                column=i,
                padx=5,
                sticky="ew"
            )

            self.control_buttons[color_key] = button
            buttons.grid_columnconfigure(i, weight=1)

        timing=ctk.CTkFrame(main,fg_color='#151c2a');timing.pack(fill='x',pady=6)
        ctk.CTkLabel(timing,text='AUTO-HOLD',font=('Arial',17,'bold')).pack(anchor='w',padx=18,pady=(12,6))
        timing_row=ctk.CTkFrame(timing,fg_color='transparent');timing_row.pack(fill='x',padx=18,pady=(0,12))
        self.auto_hold=tk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            timing_row,
            text="Enabled",
            variable=self.auto_hold,
            command=self.update_auto_hold
        ).pack(side="left", padx=(0, 16))
        ctk.CTkLabel(timing_row,text='Hold at').pack(side='left')
        self.hold_at=ctk.CTkEntry(timing_row,width=105);self.hold_at.insert(0,self.cfg['auto_hold_time']);self.hold_at.pack(side='left',padx=8)
        ctk.CTkLabel(timing_row,text='Minimum reset').pack(side='left',padx=(10,0))
        self.min_reset=ctk.CTkEntry(timing_row,width=105);self.min_reset.insert(0,self.cfg['min_hold_reset']);self.min_reset.pack(side='left',padx=8)
        ctk.CTkButton(timing_row,text='Apply',width=65,command=self.apply_timing).pack(side='right')

        status=ctk.CTkFrame(main,fg_color='#151c2a');status.pack(fill='x',pady=6)
        ctk.CTkLabel(status,text='MANUAL STATUS  ·  click to cycle',font=('Arial',17,'bold')).pack(anchor='w',padx=18,pady=(12,6))
        sr=ctk.CTkFrame(status,fg_color='transparent');sr.pack(fill='x',padx=12,pady=(0,12))
        self.status_buttons={}
        for i,key in enumerate(KEYS):
            btn=ctk.CTkButton(sr,text='',height=55,command=lambda k=key:self.cycle_status(k))
            btn.grid(row=0,column=i,padx=6,sticky='ew');sr.grid_columnconfigure(i,weight=1)
            self.status_buttons[key]=btn
        self.render_status()

        concerns=ctk.CTkFrame(main,fg_color='#151c2a');concerns.pack(fill='x',pady=6)
        ctk.CTkLabel(concerns,text='MAJOR CONCERNS',font=('Arial',17,'bold')).pack(anchor='w',padx=18,pady=(12,6))
        self.concerns_box=ctk.CTkTextbox(concerns,height=75)
        self.concerns_box.pack(fill='x',padx=18,pady=(0,8))
        self.set_concerns(self.concerns_text)
        ctk.CTkButton(concerns,text='Apply concerns',command=self.apply_concerns,width=140).pack(anchor='e',padx=18,pady=(0,12))

        pops=ctk.CTkFrame(main,fg_color='#151c2a');pops.pack(fill='x',pady=6)
        ctk.CTkLabel(pops,text='OBS / DISPLAY WINDOWS',font=('Arial',17,'bold')).pack(anchor='w',padx=18,pady=(12,6))
        pr=ctk.CTkFrame(pops,fg_color='transparent');pr.pack(fill='x',padx=12,pady=(0,12))
        for i,(label,kind) in enumerate((('Countdown','countdown'),('Status','status'),('Concerns','concerns'),('Timeline','timeline'))):
            ctk.CTkButton(pr,text=f'Open {label}',command=lambda k=kind:self.open_display(k)).grid(row=0,column=i,padx=6,sticky='ew')
            pr.grid_columnconfigure(i,weight=1)

        self.console=ctk.CTkTextbox(main,height=100,state='disabled')
        self.console.pack(fill='x',pady=8)

    def log(self,text):
        self.logs.append(f'[{datetime.now():%H:%M:%S}] {text}')
        self.logs=self.logs[-50:]
        self.console.configure(state='normal')
        self.console.delete('1.0','end');self.console.insert('1.0','\n'.join(self.logs))
        self.console.see('end');self.console.configure(state='disabled')


    def export_settings(self):
        """Export current settings to an RLC file."""

        path = filedialog.asksaveasfilename(
            parent=self,
            title="Export RLC Settings",
            defaultextension=".rlc",
            filetypes=[
                ("RocketLaunchCountdown Settings", "*.rlc")
            ],
            initialfile="RocketLaunchCountdown_Settings.rlc"
        )

        if not path:
            return

        try:
            saved_path = export_rlc(
                path,
                self.cfg
            )

            self.log(
                f"Settings exported: {saved_path}"
            )

            messagebox.showinfo(
                "Export Successful",
                "Settings exported successfully!",
                parent=self
            )

        except RLCError as exc:
            messagebox.showerror(
                "Export Failed",
                str(exc),
                parent=self
            )


    def import_settings(self):
        """Import settings from an RLC file."""

        path = filedialog.askopenfilename(
            parent=self,
            title="Import RLC Settings",
            filetypes=[
                ("RocketLaunchCountdown Settings", "*.rlc")
            ]
        )

        if not path:
            return

        try:
            imported_cfg = import_rlc(path)

        except RLCError as exc:
            messagebox.showerror(
                "Import Failed",
                str(exc),
                parent=self
            )
            return

        confirmed = messagebox.askyesno(
            "Import Settings",
            "Import these settings?\n\n"
            "Your existing configuration will be replaced.\n"
            "Restart RocketLaunchCountdown to apply all changes.",
            parent=self
        )

        if not confirmed:
            return

        try:
            config_store.save(imported_cfg)
        except OSError as exc:
            messagebox.showerror(
                "Import Failed",
                f"Unable to save imported settings:\n{exc}",
                parent=self
            )
            return

        self.cfg = imported_cfg

        self.log(
            f"Settings imported: {path}"
        )

        messagebox.showinfo(
            "Import Successful",
            "Settings imported successfully!\n\n"
            "Restart RocketLaunchCountdown to apply all changes.",
            parent=self
        )



    def apply_touch_mode(self):
        """Resize all application buttons for touch screen use."""

        enabled = self.cfg.get("touch_screen", False)

        def update_widgets(widget):
            for child in widget.winfo_children():

                if isinstance(child, ctk.CTkButton):

                    # Remember the button's original dimensions.
                    if not hasattr(child, "_touch_original"):
                        current_font = child.cget("font")

                        if isinstance(current_font, ctk.CTkFont):
                            font_info = (
                                current_font.cget("family"),
                                current_font.cget("size"),
                                current_font.cget("weight")
                            )
                        elif isinstance(current_font, (tuple, list)):
                            font_info = tuple(current_font)
                        else:
                            font_info = ("Arial", 13, "normal")

                        child._touch_original = {
                            "height": child.cget("height"),
                            "width": child.cget("width"),
                            "font": font_info
                        }

                    original = child._touch_original

                    if enabled:
                        new_height = max(
                            55,
                            round(original["height"] * 1.4)
                        )

                        new_width = round(
                            original["width"] * 1.2
                        )

                        font = original["font"]
                        new_font = (
                            font[0],
                            round(font[1] * 1.2),
                            font[2] if len(font) > 2 else "normal"
                        )

                    else:
                        new_height = original["height"]
                        new_width = original["width"]
                        new_font = original["font"]

                    child.configure(
                        height=new_height,
                        width=new_width,
                        font=new_font
                    )

                update_widgets(child)

        # Main application
        update_widgets(self)

        # Other open windows
        for child in self.winfo_children():
            if isinstance(child, ctk.CTkToplevel):
                update_widgets(child)


    def update_mission(self):
        self.cfg['mission_name']=self.mission_var.get()
        self.cfg['show_mission']=self.show_mission.get()
        self.mission_label.configure(text=self.cfg['mission_name'] if self.cfg['show_mission'] else '')
        self.refresh_displays()

    def toggle_prefix(self):
        self.cfg['prefix']='L-' if self.cfg['prefix']=='T-' else 'T-'
        self.render_clock()

    def apply_timing(self):
        try:
            self.timer.auto_hold_at=parse_duration(self.hold_at.get())
            self.timer.minimum_reset=parse_duration(self.min_reset.get())
        except ValueError as exc:
            messagebox.showerror('Invalid time',str(exc),parent=self);return False
        self.cfg['auto_hold_time']=self.hold_at.get()
        self.cfg['min_hold_reset']=self.min_reset.get()
        return True

    def finish_utc_start(
        self,
        target,
        current_utc,
        sync_monotonic,
        auto_hold
    ):
        try:
            # Advance the synchronized UTC timestamp by the
            # elapsed monotonic time since synchronization.
            elapsed = time.monotonic() - sync_monotonic

            from datetime import timedelta

            adjusted_utc = current_utc + timedelta(
                seconds=elapsed
            )

            self.timer.start_utc(
                target,
                adjusted_utc,
                auto_hold
            )

            self.log(
                f"UTC countdown started: {target} UTC"
            )

            self.render_clock()

        except ValueError as exc:
            messagebox.showerror(
                "Invalid UTC launch time",
                str(exc),
                parent=self
            )

    def start(self):
        if not self.apply_timing():
            return

        mode = self.countdown_mode.get()
        target = self.target.get().strip()
        auto_hold = self.auto_hold.get()

        if mode == "duration":
            try:
                self.timer.start(target, auto_hold)

            except ValueError as exc:
                messagebox.showerror(
                    "Invalid countdown",
                    str(exc),
                    parent=self
                )
                return

            self.log("Duration countdown started")
            self.render_clock()

        else:
            # Run network synchronization in a background thread.
            # Tkinter must not be blocked by network requests.
            self.log("Synchronizing UTC time...")

            def sync_worker():
                try:
                    # Capture monotonic time around the request.
                    before = time.monotonic()
                    current_utc = get_network_utc()
                    after = time.monotonic()

                    # Approximate the network timestamp as corresponding
                    # to the midpoint of the synchronization request.
                    midpoint = (before + after) / 2

                    self.after(
                        0,
                        lambda: self.finish_utc_start(
                            target,
                            current_utc,
                            midpoint,
                            auto_hold
                        )
                    )

                except Exception as exc:
                    error = str(exc)

                    self.after(
                        0,
                        lambda: messagebox.showerror(
                            "UTC Synchronization Failed",
                            error,
                            parent=self
                        )
                    )

            threading.Thread(
                target=sync_worker,
                daemon=True
            ).start()

    def change_countdown_mode(self, value):
        if value == "UTC Launch Time":
            self.countdown_mode.set("utc")
            placeholder = "YYYY-MM-DD HH:MM:SS (UTC)"
        else:
            self.countdown_mode.set("duration")
            placeholder = "HH:MM:SS"

        # Clear any existing input first
        self.target.delete(0, tk.END)

        # Update the placeholder
        self.target.configure(
            placeholder_text=placeholder
        )

        # Remove focus so the placeholder becomes visible
        self.focus_set()

    def hold(self):
        if self.timer.toggle_hold(): self.log('Hold engaged' if self.timer.holding else 'Countdown resumed')
        self.render_clock()

    def scrub(self):
        self.timer.scrub();self.log(f'{self.timer.scrub_label} triggered');self.render_clock()

    def reset(self):
        self.timer.reset();self.target.delete(0,'end');self.log('System reset');self.render_clock()

    def update_auto_hold(self):
        if not self.apply_timing():
            return

        if self.timer.running and not self.timer.holding:
            self.timer.auto_hold_armed = self.auto_hold.get()

        if self.auto_hold.get():
            self.log("Automatic hold enabled")
        else:
            self.timer.auto_hold_armed = False
            self.log("Automatic hold disabled")
    
    def render_clock(self):
        # Keep auto-hold synchronized with the checkbox.
        # Disabling it disarms the pending automatic hold.
        if self.timer.running and not self.timer.holding:
            if not self.auto_hold.get():
                self.timer.auto_hold_armed = False

        # Process countdown logic
        auto_hold_triggered = self.timer.tick()

        if auto_hold_triggered:
            seconds = int(self.timer.auto_hold_at)

            hours, remainder = divmod(seconds, 3600)
            minutes, seconds = divmod(remainder, 60)

            self.log(
                f"Automatic hold triggered at "
                f"T-{hours:02}:{minutes:02}:{seconds:02}"
            )

        # Get countdown display
        prefix, value = self.timer.display(self.cfg["prefix"])
        text = f"{prefix} {value}".strip()

        # Determine current state
        if self.timer.scrubbed:
            state = "SCRUBBED"
        elif self.timer.holding:
            state = "HOLD"
        elif self.timer.running:
            state = "RUNNING"
        else:
            state = "READY"

        # Only update GUI when something changes
        if (text, state) != self.last_render:
            self.clock_text = text

            t = self.cfg["theme"]

            self.clock_label.configure(
                text=text,
                text_color=(
                    t["scrub"] if self.timer.scrubbed
                    else t["hold"] if self.timer.holding
                    else t["primary_text"]
                )
            )

            self.state_label.configure(
                text=state,
                text_color=(
                    t["scrub"] if state == "SCRUBBED"
                    else t["hold"] if state == "HOLD"
                    else t["go"] if state == "RUNNING"
                    else t["secondary_text"]
                )
            )

            self.last_render = (text, state)
            self.refresh_displays()

    def tick(self):
        self.render_clock()
        self.after(100,self.tick)


        
    def open_stream_manager(self):
        """Manage Streamlink feeds and their OBS HTTP endpoints."""

        existing = getattr(self, "stream_window", None)
        if existing and existing.winfo_exists():
            existing.lift()
            existing.focus_force()
            return

        win = ctk.CTkToplevel(self)
        self.stream_window = win
        self.apply_window_icon(win)
        win.title("Stream Manager")
        win.geometry("700x600")
        win.minsize(540, 400)
        win.transient(self)

        container = ctk.CTkScrollableFrame(win)
        container.pack(
            fill="both", expand=True, padx=15, pady=15
        )

        ctk.CTkLabel(
            container,
            text="STREAM MANAGER",
            font=("Arial", 22, "bold")
        ).pack(pady=(5, 15))

        rows = []

        def read_config():
            updated = []
            used_ports = set()

            for row in rows:
                name = row["name"].get().strip()
                url = row["url"].get().strip()

                try:
                    port = int(row["port"].get().strip())
                except ValueError:
                    raise ValueError(
                        f"Invalid port for {name or 'unnamed stream'}."
                    )

                if not name or not url:
                    raise ValueError(
                        "Every stream needs a name and URL."
                    )

                if not 1 <= port <= 65535:
                    raise ValueError(
                        "Ports must be between 1 and 65535."
                    )

                if port in used_ports:
                    raise ValueError(
                        f"Port {port} is configured more than once."
                    )

                used_ports.add(port)
                updated.append({
                    "name": name,
                    "url": url,
                    "port": port
                })

            return updated

        def save_streams():
            try:
                updated = read_config()

                # Save configuration without modifying running feeds.
                self.cfg["streams"] = updated
                config_store.save(self.cfg)
                self.log("Stream configuration saved")
                return True

            except (ValueError, OSError) as exc:
                messagebox.showerror(
                    "Stream Configuration Error",
                    str(exc),
                    parent=win
                )
                return False

        def add_stream_row(stream=None):
            stream = stream or {
                "name": "",
                "url": "",
                "port": 8080
            }

            frame = ctk.CTkFrame(container)
            frame.pack(fill="x", padx=5, pady=8)

            header = ctk.CTkFrame(
                frame, fg_color="transparent"
            )
            header.pack(
                fill="x", padx=12, pady=(12, 5)
            )

            indicator = ctk.CTkLabel(
                header,
                text="● STOPPED",
                text_color="#94A3B8",
                font=("Arial", 13, "bold")
            )
            indicator.pack(side="right")

            ctk.CTkLabel(
                header,
                text="STREAM CONFIGURATION",
                font=("Arial", 13, "bold")
            ).pack(side="left")

            name_entry = ctk.CTkEntry(
                frame, placeholder_text="Stream Name"
            )
            name_entry.insert(0, stream.get("name", ""))
            name_entry.pack(
                fill="x", padx=12, pady=4
            )

            url_entry = ctk.CTkEntry(
                frame, placeholder_text="YouTube Stream URL"
            )
            url_entry.insert(0, stream.get("url", ""))
            url_entry.pack(
                fill="x", padx=12, pady=4
            )

            port_entry = ctk.CTkEntry(
                frame, placeholder_text="HTTP Port"
            )
            port_entry.insert(
                0, str(stream.get("port", 8080))
            )
            port_entry.pack(
                fill="x", padx=12, pady=4
            )

            endpoint = ctk.CTkLabel(
                frame,
                text="",
                text_color="#94A3B8",
                anchor="w"
            )
            endpoint.pack(
                fill="x", padx=12, pady=(5, 3)
            )

            button_frame = ctk.CTkFrame(
                frame, fg_color="transparent"
            )
            button_frame.pack(
                fill="x", padx=9, pady=(5, 12)
            )

            row = {
                "frame": frame,
                "name": name_entry,
                "url": url_entry,
                "port": port_entry,
                "indicator": indicator,
                "endpoint": endpoint,
                "managed_port": (
                    int(stream["port"])
                    if (
                        str(stream.get("port", "")).isdigit()
                        and int(stream["port"]) in self.stream_manager.get_streams()
                        and self.stream_manager.get_streams()[
                            int(stream["port"])
                        ]["url"] == stream.get("url", "").strip()
                    )
                    else None
                ),
                "last_state": None
            }
            rows.append(row)

            def toggle_stream():
                managed_port = row["managed_port"]

                if managed_port is not None:
                    self.stream_manager.stop_stream(managed_port)
                    refresh_row(row)
                    return

                if not save_streams():
                    return

                try:
                    port = int(port_entry.get().strip())
                    self.stream_manager.start_stream(
                        url_entry.get().strip(), port
                    )
                    row["managed_port"] = port

                except (ValueError, RuntimeError) as exc:
                    messagebox.showerror(
                        "Stream Error",
                        str(exc),
                        parent=win
                    )

                refresh_row(row)

            def remove_stream():
                if row["managed_port"] is not None:
                    return

                rows.remove(row)
                frame.destroy()
                save_streams()

            def copy_endpoint():
                port = row["managed_port"]

                if port is None:
                    try:
                        port = int(port_entry.get().strip())
                    except ValueError:
                        return

                self.clipboard_clear()
                self.clipboard_append(
                    f"http://127.0.0.1:{port}"
                )

            toggle_button = ctk.CTkButton(
                button_frame,
                text="START STREAM",
                command=toggle_stream
            )
            toggle_button.pack(
                side="left",
                fill="x",
                expand=True,
                padx=3
            )

            copy_button = ctk.CTkButton(
                button_frame,
                text="Copy URL",
                width=95,
                command=copy_endpoint
            )
            copy_button.pack(side="left", padx=3)

            remove_button = ctk.CTkButton(
                button_frame,
                text="Remove",
                width=85,
                fg_color="#475569",
                command=remove_stream
            )
            remove_button.pack(side="left", padx=3)

            row["toggle"] = toggle_button
            row["remove"] = remove_button
            row["copy"] = copy_button

            refresh_row(row)
            self.apply_touch_mode()

        def refresh_row(row):
            active = self.stream_manager.get_streams()
            managed_port = row["managed_port"]

            # A stopped worker removes itself from the manager.
            if managed_port is not None and managed_port not in active:
                row["managed_port"] = None
                managed_port = None

            if managed_port is None:
                state = "Stopped"
            else:
                state = active[managed_port]["status"]

            colors = {
                "Stopped": "#94A3B8",
                "Starting": "#F59E0B",
                "Running": "#22C55E",
                "Reconnecting": "#F59E0B",
                "Stopping": "#F59E0B"
            }

            row["indicator"].configure(
                text=f"● {state.upper()}",
                text_color=colors.get(state, "#94A3B8")
            )

            locked = managed_port is not None

            for entry in (
                row["name"], row["url"], row["port"]
            ):
                entry.configure(
                    state="disabled" if locked else "normal"
                )

            row["remove"].configure(
                state="disabled" if locked else "normal"
            )

            if state == "Stopped":
                button_text = "START STREAM"
                button_color = "#16A34A"
                button_enabled = True

            elif state == "Stopping":
                button_text = "STOPPING..."
                button_color = "#64748B"
                button_enabled = False

            elif state == "Starting":
                button_text = "STOP STREAM"
                button_color = "#DC2626"
                button_enabled = True

            elif state == "Reconnecting":
                button_text = "STOP STREAM"
                button_color = "#DC2626"
                button_enabled = True

            else:
                button_text = "STOP STREAM"
                button_color = "#DC2626"
                button_enabled = True

            row["toggle"].configure(
                text=button_text,
                fg_color=button_color,
                state="normal" if button_enabled else "disabled"
            )

            try:
                port = (
                    managed_port if locked
                    else int(row["port"].get().strip())
                )
                row["endpoint"].configure(
                    text=f"OBS URL: http://127.0.0.1:{port}"
                )
            except ValueError:
                row["endpoint"].configure(
                    text="OBS URL: Invalid port"
                )

            row["last_state"] = state


        def start_all_streams():
            """Start every configured stream that is not already active."""

            if not save_streams():
                return

            active = self.stream_manager.get_streams()
            started = 0
            errors = []

            for row in rows:
                try:
                    url = row["url"].get().strip()
                    port = int(row["port"].get().strip())

                    # Skip streams that are already managed.
                    if port in active:
                        continue

                    self.stream_manager.start_stream(url, port)
                    row["managed_port"] = port
                    started += 1

                except (ValueError, RuntimeError) as exc:
                    errors.append(
                        f"{row['name'].get().strip()}: {exc}"
                    )

            for row in rows:
                refresh_row(row)

            self.log(f"Started {started} stream(s)")

            if errors:
                messagebox.showerror(
                    "Stream Start Errors",
                    "\n".join(errors),
                    parent=win
                )


        def stop_all_streams():
            """Stop every active Streamlink feed."""

            active = self.stream_manager.get_streams()

            if not active:
                return

            self.stream_manager.stop_all()

            for row in rows:
                refresh_row(row)

            self.log(
                f"Stopping {len(active)} stream(s)"
            )


                
        def refresh_all():
            """Refresh stream statuses and bulk controls."""

            if not win.winfo_exists():
                return

            for row in list(rows):
                refresh_row(row)

            active = self.stream_manager.get_streams()

            configured_ports = set()

            for row in rows:
                try:
                    configured_ports.add(
                        int(row["port"].get().strip())
                    )
                except ValueError:
                    pass

            # Start All is available when at least one configured
            # stream is not currently managed.
            can_start = any(
                port not in active
                for port in configured_ports
            )

            # Stop All is available whenever a stream is active
            # or is in the process of starting/reconnecting.
            can_stop = any(
                data["status"] != "Stopping"
                for data in active.values()
            )

            start_all_button.configure(
                state="normal" if can_start else "disabled"
            )

            stop_all_button.configure(
                state="normal" if can_stop else "disabled"
            )

            win.after(500, refresh_all)


        def add_new():
            # Find a free default port among configured streams.
            used = set(self.stream_manager.get_streams())

            for row in rows:
                try:
                    used.add(int(row["port"].get().strip()))
                except ValueError:
                    pass

            port = 8080
            while port in used:
                port += 1

            add_stream_row({
                "name": "",
                "url": "",
                "port": port
            })

        for stream in self.cfg.get("streams", []):
            add_stream_row(stream)


        # Start All / Stop All controls
        bulk_controls = ctk.CTkFrame(
            container,
            fg_color="transparent"
        )

        bulk_controls.pack(
            fill="x",
            padx=5,
            pady=(15, 10)
        )

        start_all_button = ctk.CTkButton(
            bulk_controls,
            text="START ALL",
            fg_color="#16A34A",
            hover_color="#15803D",
            command=start_all_streams
        )

        start_all_button.pack(
            side="left",
            fill="x",
            expand=True,
            padx=(0, 5)
        )

        stop_all_button = ctk.CTkButton(
            bulk_controls,
            text="STOP ALL",
            fg_color="#DC2626",
            hover_color="#B91C1C",
            command=stop_all_streams
        )

        stop_all_button.pack(
            side="left",
            fill="x",
            expand=True,
            padx=(5, 0)
        )


        ctk.CTkButton(
            container,
            text="ADD STREAM",
            command=add_new
        ).pack(
            fill="x", padx=5, pady=(15, 5)
        )

        ctk.CTkButton(
            container,
            text="SAVE STREAMS",
            command=save_streams
        ).pack(
            fill="x", padx=5, pady=5
        )

        self.apply_touch_mode()
        refresh_all()


    def status_display(self, key):
        t = self.cfg["theme"]
        raw = self.status_values[key]

        if key == "WEATHER" and raw.endswith("%"):
            try:
                value = float(raw[:-1])

                if value >= 60:
                    color = t["go"]
                elif value >= 45:
                    color = t["warning"]
                else:
                    color = t["no_go"]

                return raw, color

            except ValueError:
                pass

        idx = self.statuses[key]

        colors = [
            t["no_go"],
            t["go"],
            t["secondary_text"]
        ]

        return LABELS[idx], colors[idx]
    
    def render_status(self):
        for key, btn in self.status_buttons.items():
            value, color = self.status_display(key)

            btn.configure(
                text=f"{key}\n{value}",
                fg_color=color,
                text_color=self.cfg["theme"]["primary_bg"]
            )

        self.refresh_displays()

    def cycle_status(self,key):
        self.statuses[key]=(self.statuses[key]+1)%3
        self.status_values[key]=LABELS[self.statuses[key]]
        self.render_status()

    def set_concerns(self,value):
        self.concerns_text=value
        self.concerns_box.delete('1.0','end');self.concerns_box.insert('1.0',value)
        self.refresh_displays()

    def apply_concerns(self):
        self.concerns_text=self.concerns_box.get('1.0','end-1c')
        self.cfg['manual_concerns']=self.concerns_text
        self.refresh_displays()

    def open_display(self,kind):
        win=self.displays.get(kind)
        if win and win.winfo_exists(): win.lift();win.focus_force();return
        self.displays[kind] = TimelineDisplay(self) if kind == "timeline" else Display(self,kind)
        if self.font_family:
            self.apply_global_font()

    def refresh_displays(self):
        for win in list(self.displays.values()):
            if win.winfo_exists(): win.refresh()

    def sync_loop(self):
        if self.cfg.get('spreadsheet_link') and not self.sync_busy:
            self.sync_busy=True
            snapshot=deepcopy(self.cfg)
            threading.Thread(target=self.sync_worker,args=(snapshot,),daemon=True).start()
        self.after(self.sync_interval_ms,self.sync_loop)

    def sync_worker(self,snapshot):
        try: result=load_sheet_data(snapshot)
        except Exception as exc: result={'error':str(exc)}
        self.messages.put(result)

    def poll_messages(self):
        try:
            while True:
                data = self.messages.get_nowait()

                if "stream_log" in data:
                    self.log(data["stream_log"])
                    continue

                self.sync_busy = False

                if 'error' in data:
                    self.log(data['error']);continue
                self.timeline_data = data.get("timeline", self.timeline_data)
                for key in KEYS:
                    raw=str(data.get(key.lower(),'N/A')).strip().upper()
                    self.status_values[key]=raw
                    if key=='WEATHER' and raw.endswith('%'):
                        try: self.statuses[key]=1 if float(raw[:-1])>=45 else 0
                        except ValueError: self.statuses[key]=2
                    else: self.statuses[key]={'NO-GO':0,'GO':1,'N/A':2}.get(raw,2)
                raw=str(data.get('concerns','No Data'))
                if raw and raw!='No Data':
                    value='\n'.join('- '+s.strip() for s in raw.split(',') if s.strip())
                else: value='No current concerns.'
                self.set_concerns(value)
                self.render_status()
                self.log(f"Sync: W:{data.get('weather')} R:{data.get('range')} V:{data.get('vehicle')}")
        except queue.Empty: pass
        self.after(100,self.poll_messages)

    def theme_color(self, key):
        return self.cfg['theme'][key]


    def choose_theme_color(self, key, preview, entry):
        current = self.cfg['theme'][key]

        result = colorchooser.askcolor(
            color=current,
            title=f"Choose {key.replace('_', ' ').title()}",
            parent=self
        )

        if result[1] is None:
            return

        color = result[1].upper()

        self.cfg['theme'][key] = color

        entry.delete(0, 'end')
        entry.insert(0, color)

        preview.configure(fg_color=color)

        self.apply_theme()


    def apply_theme(self):
        """Apply theme colors to the main interface and popouts."""
        t = self.cfg['theme']

        self.configure(fg_color=t['primary_bg'])

        # Update the application widgets recursively.
        def update_widget(widget):
            for child in widget.winfo_children():
                if isinstance(child, ctk.CTkScrollableFrame):
                    child.configure(fg_color='transparent')

                elif isinstance(child, ctk.CTkFrame):
                    current = child.cget('fg_color')
                    if current != 'transparent':
                        child.configure(fg_color=t['secondary_bg'])

                elif isinstance(child, ctk.CTkEntry):
                    child.configure(
                        fg_color=t['primary_bg'],
                        text_color=t['primary_text'],
                        border_color=t['border']
                    )

                elif isinstance(child, ctk.CTkTextbox):
                    child.configure(
                        fg_color=t['primary_bg'],
                        text_color=t['primary_text'],
                        border_color=t['border']
                    )

                elif isinstance(child, ctk.CTkButton):
                    if child == getattr(self, "hold_button", None):
                        color = t["hold"]

                    elif child == getattr(self, "scrub_button", None):
                        color = t["scrub"]

                    else:
                        color = t["primary_accent"]

                    child.configure(
                        fg_color=color,
                        text_color=t["primary_text"],
                        hover_color=t["secondary_accent"]
                    )

                elif isinstance(child, ctk.CTkCheckBox):
                    child.configure(
                        fg_color=t['primary_accent'],
                        hover_color=t['secondary_accent'],
                        text_color=t['primary_text'],
                        border_color=t['border']
                    )

                elif isinstance(child, ctk.CTkLabel):
                    child.configure(text_color=t['primary_text'])

                update_widget(child)

        # Apply only to the main window.
        # Popouts have their own layout and theme handling.
        for child in self.winfo_children():
            if isinstance(child, ctk.CTkToplevel):
                continue
            update_widget(child)

        self.clock_label.configure(
            text_color=t['scrub'] if self.timer.scrubbed
            else t['primary_text']
        )

        self.state_label.configure(
            text_color=(
                t['scrub'] if self.timer.scrubbed
                else t['hold'] if self.timer.holding
                else t['go'] if self.timer.running
                else t['secondary_text']
            )
        )

        self.render_status()

        for display in list(self.displays.values()):
            if display.winfo_exists():
                display.apply_theme()

        for color_key, button in self.control_buttons.items():
            button.configure(
                fg_color=t[color_key],
                text_color=t["primary_text"],
                hover_color=t["secondary_accent"]
        )

    def open_settings(self):
        win = ctk.CTkToplevel(self)
        self.apply_window_icon(win)
        win.title("Appearance Settings")
        win.geometry("540x720")
        win.minsize(480, 550)
        win.transient(self)

        win.lift()
        win.focus_force()

        t = self.cfg['theme']

        container = ctk.CTkScrollableFrame(win)

        container.pack(
            fill="both",
            expand=True,
            padx=15,
            pady=15
        )

        ctk.CTkLabel(
            container,
            text="APPEARANCE SETTINGS",
            font=("Arial", 23, "bold")
        ).pack(pady=(5, 15))

        ctk.CTkLabel(
            container,
            text="GLOBAL FONT",
            font=("Arial", 16, "bold")
        ).pack(anchor="w", padx=10, pady=(20, 8))

        ctk.CTkLabel(
            container,
            text="Google Fonts URL",
            anchor="w"
        ).pack(fill="x", padx=10)

        font_url_entry = ctk.CTkEntry(
            container,
            placeholder_text="https://fonts.google.com/specimen/...",
            height=36
        )

        font_url_entry.insert(
            0,
            self.cfg.get("font_url", "")
        )

        font_url_entry.pack(
            fill="x",
            padx=10,
            pady=(4, 8)
        )

        ctk.CTkLabel(
            container,
            text="Leave blank to use the default font.",
            text_color="#94A3B8",
            anchor="w"
        ).pack(fill="x", padx=10, pady=(0, 12))

        ctk.CTkLabel(
            container,
            text="POPOUT TEXT SIZES",
            font=("Arial", 16, "bold")
        ).pack(
            anchor="w",
            padx=10,
            pady=(20, 8)
        )

        popout_sliders = {}

        popout_types = {
            "countdown": "Countdown Text Size",
            "status": "Status Text Size",
            "concerns": "Major Concerns Text Size",
            "timeline": "Timeline Text Size"
        }

        font_scales = self.cfg.setdefault(
            "popout_font_scales",
            {
                "countdown": 1.0,
                "status": 1.0,
                "concerns": 1.0,
                "timeline": 1.0
            }
        )


        def update_popout_scale(kind, value, value_label):
            value = round(float(value), 2)

            font_scales[kind] = value

            value_label.configure(
                text=f"{round(value * 100)}%"
            )

            # Immediately resize the corresponding open popout.
            display = self.displays.get(kind)

            if display and display.winfo_exists():
                display._last_layout = None
                display.resize_content()


        for kind, title in popout_types.items():

            row = ctk.CTkFrame(
                container,
                fg_color="transparent"
            )
            row.pack(
                fill="x",
                padx=10,
                pady=(8, 12)
            )

            header = ctk.CTkFrame(
                row,
                fg_color="transparent"
            )
            header.pack(fill="x")

            ctk.CTkLabel(
                header,
                text=title,
                anchor="w"
            ).pack(side="left")

            initial_value = font_scales.get(kind, 1.0)

            value_label = ctk.CTkLabel(
                header,
                text=f"{round(initial_value * 100)}%",
                width=55
            )
            value_label.pack(side="right")

            slider = ctk.CTkSlider(
                row,
                from_=0.25,
                to=1.5,
                number_of_steps=25
            )

            slider.set(initial_value)

            slider.configure(
                command=lambda value, k=kind, lbl=value_label:
                    update_popout_scale(k, value, lbl)
            )

            slider.pack(
                fill="x",
                pady=(6, 0)
            )

            popout_sliders[kind] = (slider, value_label)

        ctk.CTkLabel(
            container,
            text="25% - 150% | Default: 100%",
            text_color="#94A3B8"
        ).pack(
            anchor="w",
            padx=10,
            pady=(0, 12)
        )

        touch = tk.BooleanVar(
            value=self.cfg['touch_screen']
        )

        ctk.CTkCheckBox(
            container,
            text="Touch screen mode",
            variable=touch
        ).pack(anchor="w", padx=10, pady=10)

        color_fields = {}

        groups = {
            "Background Colors": [
                ("Primary Background", "primary_bg"),
                ("Secondary Background", "secondary_bg"),
                ("Popout Background", "popout_bg"),
                ("Border", "border")
            ],
            "Accent Colors": [
                ("Primary Accent", "primary_accent"),
                ("Secondary Accent", "secondary_accent")
            ],
            "Text Colors": [
                ("Primary Text", "primary_text"),
                ("Secondary Text", "secondary_text")
            ],
            "Timeline Colors": [
                ("Background", "timeline_bg"),
                ("Complete", "timeline_complete"),
                ("Ready", "timeline_ready"),
                ("Failed", "timeline_failed"),
                ("Pending", "timeline_pending"),
                ("Text", "timeline_text")
            ],
            "Status Colors": [
                ("GO", "go"),
                ("NO-GO", "no_go"),
                ("Warning", "warning"),
                ("Hold", "hold"),
                ("Scrub / RUD", "scrub")
            ]
        }

        for group_name, colors in groups.items():

            ctk.CTkLabel(
                container,
                text=group_name.upper(),
                font=("Arial", 16, "bold")
            ).pack(
                anchor="w",
                padx=10,
                pady=(20, 8)
            )

            for label, key in colors:

                row = ctk.CTkFrame(
                    container,
                    fg_color="transparent"
                )
                row.pack(fill="x", padx=10, pady=5)

                ctk.CTkLabel(
                    row,
                    text=label,
                    width=175,
                    anchor="w"
                ).pack(side="left")

                preview = ctk.CTkFrame(
                    row,
                    width=34,
                    height=30,
                    corner_radius=5,
                    fg_color=t[key]
                )
                preview.pack(side="left", padx=(0, 8))
                preview.pack_propagate(False)

                entry = ctk.CTkEntry(
                    row,
                    width=100
                )
                entry.insert(0, t[key])
                entry.pack(side="left", padx=(0, 8))

                color_fields[key] = (entry, preview)

                ctk.CTkButton(
                    row,
                    text="Pick",
                    width=55,
                    command=lambda k=key, p=preview, e=entry:
                        self.choose_theme_color(k, p, e)
                ).pack(side="right")

        def save():
            for key, (entry, _) in color_fields.items():
                color = entry.get().strip()

                if not re.fullmatch(r"#[0-9a-fA-F]{6}", color):
                    messagebox.showerror(
                        "Invalid Color",
                        f"Invalid color for {key}: {color}",
                        parent=win
                    )
                    return

                self.cfg['theme'][key] = color.upper()

            self.cfg['touch_screen'] = touch.get()

            self.cfg["popout_font_scales"] = {
                kind: round(slider.get(), 2)
                for kind, (slider, _) in popout_sliders.items()
            }

            new_font_url = font_url_entry.get().strip()

            try:
                self.set_global_font(new_font_url)

            except Exception as exc:
                messagebox.showerror(
                    "Font Error",
                    f"Could not load the selected font:\n\n{exc}",
                    parent=win
                )
                return

            self.apply_theme()
            self.apply_touch_mode()
            config_store.save(self.cfg)
            win.destroy()

        def reset_settings():
            self.cfg['theme'] = deepcopy(
                config_store.DEFAULTS['theme']
            )

            for key, (entry, preview) in color_fields.items():
                color = self.cfg['theme'][key]

                entry.delete(0, "end")
                entry.insert(0, color)
                preview.configure(fg_color=color)

            font_url_entry.delete(0, "end")
            self.set_global_font("")

            # Reset all popout text sizes to 100%.
            for kind, (slider, value_label) in popout_sliders.items():

                slider.set(1.0)

                update_popout_scale(
                    kind,
                    1.0,
                    value_label
                )

            self.apply_theme()

        ctk.CTkLabel(
            container,
            text="SETTINGS BACKUP",
            font=("Arial", 16, "bold")
        ).pack(
            anchor="w",
            padx=10,
            pady=(20, 8)
        )

        backup_frame = ctk.CTkFrame(
            container,
            fg_color="transparent"
        )

        backup_frame.pack(
            fill="x",
            padx=10,
            pady=(0, 15)
        )

        ctk.CTkButton(
            backup_frame,
            text="Export Settings",
            command=self.export_settings
        ).pack(
            side="left",
            fill="x",
            expand=True,
            padx=(0, 5)
        )

        ctk.CTkButton(
            backup_frame,
            text="Import Settings",
            command=self.import_settings
        ).pack(
            side="left",
            fill="x",
            expand=True,
            padx=(5, 0)
        )

        ctk.CTkButton(
            container,
            text="SAVE SETTINGS",
            height=42,
            command=save
        ).pack(fill="x", padx=10, pady=(25, 8))

        ctk.CTkButton(
            container,
            text="RESET SETTINGS",
            height=38,
            command=reset_settings
        ).pack(fill="x", padx=10, pady=(0, 15))

        self.apply_touch_mode()

    def open_sheet_settings(self):
        win=ctk.CTkToplevel(self);win.title('Google Sheets Settings');win.geometry('560x560');win.transient(self)
        self.apply_window_icon(win)
        fields={}
        for label,key in (('Spreadsheet URL','spreadsheet_link'),('Sheet GID','sheet_gid'),('Weather cell','weather_sheet_cell'),('Range cell','range_sheet_cell'),('Vehicle cell','vehicle_sheet_cell'),('Concerns cell','concerns_sheet_cell')):
            ctk.CTkLabel(win,text=label).pack(anchor='w',padx=22,pady=(12,2))
            entry=ctk.CTkEntry(win);entry.insert(0,str(self.cfg.get(key,'')))
            entry.pack(fill='x',padx=22);fields[key]=entry
        def save():
            for key,field in fields.items(): self.cfg[key]=field.get().strip()
            match=re.search(r'(?:[?#&])gid=(\d+)',self.cfg['spreadsheet_link'])
            if match and not self.cfg['sheet_gid']: self.cfg['sheet_gid']=match.group(1)
            self.save_settings();win.destroy();self.log('Spreadsheet settings saved')
        ctk.CTkButton(win,text='Save spreadsheet settings',command=save).pack(fill='x',padx=22,pady=22)

        self.apply_touch_mode()

    def save_settings(self):
        self.apply_concerns()
        if not self.apply_timing(): return
        try: config_store.save(self.cfg);self.log('Settings saved')
        except OSError as exc: messagebox.showerror('Save failed',str(exc),parent=self)

    def close(self):
        try:
            self.apply_concerns()
            self.apply_timing()
            self.stream_manager.stop_all()
            config_store.save(self.cfg)
        except OSError: pass
        self.destroy()

    
    def set_global_font(self, url):
        """
        Load a Google Font and apply it to all application windows.
        An empty URL restores the original font families.
        """
        url = url.strip()

        # Load first, so a failed download doesn't change the UI.
        family = load_google_font(url, self) if url else None

        self.font_family = family
        self.cfg["font_url"] = url

        self.apply_global_font()

        return family


    def apply_global_font(self):
        """Update font families without changing existing font sizes."""
        family = getattr(self, "font_family", None)

        def update_widget(widget):
            for child in widget.winfo_children():
                if isinstance(child, (ctk.CTkLabel,
                                    ctk.CTkButton,
                                    ctk.CTkEntry,
                                    ctk.CTkTextbox,
                                    ctk.CTkCheckBox,
                                    ctk.CTkOptionMenu,
                                    ctk.CTkRadioButton,
                                    ctk.CTkSwitch)):

                    # Remember each widget's original font.
                    if not hasattr(child, "_original_font"):
                        current = child.cget("font")

                        if isinstance(current, ctk.CTkFont):
                            original = (
                                current.cget("family"),
                                current.cget("size"),
                                current.cget("weight")
                            )
                        elif isinstance(current, (tuple, list)):
                            original = tuple(current)
                        else:
                            original = ("Arial", 13)

                        child._original_font = original

                    original = child._original_font

                    if family:
                        new_font = (family,) + original[1:]
                    else:
                        new_font = original

                    try:
                        child.configure(font=new_font)
                    except (ValueError, TypeError, tk.TclError):
                        pass

                update_widget(child)

        update_widget(self)

        # Existing popouts may have dynamically calculated font sizes.
        for display in list(self.displays.values()):
            if not display.winfo_exists():
                continue

            # Force the next layout pass to recalculate font metrics.
            if hasattr(display, "_last_layout"):
                display._last_layout = None

            if hasattr(display, "resize_content"):
                display.resize_content()

        self.apply_touch_mode()


if __name__=='__main__':
    App().mainloop()
