
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import subprocess
import threading
import sys
import os


class RLCBuilder(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title("RLC PyInstaller Builder v2.2")
        self.geometry("750x750")

        self.script_path = tk.StringVar()
        self.exe_name = tk.StringVar(value="RocketLaunchCountdown")
        self.hide_console = tk.BooleanVar(value=True)
        self.icon_path = tk.StringVar()

        self.additional_files = []
        self.supporting_scripts = []

        self.building = False

        # Step 1: Main Script or Spec
        step1 = tk.LabelFrame(
            self,
            text="Step 1: Select Python Script or PyInstaller Spec"
        )
        step1.pack(fill="x", padx=10, pady=5)

        tk.Entry(
            step1,
            textvariable=self.script_path,
            width=60
        ).pack(side="left", padx=5, pady=5)

        tk.Button(
            step1,
            text="Browse",
            command=self.browse_script
        ).pack(side="left", padx=5)

        self.mode_label = tk.Label(
            self,
            text="Build Mode: No file selected",
            fg="gray"
        )
        self.mode_label.pack(anchor="w", padx=15)

        self.script_path.trace_add(
            "write",
            lambda *_: self.update_build_mode()
        )

        # Step 2: Supporting Scripts
        self.step2 = tk.LabelFrame(
            self,
            text="Step 2: Supporting Logic Scripts"
        )
        self.step2.pack(fill="x", padx=10, pady=5)

        self.scripts_listbox = tk.Listbox(
            self.step2,
            height=3
        )
        self.scripts_listbox.pack(
            side="left",
            fill="x",
            expand=True,
            padx=5,
            pady=5
        )

        s_btn_frame = tk.Frame(self.step2)
        s_btn_frame.pack(side="right")

        self.add_script_btn = tk.Button(
            s_btn_frame,
            text="Add Script",
            command=self.add_script
        )
        self.add_script_btn.pack(fill="x", padx=5)

        self.clear_scripts_btn = tk.Button(
            s_btn_frame,
            text="Clear",
            command=self.clear_scripts
        )
        self.clear_scripts_btn.pack(fill="x", padx=5)

        # Step 3: External Folders
        self.step3 = tk.LabelFrame(
            self,
            text="Step 3: Include External Folders"
        )
        self.step3.pack(fill="x", padx=10, pady=5)

        self.files_listbox = tk.Listbox(
            self.step3,
            height=3
        )
        self.files_listbox.pack(
            side="left",
            fill="x",
            expand=True,
            padx=5,
            pady=5
        )

        btn_frame = tk.Frame(self.step3)
        btn_frame.pack(side="right")

        self.add_folder_btn = tk.Button(
            btn_frame,
            text="Add Folder",
            command=self.add_folder
        )
        self.add_folder_btn.pack(fill="x", padx=5)

        self.clear_folders_btn = tk.Button(
            btn_frame,
            text="Clear",
            command=self.clear_folders
        )
        self.clear_folders_btn.pack(fill="x", padx=5)

        # Step 4: Build Options
        self.step4 = tk.LabelFrame(
            self,
            text="Step 4: Build Options"
        )
        self.step4.pack(fill="x", padx=10, pady=5)

        self.name_entry = tk.Entry(
            self.step4,
            textvariable=self.exe_name,
            width=30
        )
        self.name_entry.pack(
            side="left",
            padx=5,
            pady=5
        )

        self.console_checkbox = tk.Checkbutton(
            self.step4,
            text="Hide Console Window",
            variable=self.hide_console
        )
        self.console_checkbox.pack(
            side="left",
            padx=5,
            pady=5
        )

        # Step 5: Icon
        self.step5 = tk.LabelFrame(
            self,
            text="Step 5: EXE Icon (Optional, .ico)"
        )
        self.step5.pack(fill="x", padx=10, pady=5)

        self.icon_entry = tk.Entry(
            self.step5,
            textvariable=self.icon_path,
            width=60
        )
        self.icon_entry.pack(
            side="left",
            padx=5,
            pady=5
        )

        self.icon_browse_btn = tk.Button(
            self.step5,
            text="Browse",
            command=self.browse_icon
        )
        self.icon_browse_btn.pack(side="left", padx=5)

        self.icon_clear_btn = tk.Button(
            self.step5,
            text="Clear",
            command=lambda: self.icon_path.set("")
        )
        self.icon_clear_btn.pack(side="left", padx=5)

        # Build Button
        self.build_button = tk.Button(
            self,
            text="BUILD ONE-FILE EXE",
            bg="#2e7d32",
            fg="white",
            font=("Arial", 10, "bold"),
            command=self.start_build
        )
        self.build_button.pack(pady=10)

        # Log Output
        self.log = scrolledtext.ScrolledText(
            self,
            height=12,
            bg="#1e1e1e",
            fg="#d4d4d4"
        )
        self.log.pack(
            fill="both",
            expand=True,
            padx=10,
            pady=10
        )

    # ============================================================
    # FILE SELECTION
    # ============================================================

    def browse_script(self):
        path = filedialog.askopenfilename(
            title="Select Python Script or PyInstaller Spec",
            filetypes=[
                ("Python / PyInstaller", "*.py *.spec"),
                ("Python Scripts", "*.py"),
                ("PyInstaller Spec Files", "*.spec"),
                ("All Files", "*.*")
            ]
        )

        if path:
            self.script_path.set(path)

    def browse_icon(self):
        path = filedialog.askopenfilename(
            title="Select Icon",
            filetypes=[
                ("Icon Files", "*.ico"),
                ("All Files", "*.*")
            ]
        )

        if path:
            self.icon_path.set(path)

    def add_script(self):
        paths = filedialog.askopenfilenames(
            filetypes=[("Python Files", "*.py")]
        )

        for path in paths:
            if path not in self.supporting_scripts:
                self.supporting_scripts.append(path)
                self.scripts_listbox.insert(
                    tk.END,
                    os.path.basename(path)
                )

    def clear_scripts(self):
        self.supporting_scripts.clear()
        self.scripts_listbox.delete(0, tk.END)

    def add_folder(self):
        path = filedialog.askdirectory(
            title="Select Folder to Bundle"
        )

        if path:
            folder_name = os.path.basename(path)

            item = f"{path}{os.pathsep}{folder_name}"

            if item not in self.additional_files:
                self.additional_files.append(item)
                self.files_listbox.insert(
                    tk.END,
                    f"Folder: {folder_name}"
                )

    def clear_folders(self):
        self.additional_files.clear()
        self.files_listbox.delete(0, tk.END)

    # ============================================================
    # BUILD MODE
    # ============================================================

    def update_build_mode(self):
        path = self.script_path.get().strip()
        is_spec = path.lower().endswith(".spec")

        if is_spec:
            self.mode_label.config(
                text="Build Mode: PyInstaller Spec File",
                fg="#15803d"
            )

            self.build_button.config(
                text="BUILD FROM SPEC"
            )

        else:
            self.mode_label.config(
                text="Build Mode: Python Script",
                fg="#2563eb"
            )

            self.build_button.config(
                text="BUILD ONE-FILE EXE"
            )

        state = "disabled" if is_spec else "normal"

        for widget in (
            self.add_script_btn,
            self.clear_scripts_btn,
            self.add_folder_btn,
            self.clear_folders_btn,
            self.name_entry,
            self.console_checkbox,
            self.icon_entry,
            self.icon_browse_btn,
            self.icon_clear_btn
        ):
            widget.config(state=state)

    # ============================================================
    # LOGGING
    # ============================================================

    def log_write(self, text):
        """Safely update the log from the Tkinter main thread."""

        self.after(
            0,
            lambda: self._append_log(text)
        )

    def _append_log(self, text):
        self.log.insert(tk.END, text)
        self.log.see(tk.END)

    # ============================================================
    # BUILD PROCESS
    # ============================================================

    def start_build(self):
        if self.building:
            return

        path = self.script_path.get().strip()

        if not path or not os.path.isfile(path):
            messagebox.showerror(
                "Error",
                "Please select a valid .py or .spec file."
            )
            return

        if not path.lower().endswith((".py", ".spec")):
            messagebox.showerror(
                "Error",
                "Only .py and .spec files are supported."
            )
            return

        self.building = True
        self.build_button.config(
            state="disabled",
            text="BUILDING..."
        )

        self.log.delete("1.0", tk.END)

        # Capture UI values before starting the worker thread.
        options = {
            "path": path,
            "exe_name": self.exe_name.get().strip(),
            "hide_console": self.hide_console.get(),
            "icon": self.icon_path.get().strip(),
            "supporting_scripts": list(self.supporting_scripts),
            "additional_files": list(self.additional_files)
        }

        threading.Thread(
            target=self.build_exe,
            args=(options,),
            daemon=True
        ).start()

    def build_exe(self, options):
        path = options["path"]
        is_spec = path.lower().endswith(".spec")

        project_dir = os.path.dirname(
            os.path.abspath(path)
        )

        output_dir = os.path.join(
            project_dir,
            "dist"
        )

        cmd = [
            "py",
            "-3.14",
            "-m",
            "PyInstaller",
            "--distpath",
            output_dir
        ]

        if is_spec:
            # The .spec controls build configuration.
            # Do not pass --onefile, --name, --icon,
            # --noconsole, --paths or --add-data.
            cmd.append(path)

        else:
            cmd.extend([
                "--onefile",
                "--name",
                options["exe_name"] or "RocketLaunchCountdown"
            ])

            if options["hide_console"]:
                cmd.append("--noconsole")
            else:
                cmd.append("--console")

            if options["icon"]:
                cmd.extend([
                    "--icon",
                    options["icon"]
                ])

            for script in options["supporting_scripts"]:
                cmd.extend([
                    "--paths",
                    os.path.dirname(script)
                ])

            for item in options["additional_files"]:
                cmd.extend([
                    "--add-data",
                    item
                ])

            cmd.append(path)

        self.log_write(
            "BUILD STARTING...\n"
            f"Mode: {'SPEC' if is_spec else 'PYTHON'}\n"
            f"Working Directory: {project_dir}\n"
            f"Command: {subprocess.list2cmdline(cmd)}\n\n"
        )

        try:
            process = subprocess.Popen(
                cmd,
                cwd=project_dir,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                errors="replace",
                bufsize=1
            )

            for line in process.stdout:
                self.log_write(line)

            process.wait()

            if process.returncode == 0:
                self.log_write(
                    "\nBUILD COMPLETED SUCCESSFULLY!\n"
                    f"Output directory: {output_dir}\n"
                )

                self.after(
                    0,
                    lambda: messagebox.showinfo(
                        "Success",
                        f"Build completed successfully!\n\n"
                        f"Output folder:\n{output_dir}"
                    )
                )

            else:
                self.log_write(
                    f"\nBUILD FAILED!\n"
                    f"Exit code: {process.returncode}\n"
                )

                self.after(
                    0,
                    lambda: messagebox.showerror(
                        "Build Failed",
                        "PyInstaller failed. Check the build log."
                    )
                )

        except Exception as e:
            error_message = str(e)

            self.log_write(
                f"\nERROR: {error_message}\n"
            )

            self.after(
                0,
                lambda: messagebox.showerror(
                    "Error",
                    error_message
                )
            )

        finally:
            self.after(0, self.build_finished)

    def build_finished(self):
        self.building = False
        self.build_button.config(state="normal")
        self.update_build_mode()


if __name__ == "__main__":
    RLCBuilder().mainloop()
