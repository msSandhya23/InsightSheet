

import tkinter as tk
from tkinter import filedialog, messagebox
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

try:
    from src.generator import run
except ModuleNotFoundError:
    
    from generator import run


class App:
    def __init__(self, root):
        self.root = root
        root.title("Excel Report Generator")
        root.geometry("1280x720")

        self.input_path = tk.StringVar()
        self.output_path = tk.StringVar()

        tk.Label(root, text="CSV file:").pack(anchor="w", padx=10, pady=(10, 0))
        tk.Entry(root, textvariable=self.input_path, width=60).pack(padx=10)
        tk.Button(root, text="Browse...", command=self.browse_input).pack(
            padx=10, pady=(0, 5)
        )

        tk.Label(root, text="Output Excel:").pack(anchor="w", padx=10)
        tk.Entry(root, textvariable=self.output_path, width=60).pack(padx=10)
        tk.Button(root, text="Save As...", command=self.browse_output).pack(
            padx=10, pady=(0, 5)
        )

        tk.Button(
            root,
            text="Generate Report",
            command=self.generate,
            bg="#4caf50",
            fg="white",
        ).pack(pady=10)

    def browse_input(self):
        p = filedialog.askopenfilename(
            filetypes=[("CSV files", "*.csv"), ("All", "*.*")]
        )
        if p:
            self.input_path.set(p)
            if not self.output_path.get():
                default_out = str(Path(p).with_suffix(".xlsx").name)
                self.output_path.set(str(Path.cwd() / "outputs" / default_out))

    def browse_output(self):
        p = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")]
        )
        if p:
            
            p_path = Path(p).expanduser()
            if not p_path.is_absolute():
                p_path = Path.cwd() / p_path
            try:
                p_path = p_path.resolve()
            except Exception:
                
                p_path = p_path.absolute()
            self.output_path.set(str(p_path))

    def generate(self):
        i = self.input_path.get()
        o = self.output_path.get()
        if not i or not o:
            messagebox.showwarning(
                "Missing", "Please select input CSV and output path."
            )
            return

        inp = Path(i).expanduser()
        if not inp.exists():
            messagebox.showerror("Error", f"Input CSV not found: {inp}")
            return

        out = Path(o).expanduser()
        if not out.is_absolute():
            out = Path.cwd() / out
        
        try:
            out.parent.mkdir(parents=True, exist_ok=True)
        except Exception as e:
            messagebox.showerror(
                "Error", f"Cannot create output directory {out.parent}: {e}"
            )
            return

        try:
            
            saved = run(str(inp), str(out))
            saved_path = Path(saved) if saved else out

            if saved_path.exists():
                messagebox.showinfo("Success", f"Report saved to {saved_path}")
                return

            
            name = out.name
            candidates = list(Path.cwd().rglob(name))
            if candidates:
                
                messagebox.showwarning(
                    "Saved Elsewhere",
                    f"The file was not found at the requested location, but I found a matching file at: {candidates[0]}",
                )
            else:
                messagebox.showerror(
                    "Error",
                    f"Report generation finished but output file not found: {saved_path}",
                )
        except Exception as e:
            
            print("Error generating report:", e)
            messagebox.showerror("Error", str(e))


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
