import math
import random
import tkinter as tk
from datetime import datetime


class MechClock(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title("Mech Bolt Clock")
        self.geometry("80x80+1200+80")
        self.overrideredirect(True)
        self.attributes("-topmost", True)
        self.configure(bg="#03050a")

        try:
            self.attributes("-alpha", 0.97)
        except tk.TclError:
            pass

        self.drag_anchor = None
        self.phase = 0.0
        self.flicker = 0.0
        self.flash = 0.0

        self.canvas = tk.Canvas(
            self,
            width=80,
            height=80,
            bg="#03050a",
            highlightthickness=0,
            bd=0,
        )
        self.canvas.pack(fill="both", expand=True)

        self.canvas.bind("<ButtonPress-1>", self.begin_drag)
        self.canvas.bind("<B1-Motion>", self.do_drag)
        self.canvas.bind("<Double-Button-1>", lambda e: self.destroy())
        self.bind("<Escape>", lambda e: self.destroy())

        self.after(16, self.tick)

    def begin_drag(self, event):
        self.drag_anchor = (event.x_root, event.y_root, self.winfo_x(), self.winfo_y())

    def do_drag(self, event):
        if not self.drag_anchor:
            return
        x0, y0, win_x, win_y = self.drag_anchor
        self.geometry(f"+{win_x + (event.x_root - x0)}+{win_y + (event.y_root - y0)}")

    def tick(self):
        now = datetime.now()
        self.phase = (self.phase + 0.18) % 1.0
        self.flicker = 0.55 + 0.45 * math.sin(now.microsecond / 90000.0)
        self.flash = 0.5 + 0.5 * math.sin(now.microsecond / 55000.0)
        self.draw_frame(now)
        self.after(16, self.tick)

    def draw_frame(self, now):
        c = self.canvas
        c.delete("all")

        self.draw_backplate(c)
        self.draw_outer_ring(c)
        self.draw_electric_core(c)
        self.draw_lightning(c)
        self.draw_time_hint(c, now)
        self.draw_close_hint(c)

    def draw_backplate(self, c):
        c.create_oval(6, 6, 74, 74, fill="#050911", outline="#163042", width=1)
        for i in range(10):
            shade = 14 + i * 2
            c.create_oval(
                10 + i,
                10 + i,
                70 - i,
                70 - i,
                outline=f"#{shade:02x}{shade + 5:02x}{shade + 16:02x}",
                width=1,
            )

    def draw_outer_ring(self, c):
        glow = "#3ff3ff"
        hot = "#f2fbff"
        pulse = int(2 + 2 * self.flicker)
        c.create_oval(8, 8, 72, 72, outline=glow, width=1)
        c.create_oval(10, 10, 70, 70, outline="#1d5160", width=1)
        for i in range(8):
            ang = math.radians(-90 + i * 45 + self.phase * 360)
            x0 = 40 + math.cos(ang) * 30
            y0 = 40 + math.sin(ang) * 30
            x1 = 40 + math.cos(ang) * (24 + pulse)
            y1 = 40 + math.sin(ang) * (24 + pulse)
            c.create_line(x0, y0, x1, y1, fill=hot if i % 2 == 0 else glow, width=1)

    def draw_electric_core(self, c):
        center = 40
        outer = 18
        inner = 7
        core_glow = "#63f7ff"
        c.create_oval(center - outer, center - outer, center + outer, center + outer, outline=core_glow, width=2)
        c.create_oval(center - inner, center - inner, center + inner, center + inner, fill="#d8fbff", outline="#d8fbff")

        for _ in range(6):
            angle = random.random() * math.tau
            length = 17 + random.randint(0, 8)
            x0 = center + math.cos(angle) * 6
            y0 = center + math.sin(angle) * 6
            x1 = center + math.cos(angle) * length
            y1 = center + math.sin(angle) * length
            c.create_line(x0, y0, x1, y1, fill="#74f0ff", width=1)

    def draw_lightning(self, c):
        bolts = [
            [(17, 31), (28, 25), (24, 35), (34, 31), (29, 41)],
            [(62, 28), (52, 33), (57, 39), (48, 45)],
            [(22, 55), (31, 49), (28, 60), (36, 57)],
            [(58, 56), (49, 50), (52, 61), (43, 57)],
        ]
        flash = self.flash
        main = "#f7feff" if flash > 0.7 else "#6fe8ff"
        halo = "#2ea5ff"
        for bolt in bolts:
            self.draw_polyline(c, bolt, halo, 3)
            self.draw_polyline(c, bolt, main, 1)

        c.create_oval(14, 14, 66, 66, outline="#163544", width=1, dash=(2, 2))

    def draw_polyline(self, c, points, color, width):
        flat = [coord for point in points for coord in point]
        c.create_line(*flat, fill=color, width=width, joinstyle="round", capstyle="round")

    def draw_time_hint(self, c, now):
        s = now.strftime("%S")
        c.create_text(40, 72, text=s, fill="#aef8ff", font=("Consolas", 10, "bold"), anchor="s")

    def draw_close_hint(self, c):
        c.create_line(64, 16, 72, 24, fill="#ff8f8f", width=1)
        c.create_line(64, 24, 72, 16, fill="#ff8f8f", width=1)


if __name__ == "__main__":
    app = MechClock()
    app.mainloop()
