import queue
import json
import os
import threading
import time
import tkinter as tk
from collections import defaultdict
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

import cv2
from PIL import Image, ImageTk
from openpyxl import Workbook, load_workbook

import analitica_camara as analytics


VIDEO1_GATE_LINE = ((0.0, 0.55), (1.0, 0.55))


class CameraApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Analitica de webcam | Calibracion y vista previa")
        self.root.geometry("1120x760")
        self.root.minsize(900, 640)
        self.frames = queue.Queue(maxsize=1)
        self.stop_event = threading.Event()
        self.worker = None
        self.running = False
        self.closing = False
        self.session_id = 0
        self.camera = None
        self.video_path = None
        self.video_capture = None
        self.video_paused = False
        self.video_after_id = None
        self.video_tracks = {}
        self.video_last_analysis = {}
        self.video_frame_step = 3
        self.video_results = []
        self.video_age_groups = {}
        self.last_image = None
        self.model = None
        self.draw_mode = None
        self.gate_line = None
        self.detection_area = None
        self.track_point = {}
        self.crossed_tracks = set()
        self.last_frame_shape = None
        self.displayed_image_size = None
        self.last_frame = None
        self.drag_start = None
        self.drag_end = None
        self.pending_area = []
        self.preview_enabled = tk.BooleanVar(value=False)
        self.preview_started_at = None
        self.preview_timer_id = None
        self.settings_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config_interfaz.json")
        self.saved_settings = self._load_settings()
        self.gate_line = self._restore_points(self.saved_settings.get("gate_line"))
        self.detection_area = self._restore_points(self.saved_settings.get("detection_area"))
        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self.close)
        self.root.after(40, self._show_frame)

    def _build_ui(self):
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(1, weight=1)

        toolbar = ttk.Frame(self.root, padding=10)
        toolbar.grid(row=0, column=0, sticky="ew")
        for col in range(10):
            toolbar.columnconfigure(col, weight=0)
        ttk.Label(toolbar, text="Camara:").grid(row=0, column=0, padx=(0, 5))
        self.camera_var = tk.StringVar(value=str(self.saved_settings.get("camera_index", 0)))
        self.camera_box = ttk.Combobox(toolbar, textvariable=self.camera_var, state="readonly", width=22,
                                       values=("0 - Webcam predeterminada",))
        self.camera_box.grid(row=0, column=1)
        self.refresh_camera_button = ttk.Button(toolbar, text="Buscar", command=self.refresh_cameras)
        self.refresh_camera_button.grid(row=0, column=2, padx=(3, 8))
        ttk.Label(toolbar, text="Resolucion:").grid(row=0, column=3, padx=(6, 5))
        self.resolution_var = tk.StringVar(value=self.saved_settings.get("resolution", "640 x 360"))
        self.resolution_box = ttk.Combobox(
            toolbar, textvariable=self.resolution_var, state="readonly", width=12,
            values=("640 x 360", "854 x 480", "1280 x 720"),
        )
        self.resolution_box.grid(row=0, column=4)
        self.start_button = ttk.Button(toolbar, text="Iniciar analisis", command=self.start)
        self.start_button.grid(row=0, column=5, padx=(8, 5))
        self.stop_button = ttk.Button(toolbar, text="Detener", command=self.stop, state="disabled")
        self.stop_button.grid(row=0, column=6, padx=5)
        self.video_button = ttk.Button(toolbar, text="Elegir video", command=self.choose_video)
        self.video_button.grid(row=0, column=7, padx=(8, 5))
        self.play_button = ttk.Button(toolbar, text="Reproducir", command=self.play_video, state="disabled")
        self.play_button.grid(row=0, column=8, padx=5)
        self.pause_button = ttk.Button(toolbar, text="Pausar", command=self.pause_video, state="disabled")
        self.pause_button.grid(row=0, column=9, padx=5)
        self.stop_video_button = ttk.Button(toolbar, text="Detener video", command=self.stop_video, state="disabled")
        self.stop_video_button.grid(row=0, column=10, padx=5)
        self.export_video_button = ttk.Button(toolbar, text="Exportar Excel", command=self.export_video_results,
                                              state="disabled")
        self.export_video_button.grid(row=0, column=11, padx=5)
        self.preview_check = ttk.Checkbutton(toolbar, text="Vista previa", variable=self.preview_enabled,
                                             command=self._preview_toggled)
        self.preview_check.grid(row=0, column=12, padx=5)

        body = ttk.Panedwindow(self.root, orient=tk.HORIZONTAL)
        body.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 10))
        preview_frame = ttk.LabelFrame(body, text="Vista en vivo", padding=8)
        side = ttk.Frame(body, padding=(10, 0, 0, 0))
        body.add(preview_frame, weight=4)
        body.add(side, weight=1)
        preview_frame.rowconfigure(0, weight=1)
        preview_frame.columnconfigure(0, weight=1)
        self.preview = ttk.Label(preview_frame, text="Presiona ‘Iniciar analisis’ para abrir la webcam",
                                 anchor="center", background="#20252b", foreground="white")
        self.preview.grid(row=0, column=0, sticky="nsew")
        self.preview.bind("<ButtonPress-1>", self._calibration_press)
        self.preview.bind("<B1-Motion>", self._calibration_drag)
        self.preview.bind("<ButtonRelease-1>", self._calibration_release)
        self.preview.bind("<Double-Button-1>", self._finish_area)
        ttk.Label(preview_frame, text="Consejo: coloca la camara a la altura de los ojos y evita contraluz.").grid(
            row=1, column=0, sticky="w", pady=(8, 0)
        )
        self.video_var = tk.StringVar(value="Sin video de prueba seleccionado")
        ttk.Label(preview_frame, textvariable=self.video_var).grid(row=2, column=0, sticky="w", pady=(4, 0))
        gate_controls = ttk.Frame(preview_frame)
        gate_controls.grid(row=3, column=0, sticky="w", pady=(5, 0))
        ttk.Button(gate_controls, text="Dibujar linea", command=lambda: self._begin_drawing("line")).pack(side="left", padx=3)
        ttk.Button(gate_controls, text="Dibujar area variable", command=lambda: self._begin_drawing("area")).pack(side="left", padx=3)
        ttk.Button(gate_controls, text="Terminar area", command=self._finish_area).pack(side="left", padx=3)
        ttk.Button(gate_controls, text="Quitar filtro", command=self._clear_gate).pack(side="left", padx=3)
        initial_gate_status = ("Poligono y linea guardados: cruce activo" if self.gate_line and self.detection_area else
                               "Poligono guardado; falta dibujar linea" if self.detection_area else
                               "Linea guardada; falta dibujar poligono" if self.gate_line else
                               "Sin zona: dibuja poligono y linea")
        self.gate_status = tk.StringVar(value=initial_gate_status)
        ttk.Label(gate_controls, textvariable=self.gate_status).pack(side="left", padx=8)

        summary = ttk.LabelFrame(side, text="Lectura actual", padding=10)
        summary.pack(fill="x")
        self.status_var = tk.StringVar(value="Detenida")
        self.people_var = tk.StringVar(value="0 visibles")
        self.look_var = tk.StringVar(value="0 miradas detectadas")
        ttk.Label(summary, textvariable=self.status_var).pack(anchor="w", pady=3)
        ttk.Label(summary, textvariable=self.people_var).pack(anchor="w", pady=3)
        ttk.Label(summary, textvariable=self.look_var).pack(anchor="w", pady=3)

        guide = ttk.LabelFrame(side, text="Calibracion de angulo", padding=10)
        guide.pack(fill="x", pady=(10, 0))
        ttk.Label(guide, text=(
            "1. Ajusta fisicamente la webcam.\n\n"
            "2. Busca rostros completos, iluminados y sin inclinacion marcada.\n\n"
            "3. Observa si aparecen cuadros y ‘Camara: Si’ cuando la persona mira al lente.\n\n"
            "4. Elige la resolucion adecuada para tu equipo."
        ), wraplength=230, justify="left").pack(anchor="w")

        details = ttk.LabelFrame(side, text="Personas en escena", padding=6)
        details.pack(fill="both", expand=True, pady=(10, 0))
        self.tree = ttk.Treeview(details, columns=("edad", "grupo", "genero", "emocion", "mirada", "tiempo"),
                                 show="headings", height=8)
        for key, title, width in (("edad", "Edad", 42), ("grupo", "Grupo", 82), ("genero", "Genero", 60),
                                  ("emocion", "Emocion", 82), ("mirada", "A camara", 70),
                                  ("tiempo", "Segundos", 68)):
            self.tree.heading(key, text=title)
            self.tree.column(key, width=width, anchor="center")
        self.tree.pack(fill="both", expand=True)
        ttk.Label(side, text="El estimado de mirada es aproximado; no mide la direccion exacta de los ojos.",
                  wraplength=250, justify="left").pack(anchor="w", pady=(8, 0))
        self.refresh_cameras()
        self.preview_enabled.set(True)
        self.root.after(300, self.start)

    def _preview_toggled(self):
        if self.preview_enabled.get():
            self.preview_started_at = time.monotonic()
            if self.preview_timer_id is not None:
                self.root.after_cancel(self.preview_timer_id)
            self.preview_timer_id = self.root.after(15 * 60 * 1000, self._disable_preview_after_timeout)
        else:
            self.preview_started_at = None
            if self.preview_timer_id is not None:
                self.root.after_cancel(self.preview_timer_id)
                self.preview_timer_id = None

    def _disable_preview_after_timeout(self):
        if self.preview_enabled.get() and self.running:
            self.preview_enabled.set(False)
            self.preview_started_at = None
            self.preview_timer_id = None
            self.status_var.set("Analisis activo sin vista previa (limite de 15 minutos)")

    def refresh_cameras(self):
        """Busca indices de captura disponibles, sin dejar las camaras abiertas."""
        found = []
        for index in range(10):
            device = cv2.VideoCapture(index, cv2.CAP_DSHOW)
            if device.isOpened():
                found.append(f"{index} - Camara {index}")
            device.release()
        self.camera_box.configure(values=found or ("0 - No se detectaron camaras",))
        if found:
            current = str(self.saved_settings.get("camera_index", self.camera_var.get().split(" - ")[0]))
            selected = next((value for value in found if value.startswith(current + " - ")), found[0])
            self.camera_var.set(selected)
            self.saved_settings["camera_index"] = int(selected.split(" - ", 1)[0])
        else:
            self.camera_var.set("0 - No se detectaron camaras")

    def _selected_camera_index(self):
        return int(self.camera_var.get().split(" - ", 1)[0])

    def _begin_drawing(self, mode):
        if self.last_frame_shape is None:
            self.gate_status.set("Primero inicia la webcam o reproduce el video para ver la imagen")
            return
        self.draw_mode = mode
        self.drag_start = None
        self.drag_end = None
        self.pending_area = []
        self.gate_status.set("Arrastra sobre la imagen para dibujar la linea" if mode == "line"
                             else "Haz clic en cada vertice; doble clic o Terminar area para cerrar")

    def _clear_gate(self):
        self.draw_mode = None
        self.gate_line = None
        self.detection_area = None
        self.pending_area = []
        self.drag_start = None
        self.drag_end = None
        self.track_point.clear()
        self.crossed_tracks.clear()
        self._save_gate_settings()
        self.gate_status.set("Sin zona: dibuja poligono y linea")
        self._redraw_last_frame()

    def _event_to_normalized(self, event):
        if not self.displayed_image_size:
            return None
        image_w, image_h = self.displayed_image_size
        offset_x = max(0, (self.preview.winfo_width() - image_w) / 2)
        offset_y = max(0, (self.preview.winfo_height() - image_h) / 2)
        point = ((event.x - offset_x) / max(1, image_w),
                 (event.y - offset_y) / max(1, image_h))
        if not (0 <= point[0] <= 1 and 0 <= point[1] <= 1):
            return None
        return point

    def _calibration_press(self, event):
        if not self.draw_mode:
            return
        point = self._event_to_normalized(event)
        if point is None:
            self.gate_status.set("No hay imagen visible; activa Vista previa o reproduce un video")
            return
        if self.draw_mode == "area":
            self.pending_area.append(point)
            self._redraw_last_frame()
            self.gate_status.set(f"Area: {len(self.pending_area)} vertices; doble clic o Terminar area")
            return
        self.drag_start = point
        self.drag_end = point

    def _calibration_drag(self, event):
        if self.draw_mode == "area" and self.pending_area:
            self.drag_end = self._event_to_normalized(event)
            self._redraw_last_frame()
            return
        if self.draw_mode and self.drag_start is not None:
            self.drag_end = self._event_to_normalized(event) or self.drag_end
            self._redraw_last_frame()

    def _calibration_release(self, event):
        if self.draw_mode == "area":
            self.drag_end = None
            return
        if not self.draw_mode or self.drag_start is None:
            return
        self.drag_end = self._event_to_normalized(event) or self.drag_end
        if self.drag_end is None:
            self.drag_start = None
            return
        if self.draw_mode == "line":
            self.gate_line = (self.drag_start, self.drag_end)
            self._save_gate_settings()
            self.gate_status.set("Poligono y linea guardados: cruce activo" if self.detection_area else
                                 "Linea guardada; falta dibujar poligono")
        self.draw_mode = None
        self.drag_start = None
        self.drag_end = None
        self.track_point.clear()
        self.crossed_tracks.clear()
        self._redraw_last_frame()

    def _finish_area(self, event=None):
        if self.draw_mode != "area" or len(self.pending_area) < 3:
            if self.draw_mode == "area":
                self.gate_status.set("El area necesita al menos 3 vertices")
            return
        self.detection_area = tuple(self.pending_area)
        self.pending_area = []
        self.draw_mode = None
        self.drag_end = None
        self._save_gate_settings()
        self.track_point.clear()
        self.crossed_tracks.clear()
        self.gate_status.set("Poligono y linea guardados: cruce activo" if self.gate_line else
                             "Poligono guardado; falta dibujar linea")
        self._redraw_last_frame()

    def _redraw_last_frame(self):
        if self.last_frame is not None:
            self._display_frame(self.last_frame, 0, 0, [], self.status_var.get())

    def _crossing_allowed(self, track_id, box, frame_shape):
        if self.gate_line is None or self.detection_area is None:
            return False
        point = self._gate_point(box, frame_shape)
        previous = self.track_point.get(track_id)
        self.track_point[track_id] = point
        crossing = self._segment_crossing(previous, point, self.gate_line)
        inside_area = self._point_in_polygon(point, self.detection_area)
        if crossing is not None and inside_area and self._point_in_polygon(crossing, self.detection_area):
            self.crossed_tracks.add(track_id)
        return track_id in self.crossed_tracks and inside_area

    @staticmethod
    def _segment_crossing(previous, current, line):
        if previous is None:
            return None
        (ax, ay), (bx, by) = line
        px, py = previous
        qx, qy = current
        dx, dy = qx - px, qy - py
        denominator = (bx - ax) * dy - (by - ay) * dx
        if abs(denominator) < 1e-9 or abs(dx) + abs(dy) < 0.002:
            return None
        line_fraction = ((px - ax) * dy - (py - ay) * dx) / denominator
        motion_fraction = ((px - ax) * (by - ay) - (py - ay) * (bx - ax)) / denominator
        if 0 <= line_fraction <= 1 and 0 <= motion_fraction <= 1:
            return (ax + line_fraction * (bx - ax), ay + line_fraction * (by - ay))
        return None

    @staticmethod
    def _gate_point(box, frame_shape):
        """Use the person's foot point for the zone and crossing gate."""
        h, w = frame_shape[:2]
        foot_x = (box[0] + box[2]) / 2
        foot_y = box[3]
        return foot_x / max(1, w), foot_y / max(1, h)

    @staticmethod
    def _point_in_polygon(point, polygon):
        x, y = point
        inside = False
        j = len(polygon) - 1
        for i, (xi, yi) in enumerate(polygon):
            xj, yj = polygon[j]
            if (yi > y) != (yj > y):
                crossing_x = (xj - xi) * (y - yi) / ((yj - yi) or 1e-12) + xi
                if x < crossing_x:
                    inside = not inside
            j = i
        return inside

    def _load_settings(self):
        try:
            with open(self.settings_path, "r", encoding="utf-8") as settings_file:
                settings = json.load(settings_file)
            if not isinstance(settings, dict):
                return {}
            return settings
        except (OSError, ValueError):
            return {}

    def _save_settings(self, camera_index, resolution):
        settings = self._load_settings()
        settings.update({"camera_index": camera_index, "resolution": resolution})
        try:
            with open(self.settings_path, "w", encoding="utf-8") as settings_file:
                json.dump(settings, settings_file, indent=2)
            self.saved_settings = settings
        except OSError as exc:
            self.status_var.set(f"No se pudo guardar la configuracion: {exc}")

    @staticmethod
    def _restore_points(value):
        if not isinstance(value, list) or len(value) < 2:
            return None
        try:
            points = tuple((float(p[0]), float(p[1])) for p in value)
            if any(not (0 <= x <= 1 and 0 <= y <= 1) for x, y in points):
                return None
            return points
        except (TypeError, ValueError, IndexError):
            return None

    def _save_gate_settings(self):
        settings = self._load_settings()
        settings["gate_line"] = self.gate_line
        settings["detection_area"] = self.detection_area
        try:
            with open(self.settings_path, "w", encoding="utf-8") as settings_file:
                json.dump(settings, settings_file, indent=2)
            self.saved_settings = settings
        except OSError as exc:
            self.gate_status.set(f"No se pudo guardar la zona: {exc}")

    def start(self):
        if self.running:
            return
        self._stop_video()
        try:
            camera_index = self._selected_camera_index()
            width, height = map(int, self.resolution_var.get().replace(" ", "").split("x"))
        except ValueError:
            messagebox.showerror("Configuracion", "Revisa el numero de camara y la resolucion.")
            return
        self.session_id += 1
        session_id = self.session_id
        self.running = True
        self.stop_event.clear()
        if self.preview_enabled.get():
            self.preview_started_at = time.monotonic()
            if self.preview_timer_id is not None:
                self.root.after_cancel(self.preview_timer_id)
            self.preview_timer_id = self.root.after(15 * 60 * 1000, self._disable_preview_after_timeout)
        self.start_button.configure(state="disabled")
        self.stop_button.configure(state="normal")
        selected = next((value for value in self.camera_box.cget("values")
                         if value.startswith(f"{camera_index} - ")), f"{camera_index} - Camara {camera_index}")
        self.camera_var.set(selected)
        self._save_settings(camera_index, self.resolution_var.get())
        self.status_var.set("Cargando modelo...")
        self.model = None
        try:
            analytics.ensure_workbook(analytics.OUTPUT_FILE)
        except Exception as exc:
            self.running = False
            self.start_button.configure(state="normal")
            self.stop_button.configure(state="disabled")
            messagebox.showerror("Archivo de resultados", f"No se pudo preparar detecciones.xlsx:\n{exc}")
            return
        self.worker = threading.Thread(target=self._analyze, args=(session_id, camera_index, width, height), daemon=True)
        self.worker.start()

    def stop(self):
        if self.running:
            self.stop_event.set()
            if self.preview_timer_id is not None:
                self.root.after_cancel(self.preview_timer_id)
                self.preview_timer_id = None
            self.status_var.set("Deteniendo...")
            self.stop_button.configure(state="disabled")

    def choose_video(self):
        path = filedialog.askopenfilename(
            title="Seleccionar video de prueba",
            filetypes=[("Videos", "*.mp4 *.avi *.mov *.mkv *.wmv"), ("Todos los archivos", "*.*")],
        )
        if path:
            self._stop_video()
            self.video_path = path
            self.video_var.set(path)
            self.play_button.configure(state="normal")
            self.status_var.set("Video listo para simular")

    def play_video(self):
        if self.running:
            messagebox.showinfo("Analisis activo", "Deten primero el analisis de webcam.")
            return
        if not self.video_path:
            return
        self._stop_video()
        if (self.gate_line is None and self.detection_area is not None
                and os.path.basename(self.video_path).casefold() == "video1.mp4"):
            self.gate_line = VIDEO1_GATE_LINE
            self.track_point.clear()
            self.crossed_tracks.clear()
            self._save_gate_settings()
            self.gate_status.set("Linea de Video1 restaurada; cruce activo dentro del poligono")
        self.status_var.set("Cargando modelo para el video...")
        self.model = analytics.YOLO(analytics.MODEL_NAME)
        self.video_capture = cv2.VideoCapture(self.video_path)
        if not self.video_capture.isOpened():
            self._stop_video()
            messagebox.showerror("Video", "No se pudo abrir el video seleccionado.")
            return
        self.video_tracks = {}
        self.video_last_analysis = {}
        self.video_results = []
        self.video_age_groups = {}
        self.track_point.clear()
        self.crossed_tracks.clear()
        self.video_frame_step = max(1, round((self.video_capture.get(cv2.CAP_PROP_FPS) or 25) / 5))
        self.export_video_button.configure(state="disabled")
        self.video_paused = False
        self.pause_button.configure(text="Pausar", state="normal")
        self.stop_video_button.configure(state="normal")
        self.export_video_button.configure(state="disabled")
        self.status_var.set("Simulacion de video")
        self._play_video_frame()

    def pause_video(self):
        if self.video_capture is None:
            return
        self.video_paused = not self.video_paused
        self.pause_button.configure(text="Continuar" if self.video_paused else "Pausar")
        if not self.video_paused:
            self._play_video_frame()

    def _play_video_frame(self):
        if self.video_capture is None or self.video_paused:
            return
        ok, frame = self.video_capture.read()
        if not ok:
            self._stop_video()
            self.status_var.set("Video terminado; presiona Reproducir para reiniciar")
            self.stop_video_button.configure(state="disabled")
            self.export_video_button.configure(state="normal" if self.video_results else "disabled")
            return
        fps = self.video_capture.get(cv2.CAP_PROP_FPS) or 25
        frame_index = int(self.video_capture.get(cv2.CAP_PROP_POS_FRAMES)) - 1
        video_time = frame_index / fps
        # Process every third frame for person detection; show the processed frame at
        # its original video timestamp. This lowers CPU cost without resizing pixels.
        if frame_index % self.video_frame_step:
            self.video_after_id = self.root.after(1, self._play_video_frame)
            return
        if self.gate_line is None or self.detection_area is None:
            cv2.putText(frame, "SIN CONTEO: dibuja poligono y linea", (12, 30),
                        cv2.FONT_HERSHEY_SIMPLEX, 0.7, (0, 255, 255), 2)
            self._display_frame(frame, 0, 0, [], "Sin conteo: falta poligono o linea")
            self.video_after_id = self.root.after(max(1, int(1000 * self.video_frame_step / fps)),
                                                  self._play_video_frame)
            return
        now = video_time
        people = analytics.tracked_people(self.model, frame)
        rows, looks, visible = [], 0, 0
        for box, confidence, track_id in people:
            if track_id not in self.video_tracks:
                self.video_tracks[track_id] = {"analysis": {}, "gaze": False,
                                               "gaze_seconds": 0.0, "last_gaze_sample": None}
            info = self.video_tracks[track_id]
            info["last_seen"] = now
            allowed = self._crossing_allowed(track_id, box, frame.shape)
            if not allowed:
                continue
            visible += 1
            if now >= info.get("next_analysis_at", float("-inf")):
                analysis = analytics.analyze_face(frame, box) or {}
                gaze, _ = analytics.estimate_camera_gaze(analysis, box)
                previous_sample = self.video_last_analysis.get(track_id)
                if gaze and previous_sample is not None:
                    info["gaze_seconds"] += min(analytics.ANALYZE_EVERY_SECONDS,
                                                 max(0.0, now - previous_sample))
                info["analysis"], info["gaze"] = analysis, gaze
                self.video_last_analysis[track_id] = now
                info["next_analysis_at"] = now + analytics.analysis_retry_seconds(analysis)
                age = analysis.get("age", "")
                age_group = self._age_group(age)
                self.video_age_groups[track_id] = age_group
                self.video_results.append({
                    "second": round(video_time, 2), "id": track_id, "age": age,
                    "age_group": age_group, "gender": analysis.get("gender", ""),
                    "gender_confidence": analysis.get("gender_confidence", ""),
                    "emotion": analysis.get("emotion", ""), "looking": "Si" if gaze else "No",
                    "gaze_seconds": round(info["gaze_seconds"], 2),
                })
            analysis, gaze = info["analysis"], info["gaze"]
            looks += int(gaze)
            x1, y1, x2, y2 = box
            color = (0, 220, 0) if gaze else (0, 200, 255)
            cv2.rectangle(frame, (x1, y1), (x2, y2), color, 2)
            label = f"ID {track_id} | {analysis.get('gender', '?')} | {analysis.get('age', '?')} | {analysis.get('emotion', '?')} | Camara: {'Si' if gaze else 'No'}"
            cv2.putText(frame, label, (x1, max(20, y1 - 7)), cv2.FONT_HERSHEY_SIMPLEX, 0.42, color, 1)
            rows.append((str(track_id), str(analysis.get("age", "")), self.video_age_groups.get(track_id, ""),
                         str(analysis.get("gender", "")), str(analysis.get("emotion", "")), "Si" if gaze else "No",
                         f"{info['gaze_seconds']:.1f}"))
        self.video_tracks = {tid: info for tid, info in self.video_tracks.items()
                             if now - info["last_seen"] <= analytics.TRACK_REIDENTIFY_SECONDS}
        cv2.putText(frame, f"Video | Visibles: {visible} | Mirando a camara: {looks}", (12, 25),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.65, (0, 255, 255), 2)
        self._display_frame(frame, visible, looks, rows, "Simulacion de video")
        self.export_video_button.configure(state="normal" if self.video_results else "disabled")
        self.video_after_id = self.root.after(max(1, int(1000 * self.video_frame_step / fps)),
                                              self._play_video_frame)

    def _stop_video(self):
        if self.video_after_id is not None:
            self.root.after_cancel(self.video_after_id)
            self.video_after_id = None
        if self.video_capture is not None:
            self.video_capture.release()
            self.video_capture = None
        self.video_paused = False
        self.pause_button.configure(text="Pausar", state="disabled")

    def stop_video(self):
        if self.video_capture is not None:
            self._stop_video()
            self.status_var.set("Simulacion detenida")
        self.stop_video_button.configure(state="disabled")
        self.export_video_button.configure(state="normal" if self.video_results else "disabled")

    @staticmethod
    def _age_group(age):
        if not isinstance(age, (int, float)):
            return "No estimada"
        if age < 13:
            return "Nino/a"
        if age < 18:
            return "Adolescente"
        if age < 60:
            return "Adulto/a"
        return "Adulto mayor"

    def export_video_results(self):
        if not self.video_results:
            messagebox.showinfo("Exportar", "No hay resultados de simulacion para exportar.")
            return
        from openpyxl import Workbook

        path = filedialog.asksaveasfilename(
            title="Exportar resultados de simulacion", defaultextension=".xlsx",
            initialfile="resultados_simulacion.xlsx", filetypes=[("Excel", "*.xlsx")],
        )
        if not path:
            return
        wb = Workbook()
        detail = wb.active
        detail.title = "Muestras"
        detail.append(["Segundo", "ID", "Edad estimada", "Grupo de edad", "Genero aparente", "Confianza genero (%)",
                       "Emocion", "Mira a camara", "Tiempo mirando acumulado (s)"])
        for sample in self.video_results:
            detail.append([sample[key] for key in (
                "second", "id", "age", "age_group", "gender", "gender_confidence", "emotion", "looking", "gaze_seconds")])

        summary = wb.create_sheet("Resumen")
        summary.append(["ID", "Edad mediana estimada", "Grupo de edad", "Genero aparente", "Confianza genero (%)",
                        "Emocion dominante", "Tiempo mirando a camara (s)"])
        by_id = defaultdict(list)
        for sample in self.video_results:
            by_id[sample["id"]].append(sample)
        for track_id, samples in sorted(by_id.items()):
            ages = sorted(s["age"] for s in samples if isinstance(s["age"], (int, float)))
            age = ages[len(ages) // 2] if ages else ""
            emotions = [s["emotion"] for s in samples if s["emotion"]]
            gender_votes = defaultdict(float)
            for sample in samples:
                if sample["gender"] and isinstance(sample["gender_confidence"], (int, float)):
                    gender_votes[sample["gender"]] += sample["gender_confidence"]
            gender = analytics.stable_gender(gender_votes)
            gender_confidences = [s["gender_confidence"] for s in samples
                                  if isinstance(s["gender_confidence"], (int, float))]
            gender_confidence = (round(sum(gender_confidences) / len(gender_confidences), 1)
                                 if gender_confidences and gender != "No concluyente" else "")
            emotion = max(set(emotions), key=emotions.count) if emotions else ""
            summary.append([track_id, age, self._age_group(age), gender, gender_confidence, emotion,
                            max(s["gaze_seconds"] for s in samples)])

        for sheet in wb.worksheets:
            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions
            for column in sheet.columns:
                sheet.column_dimensions[column[0].column_letter].width = min(
                    42, max(len(str(cell.value or "")) for cell in column) + 2)
        try:
            wb.save(path)
        except OSError as exc:
            messagebox.showerror("Exportar", f"No se pudo guardar el archivo:\n{exc}")
            return
        messagebox.showinfo("Exportacion completa", f"Resultados guardados en:\n{path}")

    def _display_frame(self, frame, visible, looks, rows, status):
        self.last_frame = frame.copy()
        self.status_var.set(status)
        self.people_var.set(f"{visible} personas visibles")
        self.look_var.set(f"{looks} mirando a camara")
        existing = set(self.tree.get_children())
        wanted = {row[0] for row in rows}
        for iid in existing - wanted:
            self.tree.delete(iid)
        for row in rows:
            if self.tree.exists(row[0]):
                self.tree.item(row[0], values=row[1:])
            else:
                self.tree.insert("", "end", iid=row[0], values=row[1:])
        rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        image = Image.fromarray(rgb)
        image.thumbnail((840, 620), Image.Resampling.LANCZOS)
        self.last_frame_shape = frame.shape[:2]
        self.displayed_image_size = image.size
        from PIL import ImageDraw
        draw = ImageDraw.Draw(image)
        h, w = frame.shape[:2]
        if self.detection_area is not None:
            polygon = [(x * image.width, y * image.height) for x, y in self.detection_area]
            draw.polygon(polygon, outline="cyan", width=3)
        if self.gate_line is not None:
            (x1, y1), (x2, y2) = self.gate_line
            draw.line((x1 * image.width, y1 * image.height, x2 * image.width, y2 * image.height),
                      fill="yellow", width=4)
        if self.draw_mode and self.drag_start and self.drag_end:
            x1, y1 = self.drag_start
            x2, y2 = self.drag_end
            if self.draw_mode == "line":
                draw.line((x1 * image.width, y1 * image.height, x2 * image.width, y2 * image.height),
                          fill="red", width=4)
            else:
                draw.rectangle((min(x1, x2) * image.width, min(y1, y2) * image.height,
                                max(x1, x2) * image.width, max(y1, y2) * image.height),
                               outline="red", width=3)
        if self.draw_mode == "area" and self.pending_area:
            points = [(x * image.width, y * image.height) for x, y in self.pending_area]
            if self.drag_end:
                points.append((self.drag_end[0] * image.width, self.drag_end[1] * image.height))
            if len(points) >= 2:
                draw.line(points, fill="red", width=3)
            for px, py in points:
                draw.ellipse((px - 4, py - 4, px + 4, py + 4), fill="yellow")
        self.last_image = ImageTk.PhotoImage(image)
        self.preview.configure(image=self.last_image, text="")

    def _publish(self, frame, visible, looks, rows, status="En vivo", session_id=None):
        if self.closing or (session_id is not None and session_id != self.session_id):
            return
        try:
            while True:
                self.frames.get_nowait()
        except queue.Empty:
            pass
        self.frames.put((frame.copy() if frame is not None else None, visible, looks, rows, status,
                         self.session_id if session_id is None else session_id))

    def _analyze(self, session_id, camera_index, width, height):
        camera = None
        try:
            if self.model is None:
                self.model = analytics.YOLO(analytics.MODEL_NAME)
            camera = cv2.VideoCapture(camera_index, cv2.CAP_DSHOW)
            camera.set(cv2.CAP_PROP_FRAME_WIDTH, width)
            camera.set(cv2.CAP_PROP_FRAME_HEIGHT, height)
            camera.set(cv2.CAP_PROP_BUFFERSIZE, 1)
            if not camera.isOpened():
                raise RuntimeError(f"No se pudo abrir la camara {camera_index}.")

            tracks, last_analysis = {}, {}
            self.track_point.clear()
            self.crossed_tracks.clear()
            stats = defaultdict(lambda: {"ages": [], "genders": [], "emotions": [], "looks": 0,
                                         "samples": 0, "gaze_seconds": 0.0})
            id_offset = analytics.next_detection_id(analytics.OUTPUT_FILE) - 1
            while not self.stop_event.is_set() and not self.closing:
                ok, frame = camera.read()
                if not ok:
                    raise RuntimeError("No se pudo leer la imagen de la webcam.")
                now = time.time()
                if self.stop_event.is_set() or self.closing:
                    break
                # Publish the raw camera image before inference so calibration is
                # available even when YOLO/DeepFace takes several seconds.
                if self.preview_enabled.get():
                    self._publish(frame, 0, 0, [], "Vista de camara activa", session_id)
                if self.gate_line is None or self.detection_area is None:
                    self._publish(frame if self.preview_enabled.get() else None, 0, 0, [],
                                  "Sin conteo: falta poligono o linea", session_id)
                    continue
                people = analytics.tracked_people(self.model, frame)
                visible, looks, rows = 0, 0, []
                for box, confidence, tracker_id in people:
                    track_id = id_offset + tracker_id
                    if track_id not in tracks:
                        tracks[track_id] = {"analysis": {}, "gaze": False,
                                            "gaze_seconds": 0.0}
                    info = tracks[track_id]
                    info["last_seen"] = now
                    allowed = self._crossing_allowed(track_id, box, frame.shape)
                    if not allowed:
                        continue
                    visible += 1
                    if now >= info.get("next_analysis_at", float("-inf")):
                        analysis = analytics.analyze_face(frame, box) or {}
                        gaze, _ = analytics.estimate_camera_gaze(analysis, box)
                        previous_sample = last_analysis.get(track_id)
                        if gaze and previous_sample is not None:
                            stats[track_id]["gaze_seconds"] += min(
                                analytics.ANALYZE_EVERY_SECONDS,
                                max(0.0, now - previous_sample),
                            )
                        info["analysis"], info["gaze"] = analysis, gaze
                        analytics.update_stats(stats[track_id], analysis, gaze)
                        last_analysis[track_id] = now
                        info["next_analysis_at"] = now + analytics.analysis_retry_seconds(analysis)
                        try:
                            dt = datetime.now()
                            analytics.append_detection_record(analytics.OUTPUT_FILE, {
                                "Fecha": dt.strftime("%Y-%m-%d"),
                                "Hora": dt.strftime("%H:%M:%S"),
                                "ID seguimiento": track_id,
                                "Confianza persona": round(confidence, 3),
                                "Edad estimada": analysis.get("age", ""),
                                "Genero aparente": analysis.get("gender", ""),
                                "Estado emocional": analysis.get("emotion", ""),
                                "Confianza emocion": analysis.get("emotion_score", ""),
                                "Vio a camara": "Si" if gaze else "No",
                                "Tiempo mirando a camara (s)": round(stats[track_id]["gaze_seconds"], 1),
                                "Confianza mirada": "",
                                "X": box[0], "Y": box[1],
                                "Ancho": box[2] - box[0], "Alto": box[3] - box[1],
                            })
                        except Exception as exc:
                            raise RuntimeError(
                                "No se pudo guardar detecciones.xlsx. Cierra el archivo en Excel "
                                f"y vuelve a iniciar el analisis. Detalle: {exc}"
                            ) from exc
                    a = info["analysis"]
                    gaze = info["gaze"]
                    looks += int(gaze)
                    x1, y1, x2, y2 = box
                    color = (0, 220, 0) if gaze else (0, 200, 255)
                    cv2.rectangle(frame, (x1, y1), (x2, y2), color, 2)
                    label = f"ID {track_id} | {a.get('gender', '?')} | {a.get('age', '?')} | {a.get('emotion', '?')} | Camara: {'Si' if gaze else 'No'}"
                    cv2.putText(frame, label, (x1, max(20, y1 - 7)), cv2.FONT_HERSHEY_SIMPLEX, 0.42, color, 1)
                    rows.append((str(track_id), str(a.get("age", "")), str(a.get("gender", "")),
                                 str(a.get("emotion", "")), "Si" if gaze else "No",
                                 f"{stats[track_id]['gaze_seconds']:.1f}"))
                tracks = {tid: info for tid, info in tracks.items()
                          if now - info.get("last_seen", now) <= analytics.TRACK_REIDENTIFY_SECONDS}
                cv2.putText(frame, f"Visibles: {visible} | Mirando a camara: {looks}", (12, 25),
                            cv2.FONT_HERSHEY_SIMPLEX, 0.65, (0, 255, 255), 2)
                if self.preview_enabled.get():
                    self._publish(frame, visible, looks, rows, "En vivo", session_id)
                else:
                    self._publish(None, visible, looks, rows, "Analizando sin vista previa", session_id)
            self._publish(None, 0, 0, [], "Detenida", session_id)
        except Exception as exc:
            self._publish(None, 0, 0, [], f"Error: {exc}", session_id)
        finally:
            if camera is not None:
                camera.release()

    def _show_frame(self):
        if self.closing:
            return
        try:
            while True:
                item = self.frames.get_nowait()
                frame, visible, looks, rows, status, session_id = item
                if session_id != self.session_id:
                    continue
                self.status_var.set(status)
                self.people_var.set(f"{visible} personas visibles")
                self.look_var.set(f"{looks} mirando a camara")
                existing = set(self.tree.get_children())
                wanted = {row[0] for row in rows}
                for iid in existing - wanted:
                    self.tree.delete(iid)
                for row in rows:
                    if self.tree.exists(row[0]):
                        self.tree.item(row[0], values=row[1:])
                    else:
                        self.tree.insert("", "end", iid=row[0], values=row[1:])
                if frame is None:
                    if status != "Detenida" and not status.startswith("Error:"):
                        continue
                    self.running = False
                    self.start_button.configure(state="normal")
                    self.stop_button.configure(state="disabled")
                    self.worker = None
                    if status.startswith("Error:"):
                        messagebox.showerror("Error de analisis", status[6:].strip())
                    continue
                self._display_frame(frame, visible, looks, rows, status)
        except queue.Empty:
            pass
        if not self.closing:
            self.root.after(40, self._show_frame)

    def close(self):
        self.closing = True
        self.stop_event.set()
        if self.preview_timer_id is not None:
            self.root.after_cancel(self.preview_timer_id)
            self.preview_timer_id = None
        self._stop_video()
        self.root.destroy()


def main():
    root = tk.Tk()
    CameraApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
