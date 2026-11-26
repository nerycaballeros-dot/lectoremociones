import argparse
import os
import threading
import time
from collections import Counter, defaultdict
from datetime import datetime

import cv2
from deepface import DeepFace
from openpyxl import Workbook, load_workbook
from ultralytics import YOLO


CAMERA_INDEX = 0
OUTPUT_FILE = "detecciones.xlsx"
DETECTION_HEADERS = [
    "Fecha", "Hora", "ID seguimiento", "Confianza persona", "Edad estimada",
    "Genero aparente", "Estado emocional", "Confianza emocion", "Vio a camara",
    "Tiempo mirando a camara (s)", "Confianza mirada", "X", "Y", "Ancho", "Alto",
    "Evidencia",
]
MODEL_NAME = "yolo11n.pt"
ANALYZE_EVERY_SECONDS = 2.0
DETECTION_INTERVAL_SECONDS = 0.2
MIN_CONFIDENCE = 0.35
DETECTION_IMAGE_SIZE = 640
FACE_MODEL = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                          "face_detection_yunet_2023mar.onnx")
AGE_GROUP_MODEL = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                               "age_googlenet.onnx")
_face_detector_local = threading.local()
TRACK_MAX_DISTANCE = 220
TRACK_TIMEOUT_SECONDS = 2.0
TRACK_REIDENTIFY_SECONDS = 10.0
FRAME_WIDTH = 640
FRAME_HEIGHT = 360


def reportable_analysis(analysis):
    """Keep measured adults and age-confirmed children in exported results."""
    age = analysis.get("age", "")
    if not analysis.get("emotion") or analysis["emotion"] == "No concluyente":
        return False
    if age == "0-12":
        return True
    return (isinstance(age, (int, float)) and not isinstance(age, bool)
            and analysis.get("gender") in ("Man", "Woman"))


def reportable_record(record):
    """Normalize child unknowns and reject inconclusive spreadsheet rows."""
    record = dict(record)
    if not reportable_analysis({"age": record.get("Edad estimada"),
                                "gender": record.get("Genero aparente"),
                                "emotion": record.get("Estado emocional")}):
        return None
    if record["Edad estimada"] == "0-12":
        if record.get("Genero aparente") not in ("Man", "Woman"):
            record["Genero aparente"] = ""
        if record.get("Vio a camara") not in ("Si", "No"):
            record["Vio a camara"] = ""
    elif record.get("Vio a camara") not in ("Si", "No"):
        return None
    return record


def rebuild_detection_summary(workbook):
    if "Resumen" in workbook.sheetnames:
        del workbook["Resumen"]
    summary = workbook.create_sheet("Resumen", 0)
    summary.append(["ID", "Edad estimada", "Grupo de edad", "Genero aparente",
                    "Estado emocional", "Vio a camara", "Tiempo mirando a camara (s)",
                    "Evidencia"])
    sheet = workbook["Detecciones"]
    headers = {cell.value: cell.column - 1 for cell in sheet[1] if cell.value}
    for row in sheet.iter_rows(min_row=2, values_only=True):
        record = {name: row[index] for name, index in headers.items() if index < len(row)}
        record = reportable_record(record)
        if record is None:
            continue
        age = record["Edad estimada"]
        group = ("Nino/a" if age == "0-12" or age < 13 else
                 "Adolescente" if age < 18 else "Adulto/a" if age < 60 else "Adulto mayor")
        summary.append([record.get("ID seguimiento"), age, group,
                        record.get("Genero aparente"), record.get("Estado emocional"),
                        record.get("Vio a camara"), record.get("Tiempo mirando a camara (s)"),
                        record.get("Evidencia")])
    summary.freeze_panes = "A2"
    summary.auto_filter.ref = summary.dimensions


def ensure_workbook(path):
    wb = load_workbook(path) if os.path.exists(path) else Workbook()
    ws = wb["Detecciones"] if "Detecciones" in wb.sheetnames else wb.active
    ws.title = "Detecciones"
    old_headers = [cell.value for cell in ws[1]]
    old_rows = list(ws.iter_rows(min_row=2, values_only=True)) if ws.max_row > 1 else []
    old_index = {name: i for i, name in enumerate(old_headers) if name}
    ws.delete_rows(1, ws.max_row)
    ws.append(DETECTION_HEADERS)
    for old_row in old_rows:
        values = {name: old_row[i] for name, i in old_index.items() if i < len(old_row)}
        values = reportable_record(values)
        if values is not None:
            ws.append([values.get(name, "") for name in DETECTION_HEADERS])
    ws.freeze_panes = "A2"
    rebuild_detection_summary(wb)
    wb.save(path)


def append_detection(path, row):
    wb = load_workbook(path)
    ws = wb["Detecciones"]
    ws.append(row)
    wb.save(path)


def append_detection_record(path, record):
    record = reportable_record(record)
    if record is None:
        return False
    wb = load_workbook(path)
    ws = wb["Detecciones"]
    headers = {cell.value: cell.column for cell in ws[1] if cell.value}
    track_col = headers.get("ID seguimiento")
    existing_row = None
    if track_col:
        for row_index in range(ws.max_row, 1, -1):
            if ws.cell(row_index, track_col).value == record.get("ID seguimiento"):
                existing_row = row_index
                break
    if existing_row is None:
        existing_row = ws.max_row + 1
    for header in DETECTION_HEADERS:
        column = headers.get(header)
        if column:
            ws.cell(existing_row, column, record.get(header, ""))
    rebuild_detection_summary(wb)
    wb.save(path)
    return True


def next_detection_id(path):
    ensure_workbook(path)
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb["Detecciones"]
    headers = {cell.value: cell.column for cell in ws[1] if cell.value}
    id_col = headers["ID seguimiento"]
    max_id = max((ws.cell(row, id_col).value or 0 for row in range(2, ws.max_row + 1)
                  if isinstance(ws.cell(row, id_col).value, int)), default=0)
    wb.close()
    return max_id + 1


def center(box):
    return ((box[0] + box[2]) // 2, (box[1] + box[3]) // 2)


def distance(a, b):
    return ((a[0] - b[0]) ** 2 + (a[1] - b[1]) ** 2) ** 0.5


def tracked_people(model, frame):
    """Return person boxes, joining short tracker fragments by position."""
    result = model.track(frame, classes=[0], conf=MIN_CONFIDENCE,
                         imgsz=DETECTION_IMAGE_SIZE, tracker="bytetrack.yaml",
                         persist=True, verbose=False)[0]
    boxes = result.boxes
    if boxes is None or boxes.id is None:
        return []
    if not hasattr(model, "_stable_tracks"):
        model._stable_tracks = {}
        model._raw_to_stable = {}
        model._stable_next_id = 1
        model._stable_frame = 0
    model._stable_frame += 1
    used = set()
    people = []
    for raw_box, confidence, raw_id in zip(boxes.xyxy.cpu().tolist(),
                                           boxes.conf.cpu().tolist(),
                                           boxes.id.int().cpu().tolist()):
        box = tuple(map(int, raw_box))
        point = center(box)
        stable_id = model._raw_to_stable.get(raw_id)
        if stable_id is None or stable_id in used:
            candidates = [(distance(point, info["center"]), candidate_id)
                          for candidate_id, info in model._stable_tracks.items()
                          if candidate_id not in used
                          and model._stable_frame - info["frame"] <= 10]
            best_distance, candidate_id = min(candidates, default=(float("inf"), None))
            max_distance = max(80, 0.65 * (box[3] - box[1]))
            if candidate_id is not None and best_distance <= max_distance:
                stable_id = candidate_id
            else:
                stable_id = model._stable_next_id
                model._stable_next_id += 1
            model._raw_to_stable[raw_id] = stable_id
        model._stable_tracks[stable_id] = {"center": point, "frame": model._stable_frame}
        used.add(stable_id)
        people.append((box, float(confidence), stable_id))
    return people


def analyze_face(frame, box):
    """DeepFace recibe el recorte de persona, igual que en la prueba Video1."""
    x1, y1, x2, y2 = box
    h, w = frame.shape[:2]
    crop = frame[max(0, y1):min(h, y2), max(0, x1):min(w, x2)]
    if crop.size == 0:
        return None
    try:
        # Focus on the upper body so the face detector gets fewer irrelevant
        # pixels and a larger face than when it scans the full-body box.
        face_search = crop[:max(1, int(crop.shape[0] * 0.55)), :]
        face_h, face_w = face_search.shape[:2]
        if face_w < 32 or face_h < 32:
            raise ValueError("Recorte demasiado pequeno para encontrar un rostro")
        detector = getattr(_face_detector_local, "detector", None)
        if detector is None:
            detector = cv2.FaceDetectorYN_create(FACE_MODEL, "", (face_w, face_h),
                                                 score_threshold=0.65)
            _face_detector_local.detector = detector
        else:
            detector.setInputSize((face_w, face_h))
        _, faces = detector.detect(face_search)
        if faces is None:
            raise ValueError("Face could not be detected")
        detected = max(faces, key=lambda item: float(item[14]) * item[2] * item[3])
        fx, fy, fw, fh = (int(value) for value in detected[:4])
        if fw < 20 or fh < 20:
            raise ValueError("Face could not be detected")
        pad = max(4, int(max(fw, fh) * 0.2))
        face = face_search[max(0, fy-pad):min(face_h, fy+fh+pad),
                           max(0, fx-pad):min(face_w, fx+fw+pad)]
        child_probability = child_age_probability(face_search, (fx, fy, fw, fh))
        result = DeepFace.analyze(
            img_path=face, actions=["age", "gender", "emotion"],
            detector_backend="skip", enforce_detection=False, silent=True,
        )
        result = result[0] if isinstance(result, list) else result
        emotion_scores = result.get("emotion", {})
        emotion, emotion_score = resolve_emotion(emotion_scores)
        region = {"x": fx, "y": fy, "w": fw, "h": fh}
        gender_scores = result.get("gender", {})
        gender_confidence = max(gender_scores.values()) if gender_scores else ""
        gender = result.get("dominant_gender", "")
        if gender_confidence == "" or float(gender_confidence) < 80:
            gender = "No concluyente"
            gender_confidence = ""
        return {
            "age": result.get("age", ""),
            "gender": gender,
            "gender_confidence": float(gender_confidence) if gender_confidence != "" else "",
            "emotion": emotion,
            "emotion_score": emotion_score,
            "child_probability": child_probability,
            "region": region,
        }
    except Exception as exc:
        if "Face could not be detected" not in str(exc):
            print(f"Aviso: fallo el analisis facial: {exc}")
        return {"age": "", "gender": "No concluyente", "gender_confidence": "",
                "emotion": "neutral", "emotion_score": "", "child_probability": "", "region": {}}


def child_age_probability(frame, face_box):
    """Estimate the probability of the three child age bands in the ONNX model."""
    if not os.path.exists(AGE_GROUP_MODEL):
        return ""
    try:
        x, y, width, height = (int(value) for value in face_box)
        frame_height, frame_width = frame.shape[:2]
        pad = max(4, int(max(width, height) * 0.6))
        face = frame[max(0, y-pad):min(frame_height, y+height+pad),
                     max(0, x-pad):min(frame_width, x+width+pad)]
        if face.size == 0:
            return ""
        age_net = getattr(_face_detector_local, "age_net", None)
        if age_net is None:
            age_net = cv2.dnn.readNetFromONNX(AGE_GROUP_MODEL)
            _face_detector_local.age_net = age_net
        blob = cv2.dnn.blobFromImage(face, 1.0, (224, 224),
                                     (104, 117, 123), swapRB=True)
        age_net.setInput(blob)
        return float(age_net.forward().reshape(-1)[:3].sum())
    except Exception as exc:
        if not getattr(_face_detector_local, "age_warning_shown", False):
            print(f"Aviso: no se pudo usar el modelo de grupos de edad: {exc}")
            _face_detector_local.age_warning_shown = True
        return ""


def child_face_candidates(frame, people):
    """Find child-like faces and note whether YOLO boxed each one."""
    height, width = frame.shape[:2]
    detector = getattr(_face_detector_local, "detector", None)
    if detector is None:
        detector = cv2.FaceDetectorYN_create(FACE_MODEL, "", (width, height),
                                             score_threshold=0.65)
        _face_detector_local.detector = detector
    else:
        detector.setInputSize((width, height))
    _, faces = detector.detect(frame)
    found = []
    for face in ([] if faces is None else faces):
        x, y, fw, fh = (int(value) for value in face[:4])
        if fw < 18 or fh < 18:
            continue
        cx, cy = x + fw / 2, y + fh / 2
        boxed = any(x1 <= cx <= x2 and y1 <= cy <= y2
                    for (x1, y1, x2, y2), _, _ in people)
        probability = child_age_probability(frame, (x, y, fw, fh))
        if isinstance(probability, float) and probability >= 0.8:
            found.append(((x, y, fw, fh), probability, boxed))
    return found


def resolve_emotion(scores, minimum_confidence=45.0, minimum_margin=8.0):
    """Use neutral when the leading expression score is weak or ambiguous."""
    if not scores:
        return "neutral", ""
    ranked = sorted(scores.items(), key=lambda item: float(item[1]), reverse=True)
    top_name, top_score = ranked[0][0], float(ranked[0][1])
    second_score = float(ranked[1][1]) if len(ranked) > 1 else 0.0
    if top_score < minimum_confidence or top_score - second_score < minimum_margin:
        return "neutral", ""
    if top_name == "angry" and (top_score < 75.0 or top_score - second_score < 20.0):
        return "neutral", ""
    return top_name, top_score


def confirm_emotion(analysis, track_state):
    """Require two strong consecutive observations before showing anger."""
    if analysis.get("emotion") == "angry":
        track_state["angry_hits"] = track_state.get("angry_hits", 0) + 1
        if track_state["angry_hits"] < 2:
            analysis = dict(analysis)
            analysis["emotion"] = "neutral"
            analysis["emotion_score"] = ""
    else:
        track_state["angry_hits"] = 0
    return analysis


def confirm_age(analysis, track_state):
    """Promote a child age range after repeated strong child evidence."""
    probability = analysis.get("child_probability")
    if isinstance(probability, (int, float)) and probability >= 0.8:
        track_state["child_hits"] = track_state.get("child_hits", 0) + 1
    if track_state.get("child_hits", 0) >= 2:
        analysis = dict(analysis)
        analysis["age"] = "0-12"
    return analysis


def analyze_person(frame, box, track_state):
    """Use identical face, emotion, and age decisions for webcam and video."""
    return confirm_age(confirm_emotion(analyze_face(frame, box) or {}, track_state), track_state)


def stable_gender(votes):
    ranked = sorted(((label, score) for label, score in votes.items()
                     if label in ("Man", "Woman") and score > 0),
                    key=lambda item: item[1], reverse=True)
    if not ranked or (len(ranked) > 1 and ranked[1][1] >= 0.8 * ranked[0][1]):
        return "No concluyente"
    return ranked[0][0]


def analysis_retry_seconds(analysis):
    if not analysis or analysis.get("age", "") == "":
        return 0.6
    return ANALYZE_EVERY_SECONDS


def estimate_camera_gaze(analysis, box):
    """Heuristica visual: cara detectada, arriba y aproximadamente centrada."""
    region = analysis.get("region", {}) if analysis else {}
    rw, rh = region.get("w", 0), region.get("h", 0)
    if rw <= 0 or rh <= 0:
        return False, 0.0
    pw, ph = max(1, box[2] - box[0]), max(1, box[3] - box[1])
    face_cx = region.get("x", 0) + rw / 2
    face_cy = region.get("y", 0) + rh / 2
    center_error = abs(face_cx - pw / 2) / pw
    face_scale = rw / pw
    frontal = 0.12 <= face_scale <= 0.65 and face_cy <= ph * 0.55
    centered = center_error <= 0.22
    confidence = max(0.0, min(1.0, 1.0 - center_error / 0.22)) if frontal else 0.0
    return frontal and centered, confidence


def update_stats(stats, analysis, gaze):
    stats["samples"] += 1
    stats["looks"] += int(gaze)
    if analysis:
        if analysis.get("age") == "0-12":
            stats["child_confirmed"] = True
        if isinstance(analysis.get("age"), (int, float)):
            stats["ages"].append(analysis["age"])
        if analysis.get("gender"):
            stats["genders"].append(analysis["gender"])
        if analysis.get("emotion"):
            stats["emotions"].append(analysis["emotion"])


def get_summary_rows(stats_by_id):
    rows = []
    for track_id, stats in sorted(stats_by_id.items(), key=lambda item: str(item[0])):
        ages = sorted(stats["ages"])
        age = "0-12" if stats.get("child_confirmed") else (ages[len(ages) // 2] if ages else "")
        gender = Counter(stats["genders"]).most_common(1)[0][0] if stats["genders"] else ""
        emotion = Counter(stats["emotions"]).most_common(1)[0][0] if stats["emotions"] else ""
        total, looks = stats["samples"], stats["looks"]
        gaze_seconds = round(stats.get("gaze_seconds", 0.0), 1)
        rows.append((track_id, age, gender, emotion, looks, gaze_seconds, total,
                     round(100 * looks / total, 1) if total else 0))
    return rows


def write_summary(path, stats_by_id):
    wb = load_workbook(path)
    rebuild_detection_summary(wb)
    wb.save(path)


def main():
    parser = argparse.ArgumentParser(description="Analitica en tiempo real con webcam")
    parser.add_argument("--camera", type=int, default=CAMERA_INDEX, help="Indice de webcam (por defecto 0)")
    parser.add_argument("--output", default=OUTPUT_FILE, help="Archivo Excel de resultados")
    args = parser.parse_args()

    ensure_workbook(args.output)
    print("Cargando YOLO. Puede tardar unos segundos...")
    model = YOLO(MODEL_NAME)
    camera = cv2.VideoCapture(args.camera, cv2.CAP_DSHOW)
    camera.set(cv2.CAP_PROP_FRAME_WIDTH, FRAME_WIDTH)
    camera.set(cv2.CAP_PROP_FRAME_HEIGHT, FRAME_HEIGHT)
    camera.set(cv2.CAP_PROP_BUFFERSIZE, 1)
    if not camera.isOpened():
        raise RuntimeError(f"No se pudo abrir la webcam {args.camera}. Prueba --camera 1.")

    tracks = {}
    id_offset = next_detection_id(args.output) - 1
    last_analysis = {}
    next_analysis = {}
    stats_by_id = defaultdict(lambda: {
        "ages": [], "genders": [], "emotions": [], "looks": 0, "samples": 0,
        "gaze_seconds": 0.0
    })
    total_unique = 0
    last_summary_save = time.time()
    print("Analitica activa. Presiona Q para salir.")

    try:
        while True:
            ok, frame = camera.read()
            if not ok:
                print("No se pudo leer un cuadro de la webcam.")
                break
            now = time.time()
            current = tracked_people(model, frame)

            visible_ids = set()
            for box, conf, tracker_id in current:
                track_id = id_offset + tracker_id
                is_new = track_id not in tracks
                if is_new:
                    total_unique += 1
                    tracks[track_id] = {"last_seen": now, "analysis": {}, "gaze": False}
                info = tracks[track_id]
                info.setdefault("gaze_since", None)
                info["last_seen"] = now
                visible_ids.add(track_id)

                if now >= next_analysis.get(track_id, float("-inf")):
                    analysis = analyze_person(frame, box, info)
                    info["analysis"] = analysis
                    looking, gaze_confidence = estimate_camera_gaze(analysis, box)
                    info["gaze"] = looking
                    update_stats(stats_by_id[track_id], analysis, looking)
                    if looking:
                        if info["gaze_since"] is None:
                            info["gaze_since"] = now
                        stats_by_id[track_id]["gaze_seconds"] += min(
                            ANALYZE_EVERY_SECONDS, max(0.0, now - last_analysis.get(track_id, now))
                        )
                    else:
                        info["gaze_since"] = None
                    last_analysis[track_id] = now
                    next_analysis[track_id] = now + analysis_retry_seconds(analysis)
                    dt = datetime.now()
                    x1, y1, x2, y2 = box
                    append_detection_record(args.output, {
                        "Fecha": dt.strftime("%Y-%m-%d"), "Hora": dt.strftime("%H:%M:%S"),
                        "ID seguimiento": track_id, "Confianza persona": round(conf, 3),
                        "Edad estimada": analysis.get("age", ""), "Genero aparente": analysis.get("gender", ""),
                        "Estado emocional": analysis.get("emotion", ""),
                        "Confianza emocion": analysis.get("emotion_score", ""),
                        "Vio a camara": "Si" if looking else "No",
                        "Tiempo mirando a camara (s)": round(stats_by_id[track_id]["gaze_seconds"], 1),
                        "Confianza mirada": round(gaze_confidence, 3), "X": x1, "Y": y1,
                        "Ancho": x2 - x1, "Alto": y2 - y1,
                        "Evidencia": "Persona detectada",
                    })

                x1, y1, x2, y2 = box
                a = info["analysis"]
                gaze_text = "Camara: Si" if info["gaze"] else "Camara: No"
                label = f"ID {track_id} | {a.get('gender', '?')} | {a.get('age', '?')} | {a.get('emotion', '?')} | {gaze_text}"
                color = (0, 255, 255) if info["gaze"] else (0, 220, 0)
                cv2.rectangle(frame, (x1, y1), (x2, y2), color, 2)
                cv2.putText(frame, label, (x1, max(20, y1 - 7)),
                            cv2.FONT_HERSHEY_SIMPLEX, 0.42, color, 1)

            tracks = {tid: info for tid, info in tracks.items()
                      if now - info["last_seen"] <= TRACK_TIMEOUT_SECONDS}
            last_analysis = {tid: stamp for tid, stamp in last_analysis.items() if tid in tracks}
            next_analysis = {tid: stamp for tid, stamp in next_analysis.items() if tid in tracks}
            cv2.putText(frame, f"Personas visibles: {len(visible_ids)} | IDs acumulados: {total_unique}",
                        (12, 25), cv2.FONT_HERSHEY_SIMPLEX, 0.6, (0, 255, 255), 2)
            cv2.imshow("Analitica webcam - Q para salir", frame)
            if cv2.waitKey(1) & 0xFF == ord("q"):
                break

            if now - last_summary_save >= 15:
                write_summary(args.output, stats_by_id)
                last_summary_save = now
    finally:
        camera.release()
        cv2.destroyAllWindows()
        write_summary(args.output, stats_by_id)
    print(f"Analisis finalizado. IDs acumulados: {total_unique}. Resultados: {args.output}")


if __name__ == "__main__":
    main()
