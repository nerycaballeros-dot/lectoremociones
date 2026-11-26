import argparse
from collections import Counter, defaultdict

import cv2
from deepface import DeepFace
from openpyxl import Workbook
from ultralytics import YOLO
import analitica_camara as common


VIDEO_DEFAULT = "Video1.mp4"
MODEL_NAME = "yolo11n.pt"
OUTPUT_DEFAULT = "resultados_Video1.xlsx"
MIN_CONFIDENCE = common.MIN_CONFIDENCE
ANALYZE_EVERY_SECONDS = common.ANALYZE_EVERY_SECONDS


def analyze_face(frame, box):
    return common.analyze_face(frame, box)


def is_looking_at_camera(analysis, box):
    return common.estimate_camera_gaze(analysis, box)[0]


def center(box):
    return ((box[0] + box[2]) // 2, (box[1] + box[3]) // 2)


def distance(a, b):
    return ((a[0] - b[0]) ** 2 + (a[1] - b[1]) ** 2) ** 0.5


def save_report(path, source, fps, frame_count, samples, track_stats):
    child_ids = {sample["id"] for sample in samples if sample.get("age") == "0-12"}
    filtered = []
    for original in samples:
        sample = dict(original)
        if sample["id"] in child_ids:
            sample["age"], sample["age_group"] = "0-12", "Nino/a"
        if not common.reportable_analysis(sample):
            continue
        if sample["age"] == "0-12" and sample.get("gender") not in ("Man", "Woman"):
            sample["gender"], sample["gender_confidence"] = "", ""
        filtered.append(sample)
    samples = filtered
    track_stats = defaultdict(lambda: {"ages": [], "genders": [], "gender_confidences": [],
                                       "emotions": [], "looks": 0, "samples": 0})
    for sample in samples:
        stats = track_stats[sample["id"]]
        stats["samples"] += 1
        stats["looks"] += int(sample["looking"] == "Si")
        stats["ages"].append(sample["age"])
        if sample["gender"] in ("Man", "Woman") and isinstance(sample["gender_confidence"], (int, float)):
            stats["genders"].append(sample["gender"])
            stats["gender_confidences"].append(sample["gender_confidence"])
        stats["emotions"].append(sample["emotion"])
    wb = Workbook()
    summary = wb.active
    summary.title = "Resumen"
    summary.append(["Metrica", "Valor"])
    duration = frame_count / fps if fps else 0
    for row in [
        ("Video", source), ("Duracion (s)", round(duration, 2)),
        ("Personas unicas estimadas", len(track_stats)),
        ("Personas con dos o mas lecturas", sum(s["samples"] >= 2 for s in track_stats.values())),
        ("Muestras con vista a la camara", sum(s["looking"] == "Si" for s in samples)),
        ("Total de muestras analizadas", len(samples)),
    ]:
        summary.append(row)
    summary.append([])
    summary.append(["ID", "Edad estimada (mediana)", "Grupo de edad", "Genero aparente",
                    "Confianza genero (%)", "Emocion dominante", "Vistas a camara", "Muestras", "% vista a camara"])
    for track_id in sorted(track_stats):
        stats = track_stats[track_id]
        ages = sorted(a for a in stats["ages"] if isinstance(a, (int, float)))
        age = "0-12" if "0-12" in stats["ages"] else (ages[len(ages) // 2] if ages else "")
        gender_votes = Counter()
        for label, confidence in zip(stats["genders"], stats["gender_confidences"]):
            gender_votes[label] += confidence
        gender = common.stable_gender(gender_votes)
        gender_conf = (round(sum(stats["gender_confidences"]) / len(stats["gender_confidences"]), 1)
                       if stats["gender_confidences"] and gender != "No concluyente" else "")
        emotion = Counter(stats["emotions"]).most_common(1)[0][0] if stats["emotions"] else ""
        total, looks = stats["samples"], stats["looks"]
        if gender == "No concluyente":
            if age != "0-12":
                continue
            gender, gender_conf = "", ""
        summary.append([track_id, age, age_group(age), gender, gender_conf, emotion, looks, total,
                        round(100 * looks / total, 1) if total else 0])

    detail = wb.create_sheet("Muestras")
    detail.append(["Segundo", "ID", "Confianza persona", "Edad estimada", "Grupo de edad", "Genero aparente", "Confianza genero (%)",
                   "Emocion", "Confianza emocion", "Vista a camara"])
    for sample in samples:
        detail.append([sample[k] for k in ("second", "id", "confidence", "age", "age_group", "gender",
                                           "gender_confidence", "emotion", "emotion_score", "looking")])
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for column in ws.columns:
            width = min(45, max(len(str(cell.value or "")) for cell in column) + 2)
            ws.column_dimensions[column[0].column_letter].width = width
    wb.save(path)


def age_group(age):
    if age == "0-12":
        return "Nino/a"
    if not isinstance(age, (int, float)):
        return "No estimada"
    if age < 13:
        return "Nino/a"
    if age < 18:
        return "Adolescente"
    if age < 60:
        return "Adulto/a"
    return "Adulto mayor"


def process_video(source, output, preview=False):
    model = YOLO(MODEL_NAME)
    capture = cv2.VideoCapture(source)
    if not capture.isOpened():
        raise RuntimeError(f"No se pudo abrir el video: {source}")
    fps = capture.get(cv2.CAP_PROP_FPS) or 30.0
    frame_count = int(capture.get(cv2.CAP_PROP_FRAME_COUNT))
    samples = []
    track_stats = defaultdict(lambda: {"ages": [], "genders": [], "gender_confidences": [], "emotions": [],
                                       "looks": 0, "samples": 0})
    next_sample_frame = defaultdict(int)
    emotion_state = defaultdict(dict)
    frame_no = 0

    while True:
        ok, frame = capture.read()
        if not ok:
            break
        people = common.tracked_people(model, frame)
        if people:
            for box, raw_conf, track_id in people:
                if frame_no >= next_sample_frame[track_id]:
                    analysis = common.analyze_person(frame, box, emotion_state[track_id])
                    looking = is_looking_at_camera(analysis, box)
                    sample = {
                        "second": round(frame_no / fps, 2), "id": track_id,
                        "confidence": round(float(raw_conf), 3),
                        "age": analysis.get("age", ""), "gender": analysis.get("gender", ""),
                        "gender_confidence": analysis.get("gender_confidence", ""),
                        "age_group": age_group(analysis.get("age", "")),
                        "emotion": analysis.get("emotion", ""),
                        "emotion_score": analysis.get("emotion_score", ""),
                        "looking": "Si" if looking else "No",
                    }
                    samples.append(sample)
                    stats = track_stats[track_id]
                    stats["samples"] += 1
                    stats["looks"] += int(looking)
                    if sample["age"] != "": stats["ages"].append(sample["age"])
                    if sample["gender"] in ("Man", "Woman") and isinstance(sample["gender_confidence"], (int, float)):
                        stats["genders"].append(sample["gender"])
                        stats["gender_confidences"].append(sample["gender_confidence"])
                    if sample["emotion"]: stats["emotions"].append(sample["emotion"])
                    next_sample_frame[track_id] = frame_no + max(1, int(fps * common.analysis_retry_seconds(analysis)))
                if preview:
                    looking = samples[-1]["looking"] == "Si" if samples else False
                    x1, y1, x2, y2 = box
                    color = (0, 255, 255) if looking else (0, 220, 0)
                    cv2.rectangle(frame, (x1, y1), (x2, y2), color, 2)
                    cv2.putText(frame, f"ID {track_id} | Camara: {'Si' if looking else 'No'}",
                                (x1, max(20, y1 - 7)), cv2.FONT_HERSHEY_SIMPLEX, .5, color, 2)
        if frame_no % max(1, int(fps * 5)) == 0:
            print(f"Procesando: {frame_no}/{frame_count} cuadros")
        if preview:
            cv2.imshow("Analitica de video - Q para salir", frame)
            if cv2.waitKey(1) & 0xFF == ord("q"):
                break
        frame_no += 1

    capture.release()
    if preview:
        cv2.destroyAllWindows()
    save_report(output, source, fps, frame_no, samples, track_stats)
    print(f"Listo: {len(track_stats)} personas. Reporte: {output}")


def parse_args():
    parser = argparse.ArgumentParser(description="Analitica de personas en un video")
    parser.add_argument("--source", default=VIDEO_DEFAULT, help="Video de entrada")
    parser.add_argument("--output", default=OUTPUT_DEFAULT, help="Excel de salida")
    parser.add_argument("--preview", action="store_true", help="Mostrar video durante el analisis")
    return parser.parse_args()


if __name__ == "__main__":
    args = parse_args()
    process_video(args.source, args.output, args.preview)
