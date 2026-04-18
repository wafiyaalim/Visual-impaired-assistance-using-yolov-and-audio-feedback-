import os
import queue
import threading
from collections import defaultdict
import pythoncom
import cv2
from ultralytics import YOLO
import win32com.client
import time

MODEL_PATH = "yolov8n.pt"
if os.path.exists(MODEL_PATH):
    print("✅ Using local yolov8n.pt")
    model = YOLO(MODEL_PATH)
else:
    model = YOLO("yolov8n.pt")

model.to("cpu")

# =========================
# TTS via Windows SAPI (UNCHANGED)
# =========================
speech_queue = queue.Queue(maxsize=1)

def speech_worker():
    pythoncom.CoInitialize()
    speaker = win32com.client.Dispatch("SAPI.SpVoice")
    print("[TTS WORKER] Started using Windows SAPI")
    while True:
        text = speech_queue.get()
        if text is None:
            break
        try:
            print(f"[TTS] Speaking: '{text}'")
            speaker.Speak(text)
            print(f"[TTS] Done: '{text}'")
        except Exception as e:
            print(f"TTS error: {e}")
        finally:
            speech_queue.task_done()
    pythoncom.CoUninitialize()

tts_thread = threading.Thread(target=speech_worker, daemon=True)
tts_thread.start()

def speak(text: str):
    try:
        speech_queue.put_nowait(text)
        print(f"[SPEAK] Queued: '{text}'")
    except queue.Full:
        print(f"[SPEAK] Dropped (busy): '{text}'")

# =========================
# Webcam
# =========================
cap = cv2.VideoCapture(0)
if not cap.isOpened():
    raise RuntimeError("Could not open webcam.")
cap.set(cv2.CAP_PROP_FRAME_WIDTH, 640)
cap.set(cv2.CAP_PROP_FRAME_HEIGHT, 480)

# =========================
# Optimization Settings
# =========================
DETECTION_INTERVAL = 3
CONF_THRESHOLD = 0.6
MIN_BOX_RATIO = 0.01

IMPORTANT_OBJECTS = {
    "person",
    "car", "bus", "truck", "motorcycle", "bicycle",
    "chair", "bench", "dining table",
    "bottle", "cell phone", "laptop", "backpack"
}
# =========================
# Stability buffer
# =========================
CONFIRM_FRAMES = 5
FORGET_FRAMES  = 8

seen_count   = defaultdict(int)
absent_count = defaultdict(int)
announced    = set()
frame_count  = 0

last_results = None

try:
    while True:
        ret, frame = cap.read()
        if not ret:
            print("Failed to read frame.")
            break

        frame_count += 1
        h, w, _ = frame.shape
        frame_area = h * w

        # =========================
        # Run detection every N frames
        # =========================
        if frame_count % DETECTION_INTERVAL == 0 or last_results is None:
            small_frame = cv2.resize(frame, (416, 320))
            last_results = model(small_frame, conf=CONF_THRESHOLD, verbose=False)

        results = last_results

        annotated_frame = frame.copy()

        current_detected = set()

        if results[0].boxes is not None:
            for box in results[0].boxes:

                conf = float(box.conf[0])
                
                cls_id = int(box.cls[0])
                cls_name = model.names[cls_id]
                
                if cls_name == "cell phone":
                    if conf < 0.4:
                        continue
                
                else:
                    if conf < CONF_THRESHOLD:
                        continue

                if cls_name not in IMPORTANT_OBJECTS:
                    continue

                x1, y1, x2, y2 = box.xyxy[0]

                # Scale boxes back to original frame size
                x_scale = w / 416
                y_scale = h / 320

                x1, x2 = x1 * x_scale, x2 * x_scale
                y1, y2 = y1 * y_scale, y2 * y_scale

                box_area = (x2 - x1) * (y2 - y1)
                
                if cls_name != "cell phone":
                    if (box_area / frame_area) < MIN_BOX_RATIO:
                        continue

                # =========================
                # Distance estimation
                # =========================
                ratio = box_area / frame_area
                
                # =========================
                # Fix laptop vs phone confusion
                # =========================
                if cls_name == "laptop" and ratio < 0.05:
                    cls_name = "cell phone"
                if ratio > 0.25:
                    distance = "very close"
                elif ratio > 0.12:
                    distance = "close"
                else:
                    distance = "far"

                # =========================
                # Direction estimation
                # =========================
                center_x = (x1 + x2) / 2

                if center_x < w * 0.33:
                    direction = "left"
                elif center_x > w * 0.66:
                    direction = "right"
                else:
                    direction = "center"

                label = f"{cls_name} {distance} {direction}"
                current_detected.add(label)

                # Draw box manually
                cv2.rectangle(
                    annotated_frame,
                    (int(x1), int(y1)),
                    (int(x2), int(y2)),
                    (0, 255, 0),
                    2
                )
                cv2.putText(
                    annotated_frame,
                    label,
                    (int(x1), int(y1) - 10),
                    cv2.FONT_HERSHEY_SIMPLEX,
                    0.5,
                    (0, 255, 0),
                    2
                )

        # =========================
        # Stability logic (UNCHANGED concept)
        # =========================
        all_tracked = set(seen_count.keys()) | set(absent_count.keys()) | current_detected
        to_speak = []

        for cls in all_tracked:
            if cls in current_detected:
                seen_count[cls] += 1
                absent_count[cls] = 0
                if seen_count[cls] == CONFIRM_FRAMES and cls not in announced:
                    to_speak.append(cls)
                    announced.add(cls)
            else:
                absent_count[cls] += 1
                seen_count[cls] = 0
                if absent_count[cls] >= FORGET_FRAMES and cls in announced:
                    announced.discard(cls)
                    print(f"[TRACK] Forgot '{cls}'")

        if to_speak:
            phrase = ", ".join(sorted(to_speak)) + " detected"
            print(f"[FRAME {frame_count}] STABLE: {to_speak} → '{phrase}'")
            speak(phrase)

        cv2.imshow("YOLOv8 Optimized Assistive Detection", annotated_frame)

        if cv2.waitKey(1) & 0xFF == ord("q"):
            break

except KeyboardInterrupt:
    print("Stopped by user.")

finally:
    cap.release()
    cv2.destroyAllWindows()
    speech_queue.put(None)
    tts_thread.join(timeout=2)