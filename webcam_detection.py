import cv2
import numpy as np
import tensorflow as tf

# =========================
# CONFIGURATION
# =========================
MODEL_PATH = "face_mask_cnn_model.keras"
VIDEO_SOURCE = "test_video.mp4"   # use 0 for webcam if your camera works
IMG_SIZE = 96
CLASS_NAMES = ["Mask", "No Mask"]

# Face detection tuning
SCALE_FACTOR = 1.1
MIN_NEIGHBORS = 8
MIN_FACE_SIZE = (100, 100)

# Classification threshold
THRESHOLD = 0.5

# Skip weak detections
MIN_CONFIDENCE_TO_SHOW = 0.60

# =========================
# LOAD MODEL AND FACE DETECTOR
# =========================
model = tf.keras.models.load_model(MODEL_PATH)

face_cascade = cv2.CascadeClassifier(
    cv2.data.haarcascades + "haarcascade_frontalface_default.xml"
)

if face_cascade.empty():
    raise RuntimeError("Failed to load Haar Cascade face detector.")

# =========================
# HELPER FUNCTIONS
# =========================
def preprocess_face(face_img: np.ndarray) -> np.ndarray:
    face_rgb = cv2.cvtColor(face_img, cv2.COLOR_BGR2RGB)
    face_resized = cv2.resize(face_rgb, (IMG_SIZE, IMG_SIZE))
    face_normalized = face_resized.astype(np.float32) / 255.0
    return np.expand_dims(face_normalized, axis=0)

def is_reasonable_face_box(x: int, y: int, w: int, h: int, frame_shape) -> bool:
    frame_h, frame_w = frame_shape[:2]

    # Filter very small boxes
    if w < MIN_FACE_SIZE[0] or h < MIN_FACE_SIZE[1]:
        return False

    # Face boxes are usually close to square
    aspect_ratio = w / float(h)
    if aspect_ratio < 0.75 or aspect_ratio > 1.35:
        return False

    # Ignore detections touching extreme edges too much
    if x <= 2 or y <= 2:
        return False
    if x + w >= frame_w - 2 or y + h >= frame_h - 2:
        return False

    return True

def classify_face(face_img: np.ndarray):
    input_face = preprocess_face(face_img)
    prob_no_mask = float(model.predict(input_face, verbose=0)[0][0])

    if prob_no_mask >= THRESHOLD:
        label = "No Mask"
        confidence = prob_no_mask
        color = (0, 0, 255)   # red
    else:
        label = "Mask"
        confidence = 1.0 - prob_no_mask
        color = (0, 255, 0)   # green

    return label, confidence, color

# =========================
# VIDEO CAPTURE
# =========================
if isinstance(VIDEO_SOURCE, int):
    cap = cv2.VideoCapture(VIDEO_SOURCE, cv2.CAP_AVFOUNDATION)
else:
    cap = cv2.VideoCapture(VIDEO_SOURCE)

if not cap.isOpened():
    print(f"Cannot open source: {VIDEO_SOURCE}")
    raise SystemExit

print("Detection started. Press 'q' to quit.")

# =========================
# MAIN LOOP
# =========================
while True:
    ret, frame = cap.read()
    if not ret:
        print("End of stream or failed to read frame.")
        break

    gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)

    faces = face_cascade.detectMultiScale(
        gray,
        scaleFactor=SCALE_FACTOR,
        minNeighbors=MIN_NEIGHBORS,
        minSize=MIN_FACE_SIZE
    )

    for (x, y, w, h) in faces:
        if not is_reasonable_face_box(x, y, w, h, frame.shape):
            continue

        face_roi = frame[y:y+h, x:x+w]
        if face_roi.size == 0:
            continue

        label, confidence, color = classify_face(face_roi)

        # Hide uncertain predictions
        if confidence < MIN_CONFIDENCE_TO_SHOW:
            continue

        text = f"{label} ({confidence * 100:.1f}%)"

        cv2.rectangle(frame, (x, y), (x + w, y + h), color, 2)

        text_y = y - 10 if y - 10 > 20 else y + h + 25
        cv2.putText(
            frame,
            text,
            (x, text_y),
            cv2.FONT_HERSHEY_SIMPLEX,
            0.7,
            color,
            2
        )

    cv2.imshow("Face Mask Detection", frame)

    if cv2.waitKey(25) & 0xFF == ord("q"):
        break

cap.release()
cv2.destroyAllWindows()