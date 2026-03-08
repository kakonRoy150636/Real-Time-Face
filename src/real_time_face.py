import cv2
import face_recognition
import os
import numpy as np
import threading
import queue
import time
import csv
import json
import pandas as pd
from datetime import datetime

# ===========================
# SETTINGS
# ===========================
CAMERA_URL = "http://192.168.0.101:4747/video"
KNOWN_FOLDER = "known_faces"
TOLERANCE = 0.50
DETECTION_MODEL = "hog"  #can be "cnn" that is more accurate and can work 4 to 5 min but slower
FRAME_RATE=0.5
NUM_JITERS=2

CSV_FILE = "attendance_today.csv"
STATUS_FILE = "attendance_status.json"
EXCEL_FILE = "attendance_today.xlsx"

REGISTER_CSV_FILE = "attendance_today_register.csv"
COLUMN_CSV_FILE = "attendance_today_column.csv"

MATCH_TIMEOUT = 3.0

CONFIRM_TIME = 1.0

# ===========================
# GLOBAL VARIABLES
# ===========================
frame_queue = queue.Queue(maxsize=1)
stop_event = threading.Event()

recently_matched = {}
known_encodings = []
known_names = []
known_paths = []

employees = []
daily_attendance = {}
all_status = {}

last_matched_img = None
last_match_time = 0

attendance_data = []
today_attendance = set()
total_attendance = 0
fps = 0.0

face_seen_time = {}

print("\nP        ROFESSIONAL FACE ATTENDANCE SYSTEM")
# print("=" * 60)

# ===========================
# CHECK KNOWN FOLDER
# ===========================
if not os.path.exists(KNOWN_FOLDER):
    print(f"ERROR: {KNOWN_FOLDER} folder not found!")
    print("Create folder: known_faces and put employee images inside it.")
    exit()

# ===========================
# LOAD FACES
# ===========================
loaded_count = 0

for file in os.listdir(KNOWN_FOLDER):
    if file.lower().endswith((".jpg", ".png", ".jpeg")):
        path = os.path.join(KNOWN_FOLDER, file)
        print(f"Loading: {file}")

        try:
            img = face_recognition.load_image_file(path)
            encs = face_recognition.face_encodings(img)

            if encs:
                known_encodings.append(encs[0])
                known_names.append(os.path.splitext(file)[0])
                known_paths.append(path)
                loaded_count += 1
                print(f"Loaded: {os.path.splitext(file)[0]}")
            else:
                print(f"WARNING: No face found in {file}")

        except Exception as e:
            print(f"Error loading {file}: {e}")

employees = known_names.copy()
today_str = datetime.now().strftime("%Y-%m-%d")

# ===========================
# LOAD OLD STATUS JSON (AUTO)
# ===========================
if os.path.exists(STATUS_FILE):
    try:
        with open(STATUS_FILE, "r") as f:
            data = json.load(f)

        all_status = data.get("all_status", {})
        daily_attendance = data.get("daily_attendance", {})

        print(f"\nPrevious attendance loaded: {len(all_status)} records")

    except Exception as e:
        print("Previous JSON corrupted, starting fresh.")
        all_status = {}
        daily_attendance = {}

# ===========================
# INITIALIZE ABSENT
# ===========================
for emp in employees:
    if emp not in all_status:
        all_status[emp] = "A"

print(f"\nTOTAL: {loaded_count} faces loaded!")
print(f"Employees: {len(employees)}")
print(f"Today: {today_str}")
print(f"Present: {sum(1 for v in all_status.values() if v=='P')}")
print(f"Absent : {sum(1 for v in all_status.values() if v=='A')}")
print("=" * 60)

# ===========================
# FUNCTIONS
# ===========================
def save_status():
    data = {
        "all_status": all_status,
        "daily_attendance": daily_attendance,
        "employees": employees,
        "last_updated": datetime.now().isoformat()
    }

    try:
        with open(STATUS_FILE, "w") as f:
            json.dump(data, f, indent=4)
    except:
        pass


def mark_attendance(name, distance):
    global total_attendance

    now = datetime.now()
    today_str_local = now.strftime("%Y-%m-%d")
    person_today = f"{today_str_local}_{name}"

    if distance > TOLERANCE:
        return False

    if person_today in today_attendance:
        return False

    all_status[name] = "P"
    daily_attendance.setdefault(today_str_local, {})[name] = "P"

    save_status()

    record = {
        "Date": today_str_local,
        "Day": now.strftime("%A"),
        "Time": now.strftime("%H:%M:%S"),
        "Employee": name,
        "Status": "P",
        "Distance": f"{distance:.2f}",
        "Confidence": f"{(1-distance)*100:.1f}%"
    }

    attendance_data.append(record)
    today_attendance.add(person_today)
    total_attendance += 1

    print(f"{total_attendance} {name} PRESENT | Dist:{distance:.3f}")
    return True


def save_csv_guaranteed():
    print("\nSaving detailed CSV log...")

    with open(CSV_FILE, "w", newline="", encoding="utf-8") as f:
        fieldnames = ["Date", "Day", "Time", "Employee", "Status", "Distance", "Confidence"]
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(attendance_data)

    print(f"Saved: {CSV_FILE}")


def save_register_style_csv():
    print("\nSaving register CSV...")

    header1 = ["Date"] + employees
    rows1 = [header1]

    row = [today_str]
    for emp in employees:
        row.append(all_status.get(emp, "A"))

    rows1.append(row)

    with open(REGISTER_CSV_FILE, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerows(rows1)

    header2 = ["Name", "Status"]
    rows2 = [header2]

    for emp in employees:
        rows2.append([emp, all_status.get(emp, "A")])

    with open(COLUMN_CSV_FILE, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerows(rows2)

    print(f"Saved: {REGISTER_CSV_FILE}")
    print(f"Saved: {COLUMN_CSV_FILE}")


def save_excel_register():
    print("\nSaving Excel file...")

    today_str_local = datetime.now().strftime("%Y-%m-%d")

    data = {"Date": [today_str_local]}
    for emp in employees:
        data[emp] = [all_status.get(emp, "A")]

    df_register = pd.DataFrame(data)

    df_column = pd.DataFrame({
        "Name": employees,
        "Status": [all_status.get(emp, "A") for emp in employees]
    })

    df_detail = pd.DataFrame(attendance_data)

    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        df_register.to_excel(writer, sheet_name="Register", index=False)
        df_column.to_excel(writer, sheet_name="Summary", index=False)
        df_detail.to_excel(writer, sheet_name="Detailed_Log", index=False)

    print(f"Excel saved: {EXCEL_FILE}")


# ===========================
# CAMERA THREAD
# ===========================
def capture_thread():
    cap = cv2.VideoCapture(CAMERA_URL, cv2.CAP_FFMPEG)
    cap.set(cv2.CAP_PROP_BUFFERSIZE, 1)

    print("\nCamera started...")

    while not stop_event.is_set():
        ret, frame = cap.read()

        if ret:
            try:
                frame_queue.get_nowait()
            except:
                pass

            frame_queue.put(frame.copy())

    cap.release()


threading.Thread(target=capture_thread, daemon=True).start()

# ===========================
# WINDOWS
# ===========================
MAIN_WINDOW = "FACE ATTENDANCE SYSTEM"
MATCHED_WINDOW = "EMPLOYEE MATCH"

cv2.namedWindow(MAIN_WINDOW, cv2.WINDOW_NORMAL)
cv2.namedWindow(MATCHED_WINDOW, cv2.WINDOW_NORMAL)

cv2.resizeWindow(MAIN_WINDOW, 1000, 750)
cv2.moveWindow(MAIN_WINDOW, 50, 50)

cv2.resizeWindow(MATCHED_WINDOW, 400, 550)
cv2.moveWindow(MATCHED_WINDOW, 1070, 50)

frame_count = 0
fps_start = time.time()

print("\nREADY!")
print("Press q = quit")
print("Press s = save")
print("Press r = report")
print("Auto JSON save enabled")
print("=" * 60)

# ===========================
# MAIN LOOP
# ===========================
while True:
    if not frame_queue.empty():
        frame = frame_queue.get()
        frame_count += 1
        current_time = time.time()

        small_frame = cv2.resize(frame, (0, 0), fx=0.25, fy=0.25)
        rgb_small = cv2.cvtColor(small_frame, cv2.COLOR_BGR2RGB)

        face_locations = face_recognition.face_locations(rgb_small)
        face_encodings = face_recognition.face_encodings(rgb_small, face_locations)

        matched_this_frame = False
        detected_names_in_frame = set()

        for (top, right, bottom, left), enc in zip(face_locations, face_encodings):
            top *= 4
            right *= 4
            bottom *= 4
            left *= 4

            name_to_show = "Unknown"
            best_dist = 1.0

            if known_encodings:
                face_distances = face_recognition.face_distance(known_encodings, enc)
                best_idx = np.argmin(face_distances)
                best_dist = face_distances[best_idx]

                if best_dist < TOLERANCE:
                    detected_name = known_names[best_idx]
                    detected_names_in_frame.add(detected_name)

                    if detected_name not in face_seen_time:
                        face_seen_time[detected_name] = current_time

                    duration = current_time - face_seen_time[detected_name]

                    if duration >= CONFIRM_TIME:
                        name_to_show = detected_name

                        if detected_name not in recently_matched or (current_time - recently_matched[detected_name] > 5):
                            recently_matched[detected_name] = current_time
                            last_match_time = current_time
                            matched_this_frame = True

                            mark_attendance(detected_name, best_dist)

                            idx = known_names.index(detected_name)
                            matched_img = cv2.imread(known_paths[idx])

                            if matched_img is not None:
                                matched_img = cv2.resize(matched_img, (380, 450))
                                cv2.rectangle(matched_img, (0, 0), (380, 60), (0, 0, 0), -1)
                                cv2.putText(matched_img, f"{detected_name} | {(1-best_dist)*100:.0f}%",
                                            (15, 40),
                                            cv2.FONT_HERSHEY_SIMPLEX, 0.9,
                                            (0, 255, 0), 2)

                                last_matched_img = matched_img.copy()

                    else:
                        remaining = CONFIRM_TIME - duration
                        name_to_show = f"Detecting... {remaining:.1f}s"

            color = (0, 255, 0) if "Detecting" in name_to_show or name_to_show != "Unknown" else (0, 0, 255)

            cv2.rectangle(frame, (left, top), (right, bottom), color, 2)
            cv2.putText(frame, name_to_show, (left, top - 10),
                        cv2.FONT_HERSHEY_SIMPLEX, 0.9, color, 2)

        for person in list(face_seen_time.keys()):
            if person not in detected_names_in_frame:
                del face_seen_time[person]

        if matched_this_frame or (last_matched_img is not None and (current_time - last_match_time < MATCH_TIMEOUT)):
            if last_matched_img is not None:
                cv2.imshow(MATCHED_WINDOW, last_matched_img)
        else:
            placeholder = np.zeros((550, 400, 3), dtype=np.uint8)
            cv2.putText(placeholder, "ATTENDANCE SYSTEM", (40, 250),
                        cv2.FONT_HERSHEY_SIMPLEX, 0.9,
                        (0, 255, 255), 2)

            cv2.putText(placeholder,
                        f"Today: {sum(1 for v in all_status.values() if v=='P')}/{len(employees)}",
                        (50, 320),
                        cv2.FONT_HERSHEY_SIMPLEX, 0.7,
                        (255, 255, 0), 2)

            cv2.imshow(MATCHED_WINDOW, placeholder)

        if time.time() - fps_start >= 1:
            fps = frame_count / (time.time() - fps_start)
            fps_start = time.time()
            frame_count = 0

        cv2.rectangle(frame, (10, 450), (350, 580), (50, 50, 50), -1)

        cv2.putText(frame, f"FPS: {fps:.1f}", (25, 475),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.7,
                    (0, 255, 0), 2)

        cv2.putText(frame, f"Known: {len(known_names)}", (25, 500),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.7,
                    (255, 255, 0), 2)

        cv2.putText(frame, f"P: {sum(1 for v in all_status.values() if v=='P')}", (25, 530),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.9,
                    (0, 255, 0), 2)

        cv2.putText(frame, f"A: {sum(1 for v in all_status.values() if v=='A')}", (25, 560),
                    cv2.FONT_HERSHEY_SIMPLEX, 0.9,
                    (0, 0, 255), 2)

        cv2.imshow(MAIN_WINDOW, frame)

    key = cv2.waitKey(1) & 0xFF

    if key == ord("q"):
        break

    elif key == ord("s"):
        save_csv_guaranteed()
        save_register_style_csv()
        save_excel_register()

    elif key == ord("r"):
        print("\nREPORT:")
        for emp, status in all_status.items():
            print(f"{emp}: {status}")

        print(f"Files: {CSV_FILE}, {REGISTER_CSV_FILE}, {EXCEL_FILE}")

# ===========================
# FINAL SAVE ON EXIT
# ===========================
print("\nAUTO FINAL SAVE...")
save_csv_guaranteed()
save_register_style_csv()
save_excel_register()
save_status()

stop_event.set()
cv2.destroyAllWindows()

print("\nSYSTEM STOPPED - Data SAVED!")
print(f"Present: {sum(1 for v in all_status.values() if v=='P')}/{len(employees)}")
print(f"Files created: {CSV_FILE}, {EXCEL_FILE}")
