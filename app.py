import streamlit as st
import pandas as pd

st.set_page_config(page_title="Seating Generator", layout="wide")

# ---------------- Sidebar ---------------- #
st.sidebar.title("⚙️ Settings")

num_classes = st.sidebar.number_input("Number of Classes", min_value=2, max_value=6, value=4)

class_data = {}
start_roll = {}

st.sidebar.subheader("📚 Enter Class Details")

for i in range(num_classes):
    cls = st.sidebar.text_input(f"Class {i+1} Name", value=str(6+i))
    count = st.sidebar.number_input(f"Students in Class {cls}", value=30, key=f"count{i}")
    start = st.sidebar.number_input(f"Start Roll for Class {cls}", value=int(f"{6+i}001"), key=f"start{i}")

    class_data[cls] = count
    start_roll[cls] = start

rooms = st.sidebar.number_input("Rooms", value=2)
rows = st.sidebar.number_input("Rows per room", value=6)
cols = st.sidebar.number_input("Columns per room", value=2)

# ---------------- Row Pattern ---------------- #
st.sidebar.subheader("🧠 Row Pattern (Select 2 classes per row)")

row_patterns = []
for r in range(rows):
    c1 = st.sidebar.selectbox(f"Row {r+1} - Class 1", list(class_data.keys()), key=f"r{r}c1")
    c2 = st.sidebar.selectbox(f"Row {r+1} - Class 2", list(class_data.keys()), key=f"r{r}c2")
    row_patterns.append((c1, c2))

generate_btn = st.sidebar.button("🚀 Generate Seating")

# ---------------- Functions ---------------- #

def generate_students(class_data, start_roll):
    students = {}
    for cls, count in class_data.items():
        start = start_roll[cls]
        students[cls] = [str(start + i) for i in range(count)]
    return students


def pair_different_classes(cls1_list, cls2_list):
    pairs = []

    while cls1_list and cls2_list:
        s1 = cls1_list.pop(0)
        s2 = cls2_list.pop(0)
        pairs.append(f"{s1} {s2}")

    return pairs


def generate_multi_room_seating(class_students, rooms, rows, cols, row_patterns):
    # Copy data
    class_students = {k: v.copy() for k, v in class_students.items()}

    all_rooms = []

    for room in range(rooms):
        seating = [["" for _ in range(cols)] for _ in range(rows)]

        for col in range(cols):  # column-first
            for r in range(rows):

                cls1, cls2 = row_patterns[r]

                if class_students[cls1] and class_students[cls2]:
                    s1 = class_students[cls1].pop(0)
                    s2 = class_students[cls2].pop(0)
                    seating[r][col] = f"{s1} {s2}"

                elif class_students[cls1]:
                    seating[r][col] = class_students[cls1].pop(0)

                elif class_students[cls2]:
                    seating[r][col] = class_students[cls2].pop(0)

        all_rooms.append(seating)

    return all_rooms


def export_all_rooms(all_rooms):
    with pd.ExcelWriter("Seating_All_Rooms.xlsx", engine="openpyxl") as writer:
        sheet_name = "Seating"
        start_row = 0

        for i, room in enumerate(all_rooms):
            df = pd.DataFrame(room)

            pd.DataFrame([[f"Room {i+1}"]]).to_excel(
                writer,
                sheet_name=sheet_name,
                startrow=start_row,
                index=False,
                header=False
            )

            df.to_excel(
                writer,
                sheet_name=sheet_name,
                startrow=start_row + 1,
                index=False,
                header=[f"Col {c+1}" for c in range(df.shape[1])]
            )

            start_row += len(room) + 4


# ---------------- Main UI ---------------- #

st.title("🪑 Smart Seating Arrangement Generator")

if generate_btn:

    class_students = generate_students(class_data, start_roll)

    all_rooms = generate_multi_room_seating(
        class_students, rooms, rows, cols, row_patterns
    )

    # Display
    for i, room in enumerate(all_rooms):
        st.subheader(f"🏫 Room {i+1}")

        for r, row in enumerate(room):
            cols_layout = st.columns(len(row))
            for c, seat in enumerate(row):
                cols_layout[c].markdown(f"**{seat if seat else 'Empty'}**")

    # Export
    export_all_rooms(all_rooms)

    with open("Seating_All_Rooms.xlsx", "rb") as file:
        st.download_button(
            label="📥 Download Full Seating",
            data=file,
            file_name="Seating_All_Rooms.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
