import io
import pandas as pd
import xlsxwriter
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import math


# ==========================================================
# SETTINGS
# ==========================================================



APP_TRIGGER = 80
RPM_TRIGGER = 1800
TORQUE_TRIGGER = 300



PRE_EVENT_TIME = 20
POST_EVENT_TIME = 10



SUCCESS_DURATION = 7



# ==========================================================
# FILE DETECTION
# ==========================================================



HEADER_SIGNALS = [
    "time",
    "app_r",
    "epm_neng",
    "vehv_v",
    "tra_numgear",
]




def detect_sheet_and_header(file):



    xl = pd.ExcelFile(file)



    best_score = -1
    best_sheet = None
    best_row = None



    for sheet in xl.sheet_names:



        preview = pd.read_excel(
            file,
            sheet_name=sheet,
            header=None,
            nrows=120
        )



        for row in range(
            min(120, len(preview))
        ):



            row_text = " ".join(
                [
                    str(x)
                    for x in preview.iloc[row]
                    if pd.notna(x)
                ]
            ).lower()



            score = 0



            for signal in HEADER_SIGNALS:



                if signal in row_text:
                    score += 10



            if score > best_score:



                best_score = score
                best_sheet = sheet
                best_row = row



    return (
        best_sheet,
        best_row,
        best_score
    )



# ==========================================================
# SIGNAL MAPPING
# ==========================================================
def map_signals(df):



    SIGNAL_MAP = {



        "app": [



            "APP_r",
            "APP_r_f",
            "Accelerator pedal position",
            "Acc Pedal",
            "Acc Pedal (%)",
            "IN_Pedal_position",
            "ACCPF"



        ],



        "rpm": [



            "Epm_nEng",
            "Engine speed",
            "Engine Speed",
            "IN_Engine_cycle_speed",
            "NE",
            "Eng_Speed"



        ],



        "speed": [



            "VehV_v",
            "Vehicle speed",
            "Vehicle Speed",
            "SPD"



        ],



        "gear": [



            "Tra_numGear",
            "Gear number",
            "Gear No.",
            "Transmission Current Gear",
            "GEARMT"



        ],



        "torque": [



            "ActMod_trqCrS_f",
            "Engine torque",
            "Actual Engine Percent Torque",
            "TRQFIN",
            "Eng torque",
            "AccPed_trqDes",
            "ActMod_trqCurr_mp"



        ],



        "time": [



            "Time (s)",
            "Time_10Hz",
            "Time",
            "time",
            "Timestamp",
            "Event Time"



        ]



    }



    mapping = {}



    lower_cols = {
        str(col).strip().lower(): col
        for col in df.columns
    }



    def locate_column(aliases):



        # exact match first



        for alias in aliases:



            alias_lower = alias.lower()



            for col_lower, original in lower_cols.items():



                if col_lower == alias_lower:



                    return original



        # partial match second



        for alias in aliases:



            alias_lower = alias.lower()



            for col_lower, original in lower_cols.items():



                if alias_lower in col_lower:



                    return original



        return None



    # ---------------------------------
    # TIME
    # ---------------------------------



    found_time = locate_column(
        SIGNAL_MAP["time"]
    )



    if found_time:



        mapping["time"] = found_time



        found_time_lower = (
            str(found_time).lower()
        )



        if (
            "time_10hz"
            in found_time_lower
        ):



            mapping["time_type"] = (
                "timestamp"
            )



        else:



            mapping["time_type"] = (
                "elapsed"
            )



    # ---------------------------------
    # APP RPM SPEED GEAR TORQUE
    # ---------------------------------



    for signal in [



        "app",
        "rpm",
        "speed",
        "gear",
        "torque"



    ]:



        found = locate_column(
            SIGNAL_MAP[signal]
        )



        if found:



            mapping[signal] = found



    return mapping
# ==========================================================
# CLASSIFICATION
# ==========================================================



def classify_climb(
    event_df,
    time_col,
    app_col,
    torque_col,
    speed_col,
    gear_col
):



    if pd.api.types.is_datetime64_any_dtype(
        event_df[time_col]
    ):



        time_sec = (
            event_df[time_col]
            -
            event_df[time_col].iloc[0]
        ).dt.total_seconds()



    else:



        time_sec = pd.to_numeric(
            event_df[time_col],
            errors="coerce"
        )



    app = pd.to_numeric(
        event_df[app_col],
        errors="coerce"
    )



    torque = pd.to_numeric(
        event_df[torque_col],
        errors="coerce"
    )



    speed = pd.to_numeric(
        event_df[speed_col],
        errors="coerce"
    )



    gear = pd.to_numeric(event_df[gear_col], errors="coerce")



    peak_speed = speed.max()



    # Warmup runs
    if peak_speed > 30:



        return "WARMUP"



    torque_max = torque.max()



    if pd.isna(torque_max):



        return "UNSUCCESSFUL"



    if torque_max < 150:



        torque_threshold = (
            torque_max * 0.50
        )



    else:



        torque_threshold = TORQUE_TRIGGER



    mask = (



        app > APP_TRIGGER



        &



        (
            torque > torque_threshold
        )



    )



    dt = (
        time_sec.diff()
        .fillna(0)
    )



    high_load_duration = (
        dt[mask]
        .sum()
    )



    speed_gain = (
        speed.max()
        -
        speed.min()
    )



    valid_gear_present = gear.isin([1,2]).any()



    if not valid_gear_present:
        return "UNSUCCESSFUL"



    if (



        high_load_duration >= SUCCESS_DURATION



        and



        speed_gain >= 10



    ):



        return "SUCCESSFUL"



    return "UNSUCCESSFUL"



# ==========================================================
# DETECTION
# ==========================================================
def detect_climbs(
    df,
    time_col,
    app_col,
    rpm_col,
    torque_col,
    time_type="elapsed"
):



    df = df.copy()



    # =====================================
    # Time handling
    # =====================================



    if time_type == "timestamp":



        df[time_col] = pd.to_datetime(
            df[time_col],
            errors="coerce"
        )



        df = df.dropna(
            subset=[time_col]
        )



        df["_elapsed_seconds"] = (



            df[time_col]



            -



            df[time_col].iloc[0]



        ).dt.total_seconds()



        working_time_col = "_elapsed_seconds"



    else:



        df[time_col] = pd.to_numeric(
            df[time_col],
            errors="coerce"
        )



        df = df.dropna(
            subset=[time_col]
        )



        working_time_col = time_col



    # =====================================
    # Dynamic RPM threshold
    # =====================================



    rpm_max = pd.to_numeric(
        df[rpm_col],
        errors="coerce"
    ).max()



    rpm_trigger = rpm_max * 0.80



    # =====================================
    # Dynamic Torque threshold
    # =====================================



    torque_max = pd.to_numeric(
        df[torque_col],
        errors="coerce"
    ).max()



    if pd.isna(torque_max):



        torque_trigger = TORQUE_TRIGGER



    elif torque_max < 150:



        torque_trigger = (
            torque_max * 0.50
        )



    else:



        torque_trigger = TORQUE_TRIGGER



    # =====================================
    # Debug
    # =====================================



    print(
        f"Max RPM = {rpm_max:.0f}"
    )



    print(
        f"RPM Trigger = {rpm_trigger:.0f}"
    )



    print(
        f"Max Torque = {torque_max:.1f}"
    )



    print(
        f"Torque Trigger = {torque_trigger:.1f}"
    )



    # =====================================
    # State machine
    # =====================================



    events = []



    active = False



    trigger_timer = 0.0
    release_timer = 0.0



    trigger_time = None



    for i in range(1, len(df)):



        current_time = (
            df.iloc[i][working_time_col]
        )



        previous_time = (
            df.iloc[i - 1][working_time_col]
        )



        dt = (
            current_time
            - previous_time
        )



        if pd.isna(dt):
            continue



        app = pd.to_numeric(
            df.iloc[i][app_col],
            errors="coerce"
        )



        rpm = pd.to_numeric(
            df.iloc[i][rpm_col],
            errors="coerce"
        )



        torque = pd.to_numeric(
            df.iloc[i][torque_col],
            errors="coerce"
        )



        start_condition = (



            app > APP_TRIGGER



            and



            rpm > rpm_trigger



            and



            torque > torque_trigger



        )



        # ---------------------------------
        # Waiting for start
        # ---------------------------------



        if not active:



            if start_condition:



                trigger_timer += dt



            else:



                trigger_timer = 0.0



            if trigger_timer >= 0.5:



                active = True



                trigger_time = (current_time - trigger_timer)



                release_timer = 0.0



        # ---------------------------------
        # Event active
        # ---------------------------------



        else:



            if app < 10:



                release_timer += dt



            else:



                release_timer = 0.0



            if release_timer >= 1.0:



                end_time = current_time



                event_df = df[



                    (
                        df[working_time_col]
                        >=
                        trigger_time
                        - PRE_EVENT_TIME
                    )



                    &



                    (
                        df[working_time_col]
                        <=
                        end_time
                        + POST_EVENT_TIME
                    )



                ].copy()



                events.append({



                    "start_time":
                        trigger_time,



                    "end_time":
                        end_time,



                    "data":
                        event_df



                })



                active = False



                trigger_timer = 0.0



                release_timer = 0.0



        # ------------------------------------
    # Final open event
    # ------------------------------------



    if active:



        end_time = (
            df.iloc[-1][working_time_col]
        )



        event_df = df[
            (
                df[
                    working_time_col
                ]
                >=
                trigger_time
                - PRE_EVENT_TIME
            )
            &
            (
                df[
                    working_time_col
                ]
                <=
                end_time
            )
        ].copy()



        events.append({



            "start_time":
                trigger_time,



            "end_time":
                end_time,



            "data":
                event_df



        })



    # ------------------------------------
    # Merge nearby events
    # ------------------------------------



    if not events:



        return events



    merged_events = []



    current = events[0]



    for nxt in events[1:]:



        gap = (



            nxt["start_time"]



            -



            current["end_time"]



        )



        if gap <= 5:



            current["end_time"] = max(
                current["end_time"],
                nxt["end_time"]
            )



            current["data"] = (
                pd.concat(
                    [
                        current["data"],
                        nxt["data"]
                    ]
                )
                .drop_duplicates()
                .sort_values(
                    by=current["data"].columns[0]
                )
            )



        else:



            merged_events.append(
                current
            )



            current = nxt



    merged_events.append(current)



    return merged_events



# ==========================================================
# REPORT
# ==========================================================



def get_climb_metrics(data, signals):



    speed = pd.to_numeric(
        data[signals["speed"]],
        errors="coerce"
    )



    rpm = pd.to_numeric(
        data[signals["rpm"]],
        errors="coerce"
    )



    gear = pd.to_numeric(
        data[signals["gear"]],
        errors="coerce"
    )



    app = pd.to_numeric(
        data[signals["app"]],
        errors="coerce"
    )



    climb_mask = (
        (app > 80)
        &
        (speed > speed.min() + 1)
    )



    if climb_mask.sum() < 5:
        return None, None



    climb_speed = speed.loc[climb_mask]
    climb_rpm = rpm.loc[climb_mask]



    # Actual climbing gear
    peak_speed_idx = climb_speed.idxmax()



    climb_gear_value = gear.loc[peak_speed_idx]



    # Mid-climb RPM valley
    rpm_middle = climb_rpm.iloc[
        int(len(climb_rpm) * 0.2):
        int(len(climb_rpm) * 0.8)
    ]



    if len(rpm_middle):
        rpm_drop = rpm_middle.min()
    else:
        rpm_drop = climb_rpm.min()



    return climb_gear_value, rpm_drop





# ==========================================================
# REPORT
# ==========================================================



def create_report(
    events,
    signals,
    gradeability_inputs=None
):



    output = io.BytesIO()



    writer = pd.ExcelWriter(
        output,
        engine="xlsxwriter"
    )



    workbook = writer.book



    summary_rows = []



    for idx, event in enumerate(
        events,
        start=1
    ):



        data = event["data"]



        result = classify_climb(
            data,
            signals["time"],
            signals["app"],
            signals["torque"],
            signals["speed"],
            signals["gear"]
        )



        speed_gain = (



            data[
                signals["speed"]
            ].max()



            -



            data[
                signals["speed"]
            ].min()



        )



        climb_gear, rpm_drop = get_climb_metrics(
            data,
            signals
        )



        summary_rows.append({
            "Attempt": idx,
            "Classification": result,
            "Start": round(event["start_time"],2),
            "End": round(event["end_time"],2),



            "Peak Speed":
                round(data[signals["speed"]].max(),2),



            "Peak RPM":
                round(data[signals["rpm"]].max(),2),



            "Peak APP":
                round(data[signals["app"]].max(),2),



            "Peak Torque":
                round(data[signals["torque"]].max(),2),



            "Speed Gain":
                round(speed_gain,2),



            "Climb Gear":
                climb_gear,



            "Min RPM During Climb":
                round(rpm_drop,0)
                if rpm_drop is not None
                else None,



            })



        sheet_name = (
            f"Attempt_{idx}"
        )



        data.to_excel(



            writer,



            sheet_name=sheet_name,



            index=False



        )



        worksheet = (
            writer.sheets[sheet_name]
        )



        # =====================================
        # Column indices
        # =====================================



        cols = list(data.columns)



        time_idx = cols.index(
            signals["time"]
        )



        speed_idx = cols.index(
            signals["speed"]
        )



        app_idx = cols.index(
            signals["app"]
        )



        torque_idx = cols.index(
            signals["torque"]
        )



        gear_idx = cols.index(
            signals["gear"]
        )



        rpm_idx = cols.index(
            signals["rpm"]
        )



        row_count = len(data)



        # =====================================
        # Main chart
        # =====================================



        chart = workbook.add_chart({



            "type":
                "scatter",



            "subtype":
                "straight"



        })



        # Vehicle Speed



        chart.add_series({



            "name":
                "Vehicle Speed",



            "categories":
                [
                    sheet_name,
                    1,
                    time_idx,
                    row_count,
                    time_idx
                ],



            "values":
                [
                    sheet_name,
                    1,
                    speed_idx,
                    row_count,
                    speed_idx
                ],



            "line": {



                "color":
                    "blue",



                "width":
                    1.5



            }



        })



        # APP



        chart.add_series({



            "name":
                "APP (%)",



            "categories":
                [
                    sheet_name,
                    1,
                    time_idx,
                    row_count,
                    time_idx
                ],



            "values":
                [
                    sheet_name,
                    1,
                    app_idx,
                    row_count,
                    app_idx
                ],



            "line": {



                "color":
                    "green",



                "width":
                    2



            }



        })



        # Torque



        chart.add_series({



            "name":
                "Torque",



            "categories":
                [
                    sheet_name,
                    1,
                    time_idx,
                    row_count,
                    time_idx
                ],



            "values":
                [
                    sheet_name,
                    1,
                    torque_idx,
                    row_count,
                    torque_idx
                ],



            "y2_axis":
                    True,



            "line": {



                "color":
                    "orange",



                "width":
                    1.5



            }



        })



        # Gear



        chart.add_series({



            "name":
                "Gear Display",



            "categories":
                [
                    sheet_name,
                    1,
                    time_idx,
                    row_count,
                    time_idx
                ],



            "values":
                [
                    sheet_name,
                    1,
                    gear_idx,
                    row_count,
                    gear_idx
                ],



            "line": {



                "color":
                    "purple",



                "width":
                    2



            }



        })



        # RPM secondary axis



        chart.add_series({



            "name":
                "Engine RPM",



            "categories":
                [
                    sheet_name,
                    1,
                    time_idx,
                    row_count,
                    time_idx
                ],



            "values":
                [
                    sheet_name,
                    1,
                    rpm_idx,
                    row_count,
                    rpm_idx
                ],



            "y2_axis":
                True,



            "line": {



                "color":
                    "red",



                "width":
                    1.5



            }



        })



        # =====================================
        # Formatting
        # =====================================



        chart.set_title({



            "name":
                "Gradeability Climb Analysis"



        })



        chart.set_size({



            "width":
                1100,



            "height":
                550



        })



        chart.set_legend({



            "position":
                "bottom"



        })



        chart.set_x_axis({



            "name":
                "Time (s)",



            "num_format":
                "0",



            "label_position":
                "low",



            "major_unit":
                5,



            "major_gridlines": {
                "visible": True
            }



        })



        chart.set_y_axis({



            "name":
                "Speed / APP / Gear",



            "min":
                0,



            "max":
                100,



            "major_unit":
                10,



            "major_gridlines": {
                "visible": True
            }



        })



        chart.set_y2_axis({



            "name":
                "Engine RPM / Engine Torque",



            "min":
                0,



            "max":
                3000,



            "major_unit":
                500



        })



        # White plot area



        chart.set_plotarea({



            "fill": {



                "color":
                    "#FFFFFF"



            },



            "border": {



                "color":
                    "#DDDDDD"



            }



        })



        chart.set_chartarea({



            "fill": {



                "color":
                    "#DDDDDD"



            }



        })



        worksheet.insert_chart(
            "J2",
            chart
        )



    # ==========================================
    # Summary Sheet (Excel Table)
    # ==========================================



    summary_df = pd.DataFrame(summary_rows)



    summary_df.to_excel(
        writer,
        sheet_name="Summary",
        index=False,
        startrow=0,
        startcol=0
    )



    summary_ws = writer.sheets["Summary"]



    # Add Excel table
    if not summary_df.empty:



        column_settings = [
            {"header": col}
            for col in summary_df.columns
        ]



        summary_ws.add_table(
            0,                              # first row
            0,                              # first col
            len(summary_df),                # last row
            len(summary_df.columns) - 1,    # last col
            {
                "name": "GradeabilitySummary",
                "style": "Table Style Medium 2",
                "columns": column_settings,
                "autofilter": True
            }
        )





    # Optional: autosize columns
    for col_num, column in enumerate(summary_df.columns):



        max_len = max(
            len(str(column)),
            summary_df[column].astype(str).map(len).max()
            if len(summary_df) > 0 else 0
        )



        summary_ws.set_column(
            col_num,
            col_num,
            min(max_len + 2, 30)
        )



    # Freeze header row
    summary_ws.freeze_panes(1, 0)



    # ==========================================================
    # GRADEABILITY RESULT SHEET
    # ==========================================================



    if gradeability_inputs:



        grade_ws = workbook.add_worksheet(
            "Gradeability Result"
        )



        header_format = workbook.add_format({
            "bold": True,
            "align": "center",
            "valign": "vcenter",
            "bg_color": "#8EAADB",
            "border": 1
        })



        cell_format = workbook.add_format({
            "align": "center",
            "border": 1
        })



        result_format = workbook.add_format({
            "align": "center",
            "border": 1,
            "bold": True,
            "font_color": "green"
        })



        headers = [
            "Test Condition",
            "Tested GVW (kg)",
            "Gradient Used (%)",
            "Gear Number",
            "Result",
            "Achieved (%)",
            "Prediction (%)",
            "Max Torque (Nm)"
        ]



        for col_num, head in enumerate(headers):
            grade_ws.write(
                0,
                col_num,
                head,
                header_format
            )



        predicted_grad = gradeability_inputs[
            "Predicted Gradient (%)"
        ]



        tested_grad = gradeability_inputs[
            "Tested Gradient (%)"
        ]



        reference_gvw = gradeability_inputs[
            "Reference GVW"
        ]



        tested_gvw = gradeability_inputs["Tested GVW"]
        achieved_grad = gradeability_inputs["Achieved Gradient (%)"]



        row = 1



        for idx, event in enumerate(events, start=1):



            data = event["data"]



            max_torque = pd.to_numeric(
                data[signals["torque"]],
                errors="coerce"
            ).max()



            climb_gear, rpm_drop = get_climb_metrics(
                data,
                signals
            )



            gear_no = climb_gear



            
            result = classify_climb(
                data,
                signals["time"],
                signals["app"],
                signals["torque"],
                signals["speed"],
                signals["gear"]
            )



            grade_ws.write(
                row,0,"Restart",cell_format
            )



            grade_ws.write(
                row,1,
                round(tested_gvw,0),
                cell_format
            )



            grade_ws.write(
                row,2,
                tested_grad,
                cell_format
            )



            grade_ws.write(
                row,3,
                gear_no,
                cell_format
            )



            grade_ws.write(
                row,4,
                result,
                result_format
            )



            grade_ws.write(
                row,5,
                round(achieved_grad,2),
                cell_format
            )



            grade_ws.write(
                row,6,
                predicted_grad,
                cell_format
            )



            grade_ws.write(
                row,7,
                round(max_torque,0),
                cell_format
            )



            row += 1



        grade_ws.set_column("A:H",20)



        grade_ws.add_table(
            0,
            0,
            row-1,
            7,
            {
                "style":
                "Table Style Medium 2",
                "columns":[
                    {"header": "Test Condition"},
                    {"header": "Tested GVW (kg)"},
                    {"header": "Gradient Used (%)"},
                    {"header": "Gear Number"},
                    {"header": "Result"},
                    {"header": "Achieved Gradient(%)"},
                    {"header": "Predicted Gradient (%)"},
                    {"header": "Max Torque (Nm)"}
                ]
            }
        )



    writer.close()
    output.seek(0)
    return output



# ==========================================================
# UI
# ==========================================================



# ==========================================================
# TKINTER UI
# ==========================================================



class GradeabilityApp:



    def __init__(self, root):



        self.root = root
        self.root.title("Gradeability Climb Detector")
        self.root.geometry("1000x700")



        self.df = None
        self.signals = None
        self.filepath = None



        title = tk.Label(
            root,
            text="Gradeability Climb Detector",
            font=("Segoe UI", 16, "bold")
        )
        title.pack(pady=10)



        btn_frame = tk.Frame(root)
        btn_frame.pack()



        self.gradeability_inputs = {}



        self.load_btn = tk.Button(
            btn_frame,
            text="Load XLSX / CSV",
            command=self.load_file_click
        )
        self.load_btn.pack(side=tk.LEFT, padx=10)



        self.detect_btn = tk.Button(
            btn_frame,
            text="Detect Climbs",
            command=self.detect_click,
            state=tk.DISABLED
        )
        self.detect_btn.pack(side=tk.LEFT, padx=10)



        # ==================================================
        # Gradeability Inputs
        # ==================================================



        input_frame = tk.LabelFrame(
            root,
            text="Achieved Gradeability Calculation"
        )
        input_frame.pack(fill="x", padx=10, pady=5)



        tk.Label(input_frame,text="Predicted Gradient (%)").grid(row=0,column=0,padx=5,pady=5)
        self.predicted_entry = tk.Entry(input_frame,width=15)
        self.predicted_entry.grid(row=0,column=1)



        tk.Label(input_frame,text="Tested Gradient (%)").grid(row=0,column=2,padx=5,pady=5)
        self.tested_entry = tk.Entry(input_frame,width=15)
        self.tested_entry.grid(row=0,column=3)



        tk.Label(input_frame,text="Reference GVW (kg)").grid(row=0,column=4,padx=5,pady=5)
        self.gvw_entry = tk.Entry(input_frame,width=15)
        self.gvw_entry.grid(row=0,column=5)



        tk.Label(input_frame, text="Actual Tested GVW (kg)").grid(row=0, column=6,padx=5, pady=5)
        self.tested_gvw_entry=tk.Entry(input_frame, width=15)
        self.tested_gvw_entry.grid(row=0, column=7)




        tk.Button(
            input_frame,
            text="Calculate",
            command=self.calculate_gradeability
        ).grid(row=0,column=8,padx=10)



        self.log = scrolledtext.ScrolledText(
            root,
            width=120,
            height=35
        )



        self.log.pack(
            fill=tk.BOTH,
            expand=True,
            padx=10,
            pady=10
        )



    def write(self, msg):



        self.log.insert(
            tk.END,
            str(msg) + "\n"
        )



        self.log.see(tk.END)



    def calculate_gradeability(self):



        try:



            predicted_grad = float(
                self.predicted_entry.get()
            )



            tested_grad = float(
                self.tested_entry.get()
            )



            reference_gvw = float(
                self.gvw_entry.get()
            )



            tested_gvw = float(self.tested_gvw_entry.get())



            theta1 = math.atan(
                predicted_grad / 100
            )



            theta2 = math.atan(
                tested_grad / 100
            )



            equivalent_gvw = (
                reference_gvw
                * math.sin(theta1)
                / math.sin(theta2)
            )



            sin_theta3 = (
                tested_gvw
                * math.sin(theta2)
            ) / reference_gvw



            sin_theta3 = max(
                -1,
                min(
                    1,
                    sin_theta3
                )
            )



            theta3 = math.asin(
                sin_theta3
            )



            achieved_grad = (
                math.tan(theta3)
                * 100
            )



            self.gradeability_inputs = {
                "Predicted Gradient (%)":
                    predicted_grad,
                "Tested Gradient (%)":
                    tested_grad,
                "Reference GVW":
                    reference_gvw,
                "Tested GVW":
                    tested_gvw,
                "Equivalent GVW":
                    round(equivalent_gvw,2),
                "Achieved Gradient (%)":
                    round(achieved_grad,2)
            }
            self.detect_btn.config(state=tk.NORMAL)



            messagebox.showinfo(
                "Gradeabilty Calculated",
                f"Achieved Gradeabilty = " f"{achieved_grad:.2f}%"
            )



        except Exception as e:
            messagebox.showerror(
                "Error",
                str(e)
            )
            
    def load_file_click(self):



        try:



            self.filepath = filedialog.askopenfilename(
                filetypes=[
                    ("Excel Files", "*.xlsx"),
                    ("CSV Files", "*.csv")
                ]
            )



            if not self.filepath:
                return



            if self.filepath.lower().endswith(".csv"):



                self.df = pd.read_csv(
                    self.filepath
                )



                sheet = "CSV"
                header = 0
                score = 100



            else:



                sheet, header, score = (
                    detect_sheet_and_header(
                        self.filepath
                    )
                )

                if sheet is None:
                    raise ValueError("Could not detect a valid sheet with required signals.")

                self.df = pd.read_excel(
                    self.filepath,
                    sheet_name=sheet,
                    header=header
                )



                self.df.dropna(
                    axis=1,
                    how="all",
                    inplace=True
                )



                self.df.dropna(
                    how="all",
                    inplace=True
                )



            self.df.columns = [str(c).strip()  for c in self.df.columns]    
            self.signals = map_signals(
                self.df
            )



            # ==========================================
            # FORCE NUMERIC SIGNALS
            # ==========================================



            numeric_signals = [
                "app",
                "rpm",
                "torque",
                "speed",
                "gear"
            ]



            for signal in numeric_signals:



                if signal in self.signals:



                    self.df[
                        self.signals[signal]
                    ] = pd.to_numeric(
                        self.df[
                            self.signals[signal]
                        ],
                        errors="coerce"
                    )



            self.write(
                "File loaded successfully"
            )



            self.write(
                f"Sheet: {sheet}"
            )



            self.write(
                f"Header Row: {header}"
            )



            self.write(
                f"Confidence: {score}"
            )



            self.write(
                "\nSignal Mapping:"
            )



            self.write(
                self.signals
            )



            messagebox.showinfo(
                "Success",
                "File loaded successfully"
            )



        except Exception as e:



            messagebox.showerror(
                "Error",
                str(e)
            )



    def detect_click(self):



        try:



            if self.df is None:



                messagebox.showerror(
                        "Error",
                        "Please Calculate before Detect Climbs"
                    )



                return



            required = [
                "time",
                "time_type",
                "app",
                "rpm",
                "torque",
                "speed",
                "gear"
            ]



            missing = [
                x
                for x in required
                if x not in self.signals
            ]



            if missing:



                messagebox.showerror(
                    "Missing Signals",
                    str(missing)
                )



                return



            climbs = detect_climbs(
                self.df,
                self.signals["time"],
                self.signals["app"],
                self.signals["rpm"],
                self.signals["torque"],
                self.signals["time_type"]
            )



            self.write(
                f"\nClimbs Found: {len(climbs)}"
            )
            
            report = create_report(
                climbs,
                self.signals,
                self.gradeability_inputs
            )



            save_path = (
                filedialog.asksaveasfilename(
                    defaultextension=".xlsx",
                    filetypes=[
                        (
                            "Excel Files",
                            "*.xlsx"
                        )
                    ]
                )
            )



            if save_path:



                with open(
                    save_path,
                    "wb"
                ) as f:



                    f.write(
                        report.getvalue()
                    )



                messagebox.showinfo(
                    "Success",
                    f"Report saved:\n{save_path}"
                )



        except Exception as e:



            messagebox.showerror(
                "Error",
                str(e)
            )




if __name__ == "__main__":



    root = tk.Tk()



    app = GradeabilityApp(root)



    root.mainloop()

