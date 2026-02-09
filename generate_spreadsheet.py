"""
MAS Conditioning Plan Spreadsheet Generator
Generates a complete Excel workbook for the 5-week pre-season conditioning program.
"""

import os

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    print("Installing openpyxl...")
    os.system('pip install openpyxl')
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter


def create_spreadsheet():
    wb = Workbook()

    # Styles
    header_font = Font(bold=True, size=12)
    title_font = Font(bold=True, size=14)
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font_white = Font(bold=True, size=12, color="FFFFFF")
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    # ==================== SHEET 1: Player Roster ====================
    ws1 = wb.active
    ws1.title = "Player Roster"

    # Title
    ws1['A1'] = "PLAYER ROSTER & MAS SCORES"
    ws1['A1'].font = title_font
    ws1.merge_cells('A1:G1')

    # Headers
    headers = ['Player Name', 'Position', 'Group', '1-Mile Time (mm:ss)', '1-Mile (seconds)', 'MAS (km/h)', 'MAS (m/s)']
    for col, header in enumerate(headers, 1):
        cell = ws1.cell(row=3, column=col, value=header)
        cell.font = header_font_white
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')
        cell.border = thin_border

    # Sample data rows with formulas
    positions = ['GK', 'CB', 'CB', 'RB', 'LB', 'CDM', 'CM', 'CM', 'RW', 'LW', 'ST']
    groups = ['Mon/Wed', 'Tue/Thu', 'Tue/Thu + Fri']

    for row in range(4, 54):  # 50 player rows
        ws1.cell(row=row, column=1, value='').border = thin_border  # Name (blank for input)
        ws1.cell(row=row, column=2, value='').border = thin_border  # Position
        ws1.cell(row=row, column=3, value='').border = thin_border  # Group
        ws1.cell(row=row, column=4, value='').border = thin_border  # 1-Mile Time

        # Formula: Convert mm:ss to seconds
        ws1.cell(row=row, column=5,
                 value=f'=IF(D{row}="","",MINUTE(D{row})*60+SECOND(D{row}))').border = thin_border

        # Formula: Calculate MAS in km/h
        # MAS = (1609.34 / seconds) * 3.6 * 1.06
        ws1.cell(row=row, column=6,
                 value=f'=IF(E{row}="","",ROUND((1609.34/E{row})*3.6*1.06,1))').border = thin_border

        # Formula: MAS in m/s
        ws1.cell(row=row, column=7,
                 value=f'=IF(F{row}="","",ROUND(F{row}/3.6,2))').border = thin_border

    # Set column widths
    ws1.column_dimensions['A'].width = 25
    ws1.column_dimensions['B'].width = 12
    ws1.column_dimensions['C'].width = 15
    ws1.column_dimensions['D'].width = 20
    ws1.column_dimensions['E'].width = 15
    ws1.column_dimensions['F'].width = 12
    ws1.column_dimensions['G'].width = 12

    # Instructions
    ws1['A56'] = "INSTRUCTIONS:"
    ws1['A56'].font = Font(bold=True)
    ws1['A57'] = "1. Enter player name in column A"
    ws1['A58'] = "2. Enter position (GK, CB, RB, LB, CDM, CM, RW, LW, ST) in column B"
    ws1['A59'] = "3. Enter training group (Mon/Wed, Tue/Thu, or Tue/Thu + Fri) in column C"
    ws1['A60'] = "4. Enter 1-mile time as mm:ss (e.g., 6:15) in column D"
    ws1['A61'] = "5. MAS values will calculate automatically"

    # ==================== SHEET 2: Training Zones ====================
    ws2 = wb.create_sheet("Training Zones")

    ws2['A1'] = "TRAINING ZONES BY MAS"
    ws2['A1'].font = title_font
    ws2.merge_cells('A1:H1')

    # Zone headers
    zone_headers = ['MAS (km/h)', 'Recovery (65%)', 'Aerobic (78%)', 'Threshold (85%)',
                    'MAS Zone (95%)', 'MAS (100%)', 'Supra (105%)', 'Supra+ (110%)']
    for col, header in enumerate(zone_headers, 1):
        cell = ws2.cell(row=3, column=col, value=header)
        cell.font = header_font_white
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')
        cell.border = thin_border

    # MAS values from 12 to 21 km/h
    for row, mas in enumerate(range(120, 215, 5), 4):  # 12.0 to 21.0
        mas_value = mas / 10
        ws2.cell(row=row, column=1, value=mas_value).border = thin_border
        ws2.cell(row=row, column=2, value=round(mas_value * 0.65, 1)).border = thin_border
        ws2.cell(row=row, column=3, value=round(mas_value * 0.78, 1)).border = thin_border
        ws2.cell(row=row, column=4, value=round(mas_value * 0.85, 1)).border = thin_border
        ws2.cell(row=row, column=5, value=round(mas_value * 0.95, 1)).border = thin_border
        ws2.cell(row=row, column=6, value=round(mas_value * 1.00, 1)).border = thin_border
        ws2.cell(row=row, column=7, value=round(mas_value * 1.05, 1)).border = thin_border
        ws2.cell(row=row, column=8, value=round(mas_value * 1.10, 1)).border = thin_border

    for col in range(1, 9):
        ws2.column_dimensions[get_column_letter(col)].width = 14

    # ==================== SHEET 3: Lookup Tables ====================
    ws3 = wb.create_sheet("Lookup Tables")

    ws3['A1'] = "TARGET TIMES FOR INTERVAL DISTANCES"
    ws3['A1'].font = title_font
    ws3.merge_cells('A1:I1')

    ws3['A3'] = "Find your MAS in the left column, then read across for target times at each distance and intensity."
    ws3.merge_cells('A3:I3')

    # 400m table
    ws3['A5'] = "400m INTERVALS"
    ws3['A5'].font = Font(bold=True, size=12)

    headers_400 = ['MAS', '85% (mm:ss)', '90% (mm:ss)', '95% (mm:ss)', '100% (mm:ss)', '105% (mm:ss)']
    for col, header in enumerate(headers_400, 1):
        cell = ws3.cell(row=6, column=col, value=header)
        cell.font = header_font_white
        cell.fill = header_fill
        cell.border = thin_border

    for row, mas in enumerate(range(130, 200, 5), 7):  # 13.0 to 19.5
        mas_value = mas / 10
        ws3.cell(row=row, column=1, value=mas_value).border = thin_border
        for col, intensity in enumerate([0.85, 0.90, 0.95, 1.00, 1.05], 2):
            speed_mps = (mas_value * intensity) / 3.6
            time_sec = 400 / speed_mps
            minutes = int(time_sec // 60)
            seconds = int(time_sec % 60)
            ws3.cell(row=row, column=col, value=f"{minutes}:{seconds:02d}").border = thin_border

    # 200m table
    ws3['A22'] = "200m INTERVALS"
    ws3['A22'].font = Font(bold=True, size=12)

    headers_200 = ['MAS', '95% (sec)', '100% (sec)', '105% (sec)', '110% (sec)']
    for col, header in enumerate(headers_200, 1):
        cell = ws3.cell(row=23, column=col, value=header)
        cell.font = header_font_white
        cell.fill = header_fill
        cell.border = thin_border

    for row, mas in enumerate(range(130, 200, 5), 24):
        mas_value = mas / 10
        ws3.cell(row=row, column=1, value=mas_value).border = thin_border
        for col, intensity in enumerate([0.95, 1.00, 1.05, 1.10], 2):
            speed_mps = (mas_value * intensity) / 3.6
            time_sec = 200 / speed_mps
            ws3.cell(row=row, column=col, value=round(time_sec, 0)).border = thin_border

    # Distance per 30 seconds table
    ws3['A39'] = "DISTANCE COVERED IN 30 SECONDS"
    ws3['A39'].font = Font(bold=True, size=12)

    headers_30s = ['MAS', '95% (m)', '100% (m)', '105% (m)']
    for col, header in enumerate(headers_30s, 1):
        cell = ws3.cell(row=40, column=col, value=header)
        cell.font = header_font_white
        cell.fill = header_fill
        cell.border = thin_border

    for row, mas in enumerate(range(130, 200, 5), 41):
        mas_value = mas / 10
        ws3.cell(row=row, column=1, value=mas_value).border = thin_border
        for col, intensity in enumerate([0.95, 1.00, 1.05], 2):
            speed_mps = (mas_value * intensity) / 3.6
            distance = speed_mps * 30
            ws3.cell(row=row, column=col, value=round(distance, 0)).border = thin_border

    for col in range(1, 7):
        ws3.column_dimensions[get_column_letter(col)].width = 14

    # ==================== SHEETS 4-8: Weekly Menus ====================
    weeks_data = {
        "Week 1 Menu": {
            "title": "WEEK 1: AEROBIC FOUNDATION",
            "conditioning": [
                ("A1 - Long Intervals", "4 x 4 min @ 85% MAS", "3 min active recovery between", "Rebuild aerobic base"),
                ("A2 - Tempo Run", "20-25 min continuous @ 78% MAS", "Steady pace throughout", "Aerobic reconditioning"),
                ("A3 - Aerobic Fartlek", "25 min with 6-8 surges @ 90% MAS", "Jog recovery between surges", "Base + intensity exposure"),
            ],
            "strength": [
                ("B1 - Hip Dominant", "RDL 3x8, Hip Thrust 3x10, Nordic (assisted) 3x5, SL Glute Bridge 2x10, Plank 3x30s", "RPE 6-7", "35-40 min"),
                ("B2 - Knee Dominant", "Goblet/Back Squat 3x8 @65%, Bulgarian Split Squat 2x8, Step-Up 2x8, Dead Bug 3x8, Side Plank 2x20s", "RPE 6-7", "35-40 min"),
                ("B3 - Upper + Core", "Push-ups 3x12, DB Row 3x10, OH Press 3x10, Pallof Press 3x10, Ab Wheel 3x8, Band Pull-Apart 3x15", "Moderate", "30-35 min"),
            ]
        },
        "Week 2 Menu": {
            "title": "WEEK 2: AEROBIC DEVELOPMENT",
            "conditioning": [
                ("A4 - Mixed Intervals", "2 sets: 6 x 30s @ 95% MAS", "30s active recovery, 4 min between sets", "Time at VO2max"),
                ("A5 - Long Intervals", "5 x 4 min @ 88% MAS", "3 min active recovery", "Extended aerobic stimulus"),
                ("A2 - Tempo Run", "25-30 min continuous @ 78% MAS", "Maintain steady effort", "Aerobic maintenance"),
                ("A3 - Aerobic Fartlek", "25-30 min with 8-10 surges", "Jog recovery", "Variety"),
            ],
            "strength": [
                ("B4 - Hip Dominant", "RDL 3x8 @70%, SL RDL 2x8, Hip Thrust 3x10, Nordic 3x5, Plank 3x40s", "RPE 7", "35-40 min"),
                ("B5 - Knee Dominant", "Back Squat 3x6 @72%, Bulgarian SS 3x6, Calf Raise 3x12, Dead Bug 3x10, Copenhagen 2x15s", "RPE 7", "35-40 min"),
                ("B3 - Upper + Core", "Same as Week 1", "Maintain", "30-35 min"),
            ]
        },
        "Week 3 Menu": {
            "title": "WEEK 3: RSA INTRODUCTION",
            "conditioning": [
                ("A6 - Short Intervals", "3 sets: 8 x 15s @ 100% MAS", "15s passive recovery, 4 min between sets", "VO2max + glycolytic"),
                ("C1 - RSA Session I", "2 sets: 6 x 20m sprints", "25s recovery, 5 min between sets", "Introduce RSA"),
                ("A4 - Mixed Intervals", "3 sets: 6 x 30s @ 100% MAS", "30s recovery, 4 min between sets", "Progression"),
                ("A5 - Long Intervals", "4 x 4 min @ 90% MAS", "3 min recovery", "Reduced volume"),
            ],
            "strength": [
                ("B6 - Power A", "Jump Squat 3x5, Back Squat 3x5 @75%, Nordic 3x4, Plank w/tap 3x10", "Explosive intent", "35-40 min"),
                ("B7 - Power B", "Box Jump 3x5, Bulgarian SS 3x5 @70%, SL Hip Thrust 3x8, MB Slam 3x8, Ab Wheel 3x8", "Explosive", "35-40 min"),
                ("B3 - Upper + Core", "Same as Week 1", "Maintain", "30-35 min"),
            ]
        },
        "Week 4 Menu": {
            "title": "WEEK 4: RSA EMPHASIS",
            "conditioning": [
                ("C2 - RSA Session II", "3 sets: 6 x 20m sprints", "20s recovery, 4 min between sets", "Fatigue resistance"),
                ("C3 - Speed-RSA Combo", "Part A: 4 x 30m (3 min rec), Part B: 2 sets 5 x 15m (20s rec)", "Quality + RSA", "Mixed session"),
                ("A7 - Glycolytic Intervals", "6 x 60s @ 95% MAS", "90s recovery", "Lactate tolerance"),
                ("A6 - Short Intervals", "2 sets: 8 x 15s @ 105% MAS", "15s recovery, 4 min between sets", "Supramaximal"),
            ],
            "strength": [
                ("B8 - Power A", "Trap Bar Jump 4x4, Back Squat 3x4 @78%, Nordic 3x5, Pallof Press 3x10", "Max intent", "35-40 min"),
                ("B9 - Power B", "Depth Jump to Sprint 3x3, Bulgarian SS 3x4 @75%, Banded Hip Thrust 3x10, Anti-rot holds 3x20s", "Explosive", "35-40 min"),
                ("B3 - Upper + Core", "Same as Week 1", "Maintain", "30-35 min"),
            ]
        },
        "Week 5 Menu": {
            "title": "WEEK 5: TAPER / REALIZATION",
            "conditioning": [
                ("C4 - RSA Sharpener", "2 sets: 5 x 20m sprints", "25s recovery, 5 min between sets", "Maintain RSA, reduce fatigue"),
                ("A8 - Aerobic Maintenance", "2 sets: 5 x 30s @ 95% MAS", "30s recovery, 4 min between sets", "Maintain capacity"),
                ("A5 - Long Intervals", "3 x 4 min @ 88% MAS", "3 min recovery", "Low volume"),
            ],
            "strength": [
                ("B10 - Maintenance", "Back Squat 3x4 @75%, Hip Thrust 2x8, Nordic 2x4, Plank 2x30s", "Quality focus", "25-30 min"),
                ("B3 - Upper + Core", "Push-ups 2x10, DB Row 2x10, Pallof Press 2x10", "Reduced volume", "20-25 min"),
            ]
        }
    }

    for sheet_name, data in weeks_data.items():
        ws = wb.create_sheet(sheet_name)

        ws['A1'] = data["title"]
        ws['A1'].font = title_font
        ws.merge_cells('A1:E1')

        # Conditioning section
        ws['A3'] = "CONDITIONING OPTIONS"
        ws['A3'].font = Font(bold=True, size=12)

        cond_headers = ['Session', 'Protocol', 'Recovery', 'Purpose']
        for col, header in enumerate(cond_headers, 1):
            cell = ws.cell(row=4, column=col, value=header)
            cell.font = header_font_white
            cell.fill = header_fill
            cell.border = thin_border

        for row_offset, session in enumerate(data["conditioning"]):
            row = 5 + row_offset
            for col, value in enumerate(session, 1):
                ws.cell(row=row, column=col, value=value).border = thin_border

        # Strength section
        strength_start = 6 + len(data["conditioning"])
        ws.cell(row=strength_start, column=1, value="STRENGTH OPTIONS").font = Font(bold=True, size=12)

        str_headers = ['Session', 'Exercises', 'Intensity', 'Duration']
        for col, header in enumerate(str_headers, 1):
            cell = ws.cell(row=strength_start + 1, column=col, value=header)
            cell.font = header_font_white
            cell.fill = header_fill
            cell.border = thin_border

        for row_offset, session in enumerate(data["strength"]):
            row = strength_start + 2 + row_offset
            for col, value in enumerate(session, 1):
                ws.cell(row=row, column=col, value=value).border = thin_border

        # Column widths
        ws.column_dimensions['A'].width = 20
        ws.column_dimensions['B'].width = 60
        ws.column_dimensions['C'].width = 35
        ws.column_dimensions['D'].width = 25

    # ==================== SHEET: Quick Reference ====================
    ws_ref = wb.create_sheet("Quick Reference")

    ws_ref['A1'] = "PLAYER QUICK REFERENCE CARD"
    ws_ref['A1'].font = title_font
    ws_ref.merge_cells('A1:D1')

    ws_ref['A3'] = "MY MAS: _____ km/h"
    ws_ref['A3'].font = Font(bold=True, size=14)

    ws_ref['A5'] = "MY TRAINING PACES:"
    ws_ref['A5'].font = Font(bold=True)

    pace_info = [
        ("Recovery (65%)", "_____ km/h = _____ per 400m"),
        ("Aerobic (78%)", "_____ km/h = _____ per 400m"),
        ("Threshold (85%)", "_____ km/h = _____ per 400m"),
        ("MAS Zone (95%)", "_____ km/h = _____ per 400m"),
        ("MAS (100%)", "_____ km/h = _____ per 400m"),
        ("Supramaximal (105%)", "_____ km/h = _____ per 400m"),
    ]

    for row, (zone, value) in enumerate(pace_info, 6):
        ws_ref.cell(row=row, column=1, value=zone)
        ws_ref.cell(row=row, column=2, value=value)

    ws_ref['A14'] = "WEEKLY TARGETS:"
    ws_ref['A14'].font = Font(bold=True)

    weekly_targets = [
        ("Weeks 1-2:", "2-3 Conditioning + 2 Strength sessions"),
        ("Weeks 3-4:", "3-4 Conditioning + 2 Strength sessions"),
        ("Week 5:", "2-3 Conditioning + 1-2 Strength sessions (taper)"),
    ]

    for row, (week, target) in enumerate(weekly_targets, 15):
        ws_ref.cell(row=row, column=1, value=week)
        ws_ref.cell(row=row, column=2, value=target)

    ws_ref.column_dimensions['A'].width = 25
    ws_ref.column_dimensions['B'].width = 45

    # Save the workbook
    output_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'MAS_Conditioning_Plan.xlsx')
    wb.save(output_path)
    print(f"Spreadsheet created successfully: {output_path}")
    return output_path


if __name__ == "__main__":
    create_spreadsheet()
