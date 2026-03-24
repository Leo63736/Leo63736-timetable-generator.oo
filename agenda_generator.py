import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment

# Read the text file
data = []
with open('midterm_agenda.txt', 'r', encoding='utf-8') as f:
    for line in f:
        parts = line.strip().split(',')
        time = parts[0].split(':', 1)[1]
        content = parts[1].split(':', 1)[1]
        speaker = parts[2].split(':', 1)[1]
        data.append([time, content, speaker])

# Create DataFrame
df = pd.DataFrame(data, columns=['時間', '內容', '講者'])

# Write to Excel
df.to_excel('agenda.xlsx', index=False)

# Load workbook to handle merges
wb = load_workbook('agenda.xlsx')
ws = wb.active

# Handle horizontal merge: if speaker is '無', merge content and speaker columns
for row in range(2, len(data) + 2):  # Start from row 2 (after header)
    speaker = ws.cell(row=row, column=3).value
    if speaker == '無':
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
        ws.cell(row=row, column=2).alignment = Alignment(horizontal='center', vertical='center')

# Handle vertical merge: merge speaker cells for consecutive same speakers
current_speaker = None
start_row = 2
for row in range(2, len(data) + 2):
    speaker = ws.cell(row=row, column=3).value
    if speaker != current_speaker:
        if current_speaker is not None and start_row < row - 1:
            ws.merge_cells(start_row=start_row, start_column=3, end_row=row-1, end_column=3)
            ws.cell(row=start_row, column=3).alignment = Alignment(horizontal='center', vertical='center')
        current_speaker = speaker
        start_row = row

# Last group
if current_speaker is not None and start_row <= len(data) + 1:
    ws.merge_cells(start_row=start_row, start_column=3, end_row=len(data)+1, end_column=3)
    ws.cell(row=start_row, column=3).alignment = Alignment(horizontal='center', vertical='center')

# Save the workbook
wb.save('agenda.xlsx')

print("agenda.xlsx has been generated successfully.")