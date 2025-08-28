'''
Algorithm 1 Assignment

Omkar Kadam - 2511AI49
Problem Statement - https://www.youtube.com/watch?v=qurAoP48vbw

''' 

import openpyxl
from openpyxl import Workbook
import math
import csv
import os
import glob
import re

workbook = openpyxl.load_workbook('a1/input_Make Groups.xlsx')
sheet = workbook["Sheet1"]
rows = sheet.max_row

def clear_old_csv():
    folders = [
        "a1/full_branchwise",
        "a1/group_branch_wise_mix",
        "a1/group_uniform_mix"
    ]
    for folder in folders:
        files = glob.glob(os.path.join(folder, "*.csv"))
        for file in files:
            open(file, "w").close()

clear_old_csv()

def create_branchwise():
    for i in range(2, rows + 1):
        branch_code = sheet.cell(row=i, column=1).value[4:6]
        path = f"a1/full_branchwise/{branch_code}.csv"
        exists = os.path.isfile(path)
        with open(path, "a", newline="") as f:
            writer = csv.writer(f)
            if not exists:
                writer.writerow(["Roll", "Name", "Email"])
            roll = sheet.cell(row=i, column=1).value
            name = sheet.cell(row=i, column=2).value
            email = name + "@mycollege.in"
            writer.writerow([roll, name, email])

create_branchwise()

groups = int(input("Enter the number of groups : "))
students = rows - 1

def branchwise_mix(groups, rows):
    for i in range(2, rows + 1):
        path = f"a1/group_branch_wise_mix/G{str((i + 1) % groups)}.csv"
        exists = os.path.isfile(path)
        with open(path, "a", newline="") as f:
            writer = csv.writer(f)
            if not exists:
                writer.writerow(["Roll", "Name", "Email"])
            roll = sheet.cell(row=i, column=1).value
            name = sheet.cell(row=i, column=2).value
            email = name + "@mycollege.in"
            writer.writerow([roll, name, email])

branchwise_mix(groups, rows)

branch_list = []
for cell in list(sheet.columns)[4]:
    if cell.value is not None and cell.value != 'Unique':
        branch_list.append(cell.value[:2])

branch_counts = {}
for b in branch_list:
    path = f"a1/full_branchwise/{b}.csv"
    with open(path, 'r') as f:
        count = sum(1 for _ in f) - 1
    branch_counts[b] = max(count, 0)

branch_sorted = dict(sorted(branch_counts.items(), key=lambda x: x[1], reverse=True))
limit = math.ceil(students / groups)

counters = [0] * groups
current = 0

for b, freq in branch_sorted.items():
    path = f"a1/full_branchwise/{b}.csv"
    with open(path, "r") as f:
        reader = csv.reader(f)
        next(reader, None)
        for row in reader:
            while counters[current] >= limit:
                current = (current + 1) % groups
            write_path = f"a1/group_uniform_mix/G{current+1}.csv"
            exists = os.path.isfile(write_path)
            with open(write_path, "a", newline="") as wf:
                writer = csv.writer(wf)
                if not exists:
                    writer.writerow(["Roll", "Name", "Email"])
                writer.writerow(row)
            counters[current] += 1

def export_results():
    out_dir = "a1/Output"
    os.makedirs(out_dir, exist_ok=True)

    out_branchwise = f"{out_dir}/branchwise_mix.xlsx"
    out_uniform = f"{out_dir}/uniform_mix.xlsx"

    wb1 = Workbook()
    ws1 = wb1.active
    ws1.title = "Group_Branchwise_Mix"
    for i, b in enumerate(branch_list, start=2):
        ws1.cell(row=1, column=i, value=b)
    ws1.cell(row=1, column=len(branch_list) + 2, value="Total")

    input1 = "a1/group_branch_wise_mix"
    for g in range(groups):
        path = f"{input1}/G{g}.csv"
        counts = {b: 0 for b in branch_list}
        total = 0
        try:
            with open(path, "r") as f:
                reader = csv.reader(f)
                for row in reader:
                    if not row:
                        continue
                    roll = row[0]
                    for b in branch_list:
                        if re.search(rf"{b}\d+", roll):
                            counts[b] += 1
                            total += 1
                            break
            row_id = g + 2
            ws1.cell(row=row_id, column=1, value=f"G{g}")
            for i, b in enumerate(branch_list, start=2):
                ws1.cell(row=row_id, column=i, value=counts[b])
            ws1.cell(row=row_id, column=len(branch_list) + 2, value=total)
        except FileNotFoundError:
            row_id = g + 2
            ws1.cell(row=row_id, column=1, value=f"G{g}")
            for i in range(2, len(branch_list) + 2):
                ws1.cell(row=row_id, column=i, value=0)
            ws1.cell(row=row_id, column=len(branch_list) + 2, value=0)
    wb1.save(out_branchwise)

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "Group_Uniform_Mix"
    for i, b in enumerate(branch_list, start=2):
        ws2.cell(row=1, column=i, value=b)
    ws2.cell(row=1, column=len(branch_list) + 2, value="Total")

    input2 = "a1/group_uniform_mix"
    for g in range(groups):
        path = f"{input2}/G{g+1}.csv"
        counts = {b: 0 for b in branch_list}
        total = 0
        try:
            with open(path, "r") as f:
                reader = csv.reader(f)
                for row in reader:
                    if not row:
                        continue
                    roll = row[0]
                    for b in branch_list:
                        if re.search(rf"{b}\d+", roll):
                            counts[b] += 1
                            total += 1
                            break
            row_id = g + 2
            ws2.cell(row=row_id, column=1, value=f"G{g}")
            for i, b in enumerate(branch_list, start=2):
                ws2.cell(row=row_id, column=i, value=counts[b])
            ws2.cell(row=row_id, column=len(branch_list) + 2, value=total)
        except FileNotFoundError:
            row_id = g + 2
            ws2.cell(row=row_id, column=1, value=f"G{g}")
            for i in range(2, len(branch_list) + 2):
                ws2.cell(row=row_id, column=i, value=0)
            ws2.cell(row=row_id, column=len(branch_list) + 2, value=0)
    wb2.save(out_uniform)

export_results()


'''
for i in branches:
    print(i)
'''
