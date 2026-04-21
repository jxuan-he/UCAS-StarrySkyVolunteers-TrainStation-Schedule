import os
import sys
from pathlib import Path
from collections import defaultdict

try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
except ImportError:
    print("正在安装依赖: openpyxl...")
    os.system(f"{sys.executable} -m pip install openpyxl")
    import openpyxl
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

try:
    import pandas as pd
except ImportError:
    print("正在安装依赖: pandas...")
    os.system(f"{sys.executable} -m pip install pandas")
    import pandas as pd


def check_file(filename):
    """检查文件是否存在"""
    filepath = Path(filename)
    if not filepath.exists():
        print("不存在")
        return None
    print("文件存在")
    return filepath


def get_latest_xlsx():
    """查找当前目录下修改时间最新的 .xlsx 文件"""
    xlsx_files = [f for f in Path('.').iterdir() if f.is_file() and f.suffix.lower() == '.xlsx']
    if not xlsx_files:
        return None
    return max(xlsx_files, key=lambda f: f.stat().st_mtime)


def read_signup(filepath):
    """
    读取问卷星报名表，提取姓名、学号、报名时段
    """
    df = pd.read_excel(filepath, header=0)
    columns = df.columns.tolist()

    name_col = None
    id_col = None
    time_col = None

    for col in columns:
        col_strip = str(col).strip()
        if '姓名' in col_strip:
            name_col = col
        elif '学号' in col_strip:
            id_col = col
        elif '时段' in col_strip or '时间' in col_strip:
            time_col = col

    if not all([name_col, id_col, time_col]):
        print("错误：未能识别报名表的必要列（姓名、学号、报名时段）")
        print(f"检测到的列: {columns}")
        sys.exit(1)

    records = []
    for _, row in df.iterrows():
        name = str(row[name_col]).strip() if pd.notna(row[name_col]) else ""
        sid = str(row[id_col]).strip() if pd.notna(row[id_col]) else ""
        times_str = str(row[time_col]).strip() if pd.notna(row[time_col]) else ""

        if not name or not sid or not times_str:
            continue

        records.append({
            'name': name,
            'student_id': sid,
            'time_slots': times_str
        })

    return records


def handle_duplicate_ids(records):
    """
    处理重复学号：
    - 相同学号且完全相同时段 -> 报错退出
    - 相同学号但不完全相同时段 -> 询问用户是否合并为并集
    """
    sid_groups = defaultdict(list)
    for i, r in enumerate(records):
        sid_groups[r['student_id']].append((i, r))

    to_remove = set()

    for sid, items in sid_groups.items():
        if len(items) <= 1:
            continue

        indices = [idx for idx, _ in items]
        recs = [r for _, r in items]
        names = [r['name'] for r in recs]
        time_sets = [set(s.strip() for s in r['time_slots'].split('┋') if s.strip()) for r in recs]

        # 检查是否所有时段集合完全相同
        all_same = all(ts == time_sets[0] for ts in time_sets)

        if all_same:
            print(f"\n[错误] 学号 {sid} ({names[0]}) 有 {len(recs)} 条完全相同的重复记录，请先去重。")
            return None

        # 不完全相同，询问用户
        print(f"\n[提示] 学号 {sid} 有 {len(recs)} 条记录，报名时段不完全相同：")
        for i, r in enumerate(recs, 1):
            print(f"  记录{i}: {r['name']} -> {r['time_slots']}")

        while True:
            inp = input("是否按同一人处理并合并时段？(y/n)：").strip().lower()
            if inp in ('y', 'yes'):
                # 合并时段：取并集
                merged_slots = set()
                for ts in time_sets:
                    merged_slots.update(ts)
                # 按原始首次出现顺序排序
                all_slots_order = extract_time_slots(records)
                ordered = [s for s in all_slots_order if s in merged_slots]
                for s in merged_slots:
                    if s not in ordered:
                        ordered.append(s)
                recs[0]['time_slots'] = '┋'.join(ordered)
                # 标记其他记录为删除
                for idx in indices[1:]:
                    to_remove.add(idx)
                print(f"  -> 已合并为: {recs[0]['time_slots']}")
                break
            elif inp in ('n', 'no'):
                print("\n程序已退出，请检查报名表。")
                return None
            else:
                print("请输入 y 或 n")

    # 删除标记的记录
    if to_remove:
        records = [r for i, r in enumerate(records) if i not in to_remove]
        print(f"\n已处理重复记录，剩余 {len(records)} 条有效记录。")

    return records


def extract_time_slots(records):
    """从所有记录中提取不重复的时段，并保持首次出现的顺序"""
    seen = []
    for r in records:
        slots = [s.strip() for s in r['time_slots'].split('┋') if s.strip()]
        for s in slots:
            if s not in seen:
                seen.append(s)
    return seen


def user_sort_time_slots(slots):
    """让用户对时段进行排序"""
    if len(slots) <= 1:
        return slots

    print("\n系统自动提取到以下时段：")
    for i, s in enumerate(slots, 1):
        print(f"  {i}. {s}")

    print("\n请输入您希望的时段排序（用逗号分隔序号，如 2,1,3,4）：")
    print("直接回车则保持当前顺序")
    user_input = input("> ").strip()

    if not user_input:
        return slots

    try:
        indices = [int(x.strip()) - 1 for x in user_input.split(',')]
        if len(set(indices)) != len(indices):
            print("输入序号有重复，保持原顺序")
            return slots
        if any(i < 0 or i >= len(slots) for i in indices):
            print("输入序号超出范围，保持原顺序")
            return slots
        sorted_slots = [slots[i] for i in indices]
        mentioned = set(indices)
        for i in range(len(slots)):
            if i not in mentioned:
                sorted_slots.append(slots[i])
        return sorted_slots
    except ValueError:
        print("输入格式错误，保持原顺序")
        return slots


def ask_demand_per_slot(slots, default=6):
    """逐个询问每个时段的人数需求"""
    demands = {}
    print(f"\n请为每个时段输入人数需求（直接回车则默认 {default} 人）：")
    for s in slots:
        while True:
            inp = input(f"  [{s}] 需要几人？（默认{default}）：").strip()
            if not inp:
                demands[s] = default
                break
            try:
                n = int(inp)
                if n <= 0:
                    print("    人数必须大于0，请重新输入")
                    continue
                demands[s] = n
                break
            except ValueError:
                print("    请输入数字")
    return demands


def assign_shifts(records, sorted_slots, demands):
    """
    排班算法：对每个时段，按报名表顺序取前 demand 名报名该时段的人
    同一人可参与多个时段，每个时段独立计算
    """
    assignments = {s: [] for s in sorted_slots}

    for slot in sorted_slots:
        need = demands[slot]
        selected = []
        for r in records:
            person_slots = [s.strip() for s in r['time_slots'].split('┋') if s.strip()]
            if slot in person_slots:
                selected.append((r['name'], r['student_id']))
            if len(selected) >= need:
                break
        assignments[slot] = selected

    return assignments


def create_weekly_schedule(assignments, sorted_slots, filename):
    """
    生成周排班表 xlsx
    每列为一个时段，列下为姓名列表（不同学号但同名者才加学号后五位）
    """
    name_to_ids = defaultdict(set)
    for slot in sorted_slots:
        for name, sid in assignments[slot]:
            name_to_ids[name].add(sid)
    need_suffix = {name: len(ids) > 1 for name, ids in name_to_ids.items()}

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "排班表"

    header_font = Font(bold=True, size=12)
    header_fill = PatternFill(start_color="B4C7DC", end_color="B4C7DC", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center")
    cell_align = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    for col_idx, slot in enumerate(sorted_slots, 1):
        cell = ws.cell(row=1, column=col_idx, value=slot)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    max_rows = max(len(assignments[s]) for s in sorted_slots) if sorted_slots else 0

    for col_idx, slot in enumerate(sorted_slots, 1):
        people = assignments[slot]
        for row_idx in range(1, max_rows + 1):
            val = ""
            if row_idx <= len(people):
                name, sid = people[row_idx - 1]
                if need_suffix.get(name, False):
                    short_id = sid[-5:] if len(sid) >= 5 else sid
                    val = f"{name}({short_id})"
                else:
                    val = name
            cell = ws.cell(row=row_idx + 1, column=col_idx, value=val)
            cell.alignment = cell_align
            cell.border = thin_border

    for col_idx, slot in enumerate(sorted_slots, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = max(18, len(slot) * 2 + 4)

    wb.save(filename)
    print(f"\n周排班表已保存: {filename}")


def update_master_table(assignments, sorted_slots, master_file="总表.xlsx"):
    """
    更新总表.xlsx
    表头：姓名 | 学号 | 参加次数
    学号为唯一键，本周被排 n 个时段则 +n
    """
    person_count = defaultdict(int)
    person_name = {}

    for slot in sorted_slots:
        for name, sid in assignments[slot]:
            person_count[sid] += 1
            person_name[sid] = name

    if Path(master_file).exists():
        wb = openpyxl.load_workbook(master_file)
        ws = wb.active
        existing = {}
        start_row = 1

        first_cell = ws.cell(row=1, column=1).value
        if first_cell == "姓名":
            start_row = 2

        for row in range(start_row, ws.max_row + 1):
            sid_val = ws.cell(row=row, column=2).value
            count_val = ws.cell(row=row, column=3).value
            if sid_val is not None:
                sid_str = str(sid_val).strip()
                try:
                    cnt = int(count_val) if count_val is not None else 0
                except ValueError:
                    cnt = 0
                existing[sid_str] = (row, cnt)
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "总表"
        headers = ["姓名", "学号", "参加次数"]
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=h)
            cell.font = Font(bold=True)
        existing = {}

    for sid, add_count in person_count.items():
        name = person_name[sid]
        if sid in existing:
            row_num, old_count = existing[sid]
            new_count = old_count + add_count
            ws.cell(row=row_num, column=1, value=name)
            ws.cell(row=row_num, column=2, value=sid)
            ws.cell(row=row_num, column=3, value=new_count)
        else:
            last_row = ws.max_row + 1
            ws.cell(row=last_row, column=1, value=name)
            ws.cell(row=last_row, column=2, value=sid)
            ws.cell(row=last_row, column=3, value=add_count)

    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 12

    try:
        wb.save(master_file)
        print(f"总表已更新: {master_file}")
    except PermissionError:
        print(f"\n[错误] 无法保存总表：{master_file}")
        print("原因：该文件正被其他程序（如 Excel、WPS）打开，或被占用。")
        print("解决：请关闭 Excel/WPS 中打开的该文件，然后重新运行本程序。")
        print("提示：排班表已正常生成，只有总表未更新。")
        sys.exit(1)


def print_summary(assignments, sorted_slots):
    """打印排班结果摘要"""
    print("\n========== 排班结果摘要 ==========")
    for slot in sorted_slots:
        people = assignments[slot]
        print(f"\n【{slot}】({len(people)}人)")
        for name, sid in people:
            print(f"  - {name} ({sid})")
    print("\n==================================")


def main():
    print("=" * 40)
    print("  怀柔北站志愿者自动排班系统")
    print("=" * 40)

    # 1. 输入文件名，默认使用目录下最新的 xlsx
    latest = get_latest_xlsx()
    if latest:
        print(f"\n检测到最新的 Excel 文件: {latest.name}")
        inp = input("请输入报名表文件名（直接回车使用默认文件）：").strip()
        filename = inp if inp else latest.name
    else:
        filename = input("\n请输入报名表文件名（含扩展名）：").strip()

    filepath = check_file(filename)
    if filepath is None:
        sys.exit(1)

    # 2. 提醒
    print("\n>>> 提醒：请确保已删除重复填写和私聊取消报名的成员后再继续！")
    input("确认已清理完毕，按回车继续...")

    # 3. 读取报名表
    print("\n正在读取报名表...")
    records = read_signup(filepath)
    print(f"共读取 {len(records)} 条有效记录")

    if len(records) == 0:
        print("没有读取到任何记录，程序退出")
        sys.exit(1)

    # 3.5 处理重复学号
    records = handle_duplicate_ids(records)
    if records is None:
        sys.exit(1)

    # 4. 提取并排序时段
    raw_slots = extract_time_slots(records)
    print(f"\n提取到 {len(raw_slots)} 个不重复时段")
    sorted_slots = user_sort_time_slots(raw_slots)
    print("\n最终时段顺序：")
    for s in sorted_slots:
        print(f"  - {s}")

    # 5. 输入人数需求
    demands = ask_demand_per_slot(sorted_slots)
    print("\n各时段人数需求：")
    for s in sorted_slots:
        print(f"  [{s}] -> {demands[s]}人")

    # 6. 排班
    print("\n正在执行排班...")
    assignments = assign_shifts(records, sorted_slots, demands)

    # 7. 打印摘要
    print_summary(assignments, sorted_slots)

    # 8. 输出周排班表
    output_name = input("\n请输入周排班表保存文件名（如：排班4.24-4.26.xlsx）：").strip()
    if not output_name.endswith('.xlsx'):
        output_name += '.xlsx'
    create_weekly_schedule(assignments, sorted_slots, output_name)

    # 9. 更新总表（可选）
    print("\n>>> 提醒：如果后续有人修改自己的排班，请在总表中手动修改。")
    while True:
        inp = input("是否将本次排班结果写入总表？(y/n，默认y)：").strip().lower()
        if inp in ('', 'y', 'yes'):
            update_master_table(assignments, sorted_slots)
            break
        elif inp in ('n', 'no'):
            print("\n已跳过总表更新。")
            break
        else:
            print("请输入 y 或 n")

    print("\n全部完成！")


if __name__ == "__main__":
    main()
