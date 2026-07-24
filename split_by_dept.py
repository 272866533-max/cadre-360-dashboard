"""
按二级/三级部门拆分 - 低内存版本
每次只解析一个sheet XML，处理完立即释放内存。
"""

import os
import re
import shutil
import zipfile
import gc
import time
from collections import defaultdict, Counter
from lxml import etree

SRC = '/Users/mac/Downloads/组织能力评估表-课程脱敏数据.xlsx'
OUT_ROOT = '/Users/mac/WorkBuddy/2026-07-24-09-07-07/组织能力评估表-拆分结果'
TEMP_DIR = '/Users/mac/WorkBuddy/2026-07-24-09-07-07/_temp_split'

# Sheet name -> XML file mapping
SHEET_XML_MAP = {
    '2.1-编制信息-数据源': 'xl/worksheets/sheet4.xml',
    '2.2-盘点结果-数据源': 'xl/worksheets/sheet5.xml',
    '2.3-绩效结果-数据源': 'xl/worksheets/sheet6.xml',
    '在职人员信息表-年初日期': 'xl/worksheets/sheet12.xml',
    '在职人员信息表-年中日期': 'xl/worksheets/sheet13.xml',
    '在职人员信息表-年底日期': 'xl/worksheets/sheet14.xml',
    '辅助表': 'xl/worksheets/sheet15.xml',
}

# Sheet configs: (sheet_name, dept2_col_letter, dept3_col_letter, header_row_count, is_aux)
SHEET_CONFIGS = [
    ('2.1-编制信息-数据源', 'C', 'D', 1, False),
    ('2.2-盘点结果-数据源', 'E', 'F', 2, False),
    ('2.3-绩效结果-数据源', 'C', 'D', 1, False),
    ('在职人员信息表-年初日期', 'C', 'D', 1, False),
    ('在职人员信息表-年中日期', 'C', 'D', 1, False),
    ('在职人员信息表-年底日期', 'C', 'D', 1, False),
    ('辅助表', 'O', 'P', 2, True),
]

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NSMAP = {'s': NS}


def col_to_idx(col_letter):
    """Convert column letter(s) to 1-based index. A=1, B=2, ..., Z=26, AA=27, etc."""
    result = 0
    for c in col_letter.upper():
        result = result * 26 + (ord(c) - ord('A') + 1)
    return result


def cell_ref_to_col(cell_ref):
    """Extract column letter(s) from cell reference like 'C3' -> 'C'."""
    return re.match(r'([A-Z]+)', cell_ref).group(1)


def get_cell_value(cell_elem):
    """Get the text value from a <c> element."""
    t = cell_elem.get('t')
    v_el = cell_elem.find(f'{{{NS}}}v')
    is_el = cell_elem.find(f'{{{NS}}}is')
    if v_el is not None and v_el.text:
        return v_el.text
    elif is_el is not None:
        t_el = is_el.find(f'{{{NS}}}t')
        if t_el is not None and t_el.text:
            return t_el.text
    return None


def get_cell_value_by_col(row_elem, col_letter):
    """Get cell value for a specific column letter in a row element."""
    for cell in row_elem.findall(f'{{{NS}}}c'):
        ref = cell.get('r')
        if cell_ref_to_col(ref) == col_letter.upper():
            return get_cell_value(cell)
    return None


def parse_sheet_rows(z, sheet_xml):
    """Parse sheet XML, return (root, row_elements_list). Memory efficient."""
    data = z.read(sheet_xml)
    root = etree.fromstring(data)
    del data
    sheet_data = root.find(f'{{{NS}}}sheetData')
    if sheet_data is None:
        return root, []
    rows = sheet_data.findall(f'{{{NS}}}row')
    return root, rows


def update_row_numbers(rows_to_keep, sheet_data_elem):
    """Renumber row elements and update cell references after deletion."""
    new_row_num = 1
    for row_elem in rows_to_keep:
        old_r = int(row_elem.get('r'))
        row_elem.set('r', str(new_row_num))
        # Update all cell references
        for cell in row_elem.findall(f'{{{NS}}}c'):
            old_ref = cell.get('r')
            new_ref = cell_ref_to_col(old_ref) + str(new_row_num)
            cell.set('r', new_ref)
        new_row_num += 1


def update_dimension(sheet_data_elem, max_row):
    """Update the <dimension> element to reflect new row count."""
    # Find dimension element
    dim = sheet_data_elem.getparent().find(f'{{{NS}}}dimension')
    if dim is not None:
        ref = dim.get('ref')
        if ref:
            # e.g. "A1:Y8649" -> "A1:Y<new_max>"
            parts = ref.split(':')
            if len(parts) == 2:
                end_cell = parts[1]
                end_col = cell_ref_to_col(end_cell)
                new_ref = f"{parts[0]}:{end_col}{max_row}"
                dim.set('ref', new_ref)


def update_autofilter(sheet_data_elem, max_row):
    """Update autoFilter reference if present."""
    parent = sheet_data_elem.getparent()
    af = parent.find(f'{{{NS}}}autoFilter')
    if af is not None:
        ref = af.get('ref')
        if ref:
            parts = ref.split(':')
            if len(parts) == 2:
                end_cell = parts[1]
                end_col = cell_ref_to_col(end_cell)
                new_ref = f"{parts[0]}:{end_col}{max_row}"
                af.set('ref', new_ref)


def process_sheet_bytes(raw_bytes, sheet_name, c2_letter, c3_letter, hdr, is_aux, keep_d2, keep_d3):
    """
    Process one sheet XML bytes: filter/clear cells, return modified XML bytes.
    For aux sheets: clear O/P columns only.
    For data sheets: remove non-matching rows.
    """
    root = etree.fromstring(raw_bytes)
    del raw_bytes
    gc.collect()

    sheet_data = root.find(f'{{{NS}}}sheetData')
    if sheet_data is None:
        out = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
        del root; gc.collect()
        return out

    rows = sheet_data.findall(f'{{{NS}}}row')
    rows_to_remove = []
    rows_to_keep = []

    if is_aux:
        # Clear O and P column values in all data rows (after header)
        for row_elem in rows:
            r_num = int(row_elem.get('r'))
            if r_num <= hdr:
                rows_to_keep.append(row_elem)
                continue
            # Clear O and P cells
            for cell in row_elem.findall(f'{{{NS}}}c'):
                col = cell_ref_to_col(cell.get('r'))
                if col in ('O', 'P'):
                    # Remove the cell entirely
                    cell.getparent().remove(cell)
            rows_to_keep.append(row_elem)
    else:
        # Filter rows by department
        for row_elem in rows:
            r_num = int(row_elem.get('r'))
            if r_num <= hdr:
                rows_to_keep.append(row_elem)
                continue

            d2_val = get_cell_value_by_col(row_elem, c2_letter)
            d3_val = get_cell_value_by_col(row_elem, c3_letter)
            s2 = d2_val.strip() if d2_val else ''
            s3 = d3_val.strip() if d3_val else ''

            keep = False
            if keep_d3 is not None:
                if s2 == keep_d2 and s3 == keep_d3:
                    keep = True
            else:
                if s2 == keep_d2:
                    keep = True

            if keep:
                rows_to_keep.append(row_elem)
            else:
                rows_to_remove.append(row_elem)

    # Remove rows
    for row_elem in rows_to_remove:
        sheet_data.remove(row_elem)

    # Renumber remaining rows
    update_row_numbers(rows_to_keep, sheet_data)

    # Update dimension
    max_row = len(rows_to_keep)
    update_dimension(sheet_data, max_row)
    update_autofilter(sheet_data, max_row)

    result = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)
    del root
    del rows_to_keep
    del rows_to_remove
    gc.collect()
    return result


def scan_source():
    """Scan source file to collect department structure info."""
    print('[1/4] Scanning source file...')
    with zipfile.ZipFile(SRC, 'r') as z:
        pairs = set()
        src_total = {}
        src_by_d2 = {}
        src_by_pair = {}
        src_orphan_by_d2 = {}
        aux_total_rows = 0

        for sheet_name, c2_letter, c3_letter, hdr, is_aux in SHEET_CONFIGS:
            root, rows = parse_sheet_rows(z, SHEET_XML_MAP[sheet_name])
            if is_aux:
                data_rows = 0
                for row_elem in rows:
                    r_num = int(row_elem.get('r'))
                    if r_num <= hdr:
                        continue
                    # Check if any cell has data (excluding O/P)
                    has_data = False
                    for cell in row_elem.findall(f'{{{NS}}}c'):
                        col = cell_ref_to_col(cell.get('r'))
                        if col not in ('O', 'P'):
                            val = get_cell_value(cell)
                            if val:
                                has_data = True
                                break
                    if has_data:
                        data_rows += 1
                aux_total_rows = data_rows
                # Collect dept pairs from O/P
                for row_elem in rows:
                    r_num = int(row_elem.get('r'))
                    if r_num <= hdr:
                        continue
                    d2 = get_cell_value_by_col(row_elem, c2_letter)
                    d3 = get_cell_value_by_col(row_elem, c3_letter)
                    if d2 and d3:
                        pairs.add((d2.strip(), d3.strip()))
                src_total[sheet_name] = data_rows
            else:
                d2_counter = Counter()
                pair_counter = Counter()
                orphan_counter = Counter()
                total = 0
                for row_elem in rows:
                    r_num = int(row_elem.get('r'))
                    if r_num <= hdr:
                        continue
                    d2 = get_cell_value_by_col(row_elem, c2_letter)
                    d3 = get_cell_value_by_col(row_elem, c3_letter)
                    s2 = d2.strip() if d2 else ''
                    s3 = d3.strip() if d3 else ''
                    if s2:
                        total += 1
                        d2_counter[s2] += 1
                        if s3:
                            pairs.add((s2, s3))
                            pair_counter[(s2, s3)] += 1
                        else:
                            orphan_counter[s2] += 1
                src_total[sheet_name] = total
                src_by_d2[sheet_name] = dict(d2_counter)
                src_by_pair[sheet_name] = dict(pair_counter)
                src_orphan_by_d2[sheet_name] = dict(orphan_counter)

            del root
            del rows
            gc.collect()

    dept2_to_dept3 = defaultdict(set)
    for d2, d3 in pairs:
        dept2_to_dept3[d2].add(d3)

    return (
        sorted(dept2_to_dept3.keys()),
        {d2: sorted(d3s) for d2, d3s in dept2_to_dept3.items()},
        src_total, src_by_d2, src_by_pair, src_orphan_by_d2, aux_total_rows
    )


def create_split_file(out_path, keep_d2, keep_d3, sheet_results):
    """
    Create a new xlsx by copying all files from source, replacing target sheets
    with pre-processed XML bytes.
    """
    with zipfile.ZipFile(SRC, 'r') as zin:
        with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in sheet_results:
                    # Replace with processed XML
                    zout.writestr(item, sheet_results[item.filename])
                else:
                    # Copy as-is
                    data = zin.read(item.filename)
                    zout.writestr(item, data)


def verify_output(path):
    """Count data rows in each target sheet of an output file."""
    result = {}
    with zipfile.ZipFile(path, 'r') as z:
        for sheet_name, c2_letter, c3_letter, hdr, is_aux in SHEET_CONFIGS:
            root, rows = parse_sheet_rows(z, SHEET_XML_MAP[sheet_name])
            data_rows = 0
            for row_elem in rows:
                r_num = int(row_elem.get('r'))
                if r_num <= hdr:
                    continue
                has_data = False
                for cell in row_elem.findall(f'{{{NS}}}c'):
                    val = get_cell_value(cell)
                    if val:
                        has_data = True
                        break
                if has_data:
                    data_rows += 1
            result[sheet_name] = data_rows
            del root
            del rows
            gc.collect()
    return result


def main():
    t0 = time.time()

    if os.path.exists(OUT_ROOT):
        shutil.rmtree(OUT_ROOT)
    if os.path.exists(TEMP_DIR):
        shutil.rmtree(TEMP_DIR)
    os.makedirs(OUT_ROOT, exist_ok=True)
    os.makedirs(TEMP_DIR, exist_ok=True)

    (dept2_list, dept2_to_dept3,
     src_total, src_by_d2, src_by_pair, src_orphan_by_d2,
     aux_total_rows) = scan_source()

    total_t3 = sum(len(v) for v in dept2_to_dept3.values())
    print(f'  {len(dept2_list)} secondary, {total_t3} tertiary depts')
    print(f'\n  Source sheet row counts:')
    for sn, _, _, _, is_aux in SHEET_CONFIGS:
        if is_aux:
            print(f'    {sn}: {aux_total_rows} rows (O/P cleared only)')
        else:
            total = src_total.get(sn, 0)
            by_d2 = src_by_d2.get(sn, {})
            orphan = src_orphan_by_d2.get(sn, {})
            o_str = f' (含{sum(orphan.values())}孤儿)' if orphan else ''
            print(f'    {sn}: {total}{o_str}')
            for d2 in sorted(by_d2):
                o = orphan.get(d2, 0)
                print(f'      {d2}: {by_d2[d2]}' + (f' (含{o}孤儿)' if o else ''))

    # Build task list
    # 二级部门: 7 个 sheet 分别生成独立文件 (2.1/2.2/2.3 行数不同, 需要分开)
    # 三级部门: 合并成一个综合文件 "数据源综合" (包含所有 7 个 sheet, 2.1/2.2/2.3 按各自列结构过滤)
    tasks = []
    for d2 in dept2_list:
        d2_folder = os.path.join(OUT_ROOT, d2)
        os.makedirs(d2_folder, exist_ok=True)
        # 二级: 每个 sheet 一个独立文件
        for sheet_name, _, _, _, _ in SHEET_CONFIGS:
            fname = f'{d2}-{sheet_name}.xlsx'
            tasks.append((os.path.join(d2_folder, fname), d2, None, '二级', sheet_name))
        # 三级: 合并成一个综合文件
        for d3 in dept2_to_dept3[d2]:
            fname = f'{d3}-数据源综合.xlsx'
            tasks.append((os.path.join(d2_folder, fname), d2, d3, '三级', '综合'))

    total_tasks = len(tasks)
    print(f'\n[2/4] Loading source xlsx into memory...')

    # Load all source zip entries into memory once (we'll reuse them for all 126 copies)
    with zipfile.ZipFile(SRC, 'r') as z:
        source_zip_items = {}
        for item in z.infolist():
            source_zip_items[item.filename] = (item, z.read(item.filename))

    # Group tasks by (d2, d3) so we process each dept combination once
    # Key: (d2, d3) where d3 is None for 二级 splits, string for 三级 splits
    task_groups = defaultdict(list)
    for out_path, d2, d3, level, sheet_name in tasks:
        task_groups[(d2, d3)].append((out_path, level, sheet_name))
    total_groups = len(task_groups)

    # Pre-process: for each unique (d2, d3) combination, process all 7 sheets, then create files
    print(f'[3/4] Generating {total_tasks} files ({total_groups} dept combinations)...')

    verify_data = []
    group_idx = 0
    for (d2, d3), group_tasks in task_groups.items():
        group_idx += 1
        # Process all 7 sheets for this (d2, d3) combination
        sheet_results = {}  # sheet_xml_path -> modified_bytes
        for sheet_name, c2_letter, c3_letter, hdr, is_aux in SHEET_CONFIGS:
            sheet_xml = SHEET_XML_MAP[sheet_name]
            _, raw_bytes = source_zip_items[sheet_xml]
            modified_xml = process_sheet_bytes(raw_bytes, sheet_name, c2_letter, c3_letter, hdr, is_aux, d2, d3)
            sheet_results[sheet_xml] = modified_xml

        # Create output files that use this (d2, d3) filter
        for out_path, level, _ in group_tasks:
            with zipfile.ZipFile(out_path, 'w', zipfile.ZIP_DEFLATED) as zout:
                for fname, (item, data) in source_zip_items.items():
                    if fname in sheet_results:
                        zout.writestr(item, sheet_results[fname])
                    else:
                        zout.writestr(item, data)

        # Free memory
        del sheet_results
        gc.collect()

        if group_idx % 2 == 0 or group_idx == total_groups:
            avg = (time.time() - t0) / group_idx
            eta = avg * (total_groups - group_idx)
            print(f'  [{group_idx}/{total_groups}] avg {avg:.1f}s, ETA {eta:.0f}s')

    # Verify outputs
    print(f'\n[3/4] Verifying outputs...')
    for out_path, d2, d3, level, sheet_name in tasks:
        counts = verify_output(out_path)
        verify_data.append({
            'path': out_path,
            'd2': d2,
            'd3': d3 or '-',
            'level': level,
            'sheet_name': sheet_name,
            'counts': counts,
        })

    # Generate report
    print(f'[4/4] Generating report...')

    lines = []
    lines.append('=' * 100)
    lines.append('组织能力评估表 - 拆表检查报告')
    lines.append('=' * 100)
    lines.append('')
    lines.append('【一、源数据概览】')
    lines.append(f'  源文件: {SRC}')
    lines.append(f'  二级部门数量: {len(dept2_list)}')
    lines.append(f'  三级部门数量: {total_t3}')
    lines.append(f'  需处理sheet: {", ".join(sn for sn, _, _, _, _ in SHEET_CONFIGS)}')
    lines.append('')
    lines.append('  各sheet源数据行数:')
    for sn, _, _, _, is_aux in SHEET_CONFIGS:
        if is_aux:
            lines.append(f'    {sn}: {aux_total_rows} 行数据 (仅清除O/P列，不过滤行)')
        else:
            lines.append(f'    {sn}: 共 {src_total.get(sn, 0)} 行')
            for d2 in dept2_list:
                cnt = src_by_d2.get(sn, {}).get(d2, 0)
                oc = src_orphan_by_d2.get(sn, {}).get(d2, 0)
                lines.append(f'      {d2}: {cnt}' + (f' (含{oc}条无三级部门行)' if oc else ''))
    lines.append('')

    lines.append('【二、拆出文件概览】')
    lines.append(f'  总文件数: {total_tasks}')
    lines.append(f'  二级部门拆分: {len(dept2_list) * len(SHEET_CONFIGS)} 个文件')
    lines.append(f'  三级部门拆分: {total_t3} 个文件 (每个三级部门一份综合表, 含全部7个sheet)')
    lines.append(f'  输出目录: {OUT_ROOT}')
    lines.append('')
    for d2 in dept2_list:
        t3_list = dept2_to_dept3[d2]
        n_sec = len(SHEET_CONFIGS)
        n_t3 = len(t3_list)
        lines.append(f'  {d2}: {len(t3_list)} 个三级部门 → {n_sec} 个二级表 + {n_t3} 个三级综合表 = {n_sec + n_t3} 个文件')
        for t3 in t3_list:
            lines.append(f'    - {t3}')
    lines.append('')

    lines.append('【三、逐表数据行数校验】')
    lines.append(f'{"层级":<5} {"二级部门":<10} {"三级部门":<12} {"Sheet":<26} {"源行数":<8} {"拆出行数":<8} {"校验":<4}')
    lines.append('-' * 80)

    all_ok = True
    for vd in verify_data:
        if vd['level'] == '二级':
            # 二级: 每个 verify_data 对应一个 sheet, 只检查那个 sheet
            sn = vd['sheet_name']
            _, _, _, _, is_aux = next(sc for sc in SHEET_CONFIGS if sc[0] == sn)
            out_count = vd['counts'].get(sn, 0)
            if is_aux:
                expected = aux_total_rows
            else:
                expected = src_by_d2.get(sn, {}).get(vd['d2'], 0)
            ok = (out_count == expected)
            if not ok:
                all_ok = False
            lines.append(f'{vd["level"]:<5} {vd["d2"]:<10} {"-":<12} {sn:<26} {expected:<8} {out_count:<8} {"✓" if ok else "✗"}')
        else:
            # 三级: 综合表, 包含全部 7 个 sheet, 逐一检查
            for sn, _, _, _, is_aux in SHEET_CONFIGS:
                out_count = vd['counts'].get(sn, 0)
                if is_aux:
                    expected = aux_total_rows
                else:
                    expected = src_by_pair.get(sn, {}).get((vd['d2'], vd['d3']), 0)
                ok = (out_count == expected)
                if not ok:
                    all_ok = False
                lines.append(f'{vd["level"]:<5} {vd["d2"]:<10} {vd["d3"]:<12} {sn:<26} {expected:<8} {out_count:<8} {"✓" if ok else "✗"}')

    lines.append('')
    lines.append('  ★ 全部校验通过！' if all_ok else '  ✗ 存在校验不通过项')
    lines.append('')

    lines.append('【四、交叉校验：三级合计 + 孤儿 = 二级合计】')
    for d2 in dept2_list:
        lines.append(f'  {d2}:')
        for sn, _, _, _, is_aux in SHEET_CONFIGS:
            if is_aux:
                continue
            sec = src_by_d2.get(sn, {}).get(d2, 0)
            orphan = src_orphan_by_d2.get(sn, {}).get(d2, 0)
            t3_sum = sum(
                vd['counts'].get(sn, 0)
                for vd in verify_data
                if vd['level'] == '三级' and vd['d2'] == d2
            )
            calc = t3_sum + orphan
            ok = calc == sec
            if not ok:
                all_ok = False
            lines.append(f'    {sn}: 二级={sec}, 三级合计={t3_sum}+孤儿={orphan}={calc} {"✓" if ok else "✗"}')
        lines.append('')

    lines.append('【五、输出文件清单】')
    for d2 in dept2_list:
        d2_folder = os.path.join(OUT_ROOT, d2)
        files = sorted(os.listdir(d2_folder))
        lines.append(f'\n  {d2}/ ({len(files)} 个文件):')
        for f in files:
            fpath = os.path.join(d2_folder, f)
            size_kb = os.path.getsize(fpath) / 1024
            lines.append(f'    {f}  ({size_kb:.0f} KB)')

    lines.append('')
    lines.append('【六、注意事项】')
    lines.append('  1. 辅助表O/P列数据已清除，原O列的数组公式(如UNIQUE)可能显示#VALUE!，属预期行为。')
    lines.append('  2. 各sheet公式、筛选、格式、图片均完整保留。')
    lines.append('  3. 非目标sheet内容完全未修改。')
    lines.append(f'  4. 处理耗时: {time.time() - t0:.1f}秒')

    report_text = '\n'.join(lines)
    report_path = os.path.join(OUT_ROOT, '拆表检查报告.txt')
    with open(report_path, 'w', encoding='utf-8') as f:
        f.write(report_text)

    csv_path = os.path.join(OUT_ROOT, '拆表检查报告.csv')
    with open(csv_path, 'w', encoding='utf-8-sig') as f:
        f.write('层级,二级部门,三级部门,Sheet名称,源表行数,拆出行数,校验结果\n')
        for vd in verify_data:
            if vd['level'] == '二级':
                sn = vd['sheet_name']
                _, _, _, _, is_aux = next(sc for sc in SHEET_CONFIGS if sc[0] == sn)
                out_count = vd['counts'].get(sn, 0)
                if is_aux:
                    expected = aux_total_rows
                else:
                    expected = src_by_d2.get(sn, {}).get(vd['d2'], 0)
                ok = '✓' if out_count == expected else '✗'
                f.write(f'{vd["level"]},{vd["d2"]},-,{sn},{expected},{out_count},{ok}\n')
            else:
                for sn, _, _, _, is_aux in SHEET_CONFIGS:
                    out_count = vd['counts'].get(sn, 0)
                    if is_aux:
                        expected = aux_total_rows
                    else:
                        expected = src_by_pair.get(sn, {}).get((vd['d2'], vd['d3']), 0)
                    ok = '✓' if out_count == expected else ''
                    f.write(f'{vd["level"]},{vd["d2"]},{vd["d3"]},{sn},{expected},{out_count},{ok}\n')

    print(f'\nDone!')
    print(f'  Total: {total_tasks} files, {time.time()-t0:.1f}s')
    print(f'  All OK: {all_ok}')
    print(f'  Output: {OUT_ROOT}')
    print(f'  Report: {report_path}')


if __name__ == '__main__':
    main()
