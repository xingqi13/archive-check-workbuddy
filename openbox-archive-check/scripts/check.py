"""Audit a local archive copy against an explicit checklist. Python 3.10+."""
import argparse
import csv
import hashlib
import os
import re
import stat
import unicodedata
import zipfile
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

MIB = 1024**2
HEAD = ['分组', '资料项', '关键词', '目录', '扩展名', '最少份数', '排除词']


def check(ok, reason):
    if not ok:
        raise ValueError(reason)


def norm(text):
    return unicodedata.normalize('NFKC', text).casefold()


def fields(path):
    check(path.is_file() and path.stat().st_size <= 2*MIB, '请提供 2 MiB 以内的清单文件')
    if path.suffix.lower() == '.csv':
        with path.open(encoding='utf-8-sig', newline='') as stream:
            yield from csv.reader(stream, strict=True)
    elif path.suffix.lower() == '.xlsx':
        with zipfile.ZipFile(path) as z:
            check(sum(i.file_size for i in z.infolist()) <= 16*MIB, '清单解压过大，请转 CSV')
        book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
        try:
            sheet = book.worksheets[0]
            sheet.reset_dimensions()
            for row in sheet.rows:
                check(not any(c.data_type in ('f', 'e') for c in row), '清单请使用确定值，勿用公式或错误值')
                yield [c.value for c in row]
        finally:
            book.close()
    else:
        raise ValueError('清单只接受 XLSX 或 UTF-8 CSV')


def rules(path):
    result = []
    seen = set()
    for num, line in enumerate(fields(path), 1):
        check(num <= 1001, '清单最多 1000 行数据，请分批处理')
        row = [str(v).strip() if v is not None else '' for v in line]
        while row and not row[-1]:
            row.pop()
        if num == 1:
            check(set(HEAD[:3]) <= set(row) <= set(HEAD) and len(set(row)) == len(row),
                  '首行须含分组、资料项、关键词。可选目录、扩展名、最少份数、排除词。请核对列名或重复列。')
            header = row
            continue
        if not row:
            continue
        check(len(row) <= len(header) and max(map(len, row)) <= 500, f'清单第 {num} 行超长或多列')
        d = dict(zip(header, row))
        group, item, keys, folder, ext, count, exclude = (d.get(k, '') for k in HEAD)
        check(group and item and keys, f'第 {num} 行缺少分组、资料项或关键词')
        check(not count or re.fullmatch(r'[1-9][0-9]{0,4}', count), f'第 {num} 行最少份数需为正整数')
        folder = folder.replace('\\', '/')
        check(not folder.startswith('/'), f'第 {num} 行目录须是相对路径')
        folder = folder.rstrip('/')
        check(not folder or (':' not in folder and not {'', '.', '..'}.intersection(folder.split('/'))),
              f'第 {num} 行请用子目录相对路径')
        identity = (group, item, folder)
        check(identity not in seen, f'第 {num} 行重复，请合并同组、同目录的同一资料项')
        seen.add(identity)
        terms = [[norm(t.strip()) for t in a.split('+')] for a in keys.split('|')]
        suffixes = [norm(t.strip().lstrip('.')) for t in ext.split('|')] if ext else []
        deny = [norm(t.strip()) for t in exclude.split('|')] if exclude else []
        check(all(all(a) for a in terms) and all(suffixes) and all(deny), f'第 {num} 行有空匹配条件')
        result.append((num, group, item, folder, keys, terms, suffixes, int(count or 1), deny))
    check(result, '清单没有数据')
    return result


def linked(info):
    return stat.S_ISLNK(info.st_mode) or bool(getattr(info, 'st_file_attributes', 0) & 1024)


def scan(root, checklist):
    files, skipped, folders = [], [], {''}
    pending = [root]
    left = 2048*MIB
    entries = 0
    while pending:
        base = pending.pop()
        try:
            with os.scandir(base) as it:
                batch = []
                for child in it:
                    entries += 1
                    check(entries <= 20000, '超出两万条目录项，请按项目拆分')
                    batch.append(Path(child.path))
        except OSError as err:
            skipped.append([base.relative_to(root).as_posix(), '目录无法枚举', type(err).__name__])
            continue
        for p in sorted(batch):
            rel = p.relative_to(root).as_posix()
            check(len(rel) <= 4000, '相对路径超过 4000 字符，请按子目录拆分')
            try:
                info = p.lstat()
                if linked(info):
                    skipped.append([rel, '跳过链接或重解析点', '未进入目标'])
                elif stat.S_ISDIR(info.st_mode):
                    check(len(p.relative_to(root).parts) <= 40, '超过 40 层，请按项目拆分')
                    pending.append(p)
                    folders.add(rel)
                elif not stat.S_ISREG(info.st_mode) or p.name.startswith('~$') or p == checklist:
                    skipped.append([rel, '特殊文件、办公锁文件或清单本身', '不计入'])
                elif not info.st_size:
                    skipped.append([rel, '空文件', '不计入'])
                else:
                    digest = ''
                    if info.st_size <= min(left, 256*MIB):
                        h = hashlib.sha256()
                        remaining = info.st_size
                        left -= info.st_size
                        with p.open('rb') as f:
                            while remaining:
                                data = f.read(min(MIB, remaining))
                                if not data:
                                    break
                                h.update(data)
                                remaining -= len(data)
                            if remaining or f.read(1) or p.stat().st_mtime_ns != info.st_mtime_ns:
                                skipped.append([rel, '读取中发生变化', '请在静止副本复核'])
                                continue
                        digest = h.hexdigest()
                    else:
                        skipped.append([rel, '超过哈希预算', '保留文件名候选，不计已核份数'])
                    files.append((rel, norm(p.stem), norm(p.name), norm(p.suffix[1:]), info.st_size, digest))
            except OSError as err:
                skipped.append([rel, '无法读取', type(err).__name__])
    return sorted(files), skipped, folders


def analyze(items, files, folders):
    by_hash, by_name = defaultdict(list), defaultdict(list)
    for i, f in enumerate(files):
        by_name[f[2]].append(i)
        if f[-1]:
            by_hash[f[-1]].append(i)
    hits, owners, evidence = [], defaultdict(list), []
    hit_count = 0
    for num, group, item, folder, keys, terms, suffixes, need, deny in items:
        chosen = []
        for i, (rel, stem, _, ext, size, sha) in enumerate(files):
            if folder and not rel.startswith(folder + '/'):
                continue
            if (suffixes and ext not in suffixes) or any(x in stem for x in deny):
                continue
            if any(all(t in stem for t in alt) for alt in terms):
                hit_count += 1
                check(hit_count <= 50000, '匹配超过五万次，请收紧关键词或按目录拆分')
                owners[i].append(num)
                chosen.append(i)
        hits.append(chosen)
    outcomes = []
    for rule, chosen in zip(items, hits):
        num, group, item, folder, keys, terms, suffixes, need, deny = rule
        hashes = {files[i][-1] for i in chosen} - {''}
        repeat_name = any(len(by_name[files[i][2]]) > 1 for i in chosen)
        notes = []
        if folder not in folders:
            notes.append('目录未找到')
        if any(not files[i][-1] for i in chosen):
            notes.append('存在未核哈希')
        if len(chosen) > len(hashes) and not notes:
            notes.append('相同内容已去重')
        if any(len(owners[i]) > 1 for i in chosen):
            notes.append('同一文件命中多项')
        if repeat_name:
            notes.append('同名文件请查重复与异版页')
        if len(hashes) > need:
            notes.append('超出要求，请选用适当版本')
        if not chosen:
            state = '未检出'
        elif len(hashes) < need:
            state = '待复核' if any(not files[i][-1] for i in chosen) else '份数不足'
        else:
            state = '待复核' if notes else '候选足数'
        outcomes.append([num, group, item, state, need, len(chosen), len(hashes), max(0, need-len(hashes)),
                         '；'.join(notes), folder or '全部目录', keys, '|'.join(suffixes), '|'.join(deny)])
        for i in chosen:
            f = files[i]
            evidence.append([num, group, item, f[0], f[4], f[-1] or '未核', '、'.join(map(str, owners[i]))])
    issues = []
    for mapping, kind in [(by_hash, '相同内容'), (by_name, '同名异版')]:
        for indexes in mapping.values():
            if len(indexes) < 2:
                continue
            hashes = {files[i][-1] for i in indexes}
            label = kind
            if mapping is by_name and len(hashes - {''}) < 2:
                if '' not in hashes:
                    continue
                label = '同名待核'
            for i in indexes:
                f = files[i]
                issues.append([label, indexes[0]+1, f[0], f[4], f[-1] or '未核'])
    return outcomes, evidence, issues


def tidy(value):
    if not isinstance(value, str):
        return value
    return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]', '�', value)


def md(text):
    return re.sub(r'([\\*_\x60\[\]<>#|!()~$])', r'\\\1', tidy(str(text)).replace('\n', ' ').replace('\r', ' '))


def report(out, data, skipped, filecount):
    outcomes, evidence, issues = data
    groups = defaultdict(list)
    for row in outcomes:
        groups[row[1]].append(row[3])
    states = ['未检出', '份数不足', '待复核', '候选足数']
    summary = [[g, len(v), *(v.count(s) for s in states)] for g, v in groups.items()]
    warn = [r for r in outcomes if r[3] != '候选足数']
    book = Workbook()
    book.remove(book.active)
    titlefont = Font(name='Microsoft YaHei', size=10, bold=True, color='FFFFFF')
    fills = {s: PatternFill('solid', fgColor=c) for s,c in zip(states, ('FFD8D1','FFE5C7','FFF1BB','DDF4EC'))}
    headfill = PatternFill('solid', fgColor='164860')
    band = PatternFill('solid', fgColor='EFF6FA')
    body = Alignment(vertical='center', wrap_text=True)
    verify = {}

    def sheet(name, headers, widths, rows):
        ws = book.create_sheet(name)
        verify[name] = (len(rows)+1, headers)
        ws.sheet_view.showGridLines = False
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.orientation = 'landscape'
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.print_title_rows = '1:1'
        ws.freeze_panes = 'B2'
        ws.sheet_properties.tabColor = '178A80' if name in ('分组概览','逐项核查') else '497091'
        for i, width in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = width
        for j, row in enumerate([headers] + rows, 1):
            height = 29 if j == 1 else 27
            for col, v in enumerate(row, 1):
                cell = ws.cell(j, col, tidy(v))
                if isinstance(v, str):
                    cell.data_type = 's'
                    n = sum(2 if ord(c)>127 else 1 for c in v)
                    height = max(height, min(145, (n//max(1,widths[col-1]-3)+1)*18+6))
                cell.alignment = body
                if j == 1:
                    cell.font, cell.fill = titlefont, headfill
                elif name == '逐项核查' and col == 4:
                    cell.fill = fills[v]
                elif j % 2 == 0:
                    cell.fill = band
            ws.row_dimensions[j].height = height
        ws.auto_filter.ref = ws.dimensions

    sheet('分组概览', ['清单分组','要求项数',*states], [36,16,16,16,16,16], summary)
    sheet('逐项核查', ['清单行','分组','资料项','状态','最少份数','命中文件','已核不同内容','尚未证明份数','复核原因','相对目录','关键词','扩展名','排除词'],
          [12,20,28,16,13,13,17,19,46,32,32,18,24], outcomes)
    sheet('命中证据', ['清单行','分组','资料项','相对路径','字节数','SHA-256','本文件命中的清单行'],
          [12,20,26,62,16,42,26], evidence)
    sheet('重复与异版', ['分类','组号','相对路径','字节数','SHA-256'], [18,12,64,16,42], issues)
    sheet('扫描异常', ['相对路径','原因','处理'], [64,33,42], skipped)
    sheet('使用说明', ['核查口径','说明'], [24,88], [
        ['扫描文件数', filecount], ['扫描异常条数', len(skipped)],
        ['候选', '核验文件名和哈希，不能确认签章、正文、文件有效性或归档合规。'],
        ['尚未证明份数', '最少份数减去本项已核不同内容数，最低为零。超限未核的候选仍需人工复核。'],
        ['重复与异版', '按分类和组号查看完整路径。相同内容按哈希归组；同名异版按文件全名和不同哈希归组。'],
        ['扫描异常', '跳过的路径可能影响结果。未检出仅指此轮扫描未找到符合条件的文件。'],
        ['目录范围', '按相对于所选根目录的路径定位；空目录条件匹配整个目录树。'],
    ])
    target = out / '工程归档查漏.xlsx'
    with target.open('xb') as f:
        book.save(f)
    proof = load_workbook(target, read_only=True)
    try:
        check(proof.sheetnames == list(verify), '工作表核验失败')
        for ws in proof:
            number, cols = verify[ws.title]
            check(ws.max_row == number and list(next(ws.values)) == cols, '核验未通过，请勿交付')
    finally:
        proof.close()
    counts = '，'.join(f'{s} {sum(r[3] == s for r in outcomes)} 项' for s in states)
    lines = ['# 工程归档查漏', '', f'共 {len(summary)} 组、{len(outcomes)} 项要求，扫描到 {filecount} 个非空候选文件。', '',
             counts + '。', '', f'重复与异版明细 {len(issues)} 行，扫描异常 {len(skipped)} 条。请先检查扫描异常，再复核文件范围。', '',
             '## 需要复核的资料', '']
    for r in warn[:100]:
        lines.append(f'- 清单第 {r[0]} 行 · {md(r[1])} / {md(r[2])} · {r[3]}。要求 {r[4]} 份，已核不同内容 {r[6]} 份。{md(r[8])}')
    if len(warn)>100:
        lines.append('仅列前 100 项，余项请在工作簿中筛选。')
    if not warn:
        lines.append('按当前规则，所有项目均有足数候选。')
    lines += ['', '到工作簿“命中证据”按清单行号查相对路径。重复或异版按分类和组号定位。未检出不证明资料不存在，候选足数不代表内容、签章或版本已验收。', '']
    with (out / '工程归档查漏.md').open('x', encoding='utf-8') as f:
        f.write('\n'.join(lines))
    print(counts)
    print(out)


def main():
    parser = argparse.ArgumentParser(description='按清单核查工程归档副本，输出报告至新目录')
    parser.add_argument('--root', type=Path, required=True, help='只读扫描的资料副本目录')
    parser.add_argument('--list', dest='checklist', type=Path, required=True, help='UTF-8 CSV 或 XLSX 清单')
    parser.add_argument('--out', type=Path, required=True, help='资料树以外的全新目录')
    args = parser.parse_args()
    try:
        check(not linked(args.root.lstat()) and args.root.is_dir(), '请使用实际资料目录，不要使用目录链接')
        root, checklist = args.root.resolve(strict=True), args.checklist.resolve(strict=True)
        out = args.out.resolve()
        check(not out.is_relative_to(root) and not out.exists(), '输出必须为资料树外尚不存在的新目录')
        items = rules(checklist)
        files, skipped, folders = scan(root, checklist)
        check(len(items) * len(files) <= 5000000, '清单与文件组合过多，请按项目拆分')
        data = analyze(items, files, folders)
        out.mkdir(parents=True, exist_ok=False)
        report(out, data, skipped, len(files))
    except (ValueError, OSError, csv.Error, zipfile.BadZipFile, KeyError) as exc:
        parser.error(str(exc))


if __name__ == '__main__':
    main()
