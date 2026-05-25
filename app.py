"""
成绩录入系统 - FastAPI 后端
"""
import json
import sys
from pathlib import Path

from fastapi import FastAPI, HTTPException, Query
from fastapi.responses import StreamingResponse, HTMLResponse
from pydantic import BaseModel, field_validator
import openpyxl
from rapidfuzz import fuzz

# === Constants ===
if getattr(sys, 'frozen', False):
    BASE_DIR = Path(sys._MEIPASS)      # PyInstaller 打包后的资源目录
    DATA_DIR = Path(sys.executable).parent / "data"  # exe 同级 data/
else:
    BASE_DIR = Path(__file__).parent
    DATA_DIR = BASE_DIR / "data"

META_FIELDS = {
    '学号', '姓名', '班级', '学院', '性别',
    '专业', '年级', '系', '院系', '序号', '编号',
    '学生姓名', '学生学号', '所在班级', '所属学院',
}

# === Global State (single-user local tool) ===
wb = None
ws = None
students = []
current_file = ""


# === Utility ===
def col_letter(idx: int) -> str:
    """1 -> A, 27 -> AA"""
    result = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        result = chr(65 + rem) + result
    return result


# === Models ===
class LoadRequest(BaseModel):
    filename: str


class ColumnRequest(BaseModel):
    name: str


class GradeRequest(BaseModel):
    sid: str
    column: str
    value: str  # 接收数字或文本，存入 Excel 时自动识别类型

    @field_validator('value', mode='before')
    @classmethod
    def any_to_str(cls, v):
        if v is None:
            return ''
        return str(v)


class ClearGradeRequest(BaseModel):
    sid: str
    column: str


# === Core Functions ===
def analyze_structure(worksheet):
    """Analyze Excel structure: classify columns, extract samples"""
    headers = []
    for col in range(1, worksheet.max_column + 1):
        val = worksheet.cell(row=1, column=col).value
        name = str(val).strip() if val else f'(空列{col})'
        headers.append({'index': col, 'name': name, 'letter': col_letter(col)})

    meta_cols = []
    grade_cols = []

    for h in headers:
        name = h['name']
        is_meta = name in META_FIELDS
        if not is_meta:
            best = max((fuzz.partial_ratio(name, mf) for mf in META_FIELDS), default=0)
            if best >= 80:
                is_meta = True

        entry = {'index': h['index'], 'name': h['name'], 'letter': h['letter']}
        if is_meta:
            meta_cols.append(entry)
        else:
            grade_cols.append(entry)

    samples = []
    for row_idx in range(2, min(worksheet.max_row + 1, 5)):
        row_data = []
        for col_idx in range(1, worksheet.max_column + 1):
            val = worksheet.cell(row=row_idx, column=col_idx).value
            row_data.append(str(val) if val is not None else '')
        samples.append(row_data)

    return {
        'headers': headers,
        'meta_columns': meta_cols,
        'grade_columns': grade_cols,
        'total_rows': worksheet.max_row,
        'student_count': worksheet.max_row - 1,
        'samples': samples,
    }


def load_students(worksheet):
    """Extract all students, auto-detecting column positions from headers"""
    col_map = {}
    for col in range(1, worksheet.max_column + 1):
        val = str(worksheet.cell(row=1, column=col).value or '')
        if '学号' in val: col_map['sid'] = col
        elif '姓名' in val: col_map['name'] = col
        elif '班级' in val: col_map['class_name'] = col
        elif '学院' in val or '院系' in val: col_map['college'] = col
        elif '性别' in val: col_map['gender'] = col
    col_map.setdefault('sid', 1)
    col_map.setdefault('class_name', 2)
    col_map.setdefault('college', 3)
    col_map.setdefault('name', 4)
    col_map.setdefault('gender', 5)

    result = []
    for row_idx in range(2, worksheet.max_row + 1):
        result.append({
            'row': row_idx,
            'sid': str(worksheet.cell(row=row_idx, column=col_map['sid']).value or ''),
            'class_name': str(worksheet.cell(row=row_idx, column=col_map['class_name']).value or ''),
            'college': str(worksheet.cell(row=row_idx, column=col_map['college']).value or ''),
            'name': str(worksheet.cell(row=row_idx, column=col_map['name']).value or ''),
            'gender': str(worksheet.cell(row=row_idx, column=col_map['gender']).value or ''),
        })
    return result


def score_student(student, search_terms, enabled_fields):
    """Score a student against search terms. 0 = no match."""
    if not search_terms:
        return 1

    field_map = {
        '学号': student.get('sid', ''),
        '姓名': student.get('name', ''),
        '班级': student.get('class_name', ''),
        '学院': student.get('college', ''),
    }

    total = 0
    for term in search_terms:
        term_lower = term.lower()
        best = 0

        for field in enabled_fields:
            if field not in field_map:
                continue
            value = field_map[field]
            value_lower = value.lower()
            if not value:
                continue

            if term_lower in value_lower:
                best = max(best, 100)
            elif field == '学号' and value.startswith(term):
                best = max(best, 80)
            elif field == '姓名':
                chars = sum(1 for c in term if c in value)
                if chars > 0:
                    best = max(best, chars * 30)
            elif field in ('班级', '学院'):
                if any(c in value for c in term if c.isalnum()):
                    best = max(best, 50)
            elif field == '学号':
                for i in range(len(term) - 1):
                    if term[i:i + 2] in value:
                        best = max(best, 60)
                        break

        if best == 0:
            return 0
        total += best

    return total


def get_student_grades(worksheet, student_row, grade_cols):
    """Get all grades for a student"""
    grades = {}
    for gc in grade_cols:
        val = worksheet.cell(row=student_row, column=gc['index']).value
        grades[gc['name']] = val
    return grades


def ensure_grade_column(worksheet, workbook, name, filepath):
    """Find or create a grade column. Scans all columns, not just a fixed range."""
    max_col = worksheet.max_column

    for col in range(1, max_col + 1):
        header_val = worksheet.cell(row=1, column=col).value
        if header_val and str(header_val).strip() == name:
            return {'index': col, 'name': name, 'letter': col_letter(col), 'created': False}

    insert_col = None
    for col in range(1, max_col + 1):
        if worksheet.cell(row=1, column=col).value is None:
            insert_col = col
            break
    if insert_col is None:
        insert_col = max_col + 1

    worksheet.cell(row=1, column=insert_col, value=name)
    workbook.save(filepath)
    return {'index': insert_col, 'name': name, 'letter': col_letter(insert_col), 'created': True}


# === App ===
app = FastAPI(title="成绩录入系统")


@app.get("/api/files")
async def list_files():
    if not DATA_DIR.exists():
        return {'files': []}
    files = []
    for f in sorted(DATA_DIR.glob("*.xlsx")):
        if not f.name.startswith('~'):
            files.append({'name': f.name, 'size': f.stat().st_size})
    return {'files': files}


@app.post("/api/load")
async def load_file(req: LoadRequest):
    global wb, ws, students, current_file

    filepath = DATA_DIR / req.filename
    if not filepath.exists():
        raise HTTPException(404, f"文件不存在: {req.filename}")

    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    current_file = str(filepath)
    students = load_students(ws)

    return {
        'filename': req.filename,
        'structure': analyze_structure(ws),
        'student_count': len(students),
    }


@app.get("/api/structure")
async def get_structure():
    if not ws:
        raise HTTPException(400, "请先加载文件")
    return {
        'filename': current_file,
        'structure': analyze_structure(ws),
        'student_count': len(students),
    }


@app.get("/api/filters")
async def get_filters():
    if not students:
        raise HTTPException(400, "请先加载文件")
    # Count students per class/college
    from collections import Counter
    class_count = Counter(s['class_name'] for s in students if s['class_name'])
    college_count = Counter(s['college'] for s in students if s['college'])

    THRESHOLD = 10
    def split_sort(counter):
        main = sorted([k for k, v in counter.items() if v > THRESHOLD])
        rest = sorted([k for k, v in counter.items() if v <= THRESHOLD])
        return {'main': main, 'rest': rest, 'counts': dict(counter)}

    return {
        'classes': split_sort(class_count),
        'colleges': split_sort(college_count),
        'threshold': THRESHOLD,
    }


@app.post("/api/columns")
async def create_column(req: ColumnRequest):
    if not ws or not wb:
        raise HTTPException(400, "请先加载文件")
    return ensure_grade_column(ws, wb, req.name, current_file)


@app.get("/api/students/search")
async def search_students(
    q: str = Query(default=""),
    fields: str = Query(default="学号,姓名,班级"),
    class_name: str = Query(default="", alias="class"),
    college: str = Query(default=""),
    grade_column: str = Query(default=""),
):
    if not students:
        raise HTTPException(400, "请先加载文件")

    async def generate():
        search_terms = [t for t in q.strip().split() if t]
        enabled_fields = [f.strip() for f in fields.split(',') if f.strip()]

        filtered = students
        if class_name:
            filtered = [s for s in filtered if s['class_name'] == class_name]
        if college:
            filtered = [s for s in filtered if s['college'] == college]

        # Find grade column index for "has_grade" check
        grade_col_idx = None
        if grade_column and ws:
            for col in range(1, ws.max_column + 1):
                val = ws.cell(row=1, column=col).value
                if val and str(val).strip() == grade_column:
                    grade_col_idx = col
                    break

        scored = [(score_student(s, search_terms, enabled_fields), s) for s in filtered]
        scored = [x for x in scored if x[0] > 0]
        scored.sort(key=lambda x: x[0], reverse=True)

        batch_size = 30
        for i in range(0, len(scored), batch_size):
            batch = scored[i:i + batch_size]
            results = []
            for score, s in batch:
                item = {
                    'sid': s['sid'], 'name': s['name'],
                    'class_name': s['class_name'], 'college': s['college'],
                    'gender': s['gender'], '_score': score,
                    'has_grade': False,
                }
                if grade_col_idx:
                    v = ws.cell(row=s['row'], column=grade_col_idx).value
                    item['has_grade'] = v is not None and v != ''
                results.append(item)
            yield json.dumps({
                'batch': i // batch_size + 1,
                'results': results,
                'has_more': i + batch_size < len(scored),
                'total': len(scored),
            }, ensure_ascii=False) + '\n'

    return StreamingResponse(generate(), media_type="application/x-ndjson")


@app.get("/api/students/{sid}")
async def get_student(sid: str):
    if not ws or not students:
        raise HTTPException(400, "请先加载文件")

    struct = analyze_structure(ws)
    grade_cols = struct['grade_columns']

    for s in students:
        if s['sid'] == sid:
            return {
                'sid': s['sid'], 'name': s['name'],
                'class_name': s['class_name'], 'college': s['college'],
                'gender': s['gender'],
                'grades': get_student_grades(ws, s['row'], grade_cols),
                'grade_columns': grade_cols,
            }

    raise HTTPException(404, f"未找到学生: {sid}")


@app.post("/api/grades")
async def set_grade(req: GradeRequest):
    if not ws or not wb:
        raise HTTPException(400, "请先加载文件")

    student_row = None
    student_name = ""
    for s in students:
        if s['sid'] == req.sid:
            student_row = s['row']
            student_name = s['name']
            break

    if student_row is None:
        raise HTTPException(404, f"未找到学生: {req.sid}")

    col_info = ensure_grade_column(ws, wb, req.column, current_file)
    old_val = ws.cell(row=student_row, column=col_info['index']).value
    if req.value == '':
        ws.cell(row=student_row, column=col_info['index'], value=None)
        cell_value = None
    else:
        try:
            cell_value = float(req.value) if '.' in req.value else int(req.value)
        except (ValueError, TypeError):
            cell_value = req.value
        ws.cell(row=student_row, column=col_info['index'], value=cell_value)
    wb.save(current_file)

    return {
        'sid': req.sid, 'name': student_name,
        'column': req.column, 'value': cell_value,
        'old_value': old_val, 'overwritten': old_val is not None,
    }


@app.post("/api/grades/clear")
async def clear_grade(req: ClearGradeRequest):
    """清除某个学生的某列成绩"""
    if not ws or not wb:
        raise HTTPException(400, "请先加载文件")

    student_row = None
    student_name = ""
    for s in students:
        if s['sid'] == req.sid:
            student_row = s['row']
            student_name = s['name']
            break

    if student_row is None:
        raise HTTPException(404, f"未找到学生: {req.sid}")

    col_info = ensure_grade_column(ws, wb, req.column, current_file)
    old_val = ws.cell(row=student_row, column=col_info['index']).value
    ws.cell(row=student_row, column=col_info['index']).value = None
    wb.save(current_file)

    return {
        'sid': req.sid, 'name': student_name,
        'column': req.column, 'old_value': old_val,
    }


@app.get("/api/table")
async def get_table():
    if not ws:
        raise HTTPException(400, "请先加载文件")

    struct = analyze_structure(ws)
    grade_cols = struct['grade_columns']
    rows = []
    for s in students:
        rows.append({
            'sid': s['sid'], 'name': s['name'],
            'class_name': s['class_name'], 'college': s['college'],
            'gender': s['gender'],
            'grades': get_student_grades(ws, s['row'], grade_cols),
        })

    all_cols = (
        [{'index': m['index'], 'name': m['name'], 'letter': m['letter'], 'type': 'meta'} for m in struct['meta_columns']] +
        [{'index': g['index'], 'name': g['name'], 'letter': g['letter'], 'type': 'grade'} for g in grade_cols]
    )

    field_keys = {'学号': 'sid', '姓名': 'name', '班级': 'class_name', '学院': 'college', '性别': 'gender'}

    return {
        'all_columns': all_cols,
        'meta_columns': struct['meta_columns'],
        'grade_columns': grade_cols,
        'field_keys': field_keys,
        'rows': rows, 'total': len(rows),
    }


# === Frontend ===
@app.get("/")
async def index():
    html_path = BASE_DIR / "templates" / "index.html"
    if html_path.exists():
        return HTMLResponse(content=html_path.read_text(encoding='utf-8'))
    return HTMLResponse(content="<h1>templates/index.html not found</h1>")


if __name__ == '__main__':
    import os as _os
    import sys as _sys
    import webbrowser
    import threading
    import uvicorn

    _port = int(_os.environ.get('PORT', '8000'))

    # Ensure data directory exists
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    # Friendly startup info
    exe_dir = Path(_sys.executable).parent if getattr(_sys, 'frozen', False) else BASE_DIR
    print(f"数据目录: {DATA_DIR}")
    print(f"请将 Excel 成绩表放入 data/ 文件夹")
    print(f"服务启动后浏览器将自动打开")
    print()

    # Auto-open browser after server starts
    def _open_browser():
        import time
        time.sleep(1.5)
        webbrowser.open(f"http://127.0.0.1:{_port}")

    threading.Thread(target=_open_browser, daemon=True).start()

    uvicorn.run(app, host="127.0.0.1", port=_port)
