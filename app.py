import hashlib, secrets, sqlite3, os, sys, re, json, time, getpass, zipfile
from datetime import date, datetime, timezone, timedelta
from pathlib import Path
from contextlib import contextmanager, closing
from io import BytesIO
from fastapi import FastAPI, Request, HTTPException
from fastapi.responses import FileResponse, Response, JSONResponse
from fastapi.staticfiles import StaticFiles
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter
import uvicorn

ROOT = Path(__file__).resolve().parent
DB = ROOT / 'school.db'
app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None)
app.mount('/static', StaticFiles(directory=ROOT/'static'), name='static')
FIELDS = 'name admission roll grade section father mother guardian phone'.split()
HEAD = ['Student Name','Admission Number','Roll Number','Class','Section',"Father's Name","Mother's Name",'Guardian Name','Parent Phone']
STATES = ['Present','Absent','Late','Leave']
SCHEMA = """
CREATE TABLE IF NOT EXISTS users(login TEXT PRIMARY KEY, salt TEXT, digest TEXT, grade TEXT, section TEXT);
CREATE TABLE IF NOT EXISTS sessions(token TEXT PRIMARY KEY, login TEXT, expires INTEGER);
CREATE TABLE IF NOT EXISTS students(id INTEGER PRIMARY KEY,name TEXT,admission TEXT UNIQUE,roll TEXT,grade TEXT,section TEXT,father TEXT,mother TEXT,guardian TEXT,phone TEXT,active INTEGER DEFAULT 1);
CREATE UNIQUE INDEX IF NOT EXISTS seat ON students(grade,section,roll) WHERE active=1;
CREATE TABLE IF NOT EXISTS marks(day TEXT,student INTEGER REFERENCES students(id),grade TEXT,section TEXT,roll TEXT,status TEXT,staff TEXT, PRIMARY KEY(day,student));
CREATE TABLE IF NOT EXISTS revisions(day TEXT, grade TEXT,section TEXT, version INTEGER, PRIMARY KEY(day,grade,section));
CREATE TABLE IF NOT EXISTS attempts(ip TEXT, stamp INTEGER);
"""
@contextmanager
def database():
    with closing(sqlite3.connect(DB,timeout=10)) as db:
        db.row_factory=sqlite3.Row
        db.execute('PRAGMA foreign_keys=ON')
        with db:
            yield db

def check(ok,msg='Invalid request',code=400):
    if not ok:
        raise HTTPException(code,msg)

def clean(val,limit=80):
    s=str(val if val is not None else '').strip()
    check(len(s)<=limit and all(c.isprintable() for c in s),'Invalid characters or field too long')
    return s

def group(p):
    pair=tuple(clean(p.get(k),20).upper() for k in ('grade','section'))
    check(all(pair),'Enter class and section')
    return pair

def digest(password,salt):
    return hashlib.pbkdf2_hmac('sha256',password.encode(),bytes.fromhex(salt),600000).hex()

def sha(s):
    return hashlib.sha256(s.encode()).hexdigest()

def login(db,p,ip,secure):
    now=int(time.time())
    db.execute('DELETE FROM attempts WHERE stamp<?',(now-300,))
    check(db.execute('SELECT count(*) FROM attempts WHERE ip=?',(ip,)).fetchone()[0]<10,'Too many attempts. Try again in 5 minutes.',429)
    u=db.execute('SELECT * FROM users WHERE login=?',(clean(p.get('login')).lower(),)).fetchone()
    h=digest(clean(p.get('password'),256),u['salt'] if u else '00'*16)
    if not u or not secrets.compare_digest(u['digest'],h):
        db.execute('INSERT INTO attempts VALUES(?,?)',(ip,now))
        return JSONResponse({'detail':'Check your username and password.'},403)
    token=secrets.token_urlsafe(32)
    db.execute('DELETE FROM sessions WHERE expires<=?',(now,))
    db.execute('INSERT INTO sessions VALUES(?,?,?)',(sha(token),u['login'],now+28800))
    res=JSONResponse({'ok':True})
    res.set_cookie('roll_session',token,httponly=True,secure=secure,samesite='strict',max_age=28800)
    return res

def save_student(db,p,sid=None):
    row=[clean(p.get(k)) for k in FIELDS]
    row[1:3]=[x.upper() for x in row[1:3]]
    row[3:5]=group(p)
    check(all(row[:5]),'The first five fields are required')
    try:
        if sid:
            check(db.execute('UPDATE students SET '+','.join(k+'=?' for k in FIELDS)+' WHERE id=? AND active=1',row+[sid]).rowcount,'Student no longer active')
        else:
            db.execute('INSERT INTO students('+','.join(FIELDS)+') VALUES(?,?,?,?,?,?,?,?,?)',row)
    except sqlite3.IntegrityError:
        raise HTTPException(409,'Admission number already exists or roll number is taken in this section.')

def workbook(headers,rows):
    wb=Workbook()
    ws=wb.active
    ws.title='Register'
    ws.freeze_panes='B2'
    for i,values in enumerate([headers,*rows],1):
        for j,v in enumerate(values,1):
            cell=ws.cell(i,j,v)
            if isinstance(v,str):
                cell.data_type='s'
            if i==1:
                cell.font=Font(bold=True,color='FFFFFF')
                cell.fill=PatternFill('solid',fgColor='105D53')
                col=ws.column_dimensions[get_column_letter(j)]
                col.width=max(18,len(v)+6,30 if 'Name' in v else 0)
                col.number_format='@'
    ws.row_dimensions[1].height=24
    out=BytesIO()
    wb.save(out)
    return out.getvalue()

def import_excel(db,data):
    try:
        with zipfile.ZipFile(BytesIO(data)) as z:
            check(len(z.infolist())<500 and sum(f.file_size for f in z.infolist())<20000000,'Workbook too large')
        wb=load_workbook(BytesIO(data),read_only=True,keep_links=False)
        sheet=wb.worksheets[0]
        check((sheet.max_column or 0)<=50 and (sheet.max_row or 0)<=5001,'Maximum 5,000 students and 50 columns')
        rows=sheet.iter_rows(max_col=50,max_row=5002)
        norm=lambda v: re.sub('[^a-z0-9]','',str(v).lower())
        mapping=dict(zip(map(norm,HEAD),FIELDS))
        mapping.update(name='name',rollno='roll',admissionno='admission',parentsname='guardian',parentname='guardian',phone='phone',mobile='phone')
        keys=[mapping.get(norm(c.value)) for c in next(rows)]
        check(set(FIELDS[:5])<=set(keys),'Missing columns. Use the Excel template with headers in row 1.')
        check(len(set(filter(None,keys)))==len(list(filter(None,keys))),'Duplicate column headings')
        count=0
        for n,cells in enumerate(rows,2):
            check(n<=5001,'Maximum 5,000 rows')
            record={}
            for k,c in zip(keys,cells):
                if k:
                    check(c.data_type not in ('e','f'),f'Row {n} contains an error or formula. Paste values only.')
                    record[k]=c.value
            if any(v is not None for v in record.values()):
                try:
                    save_student(db,record)
                except HTTPException as e:
                    raise HTTPException(400,f'Row {n} • {e.detail} No rows imported.')
                count+=1
        wb.close()
        check(count,'No students found')
        return {'count':count}
    except HTTPException:
        raise
    except Exception:
        raise HTTPException(400,'Cannot read workbook. Save as a standard .xlsx file and try again.')

def day_value(s):
    try:
        return date.fromisoformat(s).isoformat()
    except (TypeError,ValueError):
        raise HTTPException(400,'Select a valid date')

def register(db,day,g):
    # Retain saved membership, even after transfers, additions or archiving.
    revision=db.execute('SELECT version FROM revisions WHERE day=? AND grade=? AND section=?',(day,*g)).fetchone()
    if revision:
        rows=db.execute('''SELECT s.id,s.name,m.roll,m.status FROM marks m JOIN students s ON s.id=m.student
        WHERE m.day=? AND m.grade=? AND m.section=? ORDER BY cast(m.roll AS INTEGER),m.roll''',(day,*g))
    else:
        rows=db.execute('''SELECT id,name,roll,NULL status FROM students WHERE active AND grade=? AND section=?
        AND id NOT IN (SELECT student FROM marks WHERE day=?) ORDER BY cast(roll AS INTEGER),roll''',(*g,day))
    return dict(version=revision[0] if revision else 0,rows=list(map(dict,rows)))

def route(db,action,p,token,data):
    u=db.execute('SELECT users.* FROM sessions JOIN users USING(login) WHERE token=? AND expires>?',(token,time.time())).fetchone()
    check(u,'Please sign in again.',401)
    admin=u['login']=='admin'
    if action=='logout':
        db.execute('DELETE FROM sessions WHERE token=?',(token,))
        res=JSONResponse({})
        res.delete_cookie('roll_session')
        return res
    if action=='me':
        groups=[list(r) for r in db.execute('SELECT grade,section FROM students WHERE active UNION SELECT grade,section FROM marks ORDER BY 1,2')] if admin else [[u['grade'],u['section']]]
        return dict(login=u['login'],groups=groups)
    if action in ('students','save','archive','import','template'):
        check(admin,'Administrator access required',403)
        if action=='students':
            return [dict(r) for r in db.execute('SELECT * FROM students WHERE active ORDER BY grade,section,cast(roll AS INTEGER),roll')]
        if action=='template':
            return excel(workbook(HEAD,[]))
        if action=='import':
            return import_excel(db,data)
        if action=='archive':
            db.execute('UPDATE students SET active=0 WHERE id=?',(p.get('id'),))
        else:
            save_student(db,p,p.get('id'))
        return {}
    g=group(p)
    check(admin or g==(u['grade'],u['section']),'Section not assigned',403)
    if action in ('report','export'):
        start,end=day_value(p.get('start')),day_value(p.get('end'))
        check(start<=end,'Check date range')
        rows=db.execute('''SELECT day,m.grade,m.section,m.roll,s.name,s.admission,status,staff FROM marks m
        JOIN students s ON m.student=s.id WHERE m.grade=? AND m.section=? AND day BETWEEN ? AND ?
        ORDER BY day DESC,cast(m.roll AS INTEGER),m.roll''',(*g,start,end)).fetchall()
        if action=='export':
            return excel(workbook(['Date','Class','Section','Roll Number','Student Name','Admission Number','Status','Saved by'],rows))
        return [dict(r) for r in rows]
    day=day_value(p.get('day'))
    current=register(db,day,g)
    if action=='register':
        return current
    check(action=='mark')
    check(day<=datetime.now(timezone(timedelta(hours=5,minutes=30))).date().isoformat(),'Cannot mark a future date')
    rows=current['rows']
    check(rows and p.get('version')==current['version'] and p.get('roster')==[[r['id'],r['name'],r['roll']] for r in rows],'Register changed. Reload before saving.',409)
    statuses=p.get('statuses')
    check(isinstance(statuses,list) and len(statuses)==len(rows) and all(s in STATES for s in statuses),'Mark every student first.')
    db.executemany('INSERT OR REPLACE INTO marks VALUES(?,?,?,?,?,?,?)',[(day,r['id'],*g,r['roll'],s,u['login']) for r,s in zip(rows,statuses)])
    db.execute('INSERT OR REPLACE INTO revisions VALUES(?,?,?,?)',(day,*g,current['version']+1))
    return {'version':current['version']+1}

def excel(data):
    return Response(data,media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.middleware('http')
async def headers(req,call_next):
    res=await call_next(req)
    res.headers.update({'Cache-Control':'no-store','X-Content-Type-Options':'nosniff','Content-Security-Policy':"default-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'"})
    return res

@app.get('/')
def home():
    return FileResponse(ROOT/'static/index.html')

@app.post('/api/{action}')
async def api(action:str,request:Request):
    check(request.headers.get('x-rollcall')=='1','Invalid origin',403)
    data=bytearray()
    async for chunk in request.stream():
        check(len(data)+len(chunk)<=5000000,'File exceeds 5 MB')
        data.extend(chunk)
    try:
        p={} if action=='import' else json.loads(data or b'{}')
        check(isinstance(p,dict))
    except ValueError:
        raise HTTPException(400,'Invalid format')
    from starlette.concurrency import run_in_threadpool
    def handle():
        with database() as db:
            db.execute('BEGIN IMMEDIATE')
            if action=='login':
                return login(db,p,request.client.host,request.url.scheme=='https')
            return route(db,action,p,sha(request.cookies.get('roll_session','')),data)
    return await run_in_threadpool(handle)

if __name__=='__main__':
    with database() as db:
        db.executescript(SCHEMA)
    args=sys.argv[1:]
    if args and args[0] in ('admin','teacher','disable'):
        command=args[0]
        if command=='admin':
            name='admin'
            g=('','')
        else:
            if len(args)!=(4 if command=='teacher' else 2):
                sys.exit('Use teacher USER CLASS SECTION or disable USER')
            name=args[1].lower()
            if not re.fullmatch('[a-z0-9._-]{2,40}',name) or name=='admin':
                sys.exit('Invalid teacher username')
            if command=='teacher':
                g=group(dict(grade=args[2],section=args[3]))
        with database() as db:
            if command=='disable':
                db.execute('DELETE FROM users WHERE login=?',(name,))
            else:
                password=getpass.getpass('New password (12 to 256 characters): ').strip()
                if not 12<=len(password)<=256 or not password.isprintable() or password!=getpass.getpass('Repeat password: '):
                    sys.exit('Passwords invalid or different')
                salt=secrets.token_hex(16)
                db.execute('INSERT OR REPLACE INTO users VALUES(?,?,?,?,?)',(name,salt,digest(password,salt),*g))
            db.execute('DELETE FROM sessions WHERE login=?',(name,))
        print('Account updated:',name)
    elif args==['backup']:
        target=ROOT/datetime.now().strftime('backup-%Y%m%d-%H%M%S.db')
        with database() as db, closing(sqlite3.connect(target)) as out:
            db.backup(out)
            out.execute('DELETE FROM sessions')
            out.commit()
        print(target)
    elif args==['school']:
        uvicorn.run(app,host='0.0.0.0',port=8443,ssl_certfile=str(ROOT/'school.crt'),ssl_keyfile=str(ROOT/'school.key'),proxy_headers=False)
    elif not args:
        uvicorn.run(app,host='127.0.0.1',port=8000,proxy_headers=False)
    else:
        sys.exit('See README.md for commands')
