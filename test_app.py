import tempfile
from pathlib import Path
from fastapi.testclient import TestClient
import app

def run():
 with tempfile.TemporaryDirectory() as folder:
    app.DB=Path(folder)/'test.db'
    with app.database() as db:
        db.executescript(app.SCHEMA)
        for name,g in [('admin',('','')),('teacher',('8','A'))]:
            db.execute('insert into users values(?,?,?,?,?)',(name,'aa',app.digest('test-password','aa'),*g))
    c=TestClient(app.app,headers={'X-RollCall':'1'})
    def post(action,p={},code=200):
        r=c.post('/api/'+action,**({'content':p} if isinstance(p,bytes) else {'json':p}))
        assert r.status_code==code,(r.status_code,r.text[:200])
        return r.content if action in ['export','template'] else r.json()
    assert c.get('/').is_success and c.get('/static/app.js').is_success
    post('me',code=401)
    post('login',dict(login='admin',password='test-password'))
    assert post('import',(app.ROOT/'Example.xlsx').read_bytes())['count']==2
    post('import',app.workbook(app.HEAD,[['A','004','04','8','A'],['B','002','05','8','A']]),400)
    assert len(post('students'))==2
    g=dict(grade='8',section='A')
    s=dict(**g,name='Manual',admission='003',roll='03')
    post('save',s)
    post('save',dict(s,admission='005'),409)
    post('logout')
    post('login',dict(login='teacher',password='test-password'))
    post('students',code=403)
    d=dict(**g,day='2026-01-01')
    post('register',dict(d,section='B'),403)
    rows=post('register',d)['rows']
    m=dict(**d,roster=[[r[k] for k in ('id','name','roll')] for r in rows],version=0,statuses=['Absent','Present','Late'])
    post('mark',dict(m,statuses=[]),400)
    post('mark',m)
    post('mark',m,409)
    post('mark',dict(m,version=1,statuses=['Leave','Present','Late']))
    assert post('register',d)['rows'][0]['status']=='Leave'
    q=dict(**g,start=d['day'],end=d['day'])
    report=app.load_workbook(app.BytesIO(post('export',q)))
    assert report.active['F2'].value=='001' and report.active['G2'].value=='Leave'
    post('login',dict(login='admin',password='test-password'))
    post('archive',dict(id=1))
    assert len(post('register',d)['rows'])==3 and len(post('students'))==2
    print('All checks passed')
if __name__=='__main__':
    run()
