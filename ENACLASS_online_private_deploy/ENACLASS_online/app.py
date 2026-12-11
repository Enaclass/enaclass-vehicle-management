import streamlit as st
import pandas as pd
from pathlib import Path
from io import BytesIO
from difflib import SequenceMatcher
import re, hashlib, subprocess, tempfile, shutil, sqlite3, os, secrets, hmac

st.set_page_config(page_title='ENACLASS | 학원 차량관리', page_icon='🚌', layout='wide', initial_sidebar_state='expanded')
BASE = Path(__file__).resolve().parent
DATA = BASE / 'students.csv'
DB_PATH = Path(os.environ.get('ENACLASS_DB_PATH', str(BASE / 'enaclass.db')))
SETUP_TOKEN = os.environ.get('ENACLASS_SETUP_TOKEN', '')
COLS = ['요일','차량','운행구분','운행시간','순서','탑승시간','장소','이름','연락처','메모','상태','정원']
DAYS = ['월/수','화/목']
VEHICLES = ['1호차','2호차','3호차']

@st.cache_data(show_spinner=False)
def read_seed():
    p = BASE / 'base_data.xlsx'
    if p.exists():
        try:
            d = pd.read_excel(p, sheet_name='학생명단', dtype=str).fillna('')
            for c in COLS:
                if c not in d: d[c] = ''
            return d[COLS].astype(str)
        except Exception:
            pass
    return pd.DataFrame(columns=COLS)

def normalize_frame(d):
    d = d.copy()
    d.columns = [str(c).strip() for c in d.columns]
    # Common alternate headings
    aliases = {'운행요일':'요일','차량명':'차량','탑승장소':'장소','학생명':'이름','학생 이름':'이름','탑승시각':'탑승시간','비고':'메모'}
    d = d.rename(columns={k:v for k,v in aliases.items() if k in d.columns and v not in d.columns})
    for c in COLS:
        if c not in d: d[c] = ''
    d = d[COLS].fillna('').astype(str)
    d['상태'] = d['상태'].replace('', '사용')
    d['정원'] = d['정원'].replace('', '9')
    d['순서'] = d['순서'].replace('', '999')
    return d

def db_connect():
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(DB_PATH, timeout=30, check_same_thread=False)
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("PRAGMA foreign_keys=ON")
    return con

def password_hash(password, salt=None):
    salt = salt or secrets.token_bytes(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 310000)
    return salt.hex() + ":" + digest.hex()

def password_ok(password, stored):
    try:
        salt_hex, digest_hex = stored.split(":", 1)
        candidate = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), bytes.fromhex(salt_hex), 310000).hex()
        return hmac.compare_digest(candidate, digest_hex)
    except Exception:
        return False

def init_database():
    with db_connect() as con:
        con.execute("CREATE TABLE IF NOT EXISTS users(username TEXT PRIMARY KEY, display_name TEXT NOT NULL, role TEXT NOT NULL CHECK(role IN ('원장','행정실')), password TEXT NOT NULL, active INTEGER NOT NULL DEFAULT 1, created_at TEXT DEFAULT CURRENT_TIMESTAMP)")
        con.execute("CREATE TABLE IF NOT EXISTS roster(id INTEGER PRIMARY KEY CHECK(id=1), csv_text TEXT NOT NULL, updated_at TEXT DEFAULT CURRENT_TIMESTAMP)")
        row = con.execute("SELECT csv_text FROM roster WHERE id=1").fetchone()
        if row is None:
            if DATA.exists():
                try: initial = normalize_frame(pd.read_csv(DATA, dtype=str, keep_default_na=False))
                except Exception: initial = normalize_frame(read_seed())
            else: initial = normalize_frame(read_seed())
            con.execute("INSERT INTO roster(id,csv_text) VALUES(1,?)", (initial.to_csv(index=False),))

def load_data():
    init_database()
    with db_connect() as con: row = con.execute("SELECT csv_text FROM roster WHERE id=1").fetchone()
    if row and row[0]:
        try:
            from io import StringIO
            return normalize_frame(pd.read_csv(StringIO(row[0]), dtype=str, keep_default_na=False))
        except Exception: pass
    return normalize_frame(read_seed())

def save_data(d):
    init_database()
    csv_text = normalize_frame(d).to_csv(index=False)
    with db_connect() as con:
        con.execute("UPDATE roster SET csv_text=?, updated_at=CURRENT_TIMESTAMP WHERE id=1", (csv_text,))

def active(d):
    return d[d['상태'].astype(str).str.strip().str.lower().isin(['사용','임시'])].copy()

def minutes(v):
    m = re.match(r'^\s*(\d{1,2}):(\d{2})', str(v))
    return int(m.group(1))*60+int(m.group(2)) if m else 9999

def loc_norm(s):
    s = str(s or '').lower().strip()
    s = re.sub(r'(정문|후문|건너편|입구|주차장|쪽문)', ' ', s)
    return re.sub(r'[^0-9a-z가-힣]', '', s)

def location_score(a,b):
    aa,bb=loc_norm(a),loc_norm(b)
    if not aa or not bb: return 0.0
    seq=SequenceMatcher(None,aa,bb).ratio()
    # Avoid a high score from a single shared syllable.
    prefix=0
    for x,y in zip(aa,bb):
        if x!=y: break
        prefix+=1
    prefix_score=prefix/max(len(aa),len(bb))
    return max(seq*0.8, prefix_score)

def xlsx_bytes(d):
    out=BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as w:
        d=normalize_frame(d)
        active(d).to_excel(w,index=False,sheet_name='전체 운행명단')
        for (day,veh,trip),g in active(d).groupby(['요일','차량','운행구분'],dropna=False):
            name=re.sub(r'[\\/*?:\[\]]','_',f'{day}_{veh}_{trip}')[:31]
            g.assign(_정렬=g['탑승시간'].map(minutes)).sort_values(['_정렬','순서']).drop(columns='_정렬').to_excel(w,index=False,sheet_name=name or '운행표')
        d[d['상태']=='삭제'].to_excel(w,index=False,sheet_name='삭제 제외 기록')
    out.seek(0); return out.getvalue()


def docx_bytes(d):
    from docx import Document
    doc=Document(); doc.add_heading('이나클라쓰 영어학원 차량 운행 명단',0); doc.add_paragraph('ENA CLASS ENGLISH INSTITUTION')
    headers=['요일','차량','운행구분','순서','탑승시간','장소','이름','연락처','메모']
    table=doc.add_table(rows=1,cols=len(headers)); table.style='Table Grid'
    for i,h in enumerate(headers): table.rows[0].cells[i].text=h
    for _,r in active(normalize_frame(d)).iterrows():
        cells=table.add_row().cells
        for i,h in enumerate(headers): cells[i].text=str(r.get(h,''))
    out=BytesIO(); doc.save(out); return out.getvalue()

def read_docx_upload(f):
    from docx import Document
    doc=Document(f)
    for table in doc.tables:
        rows=[[c.text.strip() for c in row.cells] for row in table.rows]
        if len(rows)>1: return pd.DataFrame(rows[1:],columns=rows[0])
    raise ValueError('워드 문서에서 표를 찾지 못했습니다.')

def read_pdf_upload(f):
    import pdfplumber
    rows=[]
    with pdfplumber.open(f) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables() or []:
                rows.extend([[str(v or '').strip() for v in row] for row in table if row])
    if len(rows)<2: raise ValueError('PDF에서 표를 읽지 못했습니다. 스캔 PDF는 엑셀로 변환하거나 텍스트 선택이 가능한 PDF로 저장해 주세요.')
    return pd.DataFrame(rows[1:],columns=rows[0])

def read_hwp_upload(data,name):
    exe=shutil.which('soffice') or shutil.which('libreoffice')
    if not exe: raise ValueError('HWP/HWPX 자동 변환을 위해서는 PC에 LibreOffice가 설치되어 있어야 합니다. 한글에서 엑셀 또는 PDF로 저장해 업로드해 주세요.')
    with tempfile.TemporaryDirectory() as td:
        src=Path(td)/('source'+Path(name).suffix.lower()); src.write_bytes(data)
        result=subprocess.run([exe,'--headless','--convert-to','docx','--outdir',td,str(src)],capture_output=True,text=True,timeout=90)
        target=Path(td)/'source.docx'
        if result.returncode or not target.exists(): raise ValueError('한글 문서 변환에 실패했습니다. DOCX 또는 PDF로 저장해 다시 올려주세요.')
        return read_docx_upload(target)

# ---- 계정 및 로그인: 한 서버를 여러 직원이 함께 사용하는 구조 ----
init_database()
with db_connect() as con: user_count = con.execute("SELECT COUNT(*) FROM users").fetchone()[0]

if user_count == 0:
    st.markdown("<div class='ena-hero'><div class='ena-kicker'>ENACLASS · FIRST SETUP</div><h1>관리자 계정 만들기</h1><p>최초 1회 원장님 계정을 생성합니다.</p></div>", unsafe_allow_html=True)
    with st.form("first_owner_setup"):
        owner_id = st.text_input("원장님 아이디", placeholder="영문 또는 숫자 4자 이상")
        owner_name = st.text_input("표시 이름", value="원장님")
        owner_pw = st.text_input("비밀번호", type="password", help="10자 이상")
        owner_pw2 = st.text_input("비밀번호 확인", type="password")
        setup_token = st.text_input("초기 등록 코드", type="password", help="서버 관리자가 별도로 설정한 1회용 초기 등록 코드입니다.")
        setup = st.form_submit_button("원장님 계정 생성", type="primary", use_container_width=True)
    if setup:
        if not SETUP_TOKEN:
            st.error("서버 관리자가 초기 등록 코드를 설정하지 않았습니다. 배포 설정에서 ENACLASS_SETUP_TOKEN을 먼저 등록해 주세요.")
        elif not hmac.compare_digest(setup_token, SETUP_TOKEN):
            st.error("초기 등록 코드가 올바르지 않습니다.")
        elif len(owner_id.strip()) < 4 or len(owner_pw) < 10: st.error("아이디는 4자 이상, 비밀번호는 10자 이상 입력해 주세요.")
        elif owner_pw != owner_pw2: st.error("비밀번호 확인이 일치하지 않습니다.")
        else:
            with db_connect() as con: con.execute("INSERT INTO users(username,display_name,role,password) VALUES(?,?,?,?)", (owner_id.strip(), owner_name.strip() or "원장님", "원장", password_hash(owner_pw)))
            st.success("원장님 계정이 생성되었습니다. 다시 로그인해 주세요.")
            st.rerun()
    st.stop()

if "auth_user" not in st.session_state: st.session_state.auth_user = None
if not st.session_state.auth_user:
    st.markdown("<div class='ena-hero'><div class='ena-kicker'>ENA CLASS · STAFF PORTAL</div><h1>학원 차량관리 시스템</h1><p>원장님과 행정실 선생님 전용 업무 공간입니다.</p></div>", unsafe_allow_html=True)
    with st.form("staff_login"):
        login_id = st.text_input("아이디")
        login_pw = st.text_input("비밀번호", type="password")
        submitted = st.form_submit_button("로그인", type="primary", use_container_width=True)
    if submitted:
        with db_connect() as con: row = con.execute("SELECT username,display_name,role,password,active FROM users WHERE username=?", (login_id.strip(),)).fetchone()
        if row and row[4] and password_ok(login_pw, row[3]):
            st.session_state.auth_user = {"username":row[0],"display_name":row[1],"role":row[2]}
            st.rerun()
        else: st.error("아이디 또는 비밀번호가 올바르지 않습니다.")
    st.info("아이디를 잊었거나 비밀번호 재설정이 필요하면 원장님에게 문의해 주세요. 원장님은 로그인 후 직원 계정을 관리할 수 있습니다.")
    st.stop()
current_user = st.session_state.auth_user

if 'df' not in st.session_state: st.session_state.df=load_data()
if 'upload_hash' not in st.session_state: st.session_state.upload_hash=''
if 'recommendations' not in st.session_state: st.session_state.recommendations=[]
if 'temp_preview' not in st.session_state: st.session_state.temp_preview=None

st.markdown("""<style>
:root{--ena-navy:#17256b;--ena-blue:#3456d1;--ena-sky:#edf3ff;--ena-ink:#172033;--ena-muted:#667085}
.stApp{background:linear-gradient(180deg,#f7f9ff 0%,#ffffff 360px)}
.block-container{max-width:1440px;padding-top:1.2rem;padding-bottom:3rem}
[data-testid='stSidebar']{background:linear-gradient(180deg,#eef3ff 0%,#fff 100%);border-right:1px solid #e1e8f5}
[data-testid='stMetric']{background:#fff;border:1px solid #e4eaf5;border-radius:16px;padding:16px 18px;box-shadow:0 5px 18px rgba(30,55,110,.045)}
[data-testid='stMetricLabel']{color:#667085;font-weight:650}
[data-testid='stMetricValue']{color:#17256b;font-weight:800}
.stTabs [data-baseweb='tab-list']{gap:8px;border-bottom:1px solid #e5eaf4}
.stTabs [data-baseweb='tab']{background:#f0f3fa;border-radius:11px 11px 0 0;padding:12px 18px;font-weight:700;color:#45516b}
.stTabs [aria-selected='true']{background:#17256b!important;color:#fff!important}
.stButton>button,.stDownloadButton>button{border-radius:11px;font-weight:700;min-height:2.7rem}
.stButton>button[kind='primary']{background:linear-gradient(90deg,#20388f,#4264df);border:0;color:#fff;box-shadow:0 5px 14px rgba(40,70,170,.18)}
.stForm{background:#fff;border:1px solid #e5eaf4;border-radius:16px;padding:16px}
[data-testid='stDataFrame'],[data-testid='stTable']{border:1px solid #e6ebf4;border-radius:12px;overflow:hidden}
.ena-hero{background:linear-gradient(115deg,#17256b 0%,#2948ae 58%,#5375e8 100%);border-radius:22px;padding:26px 30px;color:#fff;margin:12px 0 22px;box-shadow:0 14px 34px rgba(30,55,130,.16)}
.ena-hero h1{color:#fff;font-size:30px;letter-spacing:-.8px;margin:0 0 8px;font-weight:850}
.ena-hero p{color:#e4eaff;font-size:15px;margin:0;line-height:1.6}
.ena-kicker{font-size:11px;letter-spacing:2px;font-weight:800;color:#c8d5ff;margin-bottom:9px}
.ena-quick{background:#fff;border:1px solid #dce5fb;border-left:5px solid #3c5ed2;border-radius:15px;padding:17px 20px;margin:10px 0 18px}
</style>""",unsafe_allow_html=True)
st.markdown("<div style='display:flex;align-items:center;gap:16px;padding:8px 0 8px'><img src='https://www.enaclass.com/_next/image?q=75&amp;url=%2Fimgs%2Flogo_1.png&amp;w=1200' style='width:min(340px,65%);height:auto;object-fit:contain'/><span style='color:#596273;font-weight:650'>ACADEMY TRANSPORT MANAGEMENT</span></div>",unsafe_allow_html=True)
st.markdown("<section class='ena-hero'><div class='ena-kicker'>ENA CLASS · SMART ACADEMY OPERATIONS</div><h1>학원 차량관리 시스템</h1><p>학생 등록부터 차량 배정, 운행표 확인과 자료 출력까지<br>원장님과 행정실 선생님을 위한 간편한 통합 관리 공간입니다.</p></section>",unsafe_allow_html=True)


with st.sidebar:
    st.markdown(f"**로그인:** {current_user['display_name']} · {current_user['role']}")
    if st.button("로그아웃", use_container_width=True):
        st.session_state.clear()
        st.rerun()
    if current_user["role"] == "원장":
        with st.expander("🔐 직원 계정 관리", expanded=False):
            with db_connect() as con: users = con.execute("SELECT username,display_name,role,active FROM users ORDER BY role,username").fetchall()
            st.caption("행정실 계정을 만들거나 비밀번호를 재설정할 수 있습니다.")
            with st.form("create_staff_account"):
                new_id = st.text_input("새 직원 아이디")
                new_name = st.text_input("직원 이름")
                new_pw = st.text_input("초기 비밀번호", type="password")
                make_staff = st.form_submit_button("행정실 계정 만들기")
            if make_staff:
                if len(new_id.strip()) < 4 or len(new_pw) < 10 or not new_name.strip(): st.error("아이디 4자 이상, 비밀번호 10자 이상, 직원 이름을 입력해 주세요.")
                else:
                    try:
                        with db_connect() as con: con.execute("INSERT INTO users(username,display_name,role,password) VALUES(?,?,?,?)", (new_id.strip(),new_name.strip(),"행정실",password_hash(new_pw)))
                        st.success("직원 계정을 만들었습니다.")
                        st.rerun()
                    except sqlite3.IntegrityError: st.error("이미 사용 중인 아이디입니다.")
            for u in users:
                st.write(f"**{u[1]}** · `{u[0]}` · {u[2]} · {'사용' if u[3] else '중지'}")
                if u[0] != current_user["username"]:
                    with st.form(f"reset_{u[0]}"):
                        reset_pw = st.text_input(f"{u[1]} 새 비밀번호", type="password")
                        reset = st.form_submit_button(f"{u[1]} 비밀번호 재설정")
                    if reset:
                        if len(reset_pw) < 10: st.error("비밀번호는 10자 이상 입력해 주세요.")
                        else:
                            with db_connect() as con: con.execute("UPDATE users SET password=? WHERE username=?", (password_hash(reset_pw),u[0]))
                            st.success(f"{u[1]} 비밀번호를 변경했습니다.")
                            st.rerun()
    st.divider()
    st.markdown("<style>.ena-card{background:white;border:1px solid #dfe5f2;border-radius:12px;padding:12px;margin:8px 0}</style>",unsafe_allow_html=True)
    st.markdown("<div style='background:#17256b;color:white;padding:16px;border-radius:14px'><small>ENA CLASS ENGLISH INSTITUTION</small><h3 style='margin:6px 0;color:white'>자료 관리 센터</h3><span>학생 명단 · 운행 자료 · 백업</span></div>",unsafe_allow_html=True)
    st.caption('기본자료 119건을 기준으로 관리합니다.')
    st.markdown('#### ① 명단 불러오기')
    up=st.file_uploader('엑셀 · PDF · 한글(HWP/HWPX) · 워드',type=['xlsx','xls','csv','pdf','hwp','hwpx','docx'],key='roster_upload')
    if up is not None:
        digest=hashlib.sha256(up.getvalue()).hexdigest()
        if digest != st.session_state.upload_hash:
            try:
                name=up.name.lower()
                if name.endswith('.csv'): incoming=pd.read_csv(up,dtype=str,keep_default_na=False)
                elif name.endswith(('.xlsx','.xls')):
                    book=pd.ExcelFile(up); sheet='학생명단' if '학생명단' in book.sheet_names else book.sheet_names[0]; incoming=pd.read_excel(up,sheet_name=sheet,dtype=str).fillna('')
                elif name.endswith('.pdf'): incoming=read_pdf_upload(up)
                elif name.endswith('.docx'): incoming=read_docx_upload(up)
                elif name.endswith(('.hwp','.hwpx')): incoming=read_hwp_upload(up.getvalue(),name)
                incoming=normalize_frame(incoming); st.session_state.df=incoming; save_data(incoming); st.session_state.upload_hash=digest
                st.session_state.recommendations=[]; st.session_state.temp_preview=None; st.success(f'명단 {len(incoming)}건을 불러왔습니다.')
            except Exception as e: st.error(f'파일을 읽지 못했습니다: {e}')
    st.divider(); st.markdown('#### ② 저장 및 복원')
    st.markdown("<div class='ena-card'><b>현재 자료 저장</b><br><small>지금까지 수정한 명단과 운행 정보를 저장합니다.</small></div>",unsafe_allow_html=True)
    if st.button('💾 현재 자료 저장하기',use_container_width=True): save_data(st.session_state.df); st.success('현재 자료를 저장했습니다.')
    st.markdown("<div class='ena-card'><b>초기자료 복원</b><br><small>처음 제공된 기본 명단으로 되돌립니다. 이후 수정 내용은 사라집니다.</small></div>",unsafe_allow_html=True)
    if st.button('↩ 초기자료로 복원',use_container_width=True): st.session_state.confirm_restore=True
    if st.session_state.get('confirm_restore',False):
        st.warning('현재 자료를 기본자료로 덮어씁니다. 계속할까요?')
        x,y=st.columns(2)
        if x.button('복원 진행',type='primary'): st.session_state.df=normalize_frame(read_seed()); save_data(st.session_state.df); st.session_state.recommendations=[]; st.session_state.temp_preview=None; st.session_state.confirm_restore=False; st.rerun()
        if y.button('취소'): st.session_state.confirm_restore=False; st.rerun()
    st.divider(); st.markdown('#### ③ 명단 내려받기')
    st.download_button('📊 엑셀 명단 다운로드',xlsx_bytes(st.session_state.df),'이나클라쓰_학생명단.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',use_container_width=True)
    st.download_button('📝 워드 명단 다운로드',docx_bytes(st.session_state.df),'이나클라쓰_학생명단.docx','application/vnd.openxmlformats-officedocument.wordprocessingml.document',use_container_width=True)

df=normalize_frame(st.session_state.df)
live=active(df)
# Dashboard
m1,m2,m3,m4=st.columns(4)
m1.metric('등록 운행 건수',f'{len(live)}건')
m2.metric('운행 차량',f'{live["차량"].nunique()}대')
m3.metric('월/수 운행',f'{(live["요일"]=="월/수").sum()}건')
m4.metric('화/목 운행',f'{(live["요일"]=="화/목").sum()}건')

tabs=st.tabs(['✨ 신입생 자동 편성','전체 운행표','학생 명단 관리','자료 내보내기','사용 안내'])
with tabs[1]:
    st.subheader('전체 차량 운행표')
    st.info('운행 기준: 2호차 야간 월/수는 등원 운행 없이 20시 하원과 22시 하원만 운행합니다. 22시가 마지막 하원입니다. 기존 119건의 학생 자료는 유지되며, 아래 명단의 운행구분은 직접 확인·수정할 수 있습니다.')
    # 필터 선택 후 조회 버튼을 눌렀을 때만 표를 갱신합니다.
    st.markdown('''<style>
    div[data-testid="stForm"] button[kind="primary"] {
        background-color: #d62828 !important;
        border-color: #d62828 !important;
        color: white !important;
        font-weight: 700 !important;
    }
    div[data-testid="stForm"] button[kind="primary"]:hover {
        background-color: #b71c1c !important;
        border-color: #b71c1c !important;
    }
    </style>''', unsafe_allow_html=True)
    trips=sorted([x for x in live['운행구분'].unique() if str(x).strip()])
    with st.form('whole_roster_filter_form'):
        c1,c2,c3,c4=st.columns([1.15,1.0,1.5,0.75], vertical_alignment='bottom')
        day=c1.selectbox('운행 요일',['전체']+DAYS,key='view_day')
        vehicle=c2.selectbox('차량',['전체']+VEHICLES,key='view_vehicle')
        trip=c3.selectbox('운행 구분',['전체']+trips,key='view_trip')
        searched=c4.form_submit_button('조회',type='primary',use_container_width=True)
    if searched or 'view_filter_applied' not in st.session_state:
        st.session_state.view_filter_applied={'day':day,'vehicle':vehicle,'trip':trip}
    applied=st.session_state.view_filter_applied
    view=live.copy()
    if applied['day']!='전체': view=view[view['요일']==applied['day']]
    if applied['vehicle']!='전체': view=view[view['차량']==applied['vehicle']]
    if applied['trip']!='전체': view=view[view['운행구분']==applied['trip']]
    # 조회 결과를 전체/등원/하원으로 나누어 표시합니다.
    trip_text=view['운행구분'].astype(str)
    boarding_count=int(trip_text.str.contains('등원', na=False).sum())
    alighting_count=int(trip_text.str.contains('하원', na=False).sum())
    count_cols=st.columns(3)
    count_cols[0].metric('조회 인원',f'{len(view)}명')
    count_cols[1].metric('등원 인원',f'{boarding_count}명')
    count_cols[2].metric('하원 인원',f'{alighting_count}명')
    # 하원은 기존 탑승시간 값과 관계없이 운행구분에 적힌 정시각으로 통일합니다.
    # 예: '18시 하원' -> '18:00', '19시 하원' -> '19:00'.
    def display_boarding_time(row):
        current=str(row.get('탑승시간','')).strip()
        label=str(row.get('운행구분',''))
        match=re.search(r'(\d{1,2})\s*시', label)
        if match and '하원' in label:
            return f'{int(match.group(1)):02d}:00'
        return current
    view['탑승시간']=view.apply(display_boarding_time,axis=1)
    view['_시간정렬']=view['탑승시간'].map(minutes)
    view['_순서정렬']=pd.to_numeric(view['순서'],errors='coerce').fillna(9999)
    view=view.sort_values(['요일','차량','운행구분','_시간정렬','_순서정렬']).drop(columns=['_시간정렬','_순서정렬'])
    # 운행시간은 운행구분과 중복되므로 전체 운행표 화면에서만 숨깁니다.
    view=view.drop(columns=['운행시간'],errors='ignore')
    # 정적 표로 표시해 영문으로 제공되는 열 머리글 점세개 메뉴 자체를 제거합니다.
    st.table(view)
    st.caption('하원 탑승시간은 운행구분의 시각에 맞춰 정시각(:00)으로 표시합니다.')
    st.markdown('#### 차량별 운행 현황')
    summary=live.groupby(['요일','차량','운행구분'],dropna=False).agg(등록건수=('이름','size'),정원=('정원','first')).reset_index()
    summary['정원']=pd.to_numeric(summary['정원'],errors='coerce').fillna(9).astype(int)
    summary['잔여좌석(단순계산)']=(summary['정원']-summary['등록건수']).clip(lower=0)
    st.table(summary)

with tabs[2]:
    st.subheader('학생 운행 정보 등록')
    with st.form('add_student',clear_on_submit=True):
        a,b,c=st.columns(3)
        nd=a.selectbox('요일',DAYS); nv=b.selectbox('차량',VEHICLES); nt=c.text_input('운행 구분',placeholder='예: 16시 등원')
        d,e,f=st.columns(3)
        tm=d.text_input('탑승시간',placeholder='예: 15:30'); place=e.text_input('탑승 장소'); name=f.text_input('학생 이름')
        g,h,i=st.columns(3)
        phone=g.text_input('연락처'); note=h.text_input('메모'); cap=i.number_input('차량 정원',min_value=1,max_value=30,value=9)
        ok=st.form_submit_button('학생 등록',type='primary')
        if ok:
            if not name.strip() or not place.strip() or not nt.strip(): st.error('학생 이름, 탑승 장소, 운행 구분을 입력해 주세요.')
            else:
                row={c:'' for c in COLS}; row.update({'요일':nd,'차량':nv,'운행구분':nt.strip(),'운행시간':nt.strip(),'순서':'999','탑승시간':tm.strip(),'장소':place.strip(),'이름':name.strip(),'연락처':phone.strip(),'메모':note.strip(),'상태':'사용','정원':str(cap)})
                st.session_state.df=normalize_frame(pd.concat([df,pd.DataFrame([row])],ignore_index=True)); save_data(st.session_state.df)
                st.success('학생을 등록했습니다.'); st.rerun()
    st.divider(); st.subheader('명단 일괄 수정')
    st.info('표에서 직접 수정한 후 저장하세요. 삭제할 학생은 상태를 “삭제”로 바꾸면 시간표와 추천 계산에서 제외됩니다.')
    edited=st.data_editor(df,num_rows='dynamic',use_container_width=True,key='roster_editor',column_config={'요일':st.column_config.SelectboxColumn(options=DAYS),'차량':st.column_config.SelectboxColumn(options=VEHICLES),'상태':st.column_config.SelectboxColumn(options=['사용','임시','삭제'])})
    if st.button('수정 내용 저장',type='primary'):
        st.session_state.df=normalize_frame(edited); save_data(st.session_state.df)
        st.session_state.recommendations=[]; st.success('수정 내용을 저장했습니다.'); st.rerun()

with tabs[0]:
    st.subheader('신입생 자동 편성')
    st.markdown("<div class='ena-quick'><b style='color:#17256b;font-size:17px'>신입생 정보만 입력하고 자동 편성하세요</b><br><span style='color:#667085'>기존 운행자료의 시간대와 차량별 정원, 탑승 장소를 비교해 배정 후보를 찾아드립니다.</span></div>",unsafe_allow_html=True)
    st.warning('자동 편성은 기존 운행 시간표·장소 유사도·차량 정원을 기준으로 후보를 계산합니다. 실제 도로 경로와 교통상황까지 검증하는 기능은 아니므로 최종 확정 전 담당자가 확인해야 합니다.')
    st.caption('입력한 학생 정보는 추천 실행만으로 저장되지 않습니다. 추천 결과를 확인한 뒤 임시등록을 선택해야 명단에 반영됩니다.')
    a,b,c=st.columns([1,1.2,1.8])
    rname=a.text_input('신입생 이름',key='rec_name',placeholder='학생 이름')
    rd=b.selectbox('운행 요일',DAYS,key='rec_day')
    rp=c.selectbox('희망 등원 시간대',['15시 등원','16시 등원','17시 등원','18시 등원','20시 등원','기타'],key='rec_trip')
    d,e=st.columns([1.8,1])
    rplace=d.text_input('탑승 장소 / 주소',key='rec_place',placeholder='예: 춘천중학교 후문 또는 상세 주소')
    rphone=e.text_input('보호자 연락처',key='rec_phone',placeholder='010-0000-0000')
    if st.button('🚌 신입생 차량 자동 편성하기',type='primary',use_container_width=True):
        if not rname.strip() or not rplace.strip(): st.error('신입생 이름과 탑승 장소를 입력해 주세요.')
        else:
            pool=live[(live['요일']==rd)&(live['운행구분'].str.contains('등원',na=False))].copy()
            # 2호차 야간 월/수는 등원 운행이 없으므로 야간 시간대 추천 후보로 만들지 않는다.
            if rd=='월/수':
                pool=pool[~((pool['차량']=='2호차') & (pool['운행구분'].str.contains(r'20시|21시|22시|23시',regex=True,na=False)))]
            if rp!='기타': pool=pool[pool['운행구분'].str.contains(rp.split('시')[0]+'시',na=False)]
            candidates=[]
            for (veh,tr),g in pool.groupby(['차량','운행구분']):
                caps=pd.to_numeric(g['정원'],errors='coerce').dropna(); capacity=int(caps.mode().iloc[0]) if len(caps) else 9
                # Existing records can be duplicate student records at same stop; capacity is a conservative record count.
                used=len(g); seats=capacity-used
                sims=g['장소'].map(lambda x:location_score(rplace,x))
                ix=sims.idxmax(); near=g.loc[ix]; sim=float(sims.loc[ix])
                # Rank free capacity first, then similarity, then remaining seats.
                candidates.append({'차량':veh,'운행구분':tr,'정원':capacity,'현재등록건수':used,'잔여좌석':seats,'장소유사도':sim,'가까운기존장소':near['장소'],'기존탑승시간':near['탑승시간'],'기존순서':near['순서']})
            candidates.sort(key=lambda z:(z['잔여좌석']>0,z['장소유사도'],z['잔여좌석']),reverse=True)
            st.session_state.recommendations=candidates
            st.session_state.temp_preview={'요일':rd,'이름':rname.strip(),'장소':rplace.strip(),'연락처':rphone.strip(),'운행구분':rp}
    candidates=st.session_state.recommendations
    if candidates:
        st.markdown('#### 추천 후보 비교')
        if st.session_state.temp_preview: st.caption(f"미리보기: {st.session_state.temp_preview['요일']} · {st.session_state.temp_preview['이름']} · {st.session_state.temp_preview['장소']} (저장되지 않음)")
        show=pd.DataFrame([{k:v for k,v in x.items()} for x in candidates])
        show['장소유사도']=show['장소유사도'].map(lambda x:f'{x:.0%}')
        st.dataframe(show,use_container_width=True,hide_index=True)
        st.info('추천 결과를 확인한 뒤 적합한 차량을 선택해 임시등록하세요. 기존 학생의 운행자료는 자동으로 덮어쓰지 않습니다.')
        free=[x for x in candidates if x['잔여좌석']>0]
        if free:
            st.markdown('#### 실제 학생 임시등록')
            labels=[f"{x['차량']} / {x['운행구분']} (잔여 {x['잔여좌석']}석 · 장소 유사도 {x['장소유사도']:.0%})" for x in free]
            pick=st.selectbox('임시등록할 추천 차량',labels,key='temp_vehicle_choice')
            actual_name=st.text_input('신입생 이름 확인',value=st.session_state.temp_preview['이름'] if st.session_state.temp_preview else '',key='temp_actual_name')
            actual_place=st.text_input('탑승 장소 확인',value=st.session_state.temp_preview['장소'] if st.session_state.temp_preview else '',key='temp_actual_place')
            confirm=st.checkbox('실제 학생 정보이며 임시등록을 진행하는 것에 동의합니다.',key='temp_confirm')
            if st.button('선택 차량에 임시등록',type='secondary'):
                if not actual_name.strip() or not actual_place.strip(): st.error('실제 학생 이름과 탑승 장소를 입력해 주세요.')
                elif not confirm: st.error('임시등록 확인란에 체크해 주세요.')
                else:
                    chosen=free[labels.index(pick)]
                    cur=normalize_frame(st.session_state.df)
                    mask=(cur['요일']==rd)&(cur['차량']==chosen['차량'])&(cur['운행구분']==chosen['운행구분'])&cur['상태'].isin(['사용','임시'])
                    group=cur[mask].copy()
                    sims=group['장소'].map(lambda z:location_score(actual_place,z))
                    near=group.loc[sims.idxmax()] if len(group) else None
                    try: insert_at=float(near['순서'])+0.5 if near is not None else 1.0
                    except Exception: insert_at=float(pd.to_numeric(group['순서'],errors='coerce').max() or 0)+1
                    new={k:'' for k in COLS}
                    new.update({'요일':rd,'차량':chosen['차량'],'운행구분':chosen['운행구분'],'운행시간':chosen['운행구분'],'순서':str(insert_at),'탑승시간':chosen['기존탑승시간'],'장소':actual_place.strip(),'이름':actual_name.strip(),'연락처':st.session_state.temp_preview.get('연락처','') if st.session_state.temp_preview else '','메모':'자동 추천 임시등록 - 실제 운행 전 확인 필요','상태':'임시','정원':str(chosen['정원'])})
                    cur=pd.concat([cur,pd.DataFrame([new])],ignore_index=True)
                    st.session_state.df=normalize_frame(cur); save_data(st.session_state.df)
                    st.session_state.recommendations=[]; st.session_state.temp_preview=None
                    st.success(f"{chosen['차량']}에 임시등록했습니다. 탑승시간은 기존 정류장 참고값({chosen['기존탑승시간']})이므로 반드시 확인하세요.")
                    st.rerun()
        if st.button('추천 결과 지우기'):
            st.session_state.recommendations=[]; st.session_state.temp_preview=None; st.rerun()
    else:
        st.caption('신입생 정보를 입력하고 위의 자동 편성 버튼을 누르면 추천 결과가 표시됩니다.')

with tabs[3]:
    st.subheader('명단 및 운행표 내보내기')
    st.write('현재 저장된 학생 명단과 운행 정보를 엑셀 또는 워드 형식으로 내려받습니다.')
    st.metric('내보낼 활성 운행 건수',len(live))
    st.download_button('📥 엑셀 운행표 다운로드',xlsx_bytes(df),'ENACLASS_차량배정_운행표.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',type='primary')
    st.download_button('📝 워드 운행명단 다운로드',docx_bytes(df),'이나클라쓰_차량운행명단.docx','application/vnd.openxmlformats-officedocument.wordprocessingml.document')

with tabs[4]:
    st.subheader('사용 안내')
    st.markdown('''
**1. 실행**  
압축을 푼 폴더에서 `start.bat`을 더블클릭합니다. 브라우저에 프로그램이 열립니다.

**2. 기존 자료**  
기본으로 제공된 기존 운행표 119건이 자동으로 표시됩니다. 별도 업로드 없이 바로 조회할 수 있습니다.

**3. 학생 수정·삭제**  
학생 등록·수정 탭에서 표를 수정하고 저장합니다. 삭제는 행을 지우기보다 상태를 `삭제`로 바꾸는 방식을 권장합니다.

**4. 신입생 자동 편성**  
신입생 이름, 요일, 희망 등원 시간대, 탑승 장소를 입력하고 자동 편성 버튼을 누릅니다. 추천 후보 중 차량을 선택해 임시등록할 수 있습니다.

**5. 엑셀 저장**  
엑셀 내보내기 탭에서 전체 및 차량별 운행표를 내려받습니다.

**중요한 제한사항**  
현재 추천은 장소명 문자열 유사도와 기존 정원 정보를 활용합니다. 지도 경로, 도로 주행시간, 실시간 교통, 실제 차량 이동 가능 여부는 계산하지 않습니다. 또한 기본 119건은 기존 PDF를 확인해 만든 1차 전사 자료이므로 원본 운행표와 대조해 누락·오기를 최종 확인해야 합니다.
''')

st.caption('ENACLASS · 현재 배포판은 실행한 PC의 폴더에 자료를 저장하는 로컬형 버전입니다. 여러 컴퓨터 동시 사용 및 계정별 로그인은 온라인 서버 구축 단계에서 적용해야 합니다.')
