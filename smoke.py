from pathlib import Path
import sys,os,zipfile,sqlite3,json,io
from unittest.mock import patch
home=Path.home()
assert (home/"case-test-profile").exists()
sys.path.insert(0,str(Path.cwd()))
for p in ["../CaseAgent","../CourtAgenda","../ControlCenter"]:sys.path.append(str(Path(p).resolve()))
if sys.platform=="win32":sys.path.append(os.environ["CASE_TEST_SDK"])
import app,agenda_gui,agent_core,gui,attack_flow,case_tools,postal_fill,fitz
from lcm import config,APP_VERSION
from lcm.ui.case_register import Register
from lcm.mac_calendar import calendar_bytes
from lcm.import_sources import import_sources
from lcm.pdf_a4.core import ocr_missing_pages
from lcm import macos_ocr
from lcm.local_document_analysis import local_ocr
from lcm.postal import count_pages
from lcm import core_api
assert APP_VERSION=="7.0.4"
from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from lcm.docgen import create_docx
from lcm.assistant_operations import _write_docx
sample = 'До <span style="background-color:#FFFF00">правка</span> и <mark>ещё</mark>.'
first = create_docx(home, "TestWord", sample)
second = home / "AssistantWord.docx"
_write_docx(second, sample)
for filename in (first, second):
    paragraph = Document(filename).paragraphs[0]
    assert paragraph.text == 'До правка и ещё.'
    assert [r.text for r in paragraph.runs if r.font.highlight_color == WD_COLOR_INDEX.YELLOW] == ['правка', 'ещё']
print("DOCX native yellow highlighting OK", flush=True)
class Vault:
    storage={}
    def set_password(self,service,user,value):self.storage[(service,user)]=value
    def get_password(self,service,user):return self.storage.get((service,user))
    def delete_password(self,service,user):self.storage.pop((service,user),None)
config.keyring=Vault()
cfg=config.load_config()
assert {k for k in cfg if k.endswith("_api_key")}=={"openai_api_key","deepseek_api_key","proxyapi_api_key"}
old=bool(cfg["openai_api_key"])
assert not cfg["deepseek_api_key"] and not cfg["proxyapi_api_key"]
if old:assert cfg["openai_api_key"]=="test-only-mac-value"
cfg.update(auto_check_updates=False,sync_enabled=False)
config.save_config(cfg)
assert config.load_config()["openai_api_key"]==cfg["openai_api_key"]
assert "test-only-mac-value" not in config.CONFIG_FILE.read_text(encoding="utf-8")
from lcm import logic_reviewer,proxyapi_client,deepseek_analysis
assert all(m.get("provider","deepseek") in ["deepseek","proxyapi"] for m in deepseek_analysis.MODELS.values())
assert set(config.PROVIDERS)=={"deepseek","proxyapi","openai"}
trial={**cfg,**{name:"example-"+name for name in config.KEYS}}
model=trial["ultra_proxyapi_model"]
trial["proxyapi_verified_profiles"]=[proxyapi_client.verified_profile(model,trial["proxyapi_api_key"])]
config.save_config(trial)
assert all(config.load_config()[k]==trial[k] for k in config.KEYS)
assert "example-" not in config.CONFIG_FILE.read_text(encoding="utf-8")
with patch.object(proxyapi_client,"verify_connection"):
    assert logic_reviewer.prepare()["api_key"]==trial["proxyapi_api_key"]
config.save_config(cfg)
app.load_config=lambda:cfg
qt=app.QApplication([])
w=app.Main()
assert w.support_monitor.action.text().startswith('Обратная связь')
from lcm.support_pairing import prepare
from lcm.ui.support import Center
support=w.support_monitor
support.clock.stop()
support.store.vault=Vault()
support.store.system='macOS'
prepare(support.store)

window=Center(support)
assert not window.opt.isChecked() and window.tabs.isEnabled()
assert not support.store.rows('select * from messages')
window.close()
print('Case feedback UI initialized without credentials or network',flush=True)
w.show()
qt.processEvents()
print("main ok",w.tabs.count(),flush=True)
from lcm.ui.postal_draft import PostalDraftDialog
from lcm.postal_draft import allowed,physical_connection
assert not physical_connection([]) and not allowed("https://example.org","paper")
assert w.breadypostal.text()=="Почта • черновик"
settings=app.SettingsDialog(w.cfg,w)
assert set(k for k in settings.value() if k.endswith('_api_key'))==set(config.KEYS)
case=next(w.base.iterdir()) if old else app.CaseService.create(w.base,"Учебное")
w.open_case(case)
qt.processEvents()
print("case ok",flush=True)
assert w.svc and w.case_dir==case
if old:
    with w.svc.db.con() as con:
        assert con.execute("SELECT COUNT(*) FROM documents").fetchone()[0]==1
        assert con.execute("select count(*) from pages where text like '%Материалы тестового дела%'").fetchone()[0]
    assert (case/".lcm/migration_backups/case_before_7_0.sqlite3").is_file()
archive=home/"archive.zip"
with zipfile.ZipFile(archive,"w") as z:z.writestr("folder/demo.txt","Учебный текстовый документ для проверки архива")
report=import_sources(w.svc,[archive])
print(report.summary(),flush=True)
assert report.added==1 and not report.failed
data=calendar_bytes([("123","2027-01-21","09:05","Заседание, суд"),("4","2027-01-22","","Проверка")])
assert b"DTSTART:20270121T090500" in data and b"DTSTART;VALUE=DATE:20270122" in data
r=Register(w)
a=agenda_gui.AgendaWindow()
assert len(a.cases)>0
print("register/agenda",len(a.cases),len(case_tools._agenda_entries()),flush=True)
assert agent_core.LCM_CODE==Path.cwd()
g=gui.Window()
print("assistant ready",flush=True)
with fitz.open() as pdf:
    page=pdf.new_page()
    page.insert_text((40,90),"CASE DOCUMENT SAMPLE",fontsize=30)
    pix=page.get_pixmap(matrix=fitz.Matrix(2,2))
    png=pix.tobytes("png")
with fitz.open() as pdf:
    page=pdf.new_page()
    page.insert_image(page.rect,stream=png)
    pdf.save(home/"test.pdf")
assert count_pages(home/"test.pdf")==1
if sys.platform=="darwin":
    print("Vision",macos_ocr.status(),flush=True)
    assert "DOCUMENT" in macos_ocr.recognize_png(png).upper()
else:macos_ocr.recognize_with_confidence=lambda x:("CASE DOCUMENT SAMPLE",.91)
assert "DOCUMENT" in local_ocr(home/"test.pdf").text.upper()
import threading
p=ocr_missing_pages(home/"test.pdf",home,threading.Event(),print)
with fitz.open(p) as pdf:assert "DOCUMENT" in pdf[0].get_text().upper()
if sys.platform!="darwin":
    from types import SimpleNamespace
    from contextlib import nullcontext
    sys.modules["objc"]=SimpleNamespace(autorelease_pool=nullcontext)
def check_index():
    item=w.svc.import_file(home/"test.pdf",index=False)
    target=w.svc.queue_ocr(item["id"])
    assert "DOCUMENT" in target.with_suffix(".txt").read_text(encoding="utf-8").upper()
    with w.svc.db.con() as con:
        assert con.execute("select count(*) from pages where text like '%DOCUMENT%'").fetchone()[0]
check_index()
print("ocr/pdf ok",flush=True)
a.close()
r.close()
w.close()
qt.processEvents()
print("PASS",flush=True)
os._exit(0)
