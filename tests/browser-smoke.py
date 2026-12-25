"""Browser smoke test: only synthetic fixtures, no external AI, no dependencies."""
import csv, datetime, json, os, shutil, socket, subprocess, tempfile, threading, time, urllib.error, urllib.request, zipfile
from functools import partial
from http.server import ThreadingHTTPServer, SimpleHTTPRequestHandler
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parents[1]
PREFIX = "/excel-mask-app/"
CANARIES = ["TEST_SECRET_ORG", "TEST_SECRET_ITEM", "TEST_SECRET_NOTE", "TEST_SECRET_HIDDEN", "TEST_SECRET_FILENAME", "TEST_SECRET_WRITER_ORG", "TEST_SECRET_WRITER_ITEM", "架空髙橋㈱", "試作①ﾊﾟｰﾂ", "FLEX_SECRET", "FLEX_PRIVATE"]
requests = []
class Handler(SimpleHTTPRequestHandler):
    def do_GET(self):
        requests.append(("GET", self.path))
        if not self.path.startswith(PREFIX):
            self.send_error(404); return
        self.path = "/" + self.path[len(PREFIX):]
        super().do_GET()
    def do_HEAD(self):
        requests.append(("HEAD", self.path))
        if not self.path.startswith(PREFIX):
            self.send_error(404); return
        self.path = "/" + self.path[len(PREFIX):]
        super().do_HEAD()
    def do_POST(self):
        requests.append(("POST", self.path)); self.send_error(405)
    def log_message(self, *args): pass

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P = "http://schemas.openxmlformats.org/package/2006/relationships"
C = "http://schemas.openxmlformats.org/package/2006/content-types"
def fixture(path, hidden=False, missing_formula=False):
    def inline(ref, text):
        return f'<c r="{ref}" t="inlineStr"><is><t>{escape(text)}</t></is></c>'
    def number(ref, text):
        return f'<c r="{ref}"><v>{text}</v></c>'
    headers = ["日付","取引先","品目","数量","単価","金額","備考","口座番号"]
    first = "".join(inline(chr(65+i)+"1",v) for i,v in enumerate(headers))
    serial = (datetime.date(2026,11,1)-datetime.date(1899,12,30)).days
    second = number("A2",serial) + '<c r="B2" t="s"><v>0</v></c>' + inline("C2","TEST_SECRET_ITEM") + number("D2",2) + number("E2",1250) + ('<c r="F2"><f>D2*E2</f></c>' if missing_formula else '<c r="F2"><f>D2*E2</f><v>2500</v></c>') + inline("G2","TEST_SECRET_NOTE") + inline("H2","00001234")
    hidden_row = ' hidden="1"' if hidden else ''
    parts = {
        "[Content_Types].xml": f'<Types xmlns="{C}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>',
        "_rels/.rels": f'<Relationships xmlns="{P}"><Relationship Id="rId1" Type="{R}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": f'<workbook xmlns="{NS}" xmlns:r="{R}"><sheets><sheet name="架空明細" sheetId="1" r:id="rId1"/><sheet name="TEST_SECRET_HIDDEN" sheetId="2" state="hidden" r:id="rId2"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{P}"><Relationship Id="rId1" Type="{R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{R}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="{R}/sharedStrings" Target="sharedStrings.xml"/></Relationships>',
        "xl/sharedStrings.xml": f'<sst xmlns="{NS}"><si><r><t>TEST_SECRET_</t></r><r><t>ORG</t></r></si></sst>',
        "xl/worksheets/sheet1.xml": f'<worksheet xmlns="{NS}"><sheetData><row r="1">{first}</row><row r="2"{hidden_row}>{second}</row></sheetData></worksheet>',
        "xl/worksheets/sheet2.xml": f'<worksheet xmlns="{NS}"><sheetData><row r="1">{inline("A1","TEST_SECRET_HIDDEN")}</row></sheetData></worksheet>'
    }
    with zipfile.ZipFile(path,"w",compression=zipfile.ZIP_DEFLATED) as z:
        for name, content in parts.items(): z.writestr(name,content.encode("utf-8"))

def wait(fn, label, timeout=20):
    limit=time.monotonic()+timeout
    while time.monotonic()<limit:
        try:
            v=fn()
            if v: return v
        except (RuntimeError,urllib.error.URLError): pass
        time.sleep(.15)
    raise AssertionError("Timeout: "+label)

def run():
    server = ThreadingHTTPServer(("127.0.0.1",0),partial(Handler,directory=str(ROOT)))
    threading.Thread(target=server.serve_forever,daemon=True).start()
    origin=f"http://127.0.0.1:{server.server_address[1]}"
    published=os.environ.get("PUBLISHED_TEST")=="1"
    if published: origin="https://longchanp7-hub.github.io"
    with socket.socket() as s:
        s.bind(("127.0.0.1",0)); port=s.getsockname()[1]
    base=f"http://127.0.0.1:{port}"
    driver_path=shutil.which("chromedriver")
    browser_path=shutil.which("google-chrome") or shutil.which("chromium")
    assert driver_path and browser_path,"Chrome and ChromeDriver are required"
    proc=subprocess.Popen([driver_path,f"--port={port}","--allowed-ips=127.0.0.1"],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
    session=None; passed=0
    def http(method,path,data=None):
        body=None if data is None else json.dumps(data).encode()
        req=urllib.request.Request(base+path,data=body,headers={"Content-Type":"application/json"},method=method)
        try:
            with urllib.request.urlopen(req,timeout=30) as resp: return json.load(resp)["value"]
        except urllib.error.HTTPError as e:
            result=json.load(e).get("value",{})
            raise RuntimeError(result.get("error","webdriver error")) from None
    def wd(method,path="",data=None): return http(method,"/session/"+session+path,data)
    def js(script,*args): return wd("POST","/execute/sync",{"script":script,"args":list(args)})
    def cdp(cmd,params): return wd("POST","/goog/cdp/execute",{"cmd":cmd,"params":params})
    def find(selector): return wd("POST","/element",{"using":"css selector","value":selector})["element-6066-11e4-a52e-4f735466cecf"]
    def click(selector): wd("POST","/element/"+find(selector)+"/click",{})
    def accept():
        wd("POST","/alert/accept",{})
    def confirm_click(selector):
        try: click(selector)
        except RuntimeError as e:
            if str(e)!="unexpected alert open": raise
        wait(lambda: wd("GET","/alert/text"),"confirm dialog"); accept()
    def check(value,label):
        nonlocal passed
        if not value: raise AssertionError(label)
        passed+=1;print("PASS",label,flush=True)
    def navigate(url):
        wd("POST","/url",{"url":url})
        wait(lambda: js("return !!document.querySelector('#sample')"),"app launch")
    def upload(path):
        wd("POST","/element/"+find("#pick")+"/value",{"text":str(path),"value":list(str(path))})
    def preview(): return js("return document.querySelector('#preview')?.value || ''")
    def screenshot(name):
        if os.environ.get("REVIEW_SCREENSHOTS") == "1":
            encoded=cdp("Page.captureScreenshot",{"format":"png","captureBeyondViewport":False})["data"]
            print("REVIEW_SCREENSHOT",name,encoded,flush=True)
    def paste_text(value):
        result=cdp("Runtime.evaluate",{"expression":"navigator.clipboard.writeText("+json.dumps(value)+")","awaitPromise":True,"returnByValue":True})
        assert "exceptionDetails" not in result,"write synthetic clipboard"
        js("document.querySelector('#answer').focus()")
        wd("POST","/actions",{"actions":[{"type":"key","id":"keyboard","actions":[
            {"type":"keyDown","value":"\ue009"},{"type":"keyDown","value":"v"},
            {"type":"keyUp","value":"v"},{"type":"keyUp","value":"\ue009"}]}]})
    def gate(): return js("return document.querySelector('#approve')?.disabled === true")
    def end():
        confirm_click("#end");wait(lambda: js("return !!document.querySelector('#sample')"),"reset")
    def no_leaks(text):
        return not any(x in text for x in CANARIES+["00001234"])
    def drag_drop_checks():
        def drag(names, target="#file-drop", kind="drop"):
            return js("""
                const transfer=new DataTransfer();
                for (const name of arguments[0]) transfer.items.add(new File(
                  ["日付,取引先,品名,数量,金額"+String.fromCharCode(10)+"2026-12-03,TEST_SECRET_ORG,TEST_SECRET_ITEM,2,1250"],
                  name,{type:"text/csv"}));
                document.querySelector(arguments[1]).dispatchEvent(
                  new DragEvent(arguments[2],{dataTransfer:transfer,bubbles:true,cancelable:true}));
                return document.querySelector("#file-drop").hasAttribute("data-file-drag");
            """, names, target, kind)
        check(drag(["synthetic.csv"],kind="dragover"),"incoming file highlights the drop target")
        check(not drag(["synthetic.csv"],target="#main",kind="dragover"),"outside area clears highlight")
        drag(["one.csv","two.csv"])
        check(js("return document.body.innerText.includes('ファイルは1つずつ追加してください')"),"multiple dropped files are rejected")
        drag(["synthetic.txt"])
        check(js("return document.body.innerText.includes('xlsxまたはCSVファイルを選んでください')"),"dropped wrong extension uses normal validation")
        drag(["synthetic.csv"])
        x=wait(preview,"dropped CSV preview")
        check(no_leaks(x) and "1250" in x,"drop uses the same masked preview")
        drag(["replacement.csv"],target="#main")
        check(preview()==x,"dropping during review preserves current work")
        end()
    def encoding_checks():
        org="架空髙橋㈱"; item="試作①ﾊﾟｰﾂ"
        source=f"日付,取引先,品目,数量,金額\r\n2026-12-02,{org},{item},2,2500\r\n"
        variants=[
            ("utf8",source.encode("utf-8"),"UTF-8"),
            ("utf8bom",source.encode("utf-8-sig"),"UTF-8（BOM付き）"),
            ("cp932",source.encode("cp932"),"Shift-JIS（CP932）"),
            ("utf16le",b"\xff\xfe"+source.encode("utf-16-le"),"UTF-16 LE"),
            ("utf16be",b"\xfe\xff"+source.encode("utf-16-be"),"UTF-16 BE"),
            ("utf16le_no_bom",source.encode("utf-16-le"),"UTF-16 LE（BOMなし）"),
            ("utf16be_no_bom",source.encode("utf-16-be"),"UTF-16 BE（BOMなし）"),
        ]
        with tempfile.TemporaryDirectory() as tmp:
            for label,raw,codec in variants:
                path=Path(tmp)/f"synthetic-{label}.csv";path.write_bytes(raw)
                upload(path)
                wait(preview,label+" actual file import")
                x=preview()
                check("文字コード："+codec in js("return document.body.innerText"),label+" detected")
                data=json.loads(x.split("\n")[-1])
                check(org not in x and item not in x and data["rows"][0][3:]==["2","2500"],label+" masking and values")
                click("#approve-check");click("#approve")
                wait(lambda:js("return !!document.querySelector('#answer') || !!document.querySelector('#manual-copy')"),label+" copy")
                if js("return !!document.querySelector('#manual-copy')"):
                    check(js("return document.querySelector('#manual-copy').value")==x,label+" manual copy text")
                    click("#manual-done")
                else:
                    copied=cdp("Runtime.evaluate",{"expression":"navigator.clipboard.readText()","awaitPromise":True,"returnByValue":True})["result"].get("value")
                    check(copied==x,label+" clipboard matches")
                token=data["rows"][0][1]+" / "+data["rows"][0][2]
                js("const e=document.querySelector('#answer');e.value=arguments[0];e.dispatchEvent(new Event('input',{bubbles:true}));",token)
                click("#restore")
                check(js("return document.querySelector('#result').value")==org+" / "+item,label+" exact Japanese restoration")
                end()
            path=Path(tmp)/"synthetic-invalid.csv";path.write_bytes(b"\xef\xbb\xbf\x82");upload(path)
            wait(lambda:js("return document.body.innerText.includes('文字コードを判別できません')"),"invalid BOM rejection")
            check(js("return !document.querySelector('#approve')"),"malformed BOM cannot be copied")
    def dialect_checks():
        org='架空"商事'; item='12"パイプ'
        header="日付,取引先,品目,数量,金額"
        with tempfile.TemporaryDirectory() as tmp:
            cases=[
                ("tab",("\t".join(header.split(","))+"\r\n2026-12-02\t架空商事\t試作品\t2\t2500\r\n").encode("utf-16-le"),"タブ",False,"架空商事","試作品"),
                ("semicolon",("sep=;\r\n"+header.replace(",",";")+"\r\n2026-12-02;架空商事;試作品;2;2500\r\n").encode("cp932"),"セミコロン",False,"架空商事","試作品"),
                ("literal",(header+"\n2026-12-02,"+org+","+item+",2,2500").encode("cp932"),"カンマ",True,org,item),
                ("padding",(header+'\n2026-12-02, "架空,商事" , "試作,品" ,2,2500').encode("utf-8"),"カンマ",True,"架空,商事","試作,品"),
                ("inner",(header+'\n2026-12-02,"架空"商事","12"パイプ",2,2500').encode("utf-8"),"カンマ",True,org,item),
            ]
            for label,raw,delimiter,repaired,original_org,original_item in cases:
                path=Path(tmp)/f"synthetic-dialect-{label}.csv";path.write_bytes(raw);upload(path)
                wait(lambda:js("return !!document.querySelector('#approve')"),label+" actual file import")
                check("区切り："+delimiter in js("return document.body.innerText"),label+" separator shown")
                if repaired:
                    check(gate() and "補正した行：1件" in js("return document.body.innerText"),label+" review guard")
                    for col in [0,3,4]: confirm_click(f"[data-col='{col}'][data-decision='keep']")
                x=wait(preview,label+" preview")
                data=json.loads(x.split("\n")[-1])["rows"][0]
                check(original_org not in x and original_item not in x and data[3:]==["2","2500"],label+" safe output")
                click("#approve-check");click("#approve")
                wait(lambda:js("return !!document.querySelector('#answer') || !!document.querySelector('#manual-copy')"),label+" copy")
                if js("return !!document.querySelector('#manual-copy')"):
                    check(js("return document.querySelector('#manual-copy').value")==x,label+" manual copy")
                    click("#manual-done")
                else:
                    copied=cdp("Runtime.evaluate",{"expression":"navigator.clipboard.readText()","awaitPromise":True,"returnByValue":True})["result"].get("value")
                    check(copied==x,label+" clipboard matches")
                js("const e=document.querySelector('#answer');e.value=arguments[0];e.dispatchEvent(new Event('input',{bubbles:true}));",data[1]+" / "+data[2])
                click("#restore")
                check(js("return document.querySelector('#result').value")==original_org+" / "+original_item,label+" exact restored names")
                end()
            for label,row,error in [
                ("unclosed",'2026-12-02,"TEST_SECRET_ORG,B,2,2500',"2行目・2列目"),
                ("mismatch","2026-12-02,TEST_SECRET_ORG,B,2,2500,extra","見出し5列に対し6列"),
                ("ambiguous", '2026-12-02,TEST_SECRET_ORG"x,"multi\nline",2,2500',"安全に判別できません"),
            ]:
                path=Path(tmp)/f"synthetic-rejected-{label}.csv";path.write_text(header+"\n"+row,encoding="utf-8");upload(path)
                wait(lambda:js("return document.body.innerText.includes(arguments[0])",error),label+" diagnostic")
                check(js("return !document.querySelector('#approve') && !document.body.innerText.includes('TEST_SECRET_ORG')"),label+" fail closed without raw values")
    def flexible_checks():
        def set_value(selector,value,event="input"):
            js("const e=document.querySelector(arguments[0]);e.value=arguments[1];e.dispatchEvent(new Event(arguments[2],{bubbles:true}));",selector,str(value),event)
        def configure(header,start,finish,roles,ragged=False):
            wait(lambda:js("return !!document.querySelector('#layout-next')"),"flexible range screen")
            check(not js("return !!document.querySelector('#approve')"),"no copy before range selection")
            set_value("#layout-header",header);set_value("#layout-start",start);set_value("#layout-end",finish)
            if ragged: click("#layout-ragged")
            click("#layout-next")
            wait(lambda:js("return !!document.querySelector('#mapping-apply')"),"column configuration")
            check(js("return document.querySelector('#mapping-apply').disabled"),"mapping confirmation required")
            for i,role in enumerate(roles): set_value(f"#role-{i}",role,"change")
            check(js("return document.querySelector('#mapping-apply').disabled"),"role changes invalidate confirmation")
            click("#mapping-confirm");click("#mapping-apply")
            wait(lambda:js("return !!document.querySelector('#approve')"),"flexible review screen")
        def complete(expected,token_index=0):
            text=wait(preview,"flexible safe preview")
            data=json.loads(text.split("\n")[-1])
            check(no_leaks(text) and "FLEX_SECRET" not in text and "FLEX_PRIVATE" not in text,"flexible output no raw private values")
            click("#approve-check");click("#approve")
            wait(lambda:js("return !!document.querySelector('#answer') || !!document.querySelector('#manual-copy')"),"flexible copy")
            if js("return !!document.querySelector('#manual-copy')"):
                check(js("return document.querySelector('#manual-copy').value")==text,"flexible manual copy matches")
                click("#manual-done")
            else:
                copied=cdp("Runtime.evaluate",{"expression":"navigator.clipboard.readText()","awaitPromise":True,"returnByValue":True})["result"].get("value")
                check(copied==text,"flexible clipboard matches")
            js("const e=document.querySelector('#answer');e.value=arguments[0];e.dispatchEvent(new Event('input',{bubbles:true}));",data["rows"][0][token_index])
            click("#restore")
            check(js("return document.querySelector('#result').value")==expected,"flexible exact restore")
            end()
            return data
        with tempfile.TemporaryDirectory() as tmp:
            tmp=Path(tmp)
            path=tmp/"synthetic-unknown-utf16.csv"
            path.write_bytes(b"\xff\xfe"+("仕入管理,品番,仕入額,連絡情報\r\nFLEX_SECRET_ORG,FLEX_SECRET_ITEM,2400,09012345678\r\nFLEX_SECRET_ORG,FLEX_SECRET_ITEM2,1500,09012345678\r\n").encode("utf-16-le"))
            upload(path);wait(lambda:js("return !!document.querySelector('#layout-next')"),"unknown UTF16 header import")
            check("文字コード：UTF-16 LE" in js("return document.body.innerText"),"unknown UTF16 recognized")
            check(js("return document.documentElement.scrollWidth <= innerWidth+1"),"range viewport")
            set_value("#layout-header",1);set_value("#layout-end",3);click("#layout-next")
            wait(lambda:js("return !!document.querySelector('#mapping-apply')"),"unknown columns")
            check(js("return [...document.querySelectorAll('[id^=role-]')].every(s=>s.value==='mask')"),"all unknown columns default masked")
            check(js("return document.documentElement.scrollWidth <= innerWidth+1"),"mapping viewport")
            set_value("#role-0","org","change");set_value("#role-1","item","change");set_value("#role-2","amount","change");set_value("#role-3","omit","change")
            click("#mapping-confirm")
            set_value("#role-1","item","change")
            check(js("return document.querySelector('#mapping-apply').disabled && !document.querySelector('#mapping-confirm').checked"),"mapping approval invalidated on edit")
            click("#mapping-confirm");click("#mapping-apply")
            data=complete("FLEX_SECRET_ORG")
            check(data["rowCount"]==2 and data["rows"][0][2]=="2400" and data["rows"][1][2]=="1500" and "仕入管理" not in data["columns"],"unknown header amounts and safe column labels")
            path=tmp/"synthetic-title-tab.csv"
            path.write_bytes(b"\xff\xfe"+("FLEX_PRIVATE_TITLE\r\n\r\n取引先\t商品コード\t仕入額\t電話番号\r\nFLEX_SECRET_ORG\tFLEX_SECRET_ITEM\t1200\t09012345678\r\nFLEX_SECRET_ORG\tFLEX_SECRET_ITEM2\t2500\t09012345678\r\n").encode("utf-16-le"))
            upload(path);wait(lambda:js("return !!document.querySelector('#layout-next')"),"title and blank tab records")
            check(js("return document.querySelector('#layout-header').value")== "3","recognized header below title suggested")
            configure(3,4,5,["org","item","amount","omit"])
            data=complete("FLEX_SECRET_ORG")
            check(data["rowCount"]==2 and data["rows"][0][2]=="1200","title excluded from selected range")
            path=tmp/"synthetic-headerless.csv"
            path.write_text("FLEX_SECRET_NOHEADER;800\nFLEX_SECRET_NOHEADER;900",encoding="utf-8")
            upload(path);configure(0,1,2,["mask","number"])
            data=complete("FLEX_SECRET_NOHEADER")
            check(data["rowCount"]==2 and data["rows"][0][1]=="800","headerless first record retained")
            path=tmp/"synthetic-ragged.csv"
            path.write_text("A,B,C\nFLEX_SECRET_ORG,1,2\nFLEX_SECRET_ORG,3",encoding="utf-8")
            upload(path);wait(lambda:js("return !!document.querySelector('#layout-next')"),"ragged preview")
            set_value("#layout-header",1);set_value("#layout-end",3);click("#layout-next")
            check("列数が揃っていません" in js("return document.body.innerText") and not js("return !!document.querySelector('#mapping-apply')"),"ragged blocked without explicit acknowledgement")
            configure(1,2,3,["mask","number","number"],True)
            check(gate(),"ragged numeric review remains required")
            confirm_click("[data-col='1'][data-decision='keep']")
            data=complete("FLEX_SECRET_ORG")
            check(data["rows"][1][1]=="3" and data["rows"][1][2]=="","ragged trailing blank not shifted")
            path=tmp/"synthetic-flexible.xlsx";fixture(path)
            with zipfile.ZipFile(path) as z: parts={name:z.read(name) for name in z.namelist()}
            def inline(ref,value):
                return f'<c r="{ref}" t="inlineStr"><is><t>{escape(value)}</t></is></c>'
            body='<row r="1">'+inline("A1","FLEX_PRIVATE_TITLE")+'</row><row r="3">'+inline("A3","店舗名称")+inline("B3","売上")+'</row><row r="4">'+inline("A4","FLEX_SECRET_ORG")+'<c r="B4"><v>1500</v></c></row>'
            parts["xl/worksheets/sheet1.xml"]=f'<worksheet xmlns="{NS}"><sheetData>{body}</sheetData></worksheet>'.encode("utf-8")
            with zipfile.ZipFile(path,"w",compression=zipfile.ZIP_DEFLATED) as z:
                for name,content in parts.items(): z.writestr(name,content)
            upload(path);configure(3,4,4,["org","amount"])
            data=complete("FLEX_SECRET_ORG")
            check(data["rowCount"]==1 and data["rows"][0][1]=="1500","Excel arbitrary header with blank row")
    def mobile_finance_checks():
        mobile=origin+PREFIX+"mobile/"
        expected=(ROOT/"mobile/index.html").read_text(encoding="utf-8").split("<title>",1)[1].split("</title>",1)[0].replace("Excelマスク ","",1)
        def mobile_version():
            try:
                req=urllib.request.Request(mobile+"?release-check=finance",headers={"Cache-Control":"no-cache"})
                with urllib.request.urlopen(req,timeout=10) as response:
                    return expected in response.read().decode("utf-8")
            except urllib.error.URLError: return False
        if published: wait(mobile_version,"matching published mobile release",timeout=150)
        wd("POST","/url",{"url":mobile+"?release-check=finance"})
        wait(lambda:js("return !!document.querySelector('#mask')"),"mobile entry point")
        check(js("return document.querySelector('header h1 small').textContent")==expected,"mobile visible version "+expected)
        for width in (390,674):
            cdp("Emulation.setDeviceMetricsOverride",{"width":width,"height":844,"deviceScaleFactor":2,"mobile":True})
            check(js("return document.documentElement.scrollWidth<=innerWidth+1"),"mobile finance layout "+str(width))
        cdp("Emulation.setDeviceMetricsOverride",{"width":390,"height":844,"deviceScaleFactor":2,"mobile":True})
        def pick_file(selector,path):
            wd("POST","/element/"+find(selector)+"/value",{"text":str(path),"value":list(str(path))})
        def read_rows(path):
            with path.open("r",encoding="utf-8-sig",newline="") as f: return list(csv.reader(f))
        with tempfile.TemporaryDirectory() as tmp:
            tmp=Path(tmp); cdp("Browser.setDownloadBehavior",{"behavior":"allow","downloadPath":str(tmp)})
            sample=tmp/"synthetic-mobile-finance.csv"
            source=[
                ["利用日","利用先","利用金額","カード番号（下4桁）","通貨","FLEX_PRIVATE_HEADER"],
                ["2026-12-25","FLEX_SECRET_ORG_A","100","1234","JPY","架空メモA"],
                ["2026-12-25","FLEX_SECRET_ORG_B","50","5678","USD","架空メモB"],
            ]
            with sample.open("w",encoding="utf-8-sig",newline="") as f: csv.writer(f).writerows(source)
            pick_file("#file",sample)
            wait(lambda:js("return !document.querySelector('#mask').disabled"),"mobile synthetic file import")
            click('[aria-label="利用先を伏せる"]')
            click('[aria-label="カード番号（下4桁）を伏せる"]')
            click("#mask")
            wait(lambda:js("return !document.querySelector('#save').disabled"),"mobile masking")
            check(js("return [...document.querySelectorAll('#result thead th')].some(x=>x.textContent==='カード番号（下4桁）')"),"mobile recognized card header displayed")
            click("#save")
            masked=tmp/"マスク結果.csv"
            wait(lambda:masked.exists(),"mobile masked CSV download")
            exported=read_rows(masked)
            check(exported[0][3]==source[0][3] and exported[0][5].startswith("MASK_") and exported[0][-1]=="__EXCEL_MASK_ROW_ID__","mobile export keeps safe headings only")
            check(all(secret not in masked.read_text(encoding="utf-8-sig") for secret in ["FLEX_PRIVATE_HEADER","FLEX_SECRET_ORG_A","FLEX_SECRET_ORG_B"]) and all(exported[i][3]!=source[i][3] for i in (1,2)),"mobile exported identifiers are masked")
            check([exported[1][2],exported[2][2]]==["100","50"],"mobile export preserves amounts")
            pick_file("#returnFile",masked)
            wait(lambda:js("return !document.querySelector('#restore').disabled"),"mobile reselect exact saved CSV")
            click("#restore")
            wait(lambda:js("return !document.querySelector('#saveRestored').disabled"),"mobile verified restoration")
            notice=js("return document.querySelector('#restoreIntegrityNotice').textContent")
            check("伏せた列の 4セル" in notice and "金額・数量の 2セル" in notice and "その他の元列の 6セル" in notice,"mobile exclusive integrity counts")
            click("#saveRestored")
            restored=tmp/"復元結果.csv"
            wait(lambda:restored.exists(),"mobile restored CSV download")
            check(read_rows(restored)==source,"mobile restored CSV equals original synthetic values")
            rank=tmp/"synthetic-mixed-ranking.csv"
            with rank.open("w",encoding="utf-8-sig",newline="") as f:
                csv.writer(f).writerows([["集計種別","対象","合計","順位","照合ID"],["曜日別","金","150","1",exported[1][-1]]])
            pick_file("#returnFile",rank)
            wait(lambda:js("return !document.querySelector('#restore').disabled"),"mobile synthetic mixed currency result import")
            click("#restore")
            check("通貨" in js("return document.querySelector('#notice').textContent") and js("return document.querySelector('#saveRestored').disabled"),"mobile mixed currency ranking cannot be saved")
    try:
        wait(lambda: http("GET","/status"),"ChromeDriver")
        result=http("POST","/session",{"capabilities":{"alwaysMatch":{"browserName":"chrome","unhandledPromptBehavior":"ignore","goog:chromeOptions":{"binary":browser_path,"args":["--headless=new","--no-sandbox","--disable-dev-shm-usage","--disable-background-networking","--disable-sync","--no-first-run","--window-size=1280,900"]},"goog:loggingPrefs":{"browser":"ALL","performance":"ALL"}}}})
        session=result["sessionId"]
        cdp("Browser.grantPermissions",{"origin":origin,"permissions":["clipboardReadWrite","clipboardSanitizedWrite"]})
        if published:
            version=json.loads((ROOT/"package.json").read_text(encoding="utf-8"))["version"]
            def published_version():
                req=urllib.request.Request(origin+PREFIX+"?release-check="+version,headers={"Cache-Control":"no-cache"})
                try:
                    with urllib.request.urlopen(req,timeout=10) as response:
                        if response.status==200 and ("試作版 "+version) in response.read().decode("utf-8"): return True
                except urllib.error.URLError: pass
                time.sleep(3)
                return False
            wait(published_version,"matching published version",timeout=150)
            navigate(origin+PREFIX+"?release-check="+version)
            check(version in js("return document.querySelector('.brand small').textContent"),"published version "+version)
            cdp("Emulation.setDeviceMetricsOverride",{"width":390,"height":844,"deviceScaleFactor":2,"mobile":True})
            check(js("return document.documentElement.scrollWidth <= innerWidth+1"),"published mobile viewport")
            encoding_checks()
            dialect_checks()
            flexible_checks()
            drag_drop_checks()
            upload(ROOT/"tests/fixtures/openpyxl-delivery.xlsx")
            wait(preview,"published XLSX regression")
            check(no_leaks(preview()) and '"2401.5"' in preview(),"published XLSX regression")
            end()
            mobile_finance_checks()
            check(not any("Uncaught" in e.get("message","") for e in wd("POST","/log",{"type":"browser"})),"published no uncaught JavaScript error")
            print(f"PASS {passed} published browser checks",flush=True)
            return
        navigate(origin+PREFIX)
        check(js("return document.documentElement.scrollWidth <= innerWidth+1"),"desktop viewport")
        screenshot("desktop-idle")
        parser=cdp("Runtime.evaluate",{"expression":"import('./tests/parser.test.mjs').then(m=>m.runParserTests())","awaitPromise":True,"returnByValue":True})
        assert "exceptionDetails" not in parser, json.dumps(parser.get("exceptionDetails"),ensure_ascii=False)
        parser_result=parser["result"]["value"]
        print("PASS",parser_result["passed"],"browser parser checks",flush=True)
        click("#sample")
        check(gate() and js("return document.querySelectorAll('button.review').length") == 2,"review blocks copy")
        click("[data-col='7'][data-decision='omit']")
        wait(preview,"approved preview")
        text=preview()
        check("架空みどり商事" not in text and "試作品A" not in text and "0000000000000000" not in text and "2500" in text,"sample masking")
        click("#approve-check");click("#approve")
        wait(lambda:js("return !!document.querySelector('#answer') || !!document.querySelector('#manual-copy')"),"clipboard result")
        if js("return !!document.querySelector('#manual-copy')"):
            check(js("return document.querySelector('#manual-copy').value")==text,"manual clipboard fallback")
            click("#manual-done")
        else:
            copied=cdp("Runtime.evaluate",{"expression":"navigator.clipboard.readText()","awaitPromise":True,"returnByValue":True})["result"].get("value")
            check(copied==text,"clipboard equals preview")
        token=json.loads(text.split("\n")[-1])["rows"][0][1]
        unknown=token.replace(token.split(":")[1],"B"*32)
        js("const e=document.querySelector('#answer');e.value=arguments[0];e.dispatchEvent(new Event('input',{bubbles:true}));",token+" "+unknown)
        click("#restore")
        check("架空みどり商事" in js("return document.querySelector('#result').value") and unknown in js("return document.querySelector('#result').value"),"known and unknown restoration")
        js("const e=document.querySelector('#answer');e.value='保持する下書き';e.dispatchEvent(new Event('input',{bubbles:true}));e.setSelectionRange(e.value.length,e.value.length)")
        paste_text("X"*250001)
        wait(lambda:js("return document.querySelector('#answer-error')?.textContent.includes('貼り付けを中止')"),"oversized native paste rejection")
        check(js("return document.querySelector('#answer').value")=="保持する下書き","oversized native paste preserves draft without truncation")
        paste_text("X"*(250001-len("保持する下書き")))
        check(js("return document.querySelector('#answer').value")=="保持する下書き","combined draft and pasted text enforce full length limit")
        js("document.querySelector('#answer').select()")
        paste_text("X"*250000)
        wait(lambda:js("return document.querySelector('#answer').value.length")==250000,"exact limit replaces selected draft")
        check(js("return document.querySelector('#answer').value==='X'.repeat(250000) && document.querySelector('#answer-error').hidden"),"native paste accepts exact limit with selection replacement")
        js("document.querySelector('#answer').select()")
        paste_text("A\r\n"*100000+"Z")
        wait(lambda:js("return document.querySelector('#answer').value.endsWith('Z')"),"native Windows line ending paste")
        check(js("return document.querySelector('#answer').value==='A\\n'.repeat(100000)+'Z'"),"Windows clipboard newlines use textarea length without truncation")
        js("document.querySelector('#answer').select()")
        paste_text(token)
        wait(lambda:js("return document.querySelector('#answer').value")==token,"native token paste")
        click("#restore")
        check(js("return document.querySelector('#result').value")=="架空みどり商事","valid native paste restores after rejected paste")
        with tempfile.TemporaryDirectory() as download:
            cdp("Browser.setDownloadBehavior",{"behavior":"allow","downloadPath":download})
            expected=js("return document.querySelector('#result').value")
            click("#save-result")
            saved=Path(download)/"復元結果.txt"
            wait(lambda:saved.exists(),"explicit text download")
            check(saved.read_text(encoding="utf-8")==expected,"explicit result file exactly matches displayed restored text")
        end()
        check("架空みどり商事" not in js("return document.body.innerText"),"end clears displayed work")
        cdp("Emulation.setDeviceMetricsOverride",{"width":390,"height":844,"deviceScaleFactor":2,"mobile":True})
        check(js("return document.documentElement.scrollWidth <= innerWidth+1"),"mobile viewport")
        upload(ROOT/"tests/fixtures/openpyxl-delivery.xlsx")
        wait(preview,"independent writer workbook")
        independent=preview()
        check(no_leaks(independent) and '"2026-11-01"' in independent and '"2401.5"' in independent,"independent writer xlsx dates, formatted amounts and masking")
        end()
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/"TEST_SECRET_FILENAME.xlsx"; fixture(path)
            upload(path)
            wait(lambda:js("return !!document.querySelector('#approve')"),"real xlsx import")
            check(gate() and "非表示シート 1枚を除外" in js("return document.body.innerText"),"xlsx deflate, shared strings, hidden sheet, formula review")
            confirm_click("[data-col='5'][data-decision='keep']")
            click("[data-col='6'][data-decision='omit']")
            wait(preview,"xlsx preview")
            x=preview()
            check(no_leaks(x) and "2026-11-01" in x and '"2500"' in x and '"1250"' in x,"xlsx values and exclusions")
            check(js("return document.documentElement.scrollWidth <= innerWidth+1"),"mobile table fits viewport")
            js("scrollTo(0,0)")
            screenshot("mobile-review")
            end()
            path=Path(tmp)/"hidden.xlsx"; fixture(path,hidden=True);upload(path)
            wait(lambda:js("return document.body.innerText.includes('非表示の行')"),"reject hidden rows")
            check(js("return !document.querySelector('#approve')"),"hidden row rejected")
            path=Path(tmp)/"missing.xlsx";fixture(path,missing_formula=True);upload(path)
            wait(lambda:js("return document.body.innerText.includes('計算結果のない数式')"),"reject missing formula")
            check(js("return !document.querySelector('#approve')"),"missing cached result rejected")
            csv_path=Path(tmp)/"TEST_SECRET_FILENAME.csv"
            with csv_path.open("w",encoding="utf-8-sig",newline="") as f:
                writer=csv.writer(f)
                writer.writerow(["金額","数量","品名","取引先","日付","備考","電話番号"])
                writer.writerow(["1,234.50","2","TEST_SECRET_ITEM","TEST_SECRET_ORG","2026/11/2",'<img src="https://example.invalid/TEST_SECRET_NOTE">',"090-1234-5678"])
            upload(csv_path)
            wait(lambda:js("return !!document.querySelector('#approve')"),"actual UTF-8 BOM CSV import")
            check(gate(),"CSV unknown/free-text review")
            click("[data-col='5'][data-decision='mask']")
            wait(preview,"CSV preview")
            x=preview()
            check(no_leaks(x) and "090-1234-5678" not in x and '"1234.50"' in x and "2026-11-02" in x,"actual CSV reorder, BOM, decimal and masked note")
            click("#approve-check")
            js("const e=document.querySelector('#task');e.value='trend';e.dispatchEvent(new Event('change',{bubbles:true}));")
            check(gate() and js("return !document.querySelector('#approve-check').checked"),"task edit invalidates approval")
            x=preview()
            js("Object.defineProperty(navigator.clipboard,'writeText',{configurable:true,value:()=>Promise.reject(new DOMException('Test rejection','NotAllowedError'))});")
            click("#approve-check");click("#approve")
            wait(lambda:js("return !!document.querySelector('#manual-copy')"),"forced clipboard rejection")
            check(js("return document.querySelector('#manual-copy').value")==x and not js("return !!document.querySelector('#answer')"),"clipboard rejection shows only approved fallback")
            check("自動コピーできませんでした" in js("return document.body.innerText"),"clipboard failure is explicit")
            click("#manual-done")
            js("scrollTo(0,0)")
            screenshot("mobile-answer")
            token=json.loads(x.split("\n")[-1])["rows"][0][5]
            js("const e=document.querySelector('#answer');e.value=arguments[0];e.dispatchEvent(new Event('input',{bubbles:true}));",token)
            click("#restore")
            check("TEST_SECRET_NOTE" in js("return document.querySelector('#result').value") and not js("return !!document.querySelector('img[src*=\"example.invalid\"]')"),"restored markup remains inert text")
            js("delete navigator.clipboard.writeText")
            end()
        encoding_checks()
        dialect_checks()
        flexible_checks()
        drag_drop_checks()
        check(js("return localStorage.length===0 && sessionStorage.length===0"),"no local/session persistence")
        cache_info=cdp("Runtime.evaluate",{"expression":"(async()=>({db:(await indexedDB.databases()).length,keys:await caches.keys(),data:await Promise.all((await caches.keys()).map(async key=>{const c=await caches.open(key);return await Promise.all((await c.keys()).map(async r=>({url:r.url,text:r.url.endsWith('.png')?'':await (await c.match(r)).text()})))}))}))()","awaitPromise":True,"returnByValue":True})["result"]["value"]
        check(cache_info["db"]==0 and no_leaks(json.dumps(cache_info,ensure_ascii=False)),"no indexedDB or fixture data in caches")
        check(all(method in ("GET","HEAD") and no_leaks(url) for method,url in requests),"local HTTP requests contain no fixture data")
        logs=wd("POST","/log",{"type":"performance"})
        http_events=[]
        for entry in logs:
            message=json.loads(entry["message"])["message"]
            if message.get("method")=="Network.requestWillBeSent":
                req=message["params"]["request"]
                if req["url"].startswith(("http://","https://")): http_events.append(req)
        check(all(r["url"].startswith(origin+"/") and no_leaks(r["url"]+r.get("postData","")) for r in http_events),"page network uses app origin only")
        wait(lambda:cdp("Runtime.evaluate",{"expression":"navigator.serviceWorker.getRegistration().then(r=>!!r?.active)","awaitPromise":True,"returnByValue":True})["result"].get("value"),"worker")
        # Initial registration does not claim open clients; reload to become controlled.
        navigate(origin+PREFIX)
        wait(lambda:js("return !!navigator.serviceWorker.controller"),"service worker control")
        check(js("return !!navigator.serviceWorker.controller"),"PWA worker active")
        cdp("Network.emulateNetworkConditions",{"offline":True,"latency":0,"downloadThroughput":0,"uploadThroughput":0})
        navigate(origin+PREFIX+"?offline=1")
        check(js("return !!document.querySelector('#sample')"),"offline app launch")
        cdp("Network.emulateNetworkConditions",{"offline":False,"latency":0,"downloadThroughput":-1,"uploadThroughput":-1})
        mobile_finance_checks()
        errors=wd("POST","/log",{"type":"browser"})
        # Browser may report the intentionally unavailable offline update. Unexpected JS errors fail.
        check(not any("Uncaught" in e.get("message","") for e in errors),"no uncaught browser JS errors")
        print(f"PASS {passed} browser checks",flush=True)
    finally:
        if session:
            try: wd("DELETE")
            except Exception: pass
        proc.terminate();proc.wait(timeout=10)
        server.shutdown();server.server_close()
if __name__=="__main__": run()
