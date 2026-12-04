"""Optional demo project (PRJ-101). Loaded once at startup when the DEMO_SEED variable is set
and PRJ-101 does not exist yet. Goes through the real API, so every approval step is recorded."""
import json, os, sqlite3, time, urllib.request, urllib.parse

class _R:
    def __init__(s, code, text, url, ctype=""):
        s.status_code, s.text, s.url, s.headers = code, text, url, {"content-type": ctype}
    def json(s): return json.loads(s.text)

def _call(method, url, json_body=None, data=None):
    hdr = {}
    if json_body is not None: payload = json.dumps(json_body).encode(); hdr["Content-Type"] = "application/json"
    elif data is not None: payload = urllib.parse.urlencode(data).encode(); hdr["Content-Type"] = "application/x-www-form-urlencoded"
    else: payload = b""
    req = urllib.request.Request(url, data=payload, headers=hdr, method=method)
    try:
        with urllib.request.urlopen(req, timeout=60) as r: return _R(r.status, r.read().decode(), url, r.headers.get("content-type", ""))
    except urllib.error.HTTPError as e: return _R(e.code, e.read().decode(), url)

class requests:
    post = staticmethod(lambda url, json=None, data=None: _call("POST", url, json, data))
    put = staticmethod(lambda url, json=None: _call("PUT", url, json))

def ok(r):
    if r.status_code>=300: print("ERR",r.url,r.status_code,r.text[:400]); raise RuntimeError(r.text[:300])
    return r.json() if r.headers.get("content-type","").startswith("application/json") else r.text
def pending_tokens():
    c=sqlite3.connect(DB); t=[x[0] for x in c.execute("""SELECT a.token FROM baseline_approvals a JOIN baseline_requests r ON r.id=a.request_id
                                        WHERE a.status='Pending' AND r.project_id='PRJ-101'""")]; c.close(); return t
def approve_all(who="Approver"):
    for _ in range(6):
        t=pending_tokens()
        if not t: return
        for tok in t: ok(requests.post(f"{B}/baseline/{tok}",data=dict(decision="Approved",name=who,comment="Reviewed - OK")))


def run(base, db_path):
    global B, DB
    B, DB = base, db_path
    c = sqlite3.connect(DB)
    if c.execute("SELECT 1 FROM milestones WHERE project_id='PRJ-101'").fetchone():
        c.close(); print("demo: PRJ-101 already exists, skipped"); return
    # clear a half-finished earlier attempt (project created, nothing else)
    rids = [r[0] for r in c.execute("SELECT id FROM baseline_requests WHERE project_id='PRJ-101'")]
    for rid in rids:
        c.execute("DELETE FROM baseline_approvals WHERE request_id=?", (rid,))
        c.execute("DELETE FROM baseline_items WHERE request_id=?", (rid,))
    for t, col in (("baseline_requests", "project_id"), ("project_workflows", "project_id"), ("project_approvers", "project_id"), ("projects", "id")):
        c.execute(f"DELETE FROM {t} WHERE {col}='PRJ-101'")
    c.commit(); c.close()
    P="PRJ-101"
    wf=dict(
     baseline=[dict(name="Ravi Menon",email="ravi.menon@trustgrowth.in"),dict(name="Harshit Kapoor",email="harshit@trustgrowth.in")],
     addition=[dict(name="Ravi Menon",email="ravi.menon@trustgrowth.in")],
     rebaseline=[dict(name="Ravi Menon",email="ravi.menon@trustgrowth.in"),dict(name="Harshit Kapoor",email="harshit@trustgrowth.in"),dict(name="Client Rep - Anita Rao",email="anita.rao@client.com")])
    proj=dict(id=P,name="Dahej Specialty Chemicals Expansion",start_date="2026-01-01",end_date="2027-06-30",
     controls_name="Winonah Rajendran",controls_id="winonah@trustgrowth.in",manager="Suresh Iyer",manager_id="suresh.iyer@trustgrowth.in",workflows=wf)
    ok(requests.post(B+"/api/projects",json=proj)); approve_all("Suresh Iyer")
    M=[("PM01","Basic Engineering Package complete","Process","2026-03-31","Process Lead","High"),
       ("PM02","Long-lead equipment PO placed","Procurement","2026-05-15","Procurement Mgr","High"),
       ("PM03","Detailed Engineering 60% review","Engineering","2026-07-31","Engg Manager","Medium"),
       ("PM04","Civil & foundation works complete","Construction","2026-10-31","Site Manager","High"),
       ("PM05","Reactor & columns erected","Construction","2027-01-31","Site Manager","High"),
       ("PM06","Mechanical completion","Construction","2027-04-30","Construction Mgr","High"),
       ("PM07","Commissioning & first product","Commissioning","2027-06-15","Commissioning Lead","High")]
    ms=[dict(id=a,name=b,category=c,baseline=d,owner=e,priority=f) for a,b,c,d,e,f in M]
    ok(requests.post(f"{B}/api/projects/{P}/milestones",json=dict(milestones=ms,submit=True,submitted_by="Winonah Rajendran",submitter_email="winonah@trustgrowth.in")))
    approve_all()
    # monthly updates: (period, {mid:(progress, forecast, completed)})
    F={ "2026-02":{"PM01":("In progress","2026-03-31",None),"PM02":("Yet to start","2026-05-15",None),"PM03":("Yet to start","2026-07-31",None),"PM04":("Yet to start","2026-10-31",None),"PM05":("Yet to start","2027-01-31",None),"PM06":("Yet to start","2027-04-30",None),"PM07":("Yet to start","2027-06-15",None)},
        "2026-03":{"PM01":("In progress","2026-04-15",None),"PM02":("In progress","2026-05-31",None),"PM03":("Yet to start","2026-07-31",None),"PM04":("Yet to start","2026-10-31",None),"PM05":("Yet to start","2027-01-31",None),"PM06":("Yet to start","2027-04-30",None),"PM07":("Yet to start","2027-06-15",None)},
        "2026-04":{"PM01":("Completed",None,"2026-04-12"),"PM02":("In progress","2026-06-15",None),"PM03":("In progress","2026-08-15",None),"PM04":("Yet to start","2026-10-31",None),"PM05":("Yet to start","2027-01-31",None),"PM06":("Yet to start","2027-04-30",None),"PM07":("Yet to start","2027-06-15",None)},
        "2026-05":{"PM02":("In progress","2026-06-30",None),"PM03":("In progress","2026-08-31",None),"PM04":("Yet to start","2026-11-15",None),"PM05":("Yet to start","2027-01-31",None),"PM06":("Yet to start","2027-04-30",None),"PM07":("Yet to start","2027-06-15",None)},
        "2026-06":{"PM02":("Completed",None,"2026-06-25"),"PM03":("In progress","2026-09-15",None),"PM04":("In progress","2026-11-30",None),"PM05":("Yet to start","2027-02-15",None),"PM06":("Yet to start","2027-04-30",None),"PM07":("Yet to start","2027-06-15",None)},
        "2026-07":{"PM03":("In progress","2026-09-15",None),"PM04":("In progress","2026-11-30",None),"PM05":("Yet to start","2027-02-28",None),"PM06":("Yet to start","2027-05-15",None),"PM07":("Yet to start","2027-06-15",None)},
        "2026-08":{"PM03":("In progress","2026-09-30",None),"PM04":("In progress","2026-12-15",None),"PM05":("Yet to start","2027-02-28",None),"PM06":("Yet to start","2027-05-31",None),"PM07":("Yet to start","2027-06-30",None)},
        "2026-09":{"PM03":("Completed",None,"2026-09-28"),"PM04":("In progress","2026-12-31",None),"PM05":("In progress","2027-03-15",None),"PM06":("Yet to start","2027-05-31",None),"PM07":("Yet to start","2027-06-30",None)},
        "2026-10":{"PM04":("In progress","2027-01-15",None),"PM05":("In progress","2027-03-15",None),"PM06":("Yet to start","2027-05-31",None),"PM07":("Yet to start","2027-06-30",None)},
    }
    def monthly(per, rows):
        out=[]
        for mid,(pg,fc,cp) in rows.items():
            out.append(dict(milestone_id=mid,progress=pg,forecast=fc or cp,completed=cp,reason="Vendor drawing delay / site constraints",comment=""))
        ok(requests.post(B+"/api/monthly",json=dict(project_id=P,period=per,submitted_by="Winonah Rajendran",submitter_email="winonah@trustgrowth.in",rows=out,baseline_changes=[])))
    for per,rows in F.items(): monthly(per,rows)
    # addition workflow: 2 new milestones -> approved
    add=[dict(id="PM08",name="Effluent treatment plant ready",category="Utilities",baseline="2027-03-31",owner="Utilities Lead",priority="Medium"),
         dict(id="PM09",name="Fire & safety statutory approval",category="HSE",baseline="2027-05-15",owner="HSE Manager",priority="High")]
    ok(requests.post(f"{B}/api/projects/{P}/milestones",json=dict(milestones=add,submit=True,submitted_by="Winonah Rajendran",submitter_email="winonah@trustgrowth.in")))
    approve_all()
    # rebaseline (Baseline 2): move M05/M06 later -> approved
    rb=dict(changes=[dict(milestone_id="PM05",new_baseline="2027-03-15",reason="Reactor delivery re-sequenced by vendor"),
                     dict(milestone_id="PM06",new_baseline="2027-05-31",reason="Knock-on from reactor erection")],
            new_milestones=[],submit=True,submitted_by="Winonah Rajendran",submitter_email="winonah@trustgrowth.in")
    ok(requests.put(f"{B}/api/projects/{P}/rebaseline",json=rb)); approve_all()
    # November update incl. new milestones
    monthly("2026-11",{"PM04":("In progress","2027-01-31",None),"PM05":("In progress","2027-03-31",None),"PM06":("Yet to start","2027-06-15",None),"PM07":("Yet to start","2027-07-15",None),"PM08":("Yet to start","2027-03-31",None),"PM09":("Yet to start","2027-05-15",None)})
    # one more addition left PENDING to show the approval chain in progress
    ok(requests.post(f"{B}/api/projects/{P}/milestones",json=dict(milestones=[dict(id="PM10",name="Performance guarantee test run",category="Commissioning",baseline="2027-06-30",owner="Commissioning Lead",priority="High")],submit=True,submitted_by="Winonah Rajendran",submitter_email="winonah@trustgrowth.in")))
    ok(requests.post(B+"/api/escalations/run"))
    print("seeded")

