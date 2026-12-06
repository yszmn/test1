import os,tempfile,sys,json
os.environ["JY_DATA"]=tempfile.mkdtemp(); sys.path.insert(0,'.')
import server as s  # 承办单自测;用 LibreOffice 转 PDF 可核对为 1 页 A4
c=s.app.test_client()
def gen(name,items,**kw):
    r=c.post("/api/ledgers/1/sheets",json={"items":items,**kw})
    print(name,r.status_code,r.headers.get("X-Record-Ids"))
    open(f"{name}.docx","wb").write(r.data)
base={"unit":"某某研究院","doc_date":"2026-12-06","doc_no":"航天〔2026〕12号","pages":"3","title":"关于开展2026年度机要保密检查工作的通知"}
gen("s1",[{"data":base,"flow":{"leaders":["魏鹏威","马楠"],"depts":["综合管理部","财务部"]}}])
gen("s_all",[{"data":dict(base,title="很长的标题"*12),"flow":{"leaders":s.get_orgs()["leaders"],"all_depts":True}}])
print(c.put("/api/org",json={"leaders":[f"领导{i}" for i in range(14)],"depts":[f"第{i}号超长名称的部门机构" for i in range(30)]}).status_code)
gen("s_big",[{"data":dict(base,title="很长的标题"*12),"flow":{"leaders":["领导1"],"all_depts":True}}])
c.put("/api/org",json={"leaders":s.DEF_LEADERS,"depts":s.DEF_DEPTS})
gen("s_multi",[{"data":dict(base,doc_no=f"X〔2026〕{i}号")} for i in range(3)],save=True,override_flow={"leaders":["张悦"],"depts":["工会"]})
print(len(c.get("/api/ledgers/1/records").get_json()))
gen("s_rec",[{"record_id":1}])
