import os,io,tempfile
os.environ["JY_DATA"]=tempfile.mkdtemp()
import server as s, openpyxl
c=s.app.test_client()
J=lambda r:(r.status_code,r.get_json() if r.is_json else len(r.data))
print(J(c.get("/api/ledgers")))
print("锁定访问:",J(c.get("/api/ledgers/3/records")))
r=c.post("/api/ledgers/3/setup",json={"password":"123456"}); print(J(r)); rk=r.get_json()["recovery_key"]
c.post("/api/ledgers/3/lock",json={})
print("错误密码:",J(c.post("/api/ledgers/3/unlock",json={"password":"x"})))
print("恢复:",J(c.post("/api/ledgers/3/recover",json={"recovery_key":rk.lower(),"new_password":"654321"})))
print(J(c.post("/api/ledgers/3/records",json={"data":{"doc_no":"A〔2026〕1号","title":"机密测试"}})))
r=c.post("/api/ledgers/3/records",json={"data":{"doc_no":"A〔2026〕1号","title":"机密测试","secret_level":"机密"}});print(J(r));rid=r.get_json()["id"]
# 磁盘密文检查
raw=s.q("select data from record where id=?",(rid,),one=True)["data"];print("密文存储:", raw.startswith("E:") and "机密测试" not in raw)
r=c.post(f"/api/records/{rid}/attachments",data={"type":"scan","file":(io.BytesIO(b"hello"),"A〔2026〕1号_机密测试.pdf")},content_type="multipart/form-data");print(J(r))
print("磁盘文件名:",os.listdir(s.FILES))
print("匹配:",J(c.post("/api/ledgers/3/auto_match",data={"type":"scan","file":(io.BytesIO(b"x"),"A〔2026〕1号_x.txt")},content_type="multipart/form-data")))
print("流转单:",J(c.get(f"/api/records/{rid}/flow_sheet")))
r=c.post("/api/circulations",json={"ledger_id":3,"record_ids":[rid],"readers":["张三","李四"],"purpose":"阅"});print(J(r));cid=r.get_json()["id"]
print("传阅表:",J(c.get(f"/api/circulations/{cid}/doc")))
print("导出:",J(c.get("/api/ledgers/3/export")))
# excel 导入到公开收文
wb=openpyxl.Workbook();ws=wb.active;ws.append(["文号","标题","备注列"]);ws.append(["B〔2026〕2号","公开件","x"]);ws.append(["B〔2026〕2号","重复","y"])
b=io.BytesIO();wb.save(b);raw_x=b.getvalue();b=io.BytesIO(raw_x)
r=c.post("/api/ledgers/1/import_preview",data={"file":(b,"a.xlsx")},content_type="multipart/form-data");print(J(r));m=r.get_json()["mapping"]
m={k:(v or "__new__") for k,v in m.items()}
b=io.BytesIO(raw_x)
print("导入:",J(c.post("/api/ledgers/1/import",data={"file":(b,"a.xlsx"),"mapping":__import__("json").dumps(m)},content_type="multipart/form-data")))
c.post("/api/ledgers/3/lock",json={})
print("锁定后:",J(c.get("/api/ledgers")), J(c.get("/api/circulations")))
print(J(c.get("/")))
