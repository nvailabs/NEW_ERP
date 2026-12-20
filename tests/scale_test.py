import os, sys, time, tempfile
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.dirname(__file__))
import numpy as np, pandas as pd
from test_models import xlsx
from erp_migration.common import load_table
from erp_migration.model1 import run_model1
from erp_migration.model2 import run_model2
from erp_migration.model3 import run_model3

N = int(sys.argv[1]) if len(sys.argv) > 1 else 150_000
rng = np.random.default_rng(1)
ids = np.arange(1, N + 1)
old = pd.DataFrame({"ID": ids, "Name": [f"Emp {i}" for i in ids], "Department": rng.choice(["HR", "IT", "Sales"], N), "Salary": rng.integers(20000, 90000, N)})
new = pd.DataFrame({"employee_id": ids[:-50], "employee_name": old["Name"][:-50], "department": old["Department"][:-50], "salary": old["Salary"][:-50]})
new.loc[::1000, "salary"] += 1
t = time.time(); ob, nb = xlsx(old), xlsx(new); print(f"build files {time.time()-t:.1f}s")
t = time.time(); o = load_table(ob, "o.xlsx", "Sheet1"); n = load_table(nb, "n.xlsx", "Sheet1"); print(f"load {time.time()-t:.1f}s")
mp = [("ID", "employee_id"), ("Name", "employee_name"), ("Department", "department"), ("Salary", "salary")]
t = time.time(); r = run_model3(o, n, "ID", "employee_id", mp, tempfile.mkdtemp()); print(f"M3 {time.time()-t:.1f}s verified={r.verified}", {k: v for k, v in r.stats.items() if k != 'Mismatches per column'})
tpl = pd.DataFrame(columns=["employee_id", "employee_name", "department", "salary"])
t = load_table(xlsx(tpl), "t.xlsx", "Sheet1")
s = time.time(); r = run_model1(o, t, xlsx(tpl), [("ID", "employee_id"), ("Name", "employee_name"), ("Department", "department"), ("Salary", "salary")], tempfile.mkdtemp()); print(f"M1 {time.time()-s:.1f}s verified={r.verified} mode={r.stats['Write mode']}")
new2 = new.copy(); new2["department"] = None
n2 = load_table(xlsx(new2), "n2.xlsx", "Sheet1")
s = time.time(); r = run_model2(o, n2, None, "ID", "employee_id", [("Department", "department")], tempfile.mkdtemp(), force_streaming=True); print(f"M2 {time.time()-s:.1f}s verified={r.verified} matched={r.stats['New records matched']} old_flagged={r.stats['Old records not used / flagged']}")
