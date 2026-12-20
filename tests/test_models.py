"""End-to-end tests using the examples from the spec (sections 13-16)."""
import io, os, sys, tempfile
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
import pandas as pd
from erp_migration.common import load_table
from erp_migration.model1 import run_model1
from erp_migration.model2 import run_model2
from erp_migration.model3 import run_model3


def xlsx(df, preamble=0):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.to_excel(w, index=False, startrow=preamble)
    return buf.getvalue()


def tab(df, name, preamble=0, hr=None):
    return load_table(xlsx(df, preamble), name, "Sheet1", hr), xlsx(df, preamble)


def test_model1():
    old, _ = tab(pd.DataFrame({"ID": [101, 102, 103], "Name": ["Arun", "Kumar", "#REF!"]}), "old.xlsx")
    tpl, tb = tab(pd.DataFrame(columns=["employee_id", "employee_name", "company"]), "tpl.xlsx")
    d = tempfile.mkdtemp()
    r = run_model1(old, tpl, tb, [("ID", "employee_id"), ("Name", "employee_name"), ("Nope", "company")], d)
    assert r.verified, r.checks
    out = pd.read_excel(r.files["ERPNext Migration Output"], dtype=object)
    assert out["employee_id"].tolist() == [101, 102, 103] and len(out) == 3
    err = pd.read_excel(r.files["ERPNext Migration Errors"], dtype=object)
    assert len(err) == 2, err   # one mapping error + one #REF! cell
    print("model1 ok", r.stats)


def test_model2():
    old, _ = tab(pd.DataFrame({"Employee ID": [1, 2, 3, 4, 4, 5], "Company Name": ["ABC Technologies", "XYZ", "Q", "D1", "D2", "NoMatch"]}), "old.xlsx")
    new, nb = tab(pd.DataFrame({"employee_id": [1, 2, 3, 4, 9], "company": [None, "Keep Me", None, None, None]}), "new.xlsx")
    d = tempfile.mkdtemp()
    r = run_model2(old, new, nb, "Employee ID", "employee_id", [("Company Name", "company")], d)
    assert r.verified, r.checks
    out = pd.read_excel(r.files["VLOOKUP Migration Output"], dtype=object)
    assert out["company"].tolist()[:3] == ["ABC Technologies", "Keep Me", "Q"], out
    assert pd.isna(out["company"][3]) and pd.isna(out["company"][4]) and len(out) == 5
    err = pd.read_excel(r.files["VLOOKUP Migration Errors"], dtype=object)
    reasons = " | ".join(err["Reason"].astype(str))
    assert "Ambiguous" in reasons and "Not found in the old file" in reasons and "Not found in the new file" in reasons, reasons
    r2 = run_model2(old, new, nb, "Employee ID", "employee_id", [("Company Name", "company")], tempfile.mkdtemp(), overwrite=True)
    assert pd.read_excel(r2.files["VLOOKUP Migration Output"], dtype=object)["company"][1] == "XYZ"
    print("model2 ok", r.stats)


def test_model2_one_to_many_with_mapping():
    """Spec case: new file repeats each supplier on many rows; names differ via the mapping file."""
    old, _ = tab(pd.DataFrame({"Supplier Name": ["Atlas MEP Services LLC", "Horizon Safety Supplies LLC", "Falcon Steel LLC", "Dup LLC", "Dup LLC"],
                               "Supplier Code": ["000125401", "000125402", "000125403", "1", "2"]}), "old.xlsx")
    new, nb = tab(pd.DataFrame({"GRN": range(1, 9),
                                "Supplier Name": ["Atlas MEP Services LLC", "Atlas MEP Services LLC", "Horizon Safety Supplies L.L.C. - Legacy",
                                                  "Horizon Safety Supplies L.L.C. - Legacy", " falcon steel llc", "Unregistered Test Supplier 009", "Dup LLC", "Atlas MEP Services LLC"],
                                "Supplier Code": [None] * 8}), "new.xlsx")
    m = pd.DataFrame({"New Supplier Name": ["Horizon Safety Supplies L.L.C. - Legacy"], "Old Supplier Name": ["Horizon Safety Supplies LLC"]})
    r = run_model2(old, new, nb, "Supplier Name", "Supplier Name", [("Supplier Code", "Supplier Code")], tempfile.mkdtemp(),
                   m, ("Old Supplier Name", "New Supplier Name"), ignore_case=True)
    assert r.verified, r.checks
    codes = pd.read_excel(r.files["VLOOKUP Migration Output"], dtype=object)["Supplier Code"].tolist()
    assert codes[:5] == ["000125401", "000125401", "000125402", "000125402", "000125403"], codes
    assert codes[7] == "000125401" and pd.isna(codes[5]) and pd.isna(codes[6]), codes
    assert r.stats["New records matched"] == 6, r.stats
    print("model2 one-to-many ok")


def test_model3():
    old, _ = tab(pd.DataFrame({"ID": [101, 102, 103, 104], "Name": ["Arun", "Kumar", "Ravi", "Priya"],
                               "Department": ["HR", "HR", "Sales", "Finance"], "Salary": [25000, 30000, 35000, 40000]}), "old.xlsx")
    new, _ = tab(pd.DataFrame({"employee_id": [101, 102, 103, 105], "employee_name": ["Arun", "Kumar Raj", "Ravi", "Manoj"],
                               "department": ["HR", "IT", "Sales", "Marketing"], "salary": [25000, 35000, 38000, 45000]}), "new.xlsx")
    mp = [("ID", "employee_id"), ("Name", "employee_name"), ("Department", "department"), ("Salary", "salary")]
    r = run_model3(old, new, "ID", "employee_id", mp, tempfile.mkdtemp())
    assert r.verified, r.checks
    o = pd.read_excel(r.files["Old Mismatched Records"], dtype=object)
    n = pd.read_excel(r.files["New Mismatched Records"], dtype=object)
    assert o["ID"].tolist() == [102, 103, 104] and n["employee_id"].tolist() == [102, 103, 105]
    assert o["Reason"][0] == "Name mismatch: New value = Kumar Raj; Department mismatch: New value = IT; Salary mismatch: New value = 35000", o["Reason"][0]
    assert o["Reason"][2] == "Missing in new file" and n["Reason"][2] == "Extra in new file"
    # wrong primary mapping is blocked
    try:
        run_model3(old, new, "ID", "employee_name", mp, tempfile.mkdtemp()); assert False
    except ValueError as e:
        assert "mapped" in str(e)
    print("model3 ok", r.stats)


def test_header_detection_and_preamble():
    t, _ = tab(pd.DataFrame({"a": [1, 2], "b": ["x", "y"], "c": ["p", "q"]}), "t.xlsx", preamble=3)
    assert t.header_row == 4 and t.n_rows == 2, (t.header_row, t.n_rows)
    print("header ok")


if __name__ == "__main__":
    test_header_detection_and_preamble(); test_model1(); test_model2(); test_model2_one_to_many_with_mapping(); test_model3(); print("ALL PASSED")
