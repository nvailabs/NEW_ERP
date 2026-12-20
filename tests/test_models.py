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


def test_model1_static():
    old, _ = tab(pd.DataFrame({"ID": [101, 102, 103], "Name": ["Arun", "Kumar", "Ravi"]}), "old.xlsx")
    tpl, tb = tab(pd.DataFrame(columns=["employee_id", "employee_name", "company_id", "status", "code"]), "tpl.xlsx")
    from erp_migration.model1 import parse_static
    assert parse_static("1") == 1 and parse_static("00123") == "00123" and parse_static("2.5") == 2.5 and parse_static("Active") == "Active"
    mp = [("ID", "employee_id", "map"), ("Name", "employee_name", "MAP"), (parse_static("1"), "company_id", "static"),
          ("Active", "status", "static"), ("00123", "code", "static"),
          ("X", "company_id", "static"),            # target already filled
          ("Nope", "employee_name", "map"),         # duplicate target
          ("ID", "ghost", "map"),                   # unknown target
          ("ID", "code", "weird")]                  # bad type
    r = run_model1(old, tpl, tb, mp, tempfile.mkdtemp())
    assert r.verified, r.checks
    out = pd.read_excel(r.files["ERPNext Migration Output"], dtype=object)
    assert out["company_id"].tolist() == [1, 1, 1] and out["status"].tolist() == ["Active"] * 3
    assert out["code"].tolist() == ["00123"] * 3 and out["employee_id"].tolist() == [101, 102, 103]
    err = pd.read_excel(r.files["ERPNext Migration Errors"], dtype=object)
    assert len(err) == 4, err
    assert r.stats["Static-value columns"] == 3 and r.stats["Mapped columns"] == 2, r.stats
    print("model1 static ok")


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


def test_safe_filename():
    from erp_migration.common import safe_filename as f
    assert f("My Output.xlsx", "d") == "My Output" and f("  ", "d") == "d" and f("a/b:c*?", "d") == "a_b_c__"
    assert f("CON", "d") == "CON_file" and f("report.", "d") == "report" and f("Q1.CSV", "d") == "Q1"
    print("filenames ok")


def test_model3_sheets_and_master():
    old, _ = tab(pd.DataFrame({"ID": [1, 2, 3, 4, 7, 7], "Name": ["A", "B", "C", "D", "G", "H"],
                               "Dept": ["x", "y", "z", "w", "v", "u"], "Amount": [100, 200, 300, 400, 1, 2]}), "old.xlsx")
    new, _ = tab(pd.DataFrame({"pid": [1, 2, 3, 5, 7], "pname": ["A", "B", "C", "E", "G"],
                               "dept": ["x", None, "q", "r", "v"], "amt": [100, 200, 999, 5, 1]}), "new.xlsx")
    mp = [("ID", "pid"), ("Name", "pname"), ("Dept", "dept"), ("Amount", "amt")]
    r = run_model3(old, new, "ID", "pid", mp, tempfile.mkdtemp())
    assert r.verified, r.checks
    of, nf, mf = r.files["Old Mismatched Records"], r.files["New Mismatched Records"], r.files["Master Comparison Report"]
    sh = lambda path, s: pd.read_excel(path, sheet_name=s, dtype=object)  # noqa: E731
    assert list(pd.ExcelFile(of).sheet_names) == ["Overall Mismatch", "Missing in New", "Missing Values in New", "Value Mismatch", "Ambiguous IDs"]
    assert list(pd.ExcelFile(nf).sheet_names)[1] == "Extra in New"
    assert sh(of, "Overall Mismatch")["ID"].tolist() == [2, 3, 4, 7, 7]
    assert sh(of, "Missing in New")["ID"].tolist() == [4]
    mv = sh(of, "Missing Values in New")
    assert mv["ID"].tolist() == [2] and mv["Reason"][0] == "Dept missing in new: Old value = y", mv
    vm = sh(of, "Value Mismatch")
    assert vm["ID"].tolist() == [3] and vm["Reason"][0] == "Dept mismatch: New value = q; Amount mismatch: New value = 999", vm
    assert sh(of, "Ambiguous IDs")["ID"].tolist() == [7, 7]
    assert sh(nf, "Extra in New")["pid"].tolist() == [5] and sh(nf, "Ambiguous IDs")["pid"].tolist() == [7]
    mm = sh(mf, "Master Comparison")
    assert list(mm.columns)[:8] == ["Old ID", "New pid", "Old Name", "New pname", "Old Dept", "New dept", "Old Amount", "New amt"], list(mm.columns)
    assert len(mm) == 6 + 2 and mm["Result"].tolist()[:4] == ["Fully Matched", "Mismatch", "Mismatch", "Missing in New"]
    assert mm["New pid"][2] == 3 and mm["New amt"][2] == 999 and mm["Old Amount"][2] == 300
    assert list(pd.ExcelFile(mf).sheet_names) == ["Summary", "Master Comparison", "Matched Master", "Mismatch Master",
                                                  "Missing in New", "Extra in New", "Missing Values in New", "Ambiguous IDs"]
    assert sh(mf, "Matched Master")["Old ID"].tolist() == [1]
    assert sh(mf, "Mismatch Master")["Old ID"].tolist() == [2, 3]
    assert sh(mf, "Missing in New")["Old ID"].tolist() == [4] and sh(mf, "Extra in New")["New pid"].tolist() == [5]
    mvm = sh(mf, "Missing Values in New")
    assert mvm["Old ID"].tolist() == [2] and mvm["Reason"][0] == "Dept missing in new: Old value = y"
    assert len(sh(mf, "Ambiguous IDs")) == 3
    print("model3 sheets+master ok")


def test_header_detection_and_preamble():
    t, _ = tab(pd.DataFrame({"a": [1, 2], "b": ["x", "y"], "c": ["p", "q"]}), "t.xlsx", preamble=3)
    assert t.header_row == 4 and t.n_rows == 2, (t.header_row, t.n_rows)
    print("header ok")


if __name__ == "__main__":
    test_header_detection_and_preamble(); test_safe_filename(); test_model1(); test_model1_static(); test_model2(); test_model2_one_to_many_with_mapping(); test_model3(); test_model3_sheets_and_master(); print("ALL PASSED")