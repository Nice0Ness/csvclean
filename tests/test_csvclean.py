"""csvclean self-tests: build messy CSVs, clean them, verify the XLSX."""
import csv
import json
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
TOOL = os.path.join(HERE, "..", "csvclean.py")
PY = sys.executable

import openpyxl  # noqa: E402

passed = failed = 0


def run_case(name, build_csv, checks, sep=None, sheet="Data"):
    global passed, failed
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "messy.csv")
        build_csv(src)
        out = os.path.join(td, "out")
        cmd = [PY, TOOL, src, "-o", out]
        if sep:
            cmd += ["--sep", sep]
        if sheet != "Data":
            cmd += ["--sheet", sheet]
        r = subprocess.run(cmd, capture_output=True, text=True)
        if r.returncode != 0:
            print(f"FAIL {name}: exit {r.returncode}\n{r.stderr}")
            failed += 1
            return
        xlsx = os.path.join(out, "messy.xlsx")
        rep_path = os.path.join(out, "messy.json")
        if not os.path.exists(xlsx):
            print(f"FAIL {name}: no xlsx produced; stdout={r.stdout}")
            failed += 1
            return
        wb = openpyxl.load_workbook(xlsx)
        ws = wb.active
        rep = json.load(open(rep_path, encoding="utf-8"))
        try:
            checks(ws, rep)
            print(f"PASS {name}")
            passed += 1
        except AssertionError as e:
            print(f"FAIL {name}: {e}")
            failed += 1


def case_basic():
    def build(p):
        with open(p, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(["Product", "Qty", "Price", "Total"])
            w.writerow([" Widget A ", "1,250", "$1,234.50", "1,543,125.00"])
            w.writerow(["Widget B", "3", "0.99", "2.97"])
            w.writerow(["Widget C", "0", "10", "0"])
    def check(ws, rep):
        assert ws.cell(1, 1).value == "Product"
        assert ws.cell(2, 1).value == "Widget A"
        assert ws.cell(2, 2).value == 1250, ws.cell(2, 2).value
        assert abs(ws.cell(2, 3).value - 1234.50) < 1e-9
        assert abs(ws.cell(2, 4).value - 1543125.0) < 1e-6
        assert ws.cell(3, 2).value == 3
        assert rep["column_types"]["Qty"] == "num"
    run_case("basic numbers/thousands/currency", build, check)


def case_pct_negative():
    def build(p):
        with open(p, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(["Month", "Growth", "Change"])
            w.writerow(["Jan", "12%", "1,000"])
            w.writerow(["Feb", "-4.5%", "(2,500)"])
            w.writerow(["Mar", "0%", "0"])
    def check(ws, rep):
        assert abs(ws.cell(2, 2).value - 0.12) < 1e-9
        assert ws.cell(3, 2).value == -0.045
        assert ws.cell(3, 3).value == -2500, ws.cell(3, 3).value
        assert ws.cell(2, 2).number_format == "0.00%"
        assert rep["column_types"]["Growth"] == "pct"
    run_case("percent + negative parentheses", build, check)


def case_dates():
    def build(p):
        with open(p, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(["Order", "Date"])
            w.writerow(["A1", "2026-01-15"])
            w.writerow(["A2", "2026-02-01"])
            w.writerow(["A3", "2026-03-20"])
    def check(ws, rep):
        import datetime as dtm
        assert ws.cell(2, 2).value == dtm.datetime(2026, 1, 15) or ws.cell(2, 2).value == dtm.date(2026, 1, 15)
        assert ws.cell(2, 2).number_format == "yyyy-mm-dd"
        assert rep["column_types"]["Date"] == "date"
    run_case("date column typed", build, check)


def case_empty_and_dupheader():
    def build(p):
        lines = [
            "Name;Amount;Note",
            "Ann;10;ok",
            "",
            "",
            "Name;Amount;Note",
            "Bob;20;two",
        ]
        with open(p, "w", newline="", encoding="utf-8") as f:
            f.write("\n".join(lines) + "\n")
    def check(ws, rep):
        assert ws.cell(2, 1).value == "Ann"
        assert ws.cell(3, 1).value == "Bob"
        assert ws.max_row == 3, ws.max_row
        assert rep["empty_rows_dropped"] == 2
        assert rep["duplicate_header_rows_dropped"] == 1
        assert rep["delimiter_detected"] == ";"
    run_case("semicolon + empty + dup header", build, check)


def case_dup_colnames():
    def build(p):
        with open(p, "w", newline="", encoding="utf-8") as f:
            f.write("Name,Name,Value\nx,y,1\n")
    def check(ws, rep):
        assert ws.cell(1, 1).value == "Name"
        assert ws.cell(1, 2).value == "Name_1"
    run_case("duplicate column names", build, check)


def case_crlf_bom_cp1252():
    def build(p):
        # cp1252 bytes with CRLF endings; quoted thousands so the comma delimiter is unambiguous
        rows = [['City', 'Pop'], ['"Málaga"', '"568,030"'], ['"Zürich"', '"421,878"']]
        with open(p, "wb") as f:
            for r in rows:
                f.write((",".join(r) + "\r\n").encode("cp1252"))
    def check(ws, rep):
        assert ws.cell(2, 1).value == "Málaga"
        assert ws.cell(2, 2).value == 568030
        assert ws.cell(3, 2).value == 421878
    run_case("cp1252 + CRLF decoded", build, check)


def case_tab_and_quoted_newline():
    def build(p):
        with open(p, "w", newline="", encoding="utf-8") as f:
            f.write('ID\tDesc\tAmount\n')
            f.write('1\t"multi\nline text"\t5.5\n')
            f.write('2\t"plain"\t7\n')
    def check(ws, rep):
        assert ws.cell(2, 2).value == "multi\nline text"
        assert ws.cell(2, 3).value == 5.5
        assert rep["delimiter_detected"] == "\t"
    run_case("tab delimiter + quoted newline", build, check)


def case_pipes_and_zerowidth():
    def build(p):
        with open(p, "w", encoding="utf-8") as f:
            f.write("Item|Price\n​A​|12\nB|13\n")
    def check(ws, rep):
        assert ws.cell(2, 1).value == "A", repr(ws.cell(2, 1).value)
        assert ws.cell(2, 2).value == 12
        assert rep["delimiter_detected"] == "|"
    run_case("pipe + zero-width chars", build, check)


def case_report_and_sheetname():
    def build(p):
        with open(p, "w", encoding="utf-8") as f:
            f.write("A,B\n1,2\n")
    def check(ws, rep):
        assert ws.title == "Orders"
        assert rep["rows_out"] == 1
        assert "column_types" in rep
    run_case("custom sheet name + report fields", build, check, sheet="Orders")


def case_missing_input():
    r = subprocess.run([PY, TOOL, "/nonexistent/nope.csv", "-o", "/tmp/x"], capture_output=True, text=True)
    global passed, failed
    if r.returncode == 2 and "not found" in r.stderr:
        print("PASS missing input error")
        passed += 1
    else:
        print(f"FAIL missing input: rc={r.returncode} err={r.stderr}")
        failed += 1


case_basic()
case_pct_negative()
case_dates()
case_empty_and_dupheader()
case_dup_colnames()
case_crlf_bom_cp1252()
case_tab_and_quoted_newline()
case_pipes_and_zerowidth()
case_report_and_sheetname()
case_missing_input()
print(f"\n{passed} passed, {failed} failed")
sys.exit(1 if failed else 0)
