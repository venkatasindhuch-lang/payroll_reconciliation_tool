"""End-to-end tests: each one runs the whole app with uploaded files, as a user would.

Run with: python -m pytest tests
"""
import io
from datetime import datetime
from pathlib import Path

import openpyxl
import pytest
from streamlit.testing.v1 import AppTest

APP = str(Path(__file__).resolve().parents[1] / "app.py")
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
HEAD = "Employee ID,Employee Name,Gross Pay,PAYE,Net Pay,Employment Status\n"
ANN = "1,Ann Lee,2500,300,2200,Active\n"
BOB = "2,Bob Ray,2000,200,1800,Active\n"
CAT = "3,Cat Poe,1500,100,1400,Active\n"
GOOD = HEAD + ANN + BOB + CAT


def upload(at, index, name, data):
    data = data.encode() if isinstance(data, str) else data
    at.file_uploader[index].set_value((name, data, XLSX if name.endswith("xlsx") else "text/csv"))
    at.run()
    assert not at.exception, at.exception
    return at


def run(payroll_input, output=None, names=("input.csv", "output.csv")):
    at = AppTest.from_file(APP, default_timeout=60).run()
    upload(at, 0, names[0], payroll_input)
    return upload(at, 1, names[1], output) if output is not None else at


def metric(at, label):
    return [m.value for m in at.metric if m.label == label][-1]


def text(at):
    return " ".join(e.value for kind in ("markdown", "success", "info", "warning", "error", "caption") for e in getattr(at, kind))


def issues(at):
    """(Employee ID, issue) for every item in the review queue."""
    for frame in at.dataframe:
        if "Blocker Type" in frame.value.columns:
            return set(zip(frame.value["Employee ID"], frame.value["Check / Issue"]))
    return set()


def approve(at):
    at.text_input(key="release_prepared_by").set_value("P")
    at.text_input(key="release_reviewed_by").set_value("R")
    [s for s in at.selectbox if s.label == "Approval status"][0].set_value("Approved")
    for box in at.checkbox:
        box.check()
    return at.run()


def is_ready(at):
    return "READY TO RELEASE</div>" in text(at)


def workbook(timesheet_first=False, tax_error=0, net_error=0):
    """Payroll and Timesheet tabs with a title block, dated day columns and TOTAL rows."""
    book = openpyxl.Workbook()
    pay, hours = book.active, book.create_sheet("Timesheet", 0 if timesheet_first else 1)
    pay.title = "Payroll"
    for sheet in (pay, hours):
        sheet.append([])
        sheet.append(["Fictional test data"])
    pay.append(["Employee ID", "Employee name", "Department", "Hourly rate", "Total hours", "Regular hours", "OT hours",
                "Regular pay", "OT pay", "Bonus", "Gross pay", "Demo tax", "Demo pension", "Other deduction",
                "Total deductions", "Net pay"])
    hours.append(["Employee ID", "Employee name", "Department"] + [datetime(2026, 10, 19 + i) for i in range(7)] + ["Total hours"])
    totals = [0.0] * 13
    for n in range(1, 6):
        row = [20, 40, 40, 0, 800, 0, 0, 800, 160, 40, 0, 200, 600]
        if n == 2:
            row[8] += tax_error
        if n == 3:
            row[12] += net_error
        totals = [a + b for a, b in zip(totals, row)]
        pay.append([f"EMP{n:03d}", f"Person {n}", "Ops"] + row)
        hours.append([f"EMP{n:03d}", f"Person {n}", "Ops", 8, 8, 8, 8, 8, 0, 0, 40])
    pay.append(["TOTAL", None, None, None] + totals[1:])
    hours.append(["TOTAL", None, None, 40, 40, 40, 40, 40, 0, 0, 200])
    data = io.BytesIO()
    book.save(data)
    return data.getvalue()


def test_matching_payroll_can_be_released():
    at = run(GOOD, GOOD)
    assert not is_ready(at)
    assert is_ready(approve(at))


# --- Nothing carries over to a new file -------------------------------------------------

def test_approval_is_cleared_when_the_output_changes():
    at = approve(run(GOOD, GOOD))
    assert is_ready(at)
    upload(at, 1, "new.csv", GOOD.replace("Cat Poe", "Cat Poe-Hall"))
    assert not is_ready(at)
    assert "earlier review decisions and approval were cleared" in text(at)


def test_review_decision_is_not_applied_to_another_employee(monkeypatch):
    """Resolve Bob's mismatch, then upload a file where Cat is wrong instead."""
    import streamlit as st

    resolved_keys = set()

    def data_editor(data, key=None, **_):
        # AppTest cannot edit tables, so stand in for a reviewer who resolves Bob only.
        if (data["Employee ID"] == "2").any():
            resolved_keys.add(key)
        if key in resolved_keys:
            data = data.assign(**{"Reviewed": True, "Review Status": "Resolved"})
        return data

    monkeypatch.setattr(st, "data_editor", data_editor)
    at = approve(run(GOOD, HEAD + ANN + BOB.replace("200,1800", "250,1750") + CAT))
    assert is_ready(at)
    upload(at, 1, "new.csv", HEAD + ANN + BOB + CAT.replace("1500,100,1400", "9500,100,9400"))
    assert ("3", "Reconciliation exception") in issues(at)
    assert not is_ready(at)


def test_column_choices_do_not_move_to_a_file_with_other_columns():
    at = run(GOOD, GOOD)
    upload(at, 1, "new.csv", "Employee ID,Employee Name,Gross Pay,Net Pay\n1,Ann Lee,2500,2200\n2,Bob Ray,2000,1800\n3,Cat Poe,1500,1400\n")
    assert metric(at, "Employees with exceptions") == "0"
    assert metric(at, "Net pay variance") == "£0.00"


# --- Checks before release --------------------------------------------------------------

def test_missing_paye_column_blocks_release():
    at = run(GOOD, "Employee ID,Employee Name,Gross Pay,Net Pay\n1,Ann Lee,2500,2200\n2,Bob Ray,2000,1800\n3,Cat Poe,1500,1400\n")
    assert issues(at) == {("", "PAYE not compared")}
    assert not is_ready(approve(at))


def test_negative_pay_leaver_and_large_change_are_flagged():
    at = run(
        HEAD + "1,Ann Lee,100,300,-200,Active\n2,Bob Ray,2000,200,1800,Leaver\n" + CAT,
        "Employee ID,Employee Name,Gross Pay,PAYE,Net Pay\n1,Ann Lee,100,300,-200\n2,Bob Ray,2000,200,1800\n3,Cat Poe,3000,100,2900\n",
    )
    found = issues(at)
    assert {("1", "Negative net pay"), ("2", "Leaver payment"), ("3", "Large pay change")} <= found


# --- Timesheet workbook -----------------------------------------------------------------

def test_workbook_total_row_tax_and_totals():
    at = run(workbook(), workbook(tax_error=100, net_error=200), ("in.xlsx", "out.xlsx"))
    assert metric(at, "Employees checked") == "5"
    assert metric(at, "Net pay variance") == "£200.00"
    assert issues(at) == {("EMP002", "Reconciliation exception"), ("EMP003", "Reconciliation exception")}
    totals = next(f.value for f in at.dataframe if "Payroll Control" in f.value.columns).set_index("Payroll Control")
    assert totals.loc["Gross Pay", "Expected Total"] == "£4,000.00"
    assert totals.loc["PAYE", "Variance"] == "£100.00"


def test_payroll_tab_is_used_wherever_it_sits():
    at = run(workbook(timesheet_first=True), names=("in.xlsx", ""))
    tab = next(s for s in at.selectbox if s.label.startswith("Tab to use"))
    assert tab.value == "Payroll" and set(tab.options) == {"Payroll", "Timesheet"}


def test_dated_timesheet_tab_is_understood():
    at = run(workbook(), names=("in.xlsx", ""))
    next(s for s in at.selectbox if s.label.startswith("Tab to use")).set_value("Timesheet").run()
    assert not at.exception
    assert metric(at, "Source detected") == "Timesheet"
    preview = next(f.value for f in at.dataframe if "Total Hours" in f.value.columns)
    assert list(preview["Total Hours"]) == [40.0] * 5


# --- Reading files ----------------------------------------------------------------------

def test_formatted_amounts_are_read_as_numbers():
    at = run(GOOD, HEAD + '1,Ann Lee,"£2,500.00",300.00,"2,200.00",Active\n' + BOB + CAT)
    assert issues(at) == set()
    at = run(GOOD, HEAD + '1,Ann Lee,"£9,500.00",300,"£9,200.00",Active\n' + BOB + CAT)
    assert metric(at, "Net pay variance") == "£7,000.00"


def test_text_that_is_not_a_number_is_still_flagged():
    at = run(GOOD, HEAD + ANN.replace("2200", "2,20") .replace("2,20,", '"2,20",') + BOB + CAT)
    assert ("1", "Invalid Net Pay") in issues(at)


@pytest.mark.parametrize("data", [
    "Acme Ltd October\n\n" + GOOD,
    GOOD.replace("Ann", "Zoë").encode("cp1252"),
    GOOD.replace(",", ";"),
    GOOD.encode("utf-16"),
])
def test_csv_variations_are_accepted(data):
    assert metric(run(data), "Employees") == "3"


def test_similar_headers_are_not_mistaken_for_pay_fields():
    header = "Employee ID,Employee Name,Net Pay,Employer Pension,Employer NI,Net Pay YTD,Hours,Total Deductions\n"
    at = run(header + "1,Ann Lee,2200,75,90,15000,160,300\n")
    understood = next(s.value for s in at.success if "CARRR understood" in s.value)
    assert understood == "CARRR understood: Employee ID, Employee Name, Net Pay"
    assert "Number columns CARRR did not use" in text(at)


def test_only_real_total_rows_are_left_out():
    at = run("Employee ID,Employee Name,Department,Net Pay\n1,Ann Lee,Ops,10\n,No Id,Total Rewards,20\n,,Grand Total,30\n")
    assert metric(at, "Employees") == "2"
