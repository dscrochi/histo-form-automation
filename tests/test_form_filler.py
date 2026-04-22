import os
from datetime import date
import pytest
from docx import Document
from form_filler import fill_form, get_checkboxes, set_checkbox, set_cell_text

TEMPLATE = "FRM2717.docx"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _w(tag):
    return f"{{{W_NS}}}{tag}"


def is_checked(para, index):
    cb = get_checkboxes(para)[index]
    default_el = cb.find(_w("default"))
    checked_el = cb.find(_w("checked"))
    if checked_el is not None:
        return checked_el.get(_w("val"), "1") != "0"
    if default_el is not None:
        return default_el.get(_w("val"), "0") == "1"
    return False


def sample_data(**overrides):
    data = {
        "ticket_number": "TEST-001",
        "system_access_role_change": True,
        "user_devices": "Issue New Equipment",
        "user_name": "John Doe",
        "user_type": "Regular Employee",
        "position": "Software Engineer",
        "department": "Engineering",
        "manager": "Jane Smith",
        "role_description": "New employee onboarding.",
        "new_devices": "Laptop",
        "device_changes": "None",
        "devices_returned": "None",
        "effective_date_asap": True,
        "effective_date": None,
        "systems": {
            "email": {"from": "", "to": "Standard"},
            "sharepoint": {"from": "", "to": "Read"},
            "sap": {"from": "", "to": ""},
            "gas": {"from": "", "to": ""},
            "solidworks": {"from": "", "to": ""},
        },
        "custom_systems": [],
        "approvals": None,
        "status": "Pending Review/Approval",
    }
    data.update(overrides)
    return data


@pytest.fixture
def doc():
    return Document(TEMPLATE)


# ---------------------------------------------------------------------------
# set_checkbox
# ---------------------------------------------------------------------------

class TestSetCheckbox:
    def test_check_unchecked_checkbox(self, doc):
        # Role/Responsibility Change: unchecked by default
        para = doc.tables[1].rows[0].cells[1].paragraphs[0]
        assert not is_checked(para, 0)
        set_checkbox(para, 0, True)
        assert is_checked(para, 0)

    def test_uncheck_checked_checkbox(self, doc):
        # ASAP is checked by default in the template
        para = doc.tables[4].rows[0].cells[1].paragraphs[0]
        assert is_checked(para, 0)
        set_checkbox(para, 0, False)
        assert not is_checked(para, 0)

    def test_check_by_index_leaves_others_unchanged(self, doc):
        # User Devices: check "Issue New Equipment" (index 1)
        para = doc.tables[1].rows[1].cells[1].paragraphs[0]
        set_checkbox(para, 1, True)
        assert not is_checked(para, 0)
        assert is_checked(para, 1)
        assert not is_checked(para, 2)


# ---------------------------------------------------------------------------
# set_cell_text
# ---------------------------------------------------------------------------

class TestSetCellText:
    def test_set_text_in_empty_cell(self, doc):
        cell = doc.tables[2].rows[0].cells[1]  # User Name
        set_cell_text(cell, "John Doe")
        assert cell.paragraphs[0].text == "John Doe"

    def test_set_text_in_cell_with_existing_content(self, doc):
        cell = doc.tables[3].rows[0].cells[1]  # New Devices (has "None")
        set_cell_text(cell, "Laptop")
        assert cell.paragraphs[0].text == "Laptop"

    def test_set_empty_string(self, doc):
        cell = doc.tables[3].rows[0].cells[1]
        set_cell_text(cell, "")
        assert cell.paragraphs[0].text == ""

    def test_overwrites_previous_set(self, doc):
        cell = doc.tables[2].rows[0].cells[1]
        set_cell_text(cell, "First")
        set_cell_text(cell, "Second")
        assert cell.paragraphs[0].text == "Second"


# ---------------------------------------------------------------------------
# fill_form integration
# ---------------------------------------------------------------------------

class TestFillForm:
    def test_creates_output_file(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(), output_path=out)
        assert os.path.exists(out)

    def test_output_named_by_ticket_number(self, tmp_path):
        out = str(tmp_path / "FRM2717-TICKET-42.docx")
        result = fill_form(sample_data(ticket_number="TICKET-42"), output_path=out)
        assert result == out

    def test_ticket_number_in_table(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(ticket_number="TICKET-42"), output_path=out)
        doc = Document(out)
        assert "TICKET-42" in doc.tables[0].rows[0].cells[1].text

    def test_section_i_system_access_checked(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(system_access_role_change=True), output_path=out)
        doc = Document(out)
        para = doc.tables[1].rows[0].cells[1].paragraphs[0]
        assert is_checked(para, 0)

    def test_section_i_system_access_unchecked(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(system_access_role_change=False), output_path=out)
        doc = Document(out)
        para = doc.tables[1].rows[0].cells[1].paragraphs[0]
        assert not is_checked(para, 0)

    def test_section_i_user_devices_no_change(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(user_devices="No Change"), output_path=out)
        doc = Document(out)
        para = doc.tables[1].rows[1].cells[1].paragraphs[0]
        assert is_checked(para, 0)
        assert not is_checked(para, 1)
        assert not is_checked(para, 2)

    def test_section_i_user_devices_issue_new(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(user_devices="Issue New Equipment"), output_path=out)
        doc = Document(out)
        para = doc.tables[1].rows[1].cells[1].paragraphs[0]
        assert not is_checked(para, 0)
        assert is_checked(para, 1)
        assert not is_checked(para, 2)

    def test_section_i_user_devices_equipment_return(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(user_devices="Equipment Return"), output_path=out)
        doc = Document(out)
        para = doc.tables[1].rows[1].cells[1].paragraphs[0]
        assert not is_checked(para, 0)
        assert not is_checked(para, 1)
        assert is_checked(para, 2)

    def test_section_i_user_devices_none(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(user_devices=None), output_path=out)
        doc = Document(out)
        para = doc.tables[1].rows[1].cells[1].paragraphs[0]
        assert not is_checked(para, 0)
        assert not is_checked(para, 1)
        assert not is_checked(para, 2)

    def test_section_ii_user_name(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(user_name="Alice Tester"), output_path=out)
        doc = Document(out)
        assert "Alice Tester" in doc.tables[2].rows[0].cells[1].text

    def test_section_ii_user_type_regular(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(user_type="Regular Employee"), output_path=out)
        doc = Document(out)
        para = doc.tables[2].rows[1].cells[1].paragraphs[0]
        assert is_checked(para, 0)
        assert not is_checked(para, 1)
        assert not is_checked(para, 2)

    def test_section_ii_user_type_temp(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(user_type="Temp/Contractor/Consultant"), output_path=out)
        doc = Document(out)
        para = doc.tables[2].rows[1].cells[1].paragraphs[0]
        assert not is_checked(para, 0)
        assert is_checked(para, 1)
        assert not is_checked(para, 2)

    def test_section_ii_user_type_supplier(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(user_type="Supplier"), output_path=out)
        doc = Document(out)
        para = doc.tables[2].rows[1].cells[1].paragraphs[0]
        assert not is_checked(para, 0)
        assert not is_checked(para, 1)
        assert is_checked(para, 2)

    def test_section_ii_text_fields(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(
            position="Staff Engineer",
            department="R&D",
            manager="Bob Boss",
            role_description="Needs SAP access.",
        ), output_path=out)
        doc = Document(out)
        t = doc.tables[2]
        assert "Staff Engineer" in t.rows[2].cells[1].text
        assert "R&D" in t.rows[3].cells[1].text
        assert "Bob Boss" in t.rows[4].cells[1].text
        assert "Needs SAP access." in t.rows[5].cells[1].text

    def test_section_iiia_equipment_fields(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(
            new_devices="Laptop, Monitor",
            device_changes="Install VS Code",
            devices_returned="None",
        ), output_path=out)
        doc = Document(out)
        t = doc.tables[3]
        assert "Laptop, Monitor" in t.rows[0].cells[1].text
        assert "Install VS Code" in t.rows[1].cells[1].text
        assert "None" in t.rows[2].cells[1].text

    def test_section_iv_effective_date_asap_default(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(effective_date_asap=True), output_path=out)
        doc = Document(out)
        t = doc.tables[4]
        # Both From and To columns should have ASAP checked
        para_from = t.rows[0].cells[1].paragraphs[0]
        para_to = t.rows[0].cells[2].paragraphs[0]
        assert is_checked(para_from, 0)      # ASAP
        assert not is_checked(para_from, 1)  # Specific Date
        assert is_checked(para_to, 0)
        assert not is_checked(para_to, 1)

    def test_section_iv_effective_date_specific(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(effective_date_asap=False, effective_date="2026-05-01"), output_path=out)
        doc = Document(out)
        t = doc.tables[4]
        para_from = t.rows[0].cells[1].paragraphs[0]
        para_to = t.rows[0].cells[2].paragraphs[0]
        assert not is_checked(para_from, 0)
        assert is_checked(para_from, 1)
        assert not is_checked(para_to, 0)
        assert is_checked(para_to, 1)
        assert "2026-05-01" in t.rows[0].cells[1].text
        assert "2026-05-01" in t.rows[0].cells[2].text

    def test_section_iv_systems(self, tmp_path):
        out = str(tmp_path / "out.docx")
        systems = {
            "email": {"from": "None", "to": "Standard"},
            "sharepoint": {"from": "None", "to": "Read"},
            "sap": {"from": "None", "to": "View Only"},
            "gas": {"from": "", "to": ""},
            "solidworks": {"from": "", "to": ""},
        }
        fill_form(sample_data(systems=systems), output_path=out)
        doc = Document(out)
        t = doc.tables[4]
        assert "None" in t.rows[2].cells[1].text
        assert "Standard" in t.rows[2].cells[2].text
        assert "None" in t.rows[3].cells[1].text
        assert "Read" in t.rows[3].cells[2].text
        assert "None" in t.rows[4].cells[1].text
        assert "View Only" in t.rows[4].cells[2].text

    def test_section_iv_custom_systems(self, tmp_path):
        out = str(tmp_path / "out.docx")
        custom = [
            {"name": "Jira", "from": "None", "to": "Developer"},
        ]
        fill_form(sample_data(custom_systems=custom), output_path=out)
        doc = Document(out)
        t = doc.tables[4]
        assert "Jira" in t.rows[7].cells[0].text
        assert "None" in t.rows[7].cells[1].text
        assert "Developer" in t.rows[7].cells[2].text

    def test_section_iv_two_custom_systems(self, tmp_path):
        out = str(tmp_path / "out.docx")
        custom = [
            {"name": "Jira", "from": "None", "to": "Developer"},
            {"name": "Confluence", "from": "None", "to": "Editor"},
        ]
        fill_form(sample_data(custom_systems=custom), output_path=out)
        doc = Document(out)
        t = doc.tables[4]
        assert "Jira" in t.rows[7].cells[0].text
        assert "Confluence" in t.rows[8].cells[0].text

    def test_section_v_skipped_when_none(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(approvals=None), output_path=out)
        doc = Document(out)
        t = doc.tables[5]
        # All approval checkboxes should remain unchecked
        para = t.rows[1].cells[1].paragraphs[0]
        assert not is_checked(para, 0)
        assert not is_checked(para, 1)

    def test_section_v_manager_approval_y(self, tmp_path):
        out = str(tmp_path / "out.docx")
        approvals = {"manager": {"approval": "Y", "user_timestamp": ""},
                     "is_manager": None, "sharepoint_admin": None,
                     "sap_admin": None, "gas_admin": None, "solidworks_admin": None,
                     "site_owner": None, "custom": None}
        fill_form(sample_data(approvals=approvals), output_path=out)
        doc = Document(out)
        para = doc.tables[5].rows[1].cells[1].paragraphs[0]
        assert is_checked(para, 0)   # Y
        assert not is_checked(para, 1)  # N

    def test_section_v_manager_approval_n(self, tmp_path):
        out = str(tmp_path / "out.docx")
        approvals = {"manager": {"approval": "N", "user_timestamp": ""},
                     "is_manager": None, "sharepoint_admin": None,
                     "sap_admin": None, "gas_admin": None, "solidworks_admin": None,
                     "site_owner": None, "custom": None}
        fill_form(sample_data(approvals=approvals), output_path=out)
        doc = Document(out)
        para = doc.tables[5].rows[1].cells[1].paragraphs[0]
        assert not is_checked(para, 0)
        assert is_checked(para, 1)

    def test_section_v_not_required(self, tmp_path):
        out = str(tmp_path / "out.docx")
        approvals = {"manager": {"approval": "Y", "user_timestamp": ""},
                     "is_manager": {"approval": "Not Required", "user_timestamp": ""},
                     "sharepoint_admin": None,
                     "sap_admin": None, "gas_admin": None, "solidworks_admin": None,
                     "site_owner": None, "custom": None}
        fill_form(sample_data(approvals=approvals), output_path=out)
        doc = Document(out)
        para = doc.tables[5].rows[2].cells[1].paragraphs[0]
        assert not is_checked(para, 0)
        assert not is_checked(para, 1)
        assert is_checked(para, 2)

    def test_section_v_user_timestamp_written(self, tmp_path):
        today = date.today().strftime("%m/%d/%Y")
        out = str(tmp_path / "out.docx")
        approvals = {"manager": {"approval": "Y", "user_timestamp": f"DS {today}"},
                     "is_manager": {"approval": "Not Required", "user_timestamp": f"MS {today}"},
                     "sharepoint_admin": None,
                     "sap_admin": None, "gas_admin": None, "solidworks_admin": None,
                     "site_owner": None, "custom": None}
        fill_form(sample_data(approvals=approvals), output_path=out)
        doc = Document(out)
        t = doc.tables[5]
        assert f"DS {today}" in t.rows[1].cells[2].text
        assert f"MS {today}" in t.rows[2].cells[2].text

    def test_section_v_site_owner_timestamp(self, tmp_path):
        today = date.today().strftime("%m/%d/%Y")
        out = str(tmp_path / "out.docx")
        approvals = {"manager": None, "is_manager": None, "sharepoint_admin": None,
                     "sap_admin": None, "gas_admin": None, "solidworks_admin": None,
                     "site_owner": {"name": "Jane Doe", "approval": "Y",
                                    "user_timestamp": f"JD {today}"},
                     "custom": None}
        fill_form(sample_data(approvals=approvals), output_path=out)
        doc = Document(out)
        assert f"JD {today}" in doc.tables[5].rows[7].cells[2].text

    def test_section_v_custom_approver_timestamp(self, tmp_path):
        today = date.today().strftime("%m/%d/%Y")
        out = str(tmp_path / "out.docx")
        approvals = {"manager": None, "is_manager": None, "sharepoint_admin": None,
                     "sap_admin": None, "gas_admin": None, "solidworks_admin": None,
                     "site_owner": None,
                     "custom": {"name": "IT Director", "approval": "Y",
                                "user_timestamp": f"XX {today}"}}
        fill_form(sample_data(approvals=approvals), output_path=out)
        doc = Document(out)
        assert f"XX {today}" in doc.tables[5].rows[8].cells[2].text

    def test_section_v_site_owner_name_and_approval(self, tmp_path):
        out = str(tmp_path / "out.docx")
        approvals = {"manager": None, "is_manager": None, "sharepoint_admin": None,
                     "sap_admin": None, "gas_admin": None, "solidworks_admin": None,
                     "site_owner": {"name": "Jane Doe", "approval": "Y"},
                     "custom": None}
        fill_form(sample_data(approvals=approvals), output_path=out)
        doc = Document(out)
        t = doc.tables[5]
        assert "Jane Doe" in t.rows[7].cells[0].text
        para = t.rows[7].cells[1].paragraphs[0]
        assert is_checked(para, 0)
        assert not is_checked(para, 1)
        assert not is_checked(para, 2)

    def test_section_v_site_owner_skipped_when_none(self, tmp_path):
        out = str(tmp_path / "out.docx")
        approvals = {"manager": None, "is_manager": None, "sharepoint_admin": None,
                     "sap_admin": None, "gas_admin": None, "solidworks_admin": None,
                     "site_owner": None, "custom": None}
        fill_form(sample_data(approvals=approvals), output_path=out)
        doc = Document(out)
        t = doc.tables[5]
        # Cell [7,0] should retain whatever the template has (not be cleared)
        para = t.rows[7].cells[1].paragraphs[0]
        assert not is_checked(para, 0)
        assert not is_checked(para, 1)

    def test_section_v_custom_approver(self, tmp_path):
        out = str(tmp_path / "out.docx")
        approvals = {"manager": None, "is_manager": None, "sharepoint_admin": None,
                     "sap_admin": None, "gas_admin": None, "solidworks_admin": None,
                     "site_owner": None,
                     "custom": {"name": "IT Director", "approval": "Y"}}
        fill_form(sample_data(approvals=approvals), output_path=out)
        doc = Document(out)
        t = doc.tables[5]
        assert "IT Director" in t.rows[8].cells[0].text
        para = t.rows[8].cells[1].paragraphs[0]
        assert is_checked(para, 0)

    def test_status_pending(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(status="Pending Review/Approval"), output_path=out)
        doc = Document(out)
        para = doc.tables[6].rows[0].cells[0].paragraphs[0]
        assert is_checked(para, 0)
        assert not is_checked(para, 1)
        assert not is_checked(para, 2)

    def test_status_approved(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(status="Approved/In Process"), output_path=out)
        doc = Document(out)
        para = doc.tables[6].rows[0].cells[0].paragraphs[0]
        assert not is_checked(para, 0)
        assert is_checked(para, 1)
        assert not is_checked(para, 2)

    def test_status_completed(self, tmp_path):
        out = str(tmp_path / "out.docx")
        fill_form(sample_data(status="Completed"), output_path=out)
        doc = Document(out)
        para = doc.tables[6].rows[0].cells[0].paragraphs[0]
        assert not is_checked(para, 0)
        assert not is_checked(para, 1)
        assert is_checked(para, 2)
