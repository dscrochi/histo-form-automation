import shutil
from docx import Document

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
TEMPLATE_PATH = "FRM2717.docx"

USER_DEVICES_MAP = {
    "No Change": 0,
    "Issue New Equipment": 1,
    "Equipment Return": 2,
}

USER_TYPE_MAP = {
    "Regular Employee": 0,
    "Temp/Contractor/Consultant": 1,
    "Supplier": 2,
}

SYSTEM_ROWS = {
    "email": 2,
    "sharepoint": 3,
    "sap": 4,
    "gas": 5,
    "solidworks": 6,
}

APPROVAL_ROWS = {
    "manager": 1,
    "is_manager": 2,
    "sharepoint_admin": 3,
    "sap_admin": 4,
    "gas_admin": 5,
    "solidworks_admin": 6,
}

APPROVAL_VALUE_MAP = {"Y": 0, "N": 1, "Not Required": 2}

STATUS_MAP = {
    "Pending Review/Approval": 0,
    "Approved/In Process": 1,
    "Completed": 2,
}


def _w(tag):
    return f"{{{W_NS}}}{tag}"


def get_checkboxes(para):
    """Return all w:checkBox elements in a paragraph."""
    return para._element.findall(f".//{_w('checkBox')}")


def set_checkbox(para, index, checked):
    """Set the nth checkbox in para to checked (True) or unchecked (False)."""
    cb = get_checkboxes(para)[index]
    val = "1" if checked else "0"
    checked_el = cb.find(_w("checked"))
    default_el = cb.find(_w("default"))
    if checked_el is not None:
        checked_el.set(_w("val"), val)
    elif default_el is not None:
        default_el.set(_w("val"), val)


def set_cell_text(cell, text):
    """Set the first paragraph text of a cell, preserving run formatting."""
    para = cell.paragraphs[0]
    if para.runs:
        para.runs[0].text = text
        for run in para.runs[1:]:
            run.text = ""
    else:
        para.add_run(text)


def _replace_text_in_para(para, old, new):
    """Replace a substring in any w:t element within a paragraph."""
    for t_el in para._element.findall(f".//{_w('t')}"):
        if old in (t_el.text or ""):
            t_el.text = t_el.text.replace(old, new)


def fill_form(data, template_path=TEMPLATE_PATH, output_path=None):
    """Fill the form template with data, save to output_path, and return the path."""
    if output_path is None:
        output_path = f"FRM2717-{data['ticket_number']}.docx"
    shutil.copy(template_path, output_path)
    doc = Document(output_path)

    _fill_ticket(doc, data)
    _fill_section_i(doc, data)
    _fill_section_ii(doc, data)
    _fill_section_iiia(doc, data)
    _fill_section_iv(doc, data)
    _fill_section_v(doc, data)
    _fill_status(doc, data)

    doc.save(output_path)
    return output_path


def _fill_ticket(doc, data):
    set_cell_text(doc.tables[0].rows[0].cells[1], data["ticket_number"])


def _fill_section_i(doc, data):
    t = doc.tables[1]

    para = t.rows[0].cells[1].paragraphs[0]
    set_checkbox(para, 0, bool(data.get("system_access_role_change")))

    para = t.rows[1].cells[1].paragraphs[0]
    choice = data.get("user_devices")
    for name, idx in USER_DEVICES_MAP.items():
        set_checkbox(para, idx, choice == name)


def _fill_section_ii(doc, data):
    t = doc.tables[2]

    set_cell_text(t.rows[0].cells[1], data.get("user_name", ""))

    para = t.rows[1].cells[1].paragraphs[0]
    user_type = data.get("user_type")
    for name, idx in USER_TYPE_MAP.items():
        set_checkbox(para, idx, user_type == name)

    set_cell_text(t.rows[2].cells[1], data.get("position", ""))
    set_cell_text(t.rows[3].cells[1], data.get("department", ""))
    set_cell_text(t.rows[4].cells[1], data.get("manager", ""))
    set_cell_text(t.rows[5].cells[1], data.get("role_description", ""))


def _fill_section_iiia(doc, data):
    t = doc.tables[3]
    set_cell_text(t.rows[0].cells[1], data.get("new_devices", "None"))
    set_cell_text(t.rows[1].cells[1], data.get("device_changes", "None"))
    set_cell_text(t.rows[2].cells[1], data.get("devices_returned", "None"))


def _fill_section_iv(doc, data):
    t = doc.tables[4]
    asap = data.get("effective_date_asap", True)
    date_str = data.get("effective_date") or ""

    for col in (1, 2):
        para = t.rows[0].cells[col].paragraphs[0]
        set_checkbox(para, 0, asap)
        set_checkbox(para, 1, not asap)
        if not asap and date_str:
            _replace_text_in_para(para, "______________", date_str)

    systems = data.get("systems", {})
    for key, row_idx in SYSTEM_ROWS.items():
        system = systems.get(key, {})
        set_cell_text(t.rows[row_idx].cells[1], system.get("from", ""))
        set_cell_text(t.rows[row_idx].cells[2], system.get("to", ""))

    for i, custom in enumerate(data.get("custom_systems", [])):
        row_idx = 7 + i
        if row_idx > 8:
            break
        set_cell_text(t.rows[row_idx].cells[0], custom.get("name", ""))
        set_cell_text(t.rows[row_idx].cells[1], custom.get("from", ""))
        set_cell_text(t.rows[row_idx].cells[2], custom.get("to", ""))


def _fill_section_v(doc, data):
    approvals = data.get("approvals")
    if not approvals:
        return

    t = doc.tables[5]

    for key, row_idx in APPROVAL_ROWS.items():
        entry = approvals.get(key)
        if entry is None:
            continue
        para = t.rows[row_idx].cells[1].paragraphs[0]
        target_idx = APPROVAL_VALUE_MAP.get(entry["approval"])
        if target_idx is not None:
            for i in range(len(get_checkboxes(para))):
                set_checkbox(para, i, i == target_idx)
        user_timestamp = entry.get("user_timestamp", "")
        if user_timestamp:
            set_cell_text(t.rows[row_idx].cells[2], user_timestamp)

    site_owner = approvals.get("site_owner")
    if site_owner:
        set_cell_text(t.rows[7].cells[0], site_owner["name"])
        para = t.rows[7].cells[1].paragraphs[0]
        target_idx = APPROVAL_VALUE_MAP.get(site_owner["approval"])
        if target_idx is not None:
            for i in range(len(get_checkboxes(para))):
                set_checkbox(para, i, i == target_idx)
        user_timestamp = site_owner.get("user_timestamp", "")
        if user_timestamp:
            set_cell_text(t.rows[7].cells[2], user_timestamp)

    custom = approvals.get("custom")
    if custom:
        set_cell_text(t.rows[8].cells[0], custom["name"])
        para = t.rows[8].cells[1].paragraphs[0]
        target_idx = APPROVAL_VALUE_MAP.get(custom["approval"])
        if target_idx is not None:
            for i in range(len(get_checkboxes(para))):
                set_checkbox(para, i, i == target_idx)
        user_timestamp = custom.get("user_timestamp", "")
        if user_timestamp:
            set_cell_text(t.rows[8].cells[2], user_timestamp)


def _fill_status(doc, data):
    para = doc.tables[6].rows[0].cells[0].paragraphs[0]
    status = data.get("status")
    target_idx = STATUS_MAP.get(status)
    if target_idx is not None:
        for i in range(3):
            set_checkbox(para, i, i == target_idx)
