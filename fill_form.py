#!/usr/bin/env python3
"""Interactive CLI for filling out FRM2717 system access request forms."""

import sys
from datetime import date
from form_filler import fill_form

SYSTEMS = ["email", "sharepoint", "sap", "gas", "solidworks"]
SYSTEM_LABELS = {
    "email": "HistoSonics Email & Outlook Server",
    "sharepoint": "SharePoint",
    "sap": "SAP (ERP)",
    "gas": "GAS (QMS)",
    "solidworks": "SolidWorks (CAD)",
}
APPROVAL_KEYS = ["manager", "is_manager", "sharepoint_admin", "sap_admin",
                 "gas_admin", "solidworks_admin"]
APPROVAL_LABELS = {
    "manager": "User's Manager/Supervisor",
    "is_manager": "IS Manager",
    "sharepoint_admin": "SharePoint Administrator",
    "sap_admin": "SAP Administrator",
    "gas_admin": "GAS Administrator",
    "solidworks_admin": "SolidWorks Administrator",
}


def prompt(label, default=None):
    hint = f" [{default}]" if default is not None else ""
    value = input(f"{label}{hint}: ").strip()
    return value if value else default


def choose(label, options, allow_none=False):
    """Prompt user to pick from a numbered list. Returns the chosen string."""
    print(f"\n{label}")
    start = 0
    if allow_none:
        print("  0. (none)")
        start = 0
    for i, opt in enumerate(options, 1):
        print(f"  {i}. {opt}")

    while True:
        raw = input("Choice: ").strip()
        if allow_none and raw == "0":
            return None
        try:
            idx = int(raw) - 1
            if 0 <= idx < len(options):
                return options[idx]
        except ValueError:
            pass
        print(f"  Please enter a number between {'0' if allow_none else '1'} and {len(options)}.")


def confirm(label, default=True):
    hint = "[Y/n]" if default else "[y/N]"
    raw = input(f"{label} {hint}: ").strip().lower()
    if not raw:
        return default
    return raw in ("y", "yes")


def collect_section_i():
    print("\n--- SECTION I: TYPE OF REQUEST ---")
    role_change = confirm("System Access: Role/Responsibility Change?")
    user_devices = choose(
        "User Devices:",
        ["No Change", "Issue New Equipment", "Equipment Return"],
        allow_none=True,
    )
    return role_change, user_devices


def collect_section_ii():
    print("\n--- SECTION II: AFFECTED USER INFORMATION ---")
    user_name = prompt("User Name")
    user_type = choose("User Type:", ["Regular Employee", "Temp/Contractor/Consultant", "Supplier"])
    position = prompt("Position/Job Title", default="")
    department = prompt("Function/Department", default="")
    manager = prompt("Manager/Supervisor", default="")
    role_description = prompt("Description of User Role(s) / reason for change", default="")
    return user_name, user_type, position, department, manager, role_description


def collect_section_iiia():
    print("\n--- SECTION IIIa: EQUIPMENT CHANGE ---")
    new_devices = prompt("New Devices to be Issued", default="None")
    device_changes = prompt("Device Changes (e.g. software to be added)", default="None")
    devices_returned = prompt("Devices to be Returned", default="None")
    return new_devices, device_changes, devices_returned


def collect_section_iv():
    print("\n--- SECTION IV: SYSTEM ACCESS ---")

    asap = confirm("Change Effective Date: ASAP?", default=True)
    effective_date = None
    if not asap:
        effective_date = prompt("Effective Date (e.g. 2026-05-01)")

    systems = {}
    for key in SYSTEMS:
        label = SYSTEM_LABELS[key]
        from_val = prompt(f"  {label} — From", default="")
        to_val = prompt(f"  {label} — To", default="")
        systems[key] = {"from": from_val, "to": to_val}

    custom_systems = []
    while len(custom_systems) < 2:
        name = prompt("  Custom system name (leave blank to stop)", default="")
        if not name:
            break
        from_val = prompt(f"  {name} — From", default="")
        to_val = prompt(f"  {name} — To", default="")
        custom_systems.append({"name": name, "from": from_val, "to": to_val})

    return asap, effective_date, systems, custom_systems


def _make_timestamp(initials):
    """Combine initials with today's date as 'INITIALS MM/DD/YYYY', or '' if no initials."""
    if not initials:
        return ""
    return f"{initials} {date.today().strftime('%m/%d/%Y')}"


def collect_section_v():
    print("\n--- SECTION V: APPROVALS (optional) ---")
    if not confirm("Fill in approvals now?", default=False):
        return None

    approvals = {}
    options_yn = ["Y", "N"]
    options_ynr = ["Y", "N", "Not Required"]

    initials_defaults = {"is_manager": "MS"}

    for key in APPROVAL_KEYS:
        label = APPROVAL_LABELS[key]
        opts = options_yn if key == "manager" else options_ynr
        value = choose(f"  {label}:", opts, allow_none=True)
        if value is None:
            approvals[key] = None
        else:
            default_initials = initials_defaults.get(key)
            initials = prompt(f"  {label} — Initials", default=default_initials)
            approvals[key] = {"approval": value, "user_timestamp": _make_timestamp(initials)}

    site_owner_name = prompt("  Site Owner name (leave blank to skip)", default="")
    if site_owner_name:
        approval = choose(f"  {site_owner_name} approval:", options_ynr)
        initials = prompt(f"  {site_owner_name} — Initials", default="")
        approvals["site_owner"] = {"name": site_owner_name, "approval": approval,
                                   "user_timestamp": _make_timestamp(initials)}
    else:
        approvals["site_owner"] = None

    custom = None
    name = prompt("  Custom approver name (leave blank to skip)", default="")
    if name:
        approval = choose(f"  {name} approval:", options_ynr)
        initials = prompt(f"  {name} — Initials", default="")
        custom = {"name": name, "approval": approval,
                  "user_timestamp": _make_timestamp(initials)}
    approvals["custom"] = custom

    return approvals


def collect_status():
    return choose(
        "\nStatus:",
        ["Pending Review/Approval", "Approved/In Process", "Completed"],
    )


def main():
    print("=== FRM2717 Form Filler ===")
    ticket_number = prompt("Ticket Number")
    if not ticket_number:
        print("Ticket number is required.")
        sys.exit(1)

    role_change, user_devices = collect_section_i()
    user_name, user_type, position, department, manager, role_desc = collect_section_ii()
    new_devices, device_changes, devices_returned = collect_section_iiia()
    asap, effective_date, systems, custom_systems = collect_section_iv()
    approvals = collect_section_v()
    status = collect_status()

    data = {
        "ticket_number": ticket_number,
        "system_access_role_change": role_change,
        "user_devices": user_devices,
        "user_name": user_name,
        "user_type": user_type,
        "position": position,
        "department": department,
        "manager": manager,
        "role_description": role_desc,
        "new_devices": new_devices,
        "device_changes": device_changes,
        "devices_returned": devices_returned,
        "effective_date_asap": asap,
        "effective_date": effective_date,
        "systems": systems,
        "custom_systems": custom_systems,
        "approvals": approvals,
        "status": status,
    }

    output_path = fill_form(data)
    print(f"\nForm saved to: {output_path}")


if __name__ == "__main__":
    main()
