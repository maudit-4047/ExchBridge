import html
import re
import xml.etree.ElementTree as ET


def _html_to_plain_text(raw: str) -> str:
    """Convert Exchange HTML/RTF-converted body text into clean plain text for Graph personalNotes."""
    if not raw:
        return ""
    text = str(raw).strip()
    if not text:
        return ""
    if not re.search(r"<[a-zA-Z!/][^>]*>", text):
        return html.unescape(text).strip()

    # Strip head, style, script, and HTML comments
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    text = re.sub(r"<(head|style|script)\b[^>]*>.*?</\1>", "", text, flags=re.I | re.S)
    # Convert block/line tags into newlines before stripping remaining tags
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.I)
    text = re.sub(r"</?(p|div|tr|li|h[1-6])\b[^>]*>", "\n", text, flags=re.I)
    text = re.sub(r"<[^>]+>", "", text)
    text = html.unescape(text).replace("\xa0", " ")
    # Normalize whitespace per line and collapse excessive blank lines
    lines = [line.strip() for line in text.replace("\r\n", "\n").replace("\r", "\n").split("\n")]
    out = re.sub(r"\n{3,}", "\n\n", "\n".join(lines)).strip()
    return out


_MONTH_MAP = {
    "january": 1,
    "february": 2,
    "march": 3,
    "april": 4,
    "may": 5,
    "june": 6,
    "july": 7,
    "august": 8,
    "september": 9,
    "october": 10,
    "november": 11,
    "december": 12,
}

_WEEK_INDEX_MAP = {
    "first": "first",
    "second": "second",
    "third": "third",
    "fourth": "fourth",
    "last": "last",
}

_DAY_EXPANSION = {
    "day": ["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"],
    "weekday": ["monday", "tuesday", "wednesday", "thursday", "friday"],
    "weekendday": ["saturday", "sunday"],
}


def _to_iso(dt_val) -> str:
    if not dt_val:
        return ""
    if hasattr(dt_val, "isoformat"):
        return dt_val.isoformat()
    return str(dt_val)


def _to_date_str(dt_val) -> str:
    if not dt_val:
        return ""
    if hasattr(dt_val, "strftime"):
        return dt_val.strftime("%Y-%m-%d")
    s = str(dt_val)
    return s[:10] if len(s) >= 10 else s


def parse_category_list_xml(xml_payload) -> list[dict]:
    """
    Parses Exchange EWS CategoryList XML into Microsoft Graph outlookCategory dicts:
    [{"displayName": "...", "color": "preset0"|"none"}, ...].
    """
    if not xml_payload:
        return []

    if isinstance(xml_payload, (bytes, bytearray)):
        raw_text = xml_payload.decode("utf-8-sig", errors="replace")
    else:
        raw_text = str(xml_payload)

    raw_text = raw_text.lstrip("\ufeff").strip()
    if not raw_text:
        return []

    root = ET.fromstring(raw_text)
    categories = []
    seen = set()
    for elem in root.iter():
        tag = elem.tag.split("}")[-1].lower()
        if tag != "category":
            continue
        name = (elem.attrib.get("name") or "").strip()
        if not name or name.lower() in seen:
            continue
        seen.add(name.lower())

        raw_color = (elem.attrib.get("color") or "").strip()
        color_name = "none"
        try:
            c_idx = int(raw_color)
            if 0 <= c_idx <= 24:
                color_name = f"preset{c_idx}"
        except (TypeError, ValueError):
            color_name = "none"

        categories.append({"displayName": name, "color": color_name})

    return categories


def _expand_days(day_value) -> list[str]:
    if not day_value:
        return []
    raw_items = day_value if isinstance(day_value, (list, tuple, set)) else [day_value]
    days = []
    for item in raw_items:
        clean = str(item).strip().lower()
        if clean in _DAY_EXPANSION:
            for d in _DAY_EXPANSION[clean]:
                if d not in days:
                    days.append(d)
        elif clean in (
            "sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"
        ) and clean not in days:
            days.append(clean)
    return days


def ews_recurrence_to_graph(rec_obj, default_tz: str = "UTC") -> dict | None:
    """Translates an exchangelib Recurrence object into Microsoft Graph patternedRecurrence."""
    if not rec_obj:
        return None
    pattern_obj = getattr(rec_obj, "pattern", None)
    boundary_obj = getattr(rec_obj, "boundary", None)
    if not pattern_obj or not boundary_obj:
        return None

    cls_name = type(pattern_obj).__name__
    graph_pattern = {"interval": max(1, int(getattr(pattern_obj, "interval", 1) or 1))}

    if cls_name == "DailyPattern":
        graph_pattern["type"] = "daily"
    elif cls_name == "WeeklyPattern":
        days = _expand_days(getattr(pattern_obj, "weekdays", None))
        if not days:
            return None
        graph_pattern["type"] = "weekly"
        graph_pattern["daysOfWeek"] = days
        fdow = str(getattr(pattern_obj, "first_day_of_week", None) or "sunday").strip().lower()
        if fdow in ("sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"):
            graph_pattern["firstDayOfWeek"] = fdow
        else:
            graph_pattern["firstDayOfWeek"] = "sunday"
    elif cls_name == "AbsoluteMonthlyPattern":
        dom = getattr(pattern_obj, "day_of_month", None)
        if not dom:
            return None
        graph_pattern["type"] = "absoluteMonthly"
        graph_pattern["dayOfMonth"] = int(dom)
    elif cls_name == "RelativeMonthlyPattern":
        days = _expand_days(getattr(pattern_obj, "weekday", None))
        idx = _WEEK_INDEX_MAP.get(str(getattr(pattern_obj, "week_number", "") or "").strip().lower())
        if not days or not idx:
            return None
        graph_pattern["type"] = "relativeMonthly"
        graph_pattern["daysOfWeek"] = days
        graph_pattern["index"] = idx
    elif cls_name == "AbsoluteYearlyPattern":
        dom = getattr(pattern_obj, "day_of_month", None)
        month_raw = getattr(pattern_obj, "month", None)
        month_num = int(month_raw) if isinstance(month_raw, int) else _MONTH_MAP.get(str(month_raw or "").strip().lower())
        if not dom or not month_num:
            return None
        graph_pattern["type"] = "absoluteYearly"
        graph_pattern["dayOfMonth"] = int(dom)
        graph_pattern["month"] = month_num
    elif cls_name == "RelativeYearlyPattern":
        days = _expand_days(getattr(pattern_obj, "weekday", None))
        idx = _WEEK_INDEX_MAP.get(str(getattr(pattern_obj, "week_number", "") or "").strip().lower())
        month_raw = getattr(pattern_obj, "month", None)
        month_num = int(month_raw) if isinstance(month_raw, int) else _MONTH_MAP.get(str(month_raw or "").strip().lower())
        if not days or not idx or not month_num:
            return None
        graph_pattern["type"] = "relativeYearly"
        graph_pattern["daysOfWeek"] = days
        graph_pattern["index"] = idx
        graph_pattern["month"] = month_num
    else:
        return None

    b_name = type(boundary_obj).__name__
    start_date = _to_date_str(getattr(boundary_obj, "start", None))
    if not start_date:
        return None

    graph_range = {
        "startDate": start_date,
        "recurrenceTimeZone": default_tz or "UTC",
    }
    if b_name == "EndDatePattern":
        end_date = _to_date_str(getattr(boundary_obj, "end", None))
        if not end_date:
            return None
        graph_range["type"] = "endDate"
        graph_range["endDate"] = end_date
    elif b_name == "NumberedPattern":
        num = int(getattr(boundary_obj, "number", 0) or 0)
        if num <= 0:
            return None
        graph_range["type"] = "numbered"
        graph_range["numberOfOccurrences"] = num
    elif b_name == "NoEndPattern":
        graph_range["type"] = "noEnd"
    else:
        return None

    return {"pattern": graph_pattern, "range": graph_range}


def _format_mailbox_label(mailbox_obj) -> str:
    if not mailbox_obj:
        return ""
    inner = getattr(mailbox_obj, "mailbox", None) or mailbox_obj
    name = (getattr(inner, "name", None) or "").strip()
    addr = (getattr(inner, "email_address", None) or "").strip()
    if name and addr and name.lower() != addr.lower():
        return f"{name} <{addr}>"
    return addr or name


def build_event_data_from_ews(item, default_tz: str = "UTC") -> dict:
    """Extracts event payload dictionary including categories, recurrence, and safe attendee text."""
    from datetime import timedelta

    start_dt = getattr(item, "start", None)
    end_dt = getattr(item, "end", None)
    start_iso = _to_iso(start_dt)
    end_iso = _to_iso(end_dt)
    if start_dt and not end_dt and hasattr(start_dt, "__add__"):
        end_iso = _to_iso(start_dt + timedelta(hours=1))

    tz_name = getattr(getattr(item, "_start_timezone", None), "ms_id", None) or default_tz or "UTC"
    show_as_map = {
        "free": "free",
        "tentative": "tentative",
        "busy": "busy",
        "oof": "oof",
        "workingelsewhere": "workingElsewhere",
        "nodata": "unknown",
    }
    sens_map = {"normal": "normal", "personal": "personal", "private": "private", "confidential": "confidential"}

    organizer = _format_mailbox_label(getattr(item, "organizer", None))
    required = [_format_mailbox_label(a) for a in (getattr(item, "required_attendees", None) or [])]
    optional = [_format_mailbox_label(a) for a in (getattr(item, "optional_attendees", None) or [])]
    resources = [_format_mailbox_label(a) for a in (getattr(item, "resources", None) or [])]

    show_as_raw = str(getattr(item, "legacy_free_busy_status", "") or "").strip().lower()
    sens_raw = str(getattr(item, "sensitivity", "") or "").strip().lower()
    rec_graph = ews_recurrence_to_graph(getattr(item, "recurrence", None), default_tz=tz_name)

    return {
        "subject": getattr(item, "subject", None) or "No Subject",
        "body": getattr(item, "body", None) or getattr(item, "text_body", None) or "",
        "start_iso": start_iso,
        "end_iso": end_iso,
        "timezone": tz_name,
        "location": getattr(item, "location", None) or "",
        "is_all_day": bool(getattr(item, "is_all_day", False)),
        "categories": list(getattr(item, "categories", None) or []),
        "show_as": show_as_map.get(show_as_raw),
        "sensitivity": sens_map.get(sens_raw),
        "is_reminder_on": getattr(item, "reminder_is_set", None),
        "reminder_minutes": getattr(item, "reminder_minutes_before_start", None),
        "organizer": organizer,
        "required_attendees": [x for x in required if x],
        "optional_attendees": [x for x in optional if x],
        "resources": [x for x in resources if x],
        "recurrence": rec_graph,
    }


def build_contact_data_from_ews(item) -> dict:
    """Extracts contact payload dictionary including Outlook categories and DL members."""
    first_name = getattr(item, "given_name", None) or ""
    last_name = getattr(item, "surname", None) or ""
    company = getattr(item, "company_name", None) or ""
    job_title = getattr(item, "job_title", None) or ""
    department = getattr(item, "department", None) or ""
    office_location = getattr(item, "office", None) or ""

    mobile_phone = ""
    business_phones = []
    home_phones = []
    for p in getattr(item, "phone_numbers", None) or []:
        label = getattr(p, "label", "") or getattr(p, "type", "")
        if isinstance(p, str):
            p_num = p.strip()
        else:
            raw_num = getattr(p, "phone_number", None) or getattr(p, "number", None) or ""
            p_num = str(raw_num).strip()
        if not p_num or p_num.lower() == "none" or p_num.startswith("PhoneNumber("):
            continue
        if label in ("MobilePhone", "CellPhone", "Mobile"):
            mobile_phone = p_num
        elif label in ("HomePhone", "HomePhone2"):
            home_phones.append(p_num)
        else:
            business_phones.append(p_num)

    business_phones = list(dict.fromkeys(p.strip() for p in business_phones if p and p.strip()))
    home_phones = list(dict.fromkeys(p.strip() for p in home_phones if p and p.strip()))

    emails = []
    for e in getattr(item, "email_addresses", None) or []:
        em = getattr(e, "email", "") or getattr(e, "email_address", "")
        if em and em not in emails:
            emails.append(em)

    notes = ""
    body_val = getattr(item, "text_body", None) or getattr(item, "notes", None) or getattr(item, "body", None)
    if body_val:
        notes = _html_to_plain_text(str(body_val))

    extra_phones = business_phones[2:] + home_phones[2:]
    if extra_phones:
        extra_line = "Additional Phones: " + ", ".join(extra_phones)
        notes = f"{notes}\n\n{extra_line}".strip() if notes else extra_line
    business_phones = business_phones[:2]
    home_phones = home_phones[:2]

    members = getattr(item, "members", None)
    if members:
        member_lines = [_format_mailbox_label(m) for m in members]
        member_lines = [line for line in member_lines if line]
        if member_lines:
            members_text = "Group Members:\n" + "\n".join(f"- {line}" for line in member_lines)
            notes = f"{notes}\n\n{members_text}".strip() if notes else members_text

    disp_name = (
        getattr(item, "display_name", None)
        or f"{first_name} {last_name}".strip()
        or getattr(item, "subject", None)
        or company
        or (emails[0] if emails else None)
        or mobile_phone
        or (business_phones[0] if business_phones else None)
        or "Contact"
    )

    return {
        "first_name": first_name,
        "last_name": last_name,
        "display_name": disp_name,
        "company_name": company,
        "job_title": job_title,
        "department": department,
        "office_location": office_location,
        "mobile_phone": mobile_phone,
        "business_phones": business_phones,
        "home_phones": home_phones,
        "emails": emails,
        "personal_notes": notes,
        "categories": list(getattr(item, "categories", None) or []),
    }


def build_task_data_from_ews(item, default_tz: str = "UTC") -> dict:
    """Extracts Exchange EWS Task fields for Microsoft Graph To Do creation."""
    return {
        "title": getattr(item, "subject", None) or "Untitled Task",
        "body": getattr(item, "body", None) or getattr(item, "text_body", None) or "",
        "importance": str(getattr(item, "importance", None) or "Normal"),
        "status": str(getattr(item, "status", None) or "NotStarted"),
        "start_iso": _to_iso(getattr(item, "start_date", None)),
        "due_iso": _to_iso(getattr(item, "due_date", None)),
        "completed_iso": _to_iso(getattr(item, "complete_date", None)),
        "is_reminder_on": bool(getattr(item, "reminder_is_set", False)),
        "reminder_iso": _to_iso(getattr(item, "reminder_due_by", None)),
        "timezone": default_tz or "UTC",
        "categories": list(getattr(item, "categories", None) or []),
    }


def _clean_str_list(values) -> list[str]:
    if not values:
        return []
    return [str(v).strip() for v in values if v is not None and str(v).strip()]


def _extract_rule_recipients(addr_list) -> tuple[list[dict], list[str]]:
    """
    Splits EWS Address objects into valid Graph recipient objects (with '@')
    and fallback display-name strings when an internal EX address lacks '@'.
    """
    valid = []
    fallback_names = []
    for entry in addr_list or []:
        name = (getattr(entry, "name", None) or "").strip()
        addr = (getattr(entry, "email_address", None) or "").strip()
        if "@" in addr:
            valid.append({"emailAddress": {"name": name or addr, "address": addr}})
        elif name:
            fallback_names.append(name)
        elif addr:
            fallback_names.append(addr)
    return valid, fallback_names


def _translate_rule_predicates(pred_obj) -> dict:
    if not pred_obj:
        return {}
    out = {}

    str_mappings = [
        ("categories", "categories"),
        ("contains_body_strings", "bodyContains"),
        ("contains_header_strings", "headerContains"),
        ("contains_recipient_strings", "recipientContains"),
        ("contains_sender_strings", "senderContains"),
        ("contains_subject_or_body_strings", "bodyOrSubjectContains"),
        ("contains_subject_strings", "subjectContains"),
    ]
    for src_attr, dst_key in str_mappings:
        vals = _clean_str_list(getattr(pred_obj, src_attr, None))
        if vals:
            out[dst_key] = vals

    bool_mappings = [
        ("has_attachments", "hasAttachments"),
        ("is_approval_request", "isApprovalRequest"),
        ("is_automatic_forward", "isAutomaticForward"),
        ("is_automatic_reply", "isAutomaticReceipt"),
        ("is_encrypted", "isEncrypted"),
        ("is_meeting_request", "isMeetingRequest"),
        ("is_meeting_response", "isMeetingResponse"),
        ("is_ndr", "isNonDeliveryReport"),
        ("is_permission_controlled", "isPermissionControlled"),
        ("is_signed", "isSigned"),
        ("is_voicemail", "isVoicemail"),
        ("not_sent_to_me", "notSentToMe"),
        ("sent_cc_me", "sentCcMe"),
        ("sent_only_to_me", "sentOnlyToMe"),
    ]
    for src_attr, dst_key in bool_mappings:
        val = getattr(pred_obj, src_attr, None)
        if val is True:
            out[dst_key] = True

    from_valid, from_names = _extract_rule_recipients(getattr(pred_obj, "from_addresses", None))
    if from_valid:
        out["fromAddresses"] = from_valid
    if from_names:
        out["senderContains"] = list(dict.fromkeys((out.get("senderContains") or []) + from_names))

    to_valid, to_names = _extract_rule_recipients(getattr(pred_obj, "sent_to_addresses", None))
    if to_valid:
        out["sentToAddresses"] = to_valid
    if to_names:
        out["recipientContains"] = list(dict.fromkeys((out.get("recipientContains") or []) + to_names))

    imp = getattr(pred_obj, "importance", None)
    if imp and str(imp).strip().lower() in ("low", "normal", "high"):
        out["importance"] = str(imp).strip().lower()

    sens = getattr(pred_obj, "sensitivity", None)
    if sens and str(sens).strip().lower() in ("normal", "personal", "private", "confidential"):
        out["sensitivity"] = str(sens).strip().lower()

    size_obj = getattr(pred_obj, "within_size_range", None)
    if size_obj:
        size_dict = {}
        if getattr(size_obj, "minimum_size", None) is not None:
            size_dict["minimumSize"] = int(size_obj.minimum_size)
        if getattr(size_obj, "maximum_size", None) is not None:
            size_dict["maximumSize"] = int(size_obj.maximum_size)
        if size_dict:
            out["withinSizeRange"] = size_dict

    return out


def _resolve_rule_folder_id(target_folder_obj, folder_id_map: dict, resolve_well_known_fn=None) -> str | None:
    if not target_folder_obj:
        return None
    f_obj = getattr(target_folder_obj, "folder_id", None)
    ews_id = getattr(f_obj, "id", None) if f_obj else None
    if ews_id and folder_id_map and ews_id in folder_id_map:
        return folder_id_map[ews_id]

    dist_obj = getattr(target_folder_obj, "distinguished_folder_id", None)
    dist_id = getattr(dist_obj, "id", None) if dist_obj else None
    if dist_id and resolve_well_known_fn:
        return resolve_well_known_fn(str(dist_id).strip().lower())
    return None


def ews_rule_to_graph(rule_obj, folder_id_map: dict = None, resolve_well_known_fn=None) -> dict | None:
    """
    Translates an Exchange EWS Rule into Microsoft Graph messageRule payload dict:
    {"displayName", "sequence", "is_enabled", "conditions", "exceptions", "actions"}.
    Returns None when rule is broken or contains zero translatable actions.
    """
    if getattr(rule_obj, "is_not_supported", False) or getattr(rule_obj, "is_in_error", False):
        return None

    display_name = (getattr(rule_obj, "display_name", None) or getattr(rule_obj, "name", None) or "").strip()
    if not display_name:
        display_name = "Migrated Rule"

    conditions = _translate_rule_predicates(getattr(rule_obj, "conditions", None))
    exceptions = _translate_rule_predicates(getattr(rule_obj, "exceptions", None))

    act_obj = getattr(rule_obj, "actions", None)
    actions = {}
    if act_obj:
        assign_cats = _clean_str_list(getattr(act_obj, "assign_categories", None))
        if assign_cats:
            actions["assignCategories"] = assign_cats

        move_id = _resolve_rule_folder_id(getattr(act_obj, "move_to_folder", None), folder_id_map, resolve_well_known_fn)
        if move_id:
            actions["moveToFolder"] = move_id

        copy_id = _resolve_rule_folder_id(getattr(act_obj, "copy_to_folder", None), folder_id_map, resolve_well_known_fn)
        if copy_id:
            actions["copyToFolder"] = copy_id

        if getattr(act_obj, "delete", None) is True:
            actions["delete"] = True
        if getattr(act_obj, "permanent_delete", None) is True:
            actions["permanentDelete"] = True
        if getattr(act_obj, "mark_as_read", None) is True:
            actions["markAsRead"] = True

        mark_imp = getattr(act_obj, "mark_importance", None)
        if mark_imp and str(mark_imp).strip().lower() in ("low", "normal", "high"):
            actions["markImportance"] = str(mark_imp).strip().lower()

        fwd_to, _ = _extract_rule_recipients(getattr(act_obj, "forward_to_recipients", None))
        if fwd_to:
            actions["forwardTo"] = fwd_to

        fwd_att, _ = _extract_rule_recipients(getattr(act_obj, "forward_as_attachment_to_recipients", None))
        if fwd_att:
            actions["forwardAsAttachmentTo"] = fwd_att

        redir, _ = _extract_rule_recipients(getattr(act_obj, "redirect_to_recipients", None))
        if redir:
            actions["redirectTo"] = redir

        if getattr(act_obj, "stop_processing_rules", None) is True:
            actions["stopProcessingRules"] = True

    if not actions:
        return None

    return {
        "displayName": display_name,
        "sequence": max(1, int(getattr(rule_obj, "priority", 1) or 1)),
        "is_enabled": bool(getattr(rule_obj, "is_enabled", True)),
        "conditions": conditions,
        "exceptions": exceptions,
        "actions": actions,
    }
