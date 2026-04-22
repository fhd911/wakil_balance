from __future__ import annotations

from dataclasses import dataclass

from django.contrib.auth import get_user_model
from django.db import transaction
from django.utils import timezone
from openpyxl import load_workbook

from .models import (
    Agent,
    AgentGender,
    AgentImportRow,
    AgentSourceType,
    AgentTransferState,
    ExternalAgentImportRow,
    ExternalAgentSupply,
    ImportBatch,
    ImportBatchStatus,
    ImportBatchType,
    School,
    SchoolBalanceImportRow,
    SchoolIndependenceStatus,
    SchoolStatus,
    SchoolUnit,
    Sector,
    TransferAction,
    TransferActionLog,
    TransferActionStatus,
    TransferActionType,
)

User = get_user_model()


@dataclass
class ServiceResult:
    ok: bool
    message: str
    obj: object | None = None


def _clean_str(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _to_int(value, default=0) -> int:
    if value in (None, "", "None"):
        return default
    try:
        return int(float(str(value).strip()))
    except Exception:
        return default


def _to_decimal(value, default=None):
    if value in (None, "", "None"):
        return default
    try:
        return round(float(str(value).strip()), 2)
    except Exception:
        return default


def _find_header_index(header_map: dict[str, int], *candidates: str) -> int | None:
    for name in candidates:
        if name in header_map:
            return header_map[name]
    return None


def _get_cell(row, idx: int | None) -> str:
    if idx is None:
        return ""
    if idx >= len(row):
        return ""
    return _clean_str(row[idx])


def _build_full_name(*parts: str) -> str:
    return " ".join([p.strip() for p in parts if _clean_str(p)]).strip()


def _normalize_mobile(value: str) -> str:
    value = _clean_str(value)
    if not value:
        return ""
    value = value.replace(" ", "").replace("-", "")
    if value.endswith(".0"):
        value = value[:-2]
    return value


def _normalize_email(value: str) -> str:
    return _clean_str(value).lower()


def _normalize_independence_status(value: str) -> str:
    value = _clean_str(value)

    mapping = {
        "مستقل": SchoolIndependenceStatus.INDEPENDENT,
        "مستقلة": SchoolIndependenceStatus.INDEPENDENT,
        "مشترك أساسي": SchoolIndependenceStatus.SHARED_PRIMARY,
        "مشترك اساسي": SchoolIndependenceStatus.SHARED_PRIMARY,
        "أساسي": SchoolIndependenceStatus.SHARED_PRIMARY,
        "اساسي": SchoolIndependenceStatus.SHARED_PRIMARY,
        "مشترك ملحق": SchoolIndependenceStatus.SHARED_ATTACHED,
        "ملحق": SchoolIndependenceStatus.SHARED_ATTACHED,
    }
    return mapping.get(value, SchoolIndependenceStatus.INDEPENDENT)


def _normalize_gender(value: str) -> str:
    text = _clean_str(value)
    if not text:
        return ""

    normalized = (
        text.replace("أ", "ا")
        .replace("إ", "ا")
        .replace("آ", "ا")
        .replace("ة", "ه")
        .strip()
        .lower()
    )

    female_values = {
        "بنات",
        "بنت",
        "اناث",
        "female",
        "f",
    }

    male_values = {
        "بنين",
        "ذكر",
        "ذكور",
        "male",
        "m",
    }

    if normalized in female_values:
        return AgentGender.FEMALE

    if normalized in male_values:
        return AgentGender.MALE

    if "بنات" in normalized or "اناث" in normalized:
        return AgentGender.FEMALE

    if "بنين" in normalized or "ذكور" in normalized or "ذكر" in normalized:
        return AgentGender.MALE

    return ""


def get_or_create_sector_by_name(name: str) -> Sector:
    name = _clean_str(name)
    sector, _ = Sector.objects.get_or_create(name=name or "غير محدد")
    return sector


def _status_from_balance(balance: int) -> str:
    if balance > 0:
        return SchoolStatus.SURPLUS
    if balance < 0:
        return SchoolStatus.DEFICIT
    return SchoolStatus.BALANCED


def _sync_schools_from_unit(unit: SchoolUnit) -> None:
    schools = School.objects.filter(school_unit=unit)
    unit_status = _status_from_balance(unit.balance)

    if getattr(unit, "status", None) != unit_status:
        unit.status = unit_status
        unit.save(update_fields=["status", "updated_at"])

    for school in schools:
        school.balance = unit.balance
        school.needed_agents_count = unit.balance
        school.status = unit_status
        school.save(update_fields=["balance", "needed_agents_count", "status", "updated_at"])


def _resolve_unit_identity(
    *,
    independence_status: str,
    school_name: str,
    ministry_number: str,
    parent_school_name: str,
    parent_school_ministry_number: str,
) -> tuple[str, str, str]:
    if independence_status == SchoolIndependenceStatus.INDEPENDENT:
        return ministry_number, school_name, ministry_number

    if independence_status == SchoolIndependenceStatus.SHARED_PRIMARY:
        return ministry_number, school_name, ministry_number

    primary_code = parent_school_ministry_number or ""
    if not primary_code:
        primary_code = f"ATTACHED::{parent_school_name or school_name}"

    unit_name = parent_school_name or school_name
    return primary_code, unit_name, parent_school_ministry_number or ""


def _delete_all_transfer_history() -> None:
    TransferActionLog.objects.all().delete()
    TransferAction.objects.all().delete()


def _delete_all_agents() -> None:
    _delete_all_transfer_history()
    Agent.objects.all().delete()
    ExternalAgentSupply.objects.all().delete()


def _delete_all_school_domain() -> None:
    _delete_all_agents()
    School.objects.all().delete()
    SchoolUnit.objects.all().delete()


def _apply_import_mode_for_school_data(batch: ImportBatch) -> None:
    mode = batch.mode

    if mode == "rebuild":
        _delete_all_school_domain()
    elif mode == "replace":
        pass
    elif mode == "append":
        pass


def _apply_import_mode_for_agent_data(batch: ImportBatch) -> None:
    mode = batch.mode

    if mode == "rebuild":
        _delete_all_agents()
    elif mode == "replace":
        _delete_all_agents()
    elif mode == "append":
        pass


def _apply_import_mode_for_external_agent_data(batch: ImportBatch) -> None:
    mode = batch.mode

    if mode in {"rebuild", "replace"}:
        ExternalAgentSupply.objects.all().delete()
    elif mode == "append":
        pass


def _filter_by_optional_sector(qs, sector_name: str):
    sector_name = _clean_str(sector_name)
    if sector_name:
        return qs.filter(sector__name=sector_name)
    return qs


def _filter_by_optional_stage(qs, educational_stage: str):
    educational_stage = _clean_str(educational_stage)
    if educational_stage:
        return qs.filter(educational_stage=educational_stage)
    return qs


def _describe_school_for_error(school: School) -> str:
    unit_part = school.school_unit.name if school.school_unit_id else "بدون وحدة"
    gender_part = school.get_gender_display() if getattr(school, "gender", "") else "—"
    return (
        f"{school.name} | الوزاري: {school.ministry_number} | "
        f"المرحلة: {school.educational_stage or '—'} | "
        f"القطاع: {school.sector.name} | الجنس: {gender_part} | الوحدة: {unit_part}"
    )


def _resolve_school_for_agent_row(
    *,
    ministry_school_number: str,
    school_name: str,
    sector_name: str,
    educational_stage: str,
    gender: str = "",
) -> tuple[School | None, list[str]]:
    debug_notes: list[str] = []
    school: School | None = None

    base_qs = School.objects.select_related("sector", "school_unit", "parent_school")

    ministry_school_number = _clean_str(ministry_school_number)
    school_name = _clean_str(school_name)
    sector_name = _clean_str(sector_name)
    educational_stage = _clean_str(educational_stage)
    gender = _clean_str(gender)

    def apply_gender_filter(qs):
        if gender:
            return qs.filter(gender=gender)
        return qs

    if ministry_school_number:
        qs = base_qs.filter(ministry_number=ministry_school_number)

        gender_qs = apply_gender_filter(qs)
        if gender and gender_qs.count() == 1:
            school = gender_qs.first()
            debug_notes.append(f"تم الربط عبر الرقم الوزاري المباشر + الجنس: {ministry_school_number}")
            return school, debug_notes

        if qs.count() == 1:
            school = qs.first()
            debug_notes.append(f"تم الربط عبر الرقم الوزاري المباشر للمدرسة: {ministry_school_number}")
            return school, debug_notes

        if qs.count() > 1:
            stage_qs = _filter_by_optional_stage(qs, educational_stage)
            stage_qs = apply_gender_filter(stage_qs) if stage_qs.exists() else stage_qs
            if stage_qs.count() == 1:
                school = stage_qs.first()
                debug_notes.append(
                    f"تم الترجيح عبر الرقم الوزاري المباشر + المرحلة + الجنس: "
                    f"{ministry_school_number} / {educational_stage}"
                )
                return school, debug_notes

            preview = " | ".join(_describe_school_for_error(s) for s in qs[:3])
            debug_notes.append(
                f"الرقم الوزاري المباشر '{ministry_school_number}' أعاد أكثر من نتيجة. أمثلة: {preview}"
            )
        else:
            debug_notes.append(f"لم يتم العثور على مدرسة برقمها الوزاري المباشر: {ministry_school_number}")

    if ministry_school_number:
        qs = base_qs.filter(school_unit__primary_school_ministry_number=ministry_school_number)

        gender_qs = apply_gender_filter(qs)
        if gender and gender_qs.count() == 1:
            school = gender_qs.first()
            debug_notes.append(f"تم الربط عبر رقم المدرسة الأساسية في الوحدة + الجنس: {ministry_school_number}")
            return school, debug_notes

        if qs.count() == 1:
            school = qs.first()
            debug_notes.append(f"تم الربط عبر رقم المدرسة الأساسية في الوحدة: {ministry_school_number}")
            return school, debug_notes

        if qs.count() > 1:
            stage_qs = _filter_by_optional_stage(qs, educational_stage)
            stage_qs = apply_gender_filter(stage_qs) if stage_qs.exists() else stage_qs
            if stage_qs.count() == 1:
                school = stage_qs.first()
                debug_notes.append(
                    f"تم الترجيح عبر رقم المدرسة الأساسية في الوحدة + المرحلة + الجنس: "
                    f"{ministry_school_number} / {educational_stage}"
                )
                return school, debug_notes

            primary_qs = qs.filter(ministry_number=ministry_school_number)
            primary_qs = apply_gender_filter(primary_qs) if primary_qs.exists() else primary_qs
            if primary_qs.count() == 1:
                school = primary_qs.first()
                debug_notes.append(
                    f"تم الربط عبر رقم المدرسة الأساسية واختيار المدرسة الأساسية نفسها: {ministry_school_number}"
                )
                return school, debug_notes

            preview = " | ".join(_describe_school_for_error(s) for s in qs[:3])
            debug_notes.append(
                f"رقم المدرسة الأساسية '{ministry_school_number}' أعاد أكثر من نتيجة ولم يمكن الحسم. "
                f"أمثلة: {preview}"
            )
        else:
            debug_notes.append(
                f"لم يتم العثور على مدرسة عبر رقم المدرسة الأساسية في الوحدة: {ministry_school_number}"
            )

    if school_name:
        qs = base_qs.filter(name=school_name)
        qs = _filter_by_optional_sector(qs, sector_name)

        gender_qs = apply_gender_filter(qs)
        if gender and gender_qs.count() == 1:
            school = gender_qs.first()
            debug_notes.append(f"تم الربط عبر اسم المدرسة + الجنس: {school_name}")
            return school, debug_notes

        if qs.count() == 1:
            school = qs.first()
            debug_notes.append(f"تم الربط عبر اسم المدرسة: {school_name}")
            return school, debug_notes

        if qs.count() > 1:
            stage_qs = _filter_by_optional_stage(qs, educational_stage)
            stage_qs = apply_gender_filter(stage_qs) if stage_qs.exists() else stage_qs
            if stage_qs.count() == 1:
                school = stage_qs.first()
                debug_notes.append(
                    f"تم الترجيح عبر اسم المدرسة + المرحلة + الجنس: {school_name} / {educational_stage}"
                )
                return school, debug_notes

            preview = " | ".join(_describe_school_for_error(s) for s in qs[:3])
            debug_notes.append(
                f"اسم المدرسة '{school_name}' أعاد أكثر من نتيجة ولم يمكن الحسم. أمثلة: {preview}"
            )
        else:
            debug_notes.append(f"لم يتم العثور على مدرسة باسم: {school_name}")

    return None, debug_notes


def _resolve_preferred_school_for_external_row(
    *,
    preferred_school_number: str,
    preferred_school_name: str,
    sector_name: str,
    gender: str = "",
) -> tuple[School | None, list[str]]:
    notes: list[str] = []
    preferred_school_number = _clean_str(preferred_school_number)
    preferred_school_name = _clean_str(preferred_school_name)
    sector_name = _clean_str(sector_name)
    gender = _clean_str(gender)

    qs = School.objects.select_related("sector", "school_unit", "parent_school")

    if preferred_school_number:
        school_qs = qs.filter(ministry_number=preferred_school_number)
        if sector_name:
            school_qs = school_qs.filter(sector__name=sector_name)
        if gender:
            school_qs = school_qs.filter(gender=gender)

        if school_qs.count() == 1:
            notes.append(f"تم ربط المدرسة المفضلة عبر الرقم الوزاري: {preferred_school_number}")
            return school_qs.first(), notes

    if preferred_school_name:
        school_qs = qs.filter(name=preferred_school_name)
        if sector_name:
            school_qs = school_qs.filter(sector__name=sector_name)
        if gender:
            school_qs = school_qs.filter(gender=gender)

        if school_qs.count() == 1:
            notes.append(f"تم ربط المدرسة المفضلة عبر الاسم: {preferred_school_name}")
            return school_qs.first(), notes

    return None, notes


def _generate_external_employee_number() -> str:
    stamp = timezone.now().strftime("%Y%m%d%H%M%S")
    counter = ExternalAgentSupply.objects.count() + Agent.objects.count() + 1
    return f"EXT-{stamp}-{counter}"


@transaction.atomic
def import_school_balance_batch(batch: ImportBatch) -> ServiceResult:
    if batch.batch_type != ImportBatchType.SCHOOL_BALANCE:
        return ServiceResult(False, "نوع الدفعة ليس معيارية مدارس.")

    batch.status = ImportBatchStatus.PROCESSING
    batch.save(update_fields=["status", "updated_at"])

    wb = load_workbook(batch.file.path, data_only=True)
    ws = wb.active

    SchoolBalanceImportRow.objects.filter(batch=batch).delete()
    _apply_import_mode_for_school_data(batch)

    total_rows = 0
    success_rows = 0
    failed_rows = 0
    errors: list[dict] = []

    headers = [str(c.value).strip() if c.value else "" for c in ws[1]]
    header_map = {name: idx for idx, name in enumerate(headers)}

    school_name_col = _find_header_index(header_map, "اسم المدرسة")
    ministry_number_col = _find_header_index(
        header_map,
        "الرقم الوزاري",
        "الرقم الوزاري للمدرسة",
        "رقم المدرسة الوزاري",
    )
    educational_stage_col = _find_header_index(
        header_map,
        "المرحلة",
        "المرحلة التعليمية",
    )
    sector_name_col = _find_header_index(header_map, "القطاع", "القطاع التعليمي")
    gender_col = _find_header_index(header_map, "الجنس", "النوع")

    independence_status_col = _find_header_index(
        header_map,
        "حالة الاستقلالية",
        "حالة الاستدامة",
    )
    parent_school_name_col = _find_header_index(
        header_map,
        "المدرسة الأساسية",
        "اسم المدرسة الأساسية",
    )
    parent_school_ministry_number_col = _find_header_index(
        header_map,
        "رقم المدرسة الأساسية",
        "الرقم الوزاري للمدرسة الأساسية",
        "المدرسة الأساسية رقمًا",
    )
    manager_name_col = _find_header_index(header_map, "اسم المدير")

    student_rate_col = _find_header_index(
        header_map,
        "معدل الطلاب",
        "معيار الطلاب",
        "متوسط الطلاب",
    )

    required_agents_col = _find_header_index(
        header_map,
        "اللازم وكيل",
        "اللازم",
        "عدد الوكلاء اللازم",
    )

    existing_agents_col = _find_header_index(
        header_map,
        "الموجود وكيل",
        "الموجود",
        "عدد الوكلاء الموجود",
    )

    needed_agents_col = _find_header_index(
        header_map,
        "الاحتياج وكيل",
        "الاحتياج",
        "العجز وكيل",
    )

    balance_col = _find_header_index(
        header_map,
        "الرصيد",
        "الميزان",
        "الفرق",
        "صافي الاحتياج",
    )

    surplus_col = _find_header_index(header_map, "الزيادة")
    deficit_col = _find_header_index(header_map, "العجز")

    if school_name_col is None or ministry_number_col is None or sector_name_col is None:
        batch.status = ImportBatchStatus.FAILED
        batch.summary = "ملف المعيارية لا يحتوي الأعمدة الأساسية المطلوبة."
        batch.save(update_fields=["status", "summary", "updated_at"])
        return ServiceResult(False, batch.summary)

    if balance_col is None and surplus_col is None and deficit_col is None and needed_agents_col is None:
        batch.status = ImportBatchStatus.FAILED
        batch.summary = "ملف المعيارية لا يحتوي عمود الرصيد النهائي ولا أعمدة الزيادة/العجز ولا عمود الاحتياج."
        batch.save(update_fields=["status", "summary", "updated_at"])
        return ServiceResult(False, batch.summary)

    touched_unit_ids: set[int] = set()

    for row_number, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        raw_values = [v for v in row if v not in (None, "", "None")]
        if not raw_values:
            continue

        total_rows += 1

        school_name = _get_cell(row, school_name_col)
        ministry_number = _get_cell(row, ministry_number_col)
        sector_name = _get_cell(row, sector_name_col)
        raw_gender = _get_cell(row, gender_col)
        normalized_gender = _normalize_gender(raw_gender)

        raw_independence_status = _get_cell(row, independence_status_col)
        independence_status = _normalize_independence_status(raw_independence_status)

        parent_school_name = _get_cell(row, parent_school_name_col)
        parent_school_ministry_number = _get_cell(row, parent_school_ministry_number_col)
        manager_name = _get_cell(row, manager_name_col)
        educational_stage = _get_cell(row, educational_stage_col)

        student_rate_value = _to_decimal(row[student_rate_col]) if student_rate_col is not None else None
        required_agents_value = _to_int(row[required_agents_col], default=0) if required_agents_col is not None else None
        existing_agents_value = _to_int(row[existing_agents_col], default=0) if existing_agents_col is not None else None
        imported_needed_agents_value = (
            _to_int(row[needed_agents_col], default=0) if needed_agents_col is not None else None
        )

        if balance_col is not None:
            balance_value = _to_int(row[balance_col])
            surplus_value = balance_value if balance_value > 0 else 0
            deficit_value = balance_value if balance_value < 0 else 0

        elif surplus_col is not None or deficit_col is not None:
            surplus_value = _to_int(row[surplus_col]) if surplus_col is not None else 0
            deficit_value = _to_int(row[deficit_col]) if deficit_col is not None else 0
            if deficit_value > 0:
                deficit_value = -deficit_value
            balance_value = surplus_value + deficit_value

        elif imported_needed_agents_value is not None:
            balance_value = imported_needed_agents_value
            surplus_value = balance_value if balance_value > 0 else 0
            deficit_value = balance_value if balance_value < 0 else 0

        else:
            balance_value = 0
            surplus_value = 0
            deficit_value = 0

        needed_agents_value = balance_value

        row_errors: list[str] = []

        if not school_name:
            row_errors.append("اسم المدرسة مفقود")
        if not ministry_number:
            row_errors.append("الرقم الوزاري مفقود")
        if not sector_name:
            row_errors.append("اسم القطاع مفقود")

        if independence_status == SchoolIndependenceStatus.SHARED_ATTACHED:
            if not parent_school_name and not parent_school_ministry_number:
                row_errors.append("المدرسة الملحقة تحتاج اسم المدرسة الأساسية أو رقمها الوزاري")

        SchoolBalanceImportRow.objects.create(
            batch=batch,
            row_number=row_number,
            school_name=school_name,
            ministry_number=ministry_number,
            sector_name=sector_name,
            gender=raw_gender,
            independence_status=raw_independence_status,
            parent_school_name=parent_school_name,
            parent_school_ministry_number=parent_school_ministry_number,
            manager_name=manager_name,
            educational_stage=educational_stage,
            surplus_value=surplus_value,
            deficit_value=deficit_value,
            balance_value=balance_value,
            row_status="failed" if row_errors else "done",
            row_errors=" | ".join(row_errors),
        )

        if row_errors:
            failed_rows += 1
            errors.append({"row": row_number, "errors": row_errors})
            continue

        sector = get_or_create_sector_by_name(sector_name)

        unit_code, unit_name, primary_ministry_number = _resolve_unit_identity(
            independence_status=independence_status,
            school_name=school_name,
            ministry_number=ministry_number,
            parent_school_name=parent_school_name,
            parent_school_ministry_number=parent_school_ministry_number,
        )

        unit_defaults = {
            "name": unit_name,
            "sector": sector,
            "primary_school_name": parent_school_name or school_name,
            "primary_school_ministry_number": primary_ministry_number or ministry_number,
            "manager_name": manager_name,
            "independence_status": independence_status,
            "is_active": True,
        }

        unit, _ = SchoolUnit.objects.update_or_create(
            unit_code=unit_code,
            defaults=unit_defaults,
        )

        if independence_status in (
            SchoolIndependenceStatus.INDEPENDENT,
            SchoolIndependenceStatus.SHARED_PRIMARY,
        ):
            unit.balance = balance_value
            unit.status = _status_from_balance(balance_value)
            unit.save(update_fields=["balance", "status", "updated_at"])
            touched_unit_ids.add(unit.id)

        school, _ = School.objects.update_or_create(
            ministry_number=ministry_number,
            defaults={
                "name": school_name,
                "sector": sector,
                "school_unit": unit,
                "gender": normalized_gender,
                "independence_status": independence_status,
                "educational_stage": educational_stage,
                "autonomy_state_label": raw_independence_status,
                "manager_name": manager_name,
                "balance": balance_value,
                "student_rate": student_rate_value,
                "required_agents_count": required_agents_value,
                "existing_agents_count": existing_agents_value,
                "needed_agents_count": needed_agents_value,
                "is_active": True,
            },
        )

        school.status = _status_from_balance(school.balance)
        school.save(update_fields=["status", "updated_at"])

        if independence_status == SchoolIndependenceStatus.SHARED_ATTACHED:
            parent_school = None
            if parent_school_ministry_number:
                parent_school = School.objects.filter(
                    ministry_number=parent_school_ministry_number
                ).first()
            elif parent_school_name:
                parent_school = School.objects.filter(
                    name=parent_school_name,
                    sector=sector,
                ).first()

            if parent_school:
                school.parent_school = parent_school
                school.save(update_fields=["parent_school", "updated_at"])

        success_rows += 1

    for unit_id in touched_unit_ids:
        unit = SchoolUnit.objects.get(pk=unit_id)
        _sync_schools_from_unit(unit)

    attached_units = SchoolUnit.objects.filter(
        schools__independence_status=SchoolIndependenceStatus.SHARED_ATTACHED
    ).distinct()
    for unit in attached_units:
        _sync_schools_from_unit(unit)

    batch.total_rows = total_rows
    batch.success_rows = success_rows
    batch.failed_rows = failed_rows
    batch.error_report = errors

    if failed_rows == 0:
        batch.status = ImportBatchStatus.DONE
    elif success_rows > 0:
        batch.status = ImportBatchStatus.PARTIAL
    else:
        batch.status = ImportBatchStatus.FAILED

    batch.summary = f"تمت معالجة {success_rows} صفوف بنجاح، وفشل {failed_rows} صفوف."
    batch.save()

    return ServiceResult(True, batch.summary, obj=batch)


@transaction.atomic
def import_agents_batch(batch: ImportBatch) -> ServiceResult:
    if batch.batch_type != ImportBatchType.AGENTS:
        return ServiceResult(False, "نوع الدفعة ليس ملف وكلاء.")

    batch.status = ImportBatchStatus.PROCESSING
    batch.save(update_fields=["status", "updated_at"])

    wb = load_workbook(batch.file.path, data_only=True)
    ws = wb.active

    AgentImportRow.objects.filter(batch=batch).delete()
    _apply_import_mode_for_agent_data(batch)

    total_rows = 0
    success_rows = 0
    failed_rows = 0
    errors: list[dict] = []

    headers = [str(c.value).strip() if c.value else "" for c in ws[1]]
    header_map = {name: idx for idx, name in enumerate(headers)}

    national_id_col = _find_header_index(
        header_map,
        "السجل المدني للوكيل",
        "رقم الهوية",
        "رقم الهوية الوطنية",
        "السجل المدني",
    )
    father_national_id_col = _find_header_index(header_map, "السجل المدني للأب")

    full_name_col = _find_header_index(header_map, "اسم الوكيل", "الاسم الكامل")
    first_name_col = _find_header_index(header_map, "الاسم الأول")
    father_name_col = _find_header_index(header_map, "اسم الأب")
    grand_name_col = _find_header_index(header_map, "اسم الجد")
    family_name_col = _find_header_index(header_map, "اسم العائلة")

    school_number_col = _find_header_index(
        header_map,
        "رقم المدرسة الوزاري",
        "الرقم الوزاري للمدرسة",
        "الرقم الوزاري",
    )
    school_name_col = _find_header_index(header_map, "اسم المدرسة", "المدرسة")
    sector_name_col = _find_header_index(header_map, "القطاع", "القطاع التعليمي")
    mobile_col = _find_header_index(header_map, "الجوال", "رقم الجوال", "الجوال الأساسي")
    email_col = _find_header_index(header_map, "البريد الإلكتروني", "الايميل", "الإيميل")
    educational_stage_col = _find_header_index(header_map, "المرحلة الحالية", "المرحلة")
    gender_col = _find_header_index(header_map, "الجنس", "النوع")

    has_name_parts = any(
        col is not None for col in [first_name_col, father_name_col, grand_name_col, family_name_col]
    )

    if full_name_col is None and not has_name_parts:
        batch.status = ImportBatchStatus.FAILED
        batch.summary = "ملف الوكلاء لا يحتوي اسم الوكيل أو مكونات الاسم."
        batch.save(update_fields=["status", "summary", "updated_at"])
        return ServiceResult(False, batch.summary)

    if national_id_col is None:
        batch.status = ImportBatchStatus.FAILED
        batch.summary = "ملف الوكلاء لا يحتوي السجل المدني للوكيل، وهو المعرف الأساسي المطلوب."
        batch.save(update_fields=["status", "summary", "updated_at"])
        return ServiceResult(False, batch.summary)

    if school_number_col is None and school_name_col is None:
        batch.status = ImportBatchStatus.FAILED
        batch.summary = "ملف الوكلاء لا يحتوي اسم المدرسة ولا رقمها الوزاري."
        batch.save(update_fields=["status", "summary", "updated_at"])
        return ServiceResult(False, batch.summary)

    for row_number, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        raw_values = [v for v in row if v not in (None, "", "None")]
        if not raw_values:
            continue

        total_rows += 1

        national_id = _get_cell(row, national_id_col)
        father_national_id = _get_cell(row, father_national_id_col)

        if full_name_col is not None:
            full_name = _get_cell(row, full_name_col)
        else:
            full_name = _build_full_name(
                _get_cell(row, first_name_col),
                _get_cell(row, father_name_col),
                _get_cell(row, grand_name_col),
                _get_cell(row, family_name_col),
            )

        ministry_school_number = _get_cell(row, school_number_col)
        school_name = _get_cell(row, school_name_col)
        sector_name = _get_cell(row, sector_name_col)
        mobile = _normalize_mobile(_get_cell(row, mobile_col))
        email = _normalize_email(_get_cell(row, email_col))
        educational_stage = _get_cell(row, educational_stage_col)
        raw_gender = _get_cell(row, gender_col)
        normalized_gender = _normalize_gender(raw_gender)

        row_errors: list[str] = []

        if not national_id:
            row_errors.append("السجل المدني للوكيل مفقود")

        if not full_name:
            row_errors.append("اسم الوكيل مفقود")

        school, debug_notes = _resolve_school_for_agent_row(
            ministry_school_number=ministry_school_number,
            school_name=school_name,
            sector_name=sector_name,
            educational_stage=educational_stage,
            gender=normalized_gender,
        )

        if school is None:
            details = []
            if ministry_school_number:
                details.append(f"رقم المدرسة={ministry_school_number}")
            if school_name:
                details.append(f"اسم المدرسة={school_name}")
            if educational_stage:
                details.append(f"المرحلة={educational_stage}")
            if sector_name:
                details.append(f"القطاع={sector_name}")
            if normalized_gender:
                details.append(f"الجنس={normalized_gender}")

            detail_text = " | ".join(details) if details else "لا توجد بيانات كافية للربط"
            row_errors.append(f"تعذر ربط المدرسة. بيانات الصف: {detail_text}")

        import_row_errors = list(row_errors)

        if debug_notes:
            import_row_errors.extend(debug_notes)

        if not national_id and father_national_id:
            import_row_errors.append("تم تجاهل عمود السجل المدني للأب لأنه لا يمثل هوية الوكيل")

        AgentImportRow.objects.create(
            batch=batch,
            row_number=row_number,
            employee_number="",
            national_id=national_id or "",
            full_name=full_name,
            gender=raw_gender,
            school_name=(school.name if school else school_name),
            ministry_school_number=(school.ministry_number if school else ministry_school_number),
            school_unit_code=(school.school_unit.unit_code if school and school.school_unit_id else ""),
            sector_name=sector_name,
            mobile=mobile,
            email=email,
            educational_stage=educational_stage,
            row_status="failed" if row_errors else "done",
            row_errors=" | ".join(import_row_errors),
        )

        if row_errors:
            failed_rows += 1
            errors.append({"row": row_number, "errors": import_row_errors})
            continue

        sector = school.sector if school and school.sector_id else get_or_create_sector_by_name(sector_name)
        school_unit = school.school_unit if school else None
        final_gender = normalized_gender or getattr(school, "gender", "")

        agent_defaults = {
            "full_name": full_name,
            "school": school,
            "school_unit": school_unit,
            "sector": sector,
            "national_id": national_id or "",
            "gender": final_gender,
            "mobile": mobile,
            "email": email,
            "is_active": True,
            "is_available_for_transfer": True,
            "transfer_state": AgentTransferState.AVAILABLE,
        }

        existing_agent = Agent.objects.filter(national_id=national_id).first()

        if existing_agent:
            for field, value in agent_defaults.items():
                setattr(existing_agent, field, value)
            existing_agent.save()
        else:
            Agent.objects.create(
                employee_number=national_id,
                source_type=AgentSourceType.PRIMARY_IMPORT,
                **agent_defaults,
            )

        success_rows += 1

    batch.total_rows = total_rows
    batch.success_rows = success_rows
    batch.failed_rows = failed_rows
    batch.error_report = errors

    if failed_rows == 0:
        batch.status = ImportBatchStatus.DONE
    elif success_rows > 0:
        batch.status = ImportBatchStatus.PARTIAL
    else:
        batch.status = ImportBatchStatus.FAILED

    batch.summary = f"تمت معالجة {success_rows} صفوف بنجاح، وفشل {failed_rows} صفوف."
    batch.save()

    return ServiceResult(True, batch.summary, obj=batch)


@transaction.atomic
def import_external_agents_batch(batch: ImportBatch) -> ServiceResult:
    if batch.batch_type != ImportBatchType.EXTERNAL_AGENTS:
        return ServiceResult(False, "نوع الدفعة ليس ملف وكلاء سد العجز.")

    batch.status = ImportBatchStatus.PROCESSING
    batch.save(update_fields=["status", "updated_at"])

    wb = load_workbook(batch.file.path, data_only=True)
    ws = wb.active

    ExternalAgentImportRow.objects.filter(batch=batch).delete()
    _apply_import_mode_for_external_agent_data(batch)

    total_rows = 0
    success_rows = 0
    failed_rows = 0
    errors: list[dict] = []

    headers = [str(c.value).strip() if c.value else "" for c in ws[1]]
    header_map = {name: idx for idx, name in enumerate(headers)}

    employee_number_col = _find_header_index(
        header_map,
        "الرقم الوزاري",
        "رقم الموظف",
        "الرقم الوظيفي",
    )
    national_id_col = _find_header_index(
        header_map,
        "رقم الهوية",
        "السجل المدني",
        "رقم الهوية الوطنية",
    )
    full_name_col = _find_header_index(header_map, "الاسم", "اسم الوكيل", "اسم الوكيلة", "الاسم الكامل")
    sector_name_col = _find_header_index(header_map, "القطاع", "القطاع التعليمي")
    gender_col = _find_header_index(header_map, "الجنس", "النوع")
    preferred_school_name_col = _find_header_index(header_map, "المدرسة المرغوبة", "اسم المدرسة المرغوبة")
    preferred_school_number_col = _find_header_index(
        header_map,
        "رقم المدرسة المرغوبة",
        "الرقم الوزاري للمدرسة المرغوبة",
    )
    preferred_unit_code_col = _find_header_index(header_map, "رمز الوحدة المرغوبة", "رمز الوحدة")
    mobile_col = _find_header_index(header_map, "الجوال", "رقم الجوال", "الجوال الأساسي")
    email_col = _find_header_index(header_map, "البريد الإلكتروني", "الايميل", "الإيميل")

    if full_name_col is None or sector_name_col is None:
        batch.status = ImportBatchStatus.FAILED
        batch.summary = "ملف وكلاء سد العجز يجب أن يحتوي على الأقل على عمودي الاسم والقطاع."
        batch.save(update_fields=["status", "summary", "updated_at"])
        return ServiceResult(False, batch.summary)

    for row_number, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        raw_values = [v for v in row if v not in (None, "", "None")]
        if not raw_values:
            continue

        total_rows += 1

        employee_number = _get_cell(row, employee_number_col)
        national_id = _get_cell(row, national_id_col)
        full_name = _get_cell(row, full_name_col)
        sector_name = _get_cell(row, sector_name_col)
        raw_gender = _get_cell(row, gender_col)
        normalized_gender = _normalize_gender(raw_gender)

        preferred_school_name = _get_cell(row, preferred_school_name_col)
        preferred_school_number = _get_cell(row, preferred_school_number_col)
        preferred_unit_code = _get_cell(row, preferred_unit_code_col)
        mobile = _normalize_mobile(_get_cell(row, mobile_col))
        email = _normalize_email(_get_cell(row, email_col))

        row_errors: list[str] = []

        if not full_name:
            row_errors.append("الاسم مفقود")
        if not sector_name:
            row_errors.append("القطاع مفقود")

        sector = get_or_create_sector_by_name(sector_name) if sector_name else None

        preferred_school = None
        preferred_unit = None
        debug_notes: list[str] = []

        if sector:
            preferred_school, debug_notes = _resolve_preferred_school_for_external_row(
                preferred_school_number=preferred_school_number,
                preferred_school_name=preferred_school_name,
                sector_name=sector_name,
                gender=normalized_gender,
            )

            if preferred_school and preferred_school.school_unit_id:
                preferred_unit = preferred_school.school_unit

            if not preferred_unit and preferred_unit_code:
                preferred_unit = SchoolUnit.objects.filter(
                    unit_code=preferred_unit_code,
                    sector=sector,
                ).first()

        ExternalAgentImportRow.objects.create(
            batch=batch,
            row_number=row_number,
            employee_number=employee_number,
            national_id=national_id,
            full_name=full_name,
            gender=raw_gender,
            sector_name=sector_name,
            preferred_school_name=preferred_school_name,
            preferred_school_number=preferred_school_number,
            preferred_unit_code=preferred_unit_code,
            mobile=mobile,
            email=email,
            row_status="failed" if row_errors else "done",
            row_errors=" | ".join(row_errors + debug_notes),
        )

        if row_errors:
            failed_rows += 1
            errors.append({"row": row_number, "errors": row_errors + debug_notes})
            continue

        existing = None
        if national_id:
            existing = ExternalAgentSupply.objects.filter(national_id=national_id).first()
        elif employee_number:
            existing = ExternalAgentSupply.objects.filter(employee_number=employee_number).first()

        defaults = {
            "full_name": full_name,
            "gender": normalized_gender,
            "sector": sector,
            "preferred_school": preferred_school,
            "preferred_unit": preferred_unit,
            "mobile": mobile,
            "email": email,
            "source_batch": batch,
            "is_active": True,
        }

        if existing:
            for field, value in defaults.items():
                setattr(existing, field, value)
            if national_id:
                existing.national_id = national_id
            if employee_number:
                existing.employee_number = employee_number
            existing.save()
        else:
            ExternalAgentSupply.objects.create(
                employee_number=employee_number,
                national_id=national_id,
                **defaults,
            )

        success_rows += 1

    batch.total_rows = total_rows
    batch.success_rows = success_rows
    batch.failed_rows = failed_rows
    batch.error_report = errors

    if failed_rows == 0:
        batch.status = ImportBatchStatus.DONE
    elif success_rows > 0:
        batch.status = ImportBatchStatus.PARTIAL
    else:
        batch.status = ImportBatchStatus.FAILED

    batch.summary = f"تمت معالجة {success_rows} صفوف لوكلاء سد العجز بنجاح، وفشل {failed_rows} صفوف."
    batch.save()

    return ServiceResult(True, batch.summary, obj=batch)


@transaction.atomic
def execute_transfer_action(
    *,
    agent_id: int,
    from_school_id: int,
    to_school_id: int,
    executed_by: User | None = None,
    notes: str = "",
) -> ServiceResult:
    try:
        agent = Agent.objects.select_for_update().select_related(
            "school",
            "school_unit",
            "sector",
        ).get(pk=agent_id)

        from_school = School.objects.select_for_update().select_related(
            "sector",
            "school_unit",
        ).get(pk=from_school_id)

        to_school = School.objects.select_for_update().select_related(
            "sector",
            "school_unit",
        ).get(pk=to_school_id)
    except (Agent.DoesNotExist, School.DoesNotExist):
        return ServiceResult(False, "تعذر العثور على بيانات المعالجة المطلوبة.")

    if agent.school_id != from_school.id:
        return ServiceResult(False, "الوكيل لا يتبع المدرسة المصدر المحددة.")

    if from_school.id == to_school.id:
        return ServiceResult(False, "لا يمكن تنفيذ المعالجة إلى نفس المدرسة.")

    if not from_school.school_unit_id or not to_school.school_unit_id:
        return ServiceResult(False, "إحدى المدرستين غير مرتبطة بوحدة مدرسية صحيحة.")

    from_unit = SchoolUnit.objects.select_for_update().select_related("sector").get(pk=from_school.school_unit_id)
    to_unit = SchoolUnit.objects.select_for_update().select_related("sector").get(pk=to_school.school_unit_id)

    if from_unit.id == to_unit.id:
        return ServiceResult(False, "لا يمكن تنفيذ المعالجة داخل نفس الوحدة المدرسية.")

    if from_unit.sector_id != to_unit.sector_id:
        return ServiceResult(False, "لا يمكن المعالجة بين وحدتين من قطاعين مختلفين.")

    if getattr(from_school, "gender", "") != getattr(to_school, "gender", ""):
        return ServiceResult(False, "لا يمكن المعالجة بين مدرستين مختلفتي الجنس.")

    if getattr(agent, "gender", "") and getattr(to_school, "gender", "") and agent.gender != to_school.gender:
        return ServiceResult(False, "جنس الوكيل لا يطابق جنس المدرسة الهدف.")

    if not agent.is_active or not agent.is_available_for_transfer:
        return ServiceResult(False, "الوكيل غير متاح للمعالجة.")

    balance_before_from = from_unit.balance
    balance_before_to = to_unit.balance

    from_unit.balance -= 1
    to_unit.balance += 1

    from_unit.status = _status_from_balance(from_unit.balance)
    to_unit.status = _status_from_balance(to_unit.balance)

    from_unit.save(update_fields=["balance", "status", "updated_at"])
    to_unit.save(update_fields=["balance", "status", "updated_at"])

    _sync_schools_from_unit(from_unit)
    _sync_schools_from_unit(to_unit)

    agent.school = to_school
    agent.school_unit = to_unit
    agent.sector = to_unit.sector
    if getattr(to_school, "gender", ""):
        agent.gender = to_school.gender
    agent.transfer_count += 1
    agent.transfer_state = AgentTransferState.TRANSFERRED
    agent.is_available_for_transfer = False
    agent.save()

    transfer = TransferAction.objects.create(
        agent=agent,
        from_school=from_school,
        to_school=to_school,
        from_unit=from_unit,
        to_unit=to_unit,
        sector=to_unit.sector,
        action_type=TransferActionType.TRANSFER_TO_DEFICIT,
        balance_before_from=balance_before_from,
        balance_after_from=from_unit.balance,
        balance_before_to=balance_before_to,
        balance_after_to=to_unit.balance,
        executed_by=executed_by,
        status=TransferActionStatus.DONE,
        notes=notes,
    )

    TransferActionLog.objects.create(
        transfer_action=transfer,
        user=executed_by,
        action="execute_transfer",
        description=(
            f"تم نقل الوكيل {agent.full_name} من {from_school.name} إلى {to_school.name} "
            f"ضمن معالجة مفتوحة داخل القطاع نفسه والجنس نفسه."
        ),
        meta_data={
            "agent_id": agent.id,
            "from_school_id": from_school.id,
            "to_school_id": to_school.id,
            "from_unit_id": from_unit.id,
            "to_unit_id": to_unit.id,
            "employee_number": agent.employee_number,
            "agent_name": agent.full_name,
            "agent_gender": agent.gender,
            "school_gender": to_school.gender,
            "from_balance_before": balance_before_from,
            "from_balance_after": from_unit.balance,
            "to_balance_before": balance_before_to,
            "to_balance_after": to_unit.balance,
        },
    )

    return ServiceResult(True, "تم تنفيذ المعالجة بنجاح.", obj=transfer)


@transaction.atomic
def execute_external_distribution(
    *,
    external_supply_id: int,
    to_school_id: int,
    executed_by: User | None = None,
    notes: str = "",
) -> ServiceResult:
    try:
        supply = ExternalAgentSupply.objects.select_for_update().select_related(
            "sector",
            "preferred_school",
            "preferred_unit",
        ).get(pk=external_supply_id)

        to_school = School.objects.select_for_update().select_related(
            "sector",
            "school_unit",
        ).get(pk=to_school_id)
    except (ExternalAgentSupply.DoesNotExist, School.DoesNotExist):
        return ServiceResult(False, "تعذر العثور على بيانات الإسناد الخارجي المطلوبة.")

    if not supply.is_active:
        return ServiceResult(False, "سجل وكيل سد العجز غير نشط.")

    if supply.is_distributed:
        return ServiceResult(False, "هذا السجل تم توزيعه مسبقًا.")

    if not to_school.is_active:
        return ServiceResult(False, "المدرسة الهدف غير نشطة.")

    if not to_school.school_unit_id:
        return ServiceResult(False, "المدرسة الهدف غير مرتبطة بوحدة مدرسية صحيحة.")

    to_unit = SchoolUnit.objects.select_for_update().select_related("sector").get(pk=to_school.school_unit_id)

    if supply.sector_id != to_school.sector_id:
        return ServiceResult(False, "لا يمكن الإسناد الخارجي إلى مدرسة خارج نفس القطاع.")

    if getattr(supply, "gender", "") and getattr(to_school, "gender", "") and supply.gender != to_school.gender:
        return ServiceResult(False, "جنس السجل الخارجي لا يطابق جنس المدرسة الهدف.")

    balance_before_to = to_unit.balance

    employee_number = _clean_str(supply.employee_number)
    if not employee_number:
        employee_number = _generate_external_employee_number()

    while Agent.objects.filter(employee_number=employee_number).exists():
        employee_number = _generate_external_employee_number()

    national_id = _clean_str(supply.national_id)

    existing_agent = None
    if national_id:
        existing_agent = Agent.objects.filter(national_id=national_id).first()

    if existing_agent:
        existing_agent.full_name = supply.full_name
        existing_agent.school = to_school
        existing_agent.school_unit = to_unit
        existing_agent.sector = to_unit.sector
        existing_agent.gender = supply.gender or getattr(to_school, "gender", "") or existing_agent.gender
        existing_agent.mobile = supply.mobile
        existing_agent.email = supply.email
        existing_agent.source_type = AgentSourceType.EXTERNAL_SUPPLY
        existing_agent.transfer_state = AgentTransferState.TRANSFERRED
        existing_agent.is_available_for_transfer = False
        existing_agent.is_active = True
        existing_agent.transfer_count += 1
        if not existing_agent.employee_number:
            existing_agent.employee_number = employee_number
        existing_agent.save()
        agent = existing_agent
    else:
        agent = Agent.objects.create(
            employee_number=employee_number,
            full_name=supply.full_name,
            school=to_school,
            school_unit=to_unit,
            sector=to_unit.sector,
            national_id=national_id,
            gender=supply.gender or getattr(to_school, "gender", ""),
            mobile=supply.mobile,
            email=supply.email,
            source_type=AgentSourceType.EXTERNAL_SUPPLY,
            transfer_state=AgentTransferState.TRANSFERRED,
            is_available_for_transfer=False,
            transfer_count=1,
            is_active=True,
        )

    to_unit.balance += 1
    to_unit.status = _status_from_balance(to_unit.balance)
    to_unit.save(update_fields=["balance", "status", "updated_at"])
    _sync_schools_from_unit(to_unit)

    supply.is_distributed = True
    supply.distributed_at = timezone.now()
    supply.distributed_by = executed_by
    supply.distributed_school = to_school
    supply.distributed_unit = to_unit
    supply.linked_agent = agent
    supply.save(
        update_fields=[
            "is_distributed",
            "distributed_at",
            "distributed_by",
            "distributed_school",
            "distributed_unit",
            "linked_agent",
            "updated_at",
        ]
    )

    transfer = TransferAction.objects.create(
        agent=agent,
        external_supply=supply,
        from_school=None,
        to_school=to_school,
        from_unit=None,
        to_unit=to_unit,
        sector=to_unit.sector,
        action_type=TransferActionType.EXTERNAL_ASSIGNMENT,
        status=TransferActionStatus.DONE,
        balance_before_from=None,
        balance_after_from=None,
        balance_before_to=balance_before_to,
        balance_after_to=to_unit.balance,
        executed_by=executed_by,
        notes=notes or "إسناد خارجي لمعالجة العجز",
    )

    TransferActionLog.objects.create(
        transfer_action=transfer,
        user=executed_by,
        action="execute_external_distribution",
        description=(
            f"تم إسناد {supply.full_name} خارجيًا إلى {to_school.name} "
            f"لسد العجز في الوحدة {to_unit.name}."
        ),
        meta_data={
            "external_supply_id": supply.id,
            "linked_agent_id": agent.id,
            "to_school_id": to_school.id,
            "to_unit_id": to_unit.id,
            "employee_number": agent.employee_number,
            "national_id": agent.national_id,
            "gender": agent.gender,
            "to_balance_before": balance_before_to,
            "to_balance_after": to_unit.balance,
        },
    )

    return ServiceResult(True, "تم تنفيذ الإسناد الخارجي بنجاح.", obj=transfer)