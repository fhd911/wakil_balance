from __future__ import annotations

from io import BytesIO

from django.contrib import messages
from django.contrib.auth.decorators import login_required
from django.core.paginator import Paginator
from django.db.models import Count, Q
from django.http import HttpResponse
from django.shortcuts import get_object_or_404, redirect, render
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .forms import ExternalDistributionForm, ImportBatchForm, TransferExecuteForm
from .models import (
    Agent,
    ExternalAgentSupply,
    ImportBatch,
    ImportBatchStatus,
    ImportBatchType,
    ReportExport,
    School,
    SchoolStatus,
    SchoolUnit,
    TransferAction,
    TransferActionType,
)
from .services import (
    execute_external_distribution,
    execute_transfer_action,
    import_agents_batch,
    import_external_agents_batch,
    import_school_balance_batch,
)


# =========================================================
# أدوات مساعدة
# =========================================================
def _get_agent_gender_choices():
    try:
        return Agent._meta.get_field("gender").choices
    except Exception:
        return []


def _get_external_agent_gender_choices():
    try:
        return ExternalAgentSupply._meta.get_field("gender").choices
    except Exception:
        return _get_agent_gender_choices()


def _agent_has_gender_field() -> bool:
    try:
        Agent._meta.get_field("gender")
        return True
    except Exception:
        return False


def _school_has_gender_field() -> bool:
    try:
        School._meta.get_field("gender")
        return True
    except Exception:
        return False


def _school_unit_has_gender_field() -> bool:
    try:
        SchoolUnit._meta.get_field("gender")
        return True
    except Exception:
        return False


def _external_agent_has_gender_field() -> bool:
    try:
        ExternalAgentSupply._meta.get_field("gender")
        return True
    except Exception:
        return False


def _get_school_gender_choices():
    try:
        return School._meta.get_field("gender").choices
    except Exception:
        return []


def _get_school_unit_gender_choices():
    try:
        return SchoolUnit._meta.get_field("gender").choices
    except Exception:
        return []


def _choice_label(value, choices, default="—"):
    if value in (None, ""):
        return default
    for v, label in choices or []:
        if str(v) == str(value):
            return str(label)
    return str(value)


def _normalize_school_status_filter(value: str) -> str:
    value = (value or "").strip().lower()

    mapping = {
        "surplus": SchoolStatus.SURPLUS,
        "زيادة": SchoolStatus.SURPLUS,
        "deficit": SchoolStatus.DEFICIT,
        "عجز": SchoolStatus.DEFICIT,
        "balanced": SchoolStatus.BALANCED,
        "متوازن": SchoolStatus.BALANCED,
    }
    return mapping.get(value, value)


def _autosize_worksheet(ws, min_width: int = 14, max_width: int = 40):
    for column_cells in ws.columns:
        length = 0
        col_letter = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            try:
                value_len = len(str(cell.value or ""))
                if value_len > length:
                    length = value_len
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = max(min_width, min(length + 2, max_width))


def _style_excel_header(ws, row_number: int = 1):
    fill = PatternFill("solid", fgColor="1F4E78")
    font = Font(color="FFFFFF", bold=True)
    for cell in ws[row_number]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")


def _excel_response(workbook: Workbook, filename: str) -> HttpResponse:
    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    response = HttpResponse(
        output.getvalue(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    response["Content-Disposition"] = f'attachment; filename="{filename}"'
    return response


def _to_number_or_none(value):
    if value in (None, "", "—"):
        return None
    try:
        return float(str(value).replace(",", ".").strip())
    except Exception:
        return None


def _resolve_school_metrics(school):
    student_rate = getattr(school, "student_rate", None)
    required_agents = getattr(school, "required_agents_count", None)
    existing_agents = getattr(school, "existing_agents_count", None)
    needed_agents = getattr(school, "needed_agents_count", None)

    if student_rate not in (None, ""):
        try:
            student_rate_display = str(int(float(str(student_rate).replace(",", "."))))
        except Exception:
            student_rate_display = str(student_rate)
    else:
        student_rate_display = "—"

    required_agents_display = required_agents if required_agents not in (None, "") else "—"
    existing_agents_display = existing_agents if existing_agents not in (None, "") else "—"
    needed_agents_display = needed_agents if needed_agents not in (None, "") else "—"

    return {
        "student_rate_display": student_rate_display,
        "required_agents_display": required_agents_display,
        "existing_agents_display": existing_agents_display,
        "needed_agents_display": needed_agents_display,
        "student_rate_value": _to_number_or_none(student_rate),
        "required_agents_value": _to_number_or_none(required_agents),
        "existing_agents_value": _to_number_or_none(existing_agents),
        "needed_agents_value": _to_number_or_none(needed_agents),
    }


def _attach_school_metrics(school):
    metrics = _resolve_school_metrics(school)
    school.student_rate_display = metrics["student_rate_display"]
    school.required_agents_display = metrics["required_agents_display"]
    school.existing_agents_display = metrics["existing_agents_display"]
    school.needed_agents_display = metrics["needed_agents_display"]

    school.student_rate_value = metrics["student_rate_value"]
    school.required_agents_value = metrics["required_agents_value"]
    school.existing_agents_value = metrics["existing_agents_value"]
    school.needed_agents_value = metrics["needed_agents_value"]
    return school


def _base_schools_queryset():
    return (
        School.objects.select_related("sector", "school_unit", "parent_school")
        .annotate(agent_count=Count("agents"))
        .order_by("name")
    )


def _base_agents_queryset():
    return (
        Agent.objects.select_related("school", "school_unit", "sector")
        .order_by("full_name")
    )


def _base_external_agents_queryset():
    return (
        ExternalAgentSupply.objects.select_related(
            "sector",
            "preferred_school",
            "preferred_unit",
            "distributed_school",
            "distributed_unit",
            "linked_agent",
            "distributed_by",
        )
        .order_by("is_distributed", "full_name")
    )


def _base_transfers_queryset():
    return (
        TransferAction.objects.select_related(
            "agent",
            "external_supply",
            "from_school",
            "to_school",
            "from_unit",
            "to_unit",
            "sector",
            "executed_by",
        )
        .order_by("-executed_at")
    )


def _school_sector_choices():
    return (
        School.objects.select_related("sector")
        .exclude(sector_id__isnull=True)
        .values("sector_id", "sector__name")
        .distinct()
        .order_by("sector__name")
    )


def _agent_sector_choices():
    return (
        Agent.objects.select_related("sector")
        .exclude(sector_id__isnull=True)
        .values("sector_id", "sector__name")
        .distinct()
        .order_by("sector__name")
    )


def _external_sector_choices():
    return (
        ExternalAgentSupply.objects.select_related("sector")
        .exclude(sector_id__isnull=True)
        .values("sector_id", "sector__name")
        .distinct()
        .order_by("sector__name")
    )


def _transfer_sector_choices():
    return (
        TransferAction.objects.select_related("sector")
        .exclude(sector_id__isnull=True)
        .values("sector_id", "sector__name")
        .distinct()
        .order_by("sector__name")
    )


def _school_unit_sector_choices():
    return (
        SchoolUnit.objects.filter(is_active=True)
        .exclude(sector_id__isnull=True)
        .values("sector_id", "sector__name")
        .distinct()
        .order_by("sector__name")
    )


def _active_school_choices():
    return School.objects.filter(is_active=True).values("id", "name").order_by("name")


def _filter_schools_queryset(request, qs=None, prefix: str = ""):
    if qs is None:
        qs = _base_schools_queryset()

    q = request.GET.get(f"{prefix}q", "").strip()
    sector = request.GET.get(f"{prefix}sector", "").strip()
    status_raw = request.GET.get(f"{prefix}status", "").strip()
    status = _normalize_school_status_filter(status_raw)

    if q:
        qs = qs.filter(
            Q(name__icontains=q)
            | Q(ministry_number__icontains=q)
            | Q(school_unit__name__icontains=q)
            | Q(school_unit__unit_code__icontains=q)
        )

    if sector:
        qs = qs.filter(sector_id=sector)

    if status:
        qs = qs.filter(status=status)

    return qs, q, sector, status_raw


def _filter_agents_queryset(request, qs=None, prefix: str = ""):
    if qs is None:
        qs = _base_agents_queryset()

    q = request.GET.get(f"{prefix}q", "").strip()
    sector = request.GET.get(f"{prefix}sector", "").strip()
    school = request.GET.get(f"{prefix}school", "").strip()
    transfer_state = request.GET.get(f"{prefix}transfer_state", "").strip()
    available = request.GET.get(f"{prefix}available", "").strip()
    gender = request.GET.get(f"{prefix}gender", "").strip()

    has_gender_field = _agent_has_gender_field()

    if q:
        qs = qs.filter(
            Q(full_name__icontains=q)
            | Q(employee_number__icontains=q)
            | Q(national_id__icontains=q)
            | Q(school__name__icontains=q)
            | Q(school_unit__name__icontains=q)
        )

    if sector:
        qs = qs.filter(sector_id=sector)

    if school:
        qs = qs.filter(school_id=school)

    if transfer_state:
        qs = qs.filter(transfer_state=transfer_state)

    if available == "1":
        qs = qs.filter(is_available_for_transfer=True)
    elif available == "0":
        qs = qs.filter(is_available_for_transfer=False)

    if has_gender_field and gender:
        qs = qs.filter(gender=gender)
    else:
        gender = ""

    return qs, q, sector, school, transfer_state, available, gender


def _filter_external_agents_queryset(request, qs=None, prefix: str = ""):
    if qs is None:
        qs = _base_external_agents_queryset()

    q = request.GET.get(f"{prefix}q", "").strip()
    sector = request.GET.get(f"{prefix}sector", "").strip()
    gender = request.GET.get(f"{prefix}gender", "").strip()
    distributed = request.GET.get(f"{prefix}distributed", "").strip()

    has_gender_field = _external_agent_has_gender_field()

    if q:
        qs = qs.filter(
            Q(full_name__icontains=q)
            | Q(employee_number__icontains=q)
            | Q(national_id__icontains=q)
            | Q(preferred_school__name__icontains=q)
            | Q(distributed_school__name__icontains=q)
        )

    if sector:
        qs = qs.filter(sector_id=sector)

    if has_gender_field and gender:
        qs = qs.filter(gender=gender)
    else:
        gender = ""

    if distributed == "1":
        qs = qs.filter(is_distributed=True)
    elif distributed == "0":
        qs = qs.filter(is_distributed=False)

    return qs, q, sector, gender, distributed


def _filter_transfers_queryset(request, qs=None, prefix: str = ""):
    if qs is None:
        qs = _base_transfers_queryset()

    q = request.GET.get(f"{prefix}q", "").strip()
    sector = request.GET.get(f"{prefix}sector", "").strip()
    status = request.GET.get(f"{prefix}status", "").strip()

    if q:
        qs = qs.filter(
            Q(agent__full_name__icontains=q)
            | Q(agent__employee_number__icontains=q)
            | Q(from_school__name__icontains=q)
            | Q(to_school__name__icontains=q)
            | Q(from_unit__name__icontains=q)
            | Q(to_unit__name__icontains=q)
        )

    if sector:
        qs = qs.filter(sector_id=sector)

    if status:
        qs = qs.filter(status=status)

    return qs, q, sector, status


def _build_dashboard_sector_gender_summary():
    has_unit_gender_field = _school_unit_has_gender_field()
    has_school_gender_field = _school_has_gender_field()

    grouped = {}

    if has_unit_gender_field:
        gender_choices = dict(_get_school_unit_gender_choices())

        raw_rows = list(
            SchoolUnit.objects.values("sector__name", "gender")
            .annotate(
                total=Count("id"),
                surplus=Count("id", filter=Q(status=SchoolStatus.SURPLUS)),
                deficit=Count("id", filter=Q(status=SchoolStatus.DEFICIT)),
                balanced=Count("id", filter=Q(status=SchoolStatus.BALANCED)),
            )
            .order_by("sector__name", "gender")
        )

        for row in raw_rows:
            sector_name = row["sector__name"] or "—"
            gender_value = row["gender"]
            gender_label = gender_choices.get(gender_value, str(gender_value or "غير محدد"))

            if sector_name not in grouped:
                grouped[sector_name] = {
                    "sector_name": sector_name,
                    "sector_total": 0,
                    "sector_surplus": 0,
                    "sector_deficit": 0,
                    "sector_balanced": 0,
                    "rows": [],
                }

            grouped[sector_name]["rows"].append(
                {
                    "gender_value": gender_value,
                    "gender_label": gender_label,
                    "total": row["total"],
                    "surplus": row["surplus"],
                    "deficit": row["deficit"],
                    "balanced": row["balanced"],
                }
            )

            grouped[sector_name]["sector_total"] += row["total"]
            grouped[sector_name]["sector_surplus"] += row["surplus"]
            grouped[sector_name]["sector_deficit"] += row["deficit"]
            grouped[sector_name]["sector_balanced"] += row["balanced"]

        results = list(grouped.values())
        results.sort(key=lambda x: x["sector_name"])
        return results, True

    if has_school_gender_field:
        gender_choices = dict(_get_school_gender_choices())

        raw_rows = list(
            School.objects.filter(school_unit__isnull=False)
            .values("sector__name", "gender")
            .annotate(
                total=Count("school_unit", distinct=True),
                surplus=Count(
                    "school_unit",
                    filter=Q(school_unit__status=SchoolStatus.SURPLUS),
                    distinct=True,
                ),
                deficit=Count(
                    "school_unit",
                    filter=Q(school_unit__status=SchoolStatus.DEFICIT),
                    distinct=True,
                ),
                balanced=Count(
                    "school_unit",
                    filter=Q(school_unit__status=SchoolStatus.BALANCED),
                    distinct=True,
                ),
            )
            .order_by("sector__name", "gender")
        )

        for row in raw_rows:
            sector_name = row["sector__name"] or "—"
            gender_value = row["gender"]
            gender_label = gender_choices.get(gender_value, str(gender_value or "غير محدد"))

            if sector_name not in grouped:
                grouped[sector_name] = {
                    "sector_name": sector_name,
                    "sector_total": 0,
                    "sector_surplus": 0,
                    "sector_deficit": 0,
                    "sector_balanced": 0,
                    "rows": [],
                }

            grouped[sector_name]["rows"].append(
                {
                    "gender_value": gender_value,
                    "gender_label": gender_label,
                    "total": row["total"],
                    "surplus": row["surplus"],
                    "deficit": row["deficit"],
                    "balanced": row["balanced"],
                }
            )

            grouped[sector_name]["sector_total"] += row["total"]
            grouped[sector_name]["sector_surplus"] += row["surplus"]
            grouped[sector_name]["sector_deficit"] += row["deficit"]
            grouped[sector_name]["sector_balanced"] += row["balanced"]

        results = list(grouped.values())
        results.sort(key=lambda x: x["sector_name"])
        return results, True

    raw_rows = list(
        SchoolUnit.objects.values("sector__name")
        .annotate(
            sector_total=Count("id"),
            sector_surplus=Count("id", filter=Q(status=SchoolStatus.SURPLUS)),
            sector_deficit=Count("id", filter=Q(status=SchoolStatus.DEFICIT)),
            sector_balanced=Count("id", filter=Q(status=SchoolStatus.BALANCED)),
        )
        .order_by("sector__name")
    )

    results = []
    for row in raw_rows:
        results.append(
            {
                "sector_name": row["sector__name"] or "—",
                "sector_total": row["sector_total"],
                "sector_surplus": row["sector_surplus"],
                "sector_deficit": row["sector_deficit"],
                "sector_balanced": row["sector_balanced"],
                "rows": [],
            }
        )

    return results, False


# =========================================================
# لوحة التحكم
# =========================================================
@login_required
def dashboard_view(request):
    total_schools = School.objects.count()
    surplus_schools = School.objects.filter(status=SchoolStatus.SURPLUS).count()
    deficit_schools = School.objects.filter(status=SchoolStatus.DEFICIT).count()
    balanced_schools = School.objects.filter(status=SchoolStatus.BALANCED).count()

    total_units = SchoolUnit.objects.count()
    surplus_units = SchoolUnit.objects.filter(status=SchoolStatus.SURPLUS).count()
    deficit_units = SchoolUnit.objects.filter(status=SchoolStatus.DEFICIT).count()
    balanced_units = SchoolUnit.objects.filter(status=SchoolStatus.BALANCED).count()

    total_agents = Agent.objects.count()
    available_agents = Agent.objects.filter(
        is_active=True,
        is_available_for_transfer=True,
    ).count()

    total_external_agents = ExternalAgentSupply.objects.count()
    distributed_external_agents = ExternalAgentSupply.objects.filter(is_distributed=True).count()
    undistributed_external_agents = ExternalAgentSupply.objects.filter(is_distributed=False).count()

    total_transfers = TransferAction.objects.count()
    internal_transfers = TransferAction.objects.filter(
        action_type=TransferActionType.TRANSFER_TO_DEFICIT
    ).count()
    external_transfers = TransferAction.objects.filter(
        action_type=TransferActionType.EXTERNAL_ASSIGNMENT
    ).count()

    recent_transfers = _base_transfers_queryset()[:10]

    latest_imports = (
        ImportBatch.objects.select_related("uploaded_by")
        .order_by("-created_at")[:5]
    )

    latest_reports = (
        ReportExport.objects.select_related("created_by")
        .order_by("-created_at")[:5]
    )

    sectors_summary, sectors_summary_has_gender = _build_dashboard_sector_gender_summary()

    remaining_gap = max(deficit_units - surplus_units - distributed_external_agents, 0)

    context = {
        "page_title": "لوحة التحكم",
        "total_schools": total_schools,
        "surplus_schools": surplus_schools,
        "deficit_schools": deficit_schools,
        "balanced_schools": balanced_schools,
        "total_units": total_units,
        "surplus_units": surplus_units,
        "deficit_units": deficit_units,
        "balanced_units": balanced_units,
        "total_agents": total_agents,
        "available_agents": available_agents,
        "total_external_agents": total_external_agents,
        "distributed_external_agents": distributed_external_agents,
        "undistributed_external_agents": undistributed_external_agents,
        "total_transfers": total_transfers,
        "internal_transfers": internal_transfers,
        "external_transfers": external_transfers,
        "remaining_gap": remaining_gap,
        "recent_transfers": recent_transfers,
        "latest_imports": latest_imports,
        "latest_reports": latest_reports,
        "sectors_summary": sectors_summary,
        "sectors_summary_has_gender": sectors_summary_has_gender,
    }
    return render(request, "portal/dashboard.html", context)


# =========================================================
# البوابة الداخلية
# =========================================================
@login_required
def entry_gate_view(request):
    total_schools = School.objects.count()
    total_units = SchoolUnit.objects.count()
    total_agents = Agent.objects.count()
    available_agents = Agent.objects.filter(
        is_active=True,
        is_available_for_transfer=True,
    ).count()

    deficit_units = SchoolUnit.objects.filter(status=SchoolStatus.DEFICIT).count()
    surplus_units = SchoolUnit.objects.filter(status=SchoolStatus.SURPLUS).count()
    balanced_units = SchoolUnit.objects.filter(status=SchoolStatus.BALANCED).count()

    total_external_agents = ExternalAgentSupply.objects.count()
    distributed_external_agents = ExternalAgentSupply.objects.filter(is_distributed=True).count()
    undistributed_external_agents = ExternalAgentSupply.objects.filter(is_distributed=False).count()

    internal_transfers = TransferAction.objects.filter(
        action_type=TransferActionType.TRANSFER_TO_DEFICIT
    ).count()
    external_transfers = TransferAction.objects.filter(
        action_type=TransferActionType.EXTERNAL_ASSIGNMENT
    ).count()

    remaining_gap = max(deficit_units - surplus_units - distributed_external_agents, 0)

    context = {
        "page_title": "البوابة الداخلية",
        "total_schools": total_schools,
        "total_units": total_units,
        "total_agents": total_agents,
        "available_agents": available_agents,
        "deficit_units": deficit_units,
        "surplus_units": surplus_units,
        "balanced_units": balanced_units,
        "total_external_agents": total_external_agents,
        "distributed_external_agents": distributed_external_agents,
        "undistributed_external_agents": undistributed_external_agents,
        "internal_transfers": internal_transfers,
        "external_transfers": external_transfers,
        "remaining_gap": remaining_gap,
    }
    return render(request, "portal/entry_gate.html", context)


# =========================================================
# المدارس
# =========================================================
@login_required
def school_list_view(request):
    qs, q, sector, status = _filter_schools_queryset(request)

    paginator = Paginator(qs, 20)
    page_obj = paginator.get_page(request.GET.get("page"))

    for school in page_obj.object_list:
        _attach_school_metrics(school)

    context = {
        "page_title": "المدارس",
        "page_obj": page_obj,
        "q": q,
        "selected_sector": sector,
        "selected_status": status,
        "school_statuses": SchoolStatus.choices,
        "sectors": _school_sector_choices(),
        "total_schools_count": School.objects.count(),
        "surplus_schools_count": School.objects.filter(status=SchoolStatus.SURPLUS).count(),
        "deficit_schools_count": School.objects.filter(status=SchoolStatus.DEFICIT).count(),
        "balanced_schools_count": School.objects.filter(status=SchoolStatus.BALANCED).count(),
        "total_units_count": SchoolUnit.objects.count(),
        "surplus_units_count": SchoolUnit.objects.filter(status=SchoolStatus.SURPLUS).count(),
        "deficit_units_count": SchoolUnit.objects.filter(status=SchoolStatus.DEFICIT).count(),
        "balanced_units_count": SchoolUnit.objects.filter(status=SchoolStatus.BALANCED).count(),
    }
    return render(request, "portal/school_list.html", context)


@login_required
def school_detail_view(request, pk: int):
    school = get_object_or_404(
        _base_schools_queryset(),
        pk=pk,
    )

    _attach_school_metrics(school)

    agents = list(
        school.agents.select_related("school", "school_unit", "sector")
        .filter(is_active=True)
        .order_by("full_name")
    )

    school.agent_count = len(agents)

    outgoing_transfers = (
        school.outgoing_transfers.select_related(
            "agent",
            "to_school",
            "to_unit",
            "executed_by",
        )
        .order_by("-executed_at")[:10]
    )

    incoming_transfers = (
        school.incoming_transfers.select_related(
            "agent",
            "from_school",
            "from_unit",
            "executed_by",
        )
        .order_by("-executed_at")[:10]
    )

    related_unit_schools = School.objects.none()
    if school.school_unit_id:
        related_unit_schools = (
            School.objects.select_related("sector", "school_unit", "parent_school")
            .filter(school_unit=school.school_unit)
            .order_by("name")
        )

    context = {
        "page_title": "تفاصيل المدرسة",
        "school": school,
        "agents": agents,
        "outgoing_transfers": outgoing_transfers,
        "incoming_transfers": incoming_transfers,
        "related_unit_schools": related_unit_schools,
    }
    return render(request, "portal/school_detail.html", context)


# =========================================================
# الوكلاء
# =========================================================
@login_required
def agent_list_view(request):
    qs, q, sector, school, transfer_state, available, gender = _filter_agents_queryset(request)

    paginator = Paginator(qs, 20)
    page_obj = paginator.get_page(request.GET.get("page"))

    context = {
        "page_title": "الوكلاء",
        "page_obj": page_obj,
        "q": q,
        "selected_sector": sector,
        "selected_school": school,
        "selected_transfer_state": transfer_state,
        "selected_available": available,
        "selected_gender": gender,
        "gender_choices": _get_agent_gender_choices(),
        "has_gender_field": _agent_has_gender_field(),
        "sectors": _agent_sector_choices(),
        "schools": _active_school_choices(),
    }
    return render(request, "portal/agent_list.html", context)


@login_required
def agent_detail_view(request, pk: int):
    agent = get_object_or_404(
        Agent.objects.select_related("school", "school_unit", "sector"),
        pk=pk,
    )

    transfers = (
        agent.transfer_actions.select_related(
            "from_school",
            "to_school",
            "from_unit",
            "to_unit",
            "executed_by",
            "external_supply",
        )
        .order_by("-executed_at")
    )

    unit_schools = School.objects.none()
    if agent.school_unit_id:
        unit_schools = (
            School.objects.select_related("sector", "school_unit", "parent_school")
            .filter(school_unit=agent.school_unit)
            .order_by("name")
        )

    context = {
        "page_title": "تفاصيل الوكيل",
        "agent": agent,
        "transfers": transfers,
        "unit_schools": unit_schools,
    }
    return render(request, "portal/agent_detail.html", context)


# =========================================================
# وكلاء سد العجز
# =========================================================
@login_required
def external_agent_list_view(request):
    qs, q, sector, gender, distributed = _filter_external_agents_queryset(request)

    paginator = Paginator(qs, 20)
    page_obj = paginator.get_page(request.GET.get("page"))

    context = {
        "page_title": "وكلاء سد العجز",
        "page_obj": page_obj,
        "q": q,
        "selected_sector": sector,
        "selected_gender": gender,
        "selected_distributed": distributed,
        "gender_choices": _get_external_agent_gender_choices(),
        "sectors": _external_sector_choices(),
        "external_total_count": ExternalAgentSupply.objects.count(),
        "external_distributed_count": ExternalAgentSupply.objects.filter(is_distributed=True).count(),
        "external_undistributed_count": ExternalAgentSupply.objects.filter(is_distributed=False).count(),
    }
    return render(request, "portal/external_agent_list.html", context)


@login_required
def external_distribution_view(request):
    sector_id = request.GET.get("sector", "").strip() or request.POST.get("sector_id", "").strip()
    selected_gender = request.GET.get("gender", "").strip() or request.POST.get("gender", "").strip()

    selected_sector = None
    if sector_id:
        sector_carrier = (
            School.objects.select_related("sector")
            .filter(sector_id=sector_id)
            .first()
        )
        selected_sector = sector_carrier.sector if sector_carrier else None

    if request.method == "POST":
        form = ExternalDistributionForm(
            request.POST,
            sector=selected_sector,
            gender=selected_gender,
            initial={
                "sector_id": sector_id,
                "gender": selected_gender,
            },
        )
        if form.is_valid():
            result = execute_external_distribution(
                external_supply_id=form.cleaned_data["external_supply_id"],
                to_school_id=form.cleaned_data["to_school_id"],
                executed_by=request.user,
                notes=form.cleaned_data.get("notes", ""),
            )

            if result.ok:
                messages.success(request, result.message)
                return redirect("portal:transfer_detail", pk=result.obj.pk)

            messages.error(request, result.message)
    else:
        form = ExternalDistributionForm(
            sector=selected_sector,
            gender=selected_gender,
            initial={
                "sector_id": sector_id,
                "gender": selected_gender,
            },
        )

    supplies = ExternalAgentSupply.objects.select_related(
        "sector",
        "preferred_school",
        "preferred_unit",
    ).filter(
        is_active=True,
        is_distributed=False,
    ).order_by("full_name")

    deficit_schools = School.objects.select_related(
        "sector",
        "school_unit",
        "parent_school",
    ).filter(
        is_active=True,
        school_unit__is_active=True,
        school_unit__status__in=[SchoolStatus.DEFICIT, SchoolStatus.BALANCED],
    ).order_by("name")

    if sector_id:
        supplies = supplies.filter(sector_id=sector_id)
        deficit_schools = deficit_schools.filter(sector_id=sector_id)

    if selected_gender:
        if _external_agent_has_gender_field():
            supplies = supplies.filter(gender=selected_gender)
        if _school_has_gender_field():
            deficit_schools = deficit_schools.filter(gender=selected_gender)

    context = {
        "page_title": "الإسناد الخارجي لسد العجز",
        "form": form,
        "sectors": _school_sector_choices(),
        "selected_sector": sector_id,
        "selected_gender": selected_gender,
        "gender_choices": _get_external_agent_gender_choices(),
        "supplies": supplies,
        "deficit_schools": deficit_schools,
    }
    return render(request, "portal/external_distribution.html", context)


# =========================================================
# المعالجات
# =========================================================
@login_required
def transfer_history_view(request):
    qs, q, sector, status = _filter_transfers_queryset(request)

    paginator = Paginator(qs, 20)
    page_obj = paginator.get_page(request.GET.get("page"))

    context = {
        "page_title": "سجل المعالجات",
        "page_obj": page_obj,
        "q": q,
        "selected_sector": sector,
        "selected_status": status,
        "sectors": _transfer_sector_choices(),
    }
    return render(request, "portal/transfer_history.html", context)


@login_required
def transfer_detail_view(request, pk: int):
    transfer = get_object_or_404(
        TransferAction.objects.select_related(
            "agent",
            "external_supply",
            "from_school",
            "to_school",
            "from_unit",
            "to_unit",
            "sector",
            "executed_by",
            "reverted_by",
        ),
        pk=pk,
    )

    logs = transfer.logs.select_related("user").order_by("-created_at")

    context = {
        "page_title": "تفاصيل المعالجة",
        "transfer": transfer,
        "logs": logs,
    }
    return render(request, "portal/transfer_detail.html", context)


@login_required
def transfer_process_view(request):
    sector_id = request.GET.get("sector", "").strip() or request.POST.get("sector_id", "").strip()
    from_school_id = request.GET.get("from_school", "").strip() or request.POST.get("from_school_id", "").strip()

    has_gender_field = _agent_has_gender_field()
    selected_gender = ""
    if has_gender_field:
        selected_gender = (
            request.GET.get("gender", "").strip()
            or request.POST.get("gender", "").strip()
        )

    from_schools = School.objects.none()
    to_schools = School.objects.none()
    candidate_agents = Agent.objects.none()
    selected_from_school = None
    execute_form = None
    scope_note = ""

    school_gender_filter = {}
    agent_gender_filter = {}

    if has_gender_field and selected_gender:
        school_gender_filter = {"gender": selected_gender}
        agent_gender_filter = {"gender": selected_gender}

    if sector_id:
        from_schools = (
            School.objects.select_related("sector", "school_unit", "parent_school")
            .filter(
                sector_id=sector_id,
                is_active=True,
                status=SchoolStatus.SURPLUS,
                **school_gender_filter,
            )
            .order_by("name")
        )

        to_schools = (
            School.objects.select_related("sector", "school_unit", "parent_school")
            .filter(
                sector_id=sector_id,
                is_active=True,
                status__in=[SchoolStatus.DEFICIT, SchoolStatus.BALANCED],
                **school_gender_filter,
            )
            .order_by("name")
        )

        if has_gender_field and selected_gender:
            gender_label = _choice_label(selected_gender, _get_agent_gender_choices(), "غير محدد")
            scope_note = f"تم تقييد نطاق المعالجة داخل القطاع المحدد وعلى جنس: {gender_label}."
        elif has_gender_field:
            scope_note = "تم فتح نطاق المعالجة داخل القطاع المحدد. اختر الجنس لتضييق المدارس والوكلاء."
        else:
            scope_note = "تم فتح نطاق المعالجة داخل القطاع المحدد."

    if sector_id and from_school_id:
        selected_from_school = get_object_or_404(
            School.objects.select_related("sector", "school_unit", "parent_school"),
            pk=from_school_id,
            sector_id=sector_id,
            is_active=True,
            **school_gender_filter,
        )

        candidate_agents = (
            Agent.objects.select_related("school", "school_unit", "sector")
            .filter(
                school=selected_from_school,
                is_active=True,
                is_available_for_transfer=True,
                **agent_gender_filter,
            )
            .order_by("full_name")
        )

        to_schools = to_schools.exclude(pk=selected_from_school.pk)

    if request.method == "POST":
        if selected_from_school is None:
            messages.error(request, "يرجى اختيار القطاع والمدرسة المصدر أولًا.")
            return redirect("portal:transfer_process")

        execute_form = TransferExecuteForm(
            request.POST,
            surplus_school=selected_from_school,
            initial={
                "sector_id": sector_id,
                "from_school_id": from_school_id,
                "gender": selected_gender,
            },
        )

        if execute_form.is_valid():
            result = execute_transfer_action(
                agent_id=execute_form.cleaned_data["agent_id"],
                from_school_id=execute_form.cleaned_data["from_school_id"],
                to_school_id=execute_form.cleaned_data["to_school_id"],
                executed_by=request.user,
                notes=execute_form.cleaned_data.get("notes", ""),
            )

            if result.ok:
                messages.success(request, result.message)
                return redirect("portal:transfer_detail", pk=result.obj.pk)

            messages.error(request, result.message)

    else:
        if selected_from_school is not None:
            execute_form = TransferExecuteForm(
                initial={
                    "sector_id": sector_id,
                    "from_school_id": from_school_id,
                    "gender": selected_gender,
                },
                surplus_school=selected_from_school,
            )

    selected_unit = (
        selected_from_school.school_unit
        if selected_from_school and selected_from_school.school_unit_id
        else None
    )

    context = {
        "page_title": "تنفيذ المعالجة",
        "sectors": _school_unit_sector_choices(),
        "from_schools": from_schools,
        "to_schools": to_schools,
        "candidate_agents": candidate_agents,
        "selected_sector": sector_id,
        "selected_gender": selected_gender,
        "selected_from_school": selected_from_school,
        "selected_from_school_id": from_school_id,
        "selected_unit": selected_unit,
        "execute_form": execute_form,
        "gender_choices": _get_agent_gender_choices(),
        "has_gender_field": has_gender_field,
        "scope_note": scope_note,
    }
    return render(request, "portal/transfer_process.html", context)


# =========================================================
# مركز الاستيراد
# =========================================================
@login_required
def import_center_view(request):
    form = ImportBatchForm(request.POST or None, request.FILES or None)

    if request.method == "POST":
        if form.is_valid():
            batch = form.save(commit=False)
            batch.uploaded_by = request.user
            batch.save()

            if batch.batch_type == ImportBatchType.SCHOOL_BALANCE:
                result = import_school_balance_batch(batch)
            elif batch.batch_type == ImportBatchType.AGENTS:
                result = import_agents_batch(batch)
            elif batch.batch_type == ImportBatchType.EXTERNAL_AGENTS:
                result = import_external_agents_batch(batch)
            else:
                result = None

            if result is None:
                messages.error(request, "نوع دفعة الاستيراد غير معروف.")
            elif result.ok:
                messages.success(request, result.message)
            else:
                messages.error(request, result.message)

            return redirect("portal:import_center")

        messages.error(request, "تعذر رفع الملف. تأكد من صحة البيانات المدخلة.")

    batches = (
        ImportBatch.objects.select_related("uploaded_by")
        .order_by("-created_at")
    )

    paginator = Paginator(batches, 15)
    page_obj = paginator.get_page(request.GET.get("page"))

    context = {
        "page_title": "مركز الاستيراد",
        "page_obj": page_obj,
        "form": form,
        "imports_total_count": ImportBatch.objects.count(),
        "imports_done_count": ImportBatch.objects.filter(status=ImportBatchStatus.DONE).count(),
        "imports_partial_count": ImportBatch.objects.filter(status=ImportBatchStatus.PARTIAL).count(),
        "imports_failed_count": ImportBatch.objects.filter(status=ImportBatchStatus.FAILED).count(),
        "imports_processing_count": ImportBatch.objects.filter(status=ImportBatchStatus.PROCESSING).count(),
    }
    return render(request, "portal/import_center.html", context)


# =========================================================
# الصفحة الرئيسية للتقارير
# =========================================================
@login_required
def reports_home_view(request):
    schools_qs, schools_q, schools_sector, schools_status = _filter_schools_queryset(
        request,
        qs=_base_schools_queryset(),
        prefix="schools_",
    )

    agents_qs, agents_q, agents_sector, agents_school, agents_transfer_state, agents_available, agents_gender = _filter_agents_queryset(
        request,
        qs=_base_agents_queryset(),
        prefix="agents_",
    )

    transfers_qs, transfers_q, transfers_sector, transfers_status = _filter_transfers_queryset(
        request,
        qs=_base_transfers_queryset(),
        prefix="transfers_",
    )

    exports = (
        ReportExport.objects.select_related("created_by")
        .order_by("-created_at")
    )

    paginator = Paginator(exports, 15)
    page_obj = paginator.get_page(request.GET.get("page"))

    context = {
        "page_title": "التقارير",
        "page_obj": page_obj,
        "schools_count": schools_qs.count(),
        "agents_count": agents_qs.count(),
        "transfers_count": transfers_qs.count(),
        "external_agents_count": ExternalAgentSupply.objects.count(),
        "gender_choices": _get_agent_gender_choices(),
        "has_gender_field": _agent_has_gender_field(),
        "school_statuses": SchoolStatus.choices,
        "schools_q": schools_q,
        "schools_selected_sector": schools_sector,
        "schools_selected_status": schools_status,
        "agents_q": agents_q,
        "agents_selected_sector": agents_sector,
        "agents_selected_school": agents_school,
        "agents_selected_transfer_state": agents_transfer_state,
        "agents_selected_available": agents_available,
        "agents_selected_gender": agents_gender,
        "transfers_q": transfers_q,
        "transfers_selected_sector": transfers_sector,
        "transfers_selected_status": transfers_status,
        "schools_sectors": _school_sector_choices(),
        "agents_sectors": _agent_sector_choices(),
        "transfer_sectors": _transfer_sector_choices(),
        "schools": _active_school_choices(),
    }
    return render(request, "portal/reports_home.html", context)


# =========================================================
# تقارير الطباعة
# =========================================================
@login_required
def schools_print_view(request):
    qs, q, sector, status = _filter_schools_queryset(request)
    normalized_status = _normalize_school_status_filter(status)

    for school in qs:
        _attach_school_metrics(school)

    context = {
        "page_title": "تقرير المدارس",
        "report_title": "تقرير المدارس",
        "items": qs,
        "q": q,
        "selected_sector": sector,
        "selected_sector_label": (
            School.objects.filter(sector_id=sector)
            .values_list("sector__name", flat=True)
            .first()
            if sector else ""
        ),
        "selected_status": status,
        "selected_status_label": _choice_label(normalized_status, SchoolStatus.choices, ""),
    }
    return render(request, "portal/reports/print_schools.html", context)


@login_required
def agents_print_view(request):
    qs, q, sector, school, transfer_state, available, gender = _filter_agents_queryset(request)

    transfer_state_choices = Agent._meta.get_field("transfer_state").choices

    context = {
        "page_title": "تقرير الوكلاء",
        "report_title": "تقرير الوكلاء",
        "items": qs,
        "q": q,
        "selected_sector": sector,
        "selected_sector_label": (
            Agent.objects.filter(sector_id=sector)
            .values_list("sector__name", flat=True)
            .first()
            if sector else ""
        ),
        "selected_school": school,
        "selected_school_label": (
            School.objects.filter(pk=school).values_list("name", flat=True).first()
            if school else ""
        ),
        "selected_transfer_state": transfer_state,
        "selected_transfer_state_label": _choice_label(
            transfer_state,
            transfer_state_choices,
            transfer_state,
        ) if transfer_state else "",
        "selected_available": available,
        "selected_available_label": (
            "متاح للمعالجة" if available == "1"
            else "غير متاح" if available == "0"
            else ""
        ),
        "selected_gender": gender,
        "selected_gender_label": _choice_label(gender, _get_agent_gender_choices(), ""),
        "has_gender_field": _agent_has_gender_field(),
    }
    return render(request, "portal/reports/print_agents.html", context)


@login_required
def transfers_print_view(request):
    qs, q, sector, status = _filter_transfers_queryset(request)

    status_choices = TransferAction._meta.get_field("status").choices

    context = {
        "page_title": "تقرير المعالجات",
        "report_title": "تقرير المعالجات",
        "items": qs,
        "q": q,
        "selected_sector": sector,
        "selected_sector_label": (
            TransferAction.objects.filter(sector_id=sector)
            .values_list("sector__name", flat=True)
            .first()
            if sector else ""
        ),
        "selected_status": status,
        "selected_status_label": _choice_label(status, status_choices, status) if status else "",
    }
    return render(request, "portal/reports/print_transfers.html", context)


# =========================================================
# تصدير Excel
# =========================================================
@login_required
def schools_excel_view(request):
    qs, _, _, _ = _filter_schools_queryset(request)

    wb = Workbook()
    ws = wb.active
    ws.title = "المدارس"

    ws.append([
        "م",
        "اسم المدرسة",
        "الرقم الوزاري",
        "القطاع",
        "الوحدة المدرسية",
        "رمز الوحدة",
        "المدرسة الأساسية",
        "الحالة",
        "معدل الطلاب",
        "اللازم وكيل",
        "الموجود وكيل",
        "الاحتياج وكيل",
        "عدد الوكلاء",
        "نشطة",
    ])
    _style_excel_header(ws)

    for i, school in enumerate(qs, start=1):
        _attach_school_metrics(school)

        ws.append([
            i,
            school.name,
            school.ministry_number,
            school.sector.name if school.sector else "",
            school.school_unit.name if school.school_unit else "",
            school.school_unit.unit_code if school.school_unit else "",
            school.parent_school.name if school.parent_school else "",
            school.get_status_display() if hasattr(school, "get_status_display") else school.status,
            school.student_rate_display,
            school.required_agents_display,
            school.existing_agents_display,
            school.needed_agents_display,
            getattr(school, "agent_count", 0),
            "نعم" if school.is_active else "لا",
        ])

    _autosize_worksheet(ws)
    return _excel_response(wb, "schools_report.xlsx")


@login_required
def agents_excel_view(request):
    qs, _, _, _, _, _, _ = _filter_agents_queryset(request)
    has_gender_field = _agent_has_gender_field()

    wb = Workbook()
    ws = wb.active
    ws.title = "الوكلاء"

    ws.append([
        "م",
        "اسم الوكيل",
        "السجل المدني",
        "الرقم الوظيفي",
        "الجنس",
        "القطاع",
        "المدرسة",
        "الوحدة المدرسية",
        "مصدر الوكيل",
        "حالة النقل",
        "متاح للنقل",
        "نشط",
    ])
    _style_excel_header(ws)

    for i, agent in enumerate(qs, start=1):
        if has_gender_field and hasattr(agent, "get_gender_display"):
            gender_display = agent.get_gender_display() or ""
        else:
            gender_display = ""

        if hasattr(agent, "get_transfer_state_display"):
            transfer_state_display = agent.get_transfer_state_display() or ""
        else:
            transfer_state_display = getattr(agent, "transfer_state", "")

        if hasattr(agent, "get_source_type_display"):
            source_display = agent.get_source_type_display() or ""
        else:
            source_display = getattr(agent, "source_type", "")

        ws.append([
            i,
            agent.full_name,
            agent.national_id,
            agent.employee_number,
            gender_display,
            agent.sector.name if agent.sector else "",
            agent.school.name if agent.school else "",
            agent.school_unit.name if agent.school_unit else "",
            source_display,
            transfer_state_display,
            "نعم" if agent.is_available_for_transfer else "لا",
            "نعم" if agent.is_active else "لا",
        ])

    _autosize_worksheet(ws)
    return _excel_response(wb, "agents_report.xlsx")


@login_required
def transfers_excel_view(request):
    qs, _, _, _ = _filter_transfers_queryset(request)

    wb = Workbook()
    ws = wb.active
    ws.title = "المعالجات"

    ws.append([
        "م",
        "نوع المعالجة",
        "الوكيل",
        "الرقم الوظيفي",
        "القطاع",
        "من مدرسة",
        "من وحدة",
        "إلى مدرسة",
        "إلى وحدة",
        "الحالة",
        "المنفذ",
        "تاريخ التنفيذ",
        "ملاحظات",
    ])
    _style_excel_header(ws)

    for i, item in enumerate(qs, start=1):
        status_display = item.get_status_display() if hasattr(item, "get_status_display") else item.status
        action_type_display = item.get_action_type_display() if hasattr(item, "get_action_type_display") else item.action_type
        executed_at = item.executed_at.strftime("%Y-%m-%d %H:%M") if item.executed_at else ""

        if item.executed_by:
            if hasattr(item.executed_by, "get_full_name") and item.executed_by.get_full_name():
                executed_by_name = item.executed_by.get_full_name()
            else:
                executed_by_name = str(item.executed_by)
        else:
            executed_by_name = ""

        ws.append([
            i,
            action_type_display,
            item.agent.full_name if item.agent else "",
            item.agent.employee_number if item.agent else "",
            item.sector.name if item.sector else "",
            item.from_school.name if item.from_school else "",
            item.from_unit.name if item.from_unit else "",
            item.to_school.name if item.to_school else "",
            item.to_unit.name if item.to_unit else "",
            status_display,
            executed_by_name,
            executed_at,
            item.notes or "",
        ])

    _autosize_worksheet(ws)
    return _excel_response(wb, "transfers_report.xlsx")