# portal/admin.py
from django.contrib import admin

from .models import (
    Sector,
    School,
    Agent,
    ImportBatch,
    SchoolBalanceImportRow,
    AgentImportRow,
    TransferAction,
    TransferActionLog,
    ActivityLog,
    ReportExport,
)


# =========================================================
# Inline Models
# =========================================================
class SchoolBalanceImportRowInline(admin.TabularInline):
    model = SchoolBalanceImportRow
    extra = 0
    fields = (
        "row_number",
        "school_name",
        "ministry_number",
        "sector_name",
        "surplus_value",
        "deficit_value",
        "balance_value",
        "row_status",
        "row_errors",
    )
    readonly_fields = fields
    show_change_link = False
    can_delete = False


class AgentImportRowInline(admin.TabularInline):
    model = AgentImportRow
    extra = 0
    fields = (
        "row_number",
        "employee_number",
        "full_name",
        "school_name",
        "ministry_school_number",
        "sector_name",
        "row_status",
        "row_errors",
    )
    readonly_fields = fields
    show_change_link = False
    can_delete = False


class TransferActionLogInline(admin.TabularInline):
    model = TransferActionLog
    extra = 0
    fields = ("created_at", "user", "action", "description", "meta_data")
    readonly_fields = fields
    show_change_link = False


# =========================================================
# Sector
# =========================================================
@admin.register(Sector)
class SectorAdmin(admin.ModelAdmin):
    list_display = ("name", "code", "is_active", "created_at")
    list_filter = ("is_active",)
    search_fields = ("name", "code")
    ordering = ("name",)


# =========================================================
# School
# =========================================================
@admin.register(School)
class SchoolAdmin(admin.ModelAdmin):
    list_display = (
        "name",
        "ministry_number",
        "sector",
        "balance",
        "status",
        "is_active",
        "created_at",
    )
    list_filter = ("status", "sector", "is_active")
    search_fields = ("name", "ministry_number")
    ordering = ("name",)
    list_editable = ("is_active",)
    readonly_fields = ("status", "created_at", "updated_at")
    fieldsets = (
        ("البيانات الأساسية", {
            "fields": (
                "name",
                "ministry_number",
                "sector",
            )
        }),
        ("الحالة العددية", {
            "fields": (
                "balance",
                "status",
            )
        }),
        ("معلومات إضافية", {
            "fields": (
                "is_active",
                "notes",
            )
        }),
        ("التواريخ", {
            "fields": (
                "created_at",
                "updated_at",
            )
        }),
    )

    @admin.display(description="عدد الوكلاء")
    def agents_count(self, obj):
        return obj.agents.count()


# =========================================================
# Agent
# =========================================================
@admin.register(Agent)
class AgentAdmin(admin.ModelAdmin):
    list_display = (
        "full_name",
        "employee_number",
        "school",
        "sector",
        "transfer_state",
        "is_available_for_transfer",
        "transfer_count",
        "is_active",
    )
    list_filter = (
        "transfer_state",
        "is_available_for_transfer",
        "sector",
        "school",
        "is_active",
    )
    search_fields = (
        "full_name",
        "employee_number",
        "national_id",
        "mobile",
        "email",
    )
    ordering = ("full_name",)
    list_editable = ("is_available_for_transfer", "is_active")
    readonly_fields = ("created_at", "updated_at", "transfer_count")
    fieldsets = (
        ("البيانات الأساسية", {
            "fields": (
                "employee_number",
                "full_name",
                "school",
                "sector",
            )
        }),
        ("بيانات إضافية", {
            "fields": (
                "national_id",
                "mobile",
                "email",
            )
        }),
        ("حالة المعالجة", {
            "fields": (
                "transfer_state",
                "is_available_for_transfer",
                "transfer_count",
            )
        }),
        ("ملاحظات وتفعيل", {
            "fields": (
                "is_active",
                "notes",
            )
        }),
        ("التواريخ", {
            "fields": (
                "created_at",
                "updated_at",
            )
        }),
    )


# =========================================================
# ImportBatch
# =========================================================
@admin.register(ImportBatch)
class ImportBatchAdmin(admin.ModelAdmin):
    list_display = (
        "id",
        "batch_type",
        "mode",
        "status",
        "file_name",
        "uploaded_by",
        "total_rows",
        "success_rows",
        "failed_rows",
        "created_at",
    )
    list_filter = ("batch_type", "mode", "status", "created_at")
    search_fields = ("file_name", "summary")
    readonly_fields = (
        "file_name",
        "uploaded_by",
        "total_rows",
        "success_rows",
        "failed_rows",
        "summary",
        "error_report",
        "created_at",
        "updated_at",
    )
    fieldsets = (
        ("معلومات الدفعة", {
            "fields": (
                "batch_type",
                "mode",
                "status",
                "file",
                "file_name",
                "uploaded_by",
            )
        }),
        ("نتائج الاستيراد", {
            "fields": (
                "total_rows",
                "success_rows",
                "failed_rows",
                "summary",
                "error_report",
            )
        }),
        ("التواريخ", {
            "fields": (
                "created_at",
                "updated_at",
            )
        }),
    )

    def get_inlines(self, request, obj):
        if not obj:
            return []
        if obj.batch_type == "school_balance":
            return [SchoolBalanceImportRowInline]
        if obj.batch_type == "agents":
            return [AgentImportRowInline]
        return []


# =========================================================
# SchoolBalanceImportRow
# =========================================================
@admin.register(SchoolBalanceImportRow)
class SchoolBalanceImportRowAdmin(admin.ModelAdmin):
    list_display = (
        "batch",
        "row_number",
        "school_name",
        "ministry_number",
        "sector_name",
        "surplus_value",
        "deficit_value",
        "balance_value",
        "row_status",
    )
    list_filter = ("row_status", "batch")
    search_fields = ("school_name", "ministry_number", "sector_name")
    ordering = ("batch", "row_number")
    readonly_fields = (
        "batch",
        "row_number",
        "school_name",
        "ministry_number",
        "sector_name",
        "surplus_value",
        "deficit_value",
        "balance_value",
        "row_status",
        "row_errors",
        "created_at",
        "updated_at",
    )


# =========================================================
# AgentImportRow
# =========================================================
@admin.register(AgentImportRow)
class AgentImportRowAdmin(admin.ModelAdmin):
    list_display = (
        "batch",
        "row_number",
        "employee_number",
        "full_name",
        "school_name",
        "ministry_school_number",
        "sector_name",
        "row_status",
    )
    list_filter = ("row_status", "batch")
    search_fields = (
        "employee_number",
        "full_name",
        "school_name",
        "ministry_school_number",
        "sector_name",
    )
    ordering = ("batch", "row_number")
    readonly_fields = (
        "batch",
        "row_number",
        "employee_number",
        "full_name",
        "school_name",
        "ministry_school_number",
        "sector_name",
        "row_status",
        "row_errors",
        "created_at",
        "updated_at",
    )


# =========================================================
# TransferAction
# =========================================================
@admin.register(TransferAction)
class TransferActionAdmin(admin.ModelAdmin):
    list_display = (
        "id",
        "agent",
        "from_school",
        "to_school",
        "sector",
        "status",
        "executed_by",
        "executed_at",
        "is_reverted",
    )
    list_filter = (
        "status",
        "action_type",
        "sector",
        "is_reverted",
        "executed_at",
    )
    search_fields = (
        "agent__full_name",
        "agent__employee_number",
        "from_school__name",
        "to_school__name",
        "notes",
    )
    ordering = ("-executed_at",)
    readonly_fields = (
        "executed_at",
        "created_at",
        "updated_at",
    )
    fieldsets = (
        ("بيانات المعالجة", {
            "fields": (
                "agent",
                "from_school",
                "to_school",
                "sector",
                "action_type",
                "status",
            )
        }),
        ("الرصيد قبل وبعد", {
            "fields": (
                "balance_before_from",
                "balance_after_from",
                "balance_before_to",
                "balance_after_to",
            )
        }),
        ("التنفيذ", {
            "fields": (
                "executed_by",
                "executed_at",
            )
        }),
        ("التراجع", {
            "fields": (
                "is_reverted",
                "reverted_at",
                "reverted_by",
            )
        }),
        ("ملاحظات", {
            "fields": (
                "notes",
            )
        }),
        ("التواريخ الفنية", {
            "fields": (
                "created_at",
                "updated_at",
            )
        }),
    )
    inlines = [TransferActionLogInline]


# =========================================================
# TransferActionLog
# =========================================================
@admin.register(TransferActionLog)
class TransferActionLogAdmin(admin.ModelAdmin):
    list_display = (
        "transfer_action",
        "user",
        "action",
        "created_at",
    )
    list_filter = ("action", "created_at")
    search_fields = (
        "transfer_action__agent__full_name",
        "transfer_action__agent__employee_number",
        "description",
    )
    ordering = ("-created_at",)
    readonly_fields = (
        "transfer_action",
        "user",
        "action",
        "description",
        "meta_data",
        "created_at",
        "updated_at",
    )


# =========================================================
# ActivityLog
# =========================================================
@admin.register(ActivityLog)
class ActivityLogAdmin(admin.ModelAdmin):
    list_display = (
        "action_name",
        "object_type",
        "object_id",
        "user",
        "created_at",
    )
    list_filter = ("action_name", "object_type", "created_at")
    search_fields = ("action_name", "object_type", "object_id", "description")
    ordering = ("-created_at",)
    readonly_fields = (
        "user",
        "action_name",
        "object_type",
        "object_id",
        "description",
        "extra_data",
        "created_at",
        "updated_at",
    )


# =========================================================
# ReportExport
# =========================================================
@admin.register(ReportExport)
class ReportExportAdmin(admin.ModelAdmin):
    list_display = (
        "report_name",
        "report_type",
        "created_by",
        "created_at",
    )
    list_filter = ("report_type", "created_at")
    search_fields = ("report_name", "report_type")
    ordering = ("-created_at",)
    readonly_fields = ("created_at", "updated_at")