from __future__ import annotations

from django.conf import settings
from django.db import models
from django.utils import timezone


# =========================================================
# Base Mixins
# =========================================================
class TimeStampedModel(models.Model):
    created_at = models.DateTimeField(default=timezone.now, db_index=True, verbose_name="تاريخ الإنشاء")
    updated_at = models.DateTimeField(auto_now=True, db_index=True, verbose_name="تاريخ التحديث")

    class Meta:
        abstract = True


class ActiveModel(models.Model):
    is_active = models.BooleanField(default=True, db_index=True, verbose_name="نشط")

    class Meta:
        abstract = True


# =========================================================
# Choices
# =========================================================
class SchoolStatus(models.TextChoices):
    SURPLUS = "surplus", "زيادة"
    DEFICIT = "deficit", "عجز"
    BALANCED = "balanced", "متوازن"


class SchoolIndependenceStatus(models.TextChoices):
    INDEPENDENT = "independent", "مستقل"
    SHARED_PRIMARY = "shared_primary", "مشترك أساسي"
    SHARED_ATTACHED = "shared_attached", "مشترك ملحق"


class AgentGender(models.TextChoices):
    MALE = "male", "بنين"
    FEMALE = "female", "بنات"


class AgentTransferState(models.TextChoices):
    AVAILABLE = "available", "متاح"
    LOCKED = "locked", "موقوف"
    TRANSFERRED = "transferred", "تمت معالجته"


class AgentSourceType(models.TextChoices):
    PRIMARY_IMPORT = "primary_import", "استيراد أساسي"
    EXTERNAL_SUPPLY = "external_supply", "سد عجز خارجي"


class ImportBatchType(models.TextChoices):
    SCHOOL_BALANCE = "school_balance", "معيارية المدارس"
    AGENTS = "agents", "ملف الوكلاء"
    EXTERNAL_AGENTS = "external_agents", "وكلاء سد العجز"


class ImportBatchStatus(models.TextChoices):
    PENDING = "pending", "قيد الانتظار"
    PROCESSING = "processing", "جاري المعالجة"
    DONE = "done", "مكتمل"
    FAILED = "failed", "فشل"
    PARTIAL = "partial", "مكتمل جزئيًا"


class ImportMode(models.TextChoices):
    REPLACE = "replace", "استبدال"
    APPEND = "append", "إضافة"
    REBUILD = "rebuild", "إعادة بناء"


class TransferActionType(models.TextChoices):
    TRANSFER_TO_DEFICIT = "transfer_to_deficit", "نقل لمعالجة عجز"
    EXTERNAL_ASSIGNMENT = "external_assignment", "إسناد خارجي لمعالجة عجز"


class TransferActionStatus(models.TextChoices):
    DONE = "done", "منفذة"
    REVERTED = "reverted", "تم التراجع عنها"
    CANCELLED = "cancelled", "ملغاة"


# =========================================================
# Core Data
# =========================================================
class Sector(TimeStampedModel, ActiveModel):
    name = models.CharField(max_length=150, unique=True, verbose_name="اسم القطاع")
    code = models.CharField(max_length=50, blank=True, null=True, unique=True, verbose_name="رمز القطاع")
    notes = models.TextField(blank=True, verbose_name="ملاحظات")

    class Meta:
        verbose_name = "قطاع"
        verbose_name_plural = "القطاعات"
        ordering = ["name"]

    def __str__(self) -> str:
        return self.name


class SchoolUnit(TimeStampedModel, ActiveModel):
    name = models.CharField(max_length=255, db_index=True, verbose_name="اسم الوحدة المدرسية")
    unit_code = models.CharField(
        max_length=50,
        unique=True,
        db_index=True,
        verbose_name="رمز الوحدة",
        help_text="يفضل أن يكون الرقم الوزاري للمدرسة الأساسية أو المستقلة",
    )
    sector = models.ForeignKey(
        Sector,
        on_delete=models.PROTECT,
        related_name="school_units",
        verbose_name="القطاع",
    )

    primary_school_name = models.CharField(max_length=255, blank=True, verbose_name="اسم المدرسة الأساسية")
    primary_school_ministry_number = models.CharField(
        max_length=50,
        blank=True,
        db_index=True,
        verbose_name="الرقم الوزاري للمدرسة الأساسية",
    )

    manager_name = models.CharField(max_length=255, blank=True, verbose_name="اسم المدير")
    independence_status = models.CharField(
        max_length=20,
        choices=SchoolIndependenceStatus.choices,
        default=SchoolIndependenceStatus.INDEPENDENT,
        db_index=True,
        verbose_name="نوع الوحدة",
    )

    balance = models.IntegerField(default=0, db_index=True, verbose_name="الرصيد")
    status = models.CharField(
        max_length=20,
        choices=SchoolStatus.choices,
        default=SchoolStatus.BALANCED,
        db_index=True,
        verbose_name="الحالة",
    )

    notes = models.TextField(blank=True, verbose_name="ملاحظات")

    class Meta:
        verbose_name = "وحدة مدرسية"
        verbose_name_plural = "الوحدات المدرسية"
        ordering = ["name"]
        indexes = [
            models.Index(fields=["sector", "status"]),
            models.Index(fields=["sector", "balance"]),
            models.Index(fields=["unit_code"]),
            models.Index(fields=["primary_school_ministry_number"]),
            models.Index(fields=["independence_status"]),
        ]

    def __str__(self) -> str:
        return self.name

    def recalculate_status(self) -> str:
        if self.balance > 0:
            self.status = SchoolStatus.SURPLUS
        elif self.balance < 0:
            self.status = SchoolStatus.DEFICIT
        else:
            self.status = SchoolStatus.BALANCED
        return self.status

    @property
    def surplus_value(self) -> int:
        return self.balance if self.balance > 0 else 0

    @property
    def deficit_value(self) -> int:
        return abs(self.balance) if self.balance < 0 else 0

    def save(self, *args, **kwargs):
        self.recalculate_status()
        super().save(*args, **kwargs)


class School(TimeStampedModel, ActiveModel):
    name = models.CharField(max_length=255, db_index=True, verbose_name="اسم المدرسة")
    ministry_number = models.CharField(
        max_length=50,
        unique=True,
        db_index=True,
        verbose_name="الرقم الوزاري للمدرسة",
    )
    sector = models.ForeignKey(
        Sector,
        on_delete=models.PROTECT,
        related_name="schools",
        verbose_name="القطاع",
    )

    school_unit = models.ForeignKey(
        SchoolUnit,
        on_delete=models.PROTECT,
        related_name="schools",
        null=True,
        blank=True,
        verbose_name="الوحدة المدرسية",
    )

    gender = models.CharField(
        max_length=10,
        choices=AgentGender.choices,
        blank=True,
        default="",
        db_index=True,
        verbose_name="الجنس",
    )

    independence_status = models.CharField(
        max_length=20,
        choices=SchoolIndependenceStatus.choices,
        default=SchoolIndependenceStatus.INDEPENDENT,
        db_index=True,
        verbose_name="حالة الاستقلالية",
    )

    parent_school = models.ForeignKey(
        "self",
        on_delete=models.PROTECT,
        null=True,
        blank=True,
        related_name="attached_schools",
        verbose_name="المدرسة الأساسية",
        help_text="يستخدم للمدارس الملحقة فقط",
    )

    educational_stage = models.CharField(max_length=100, blank=True, verbose_name="المرحلة")
    autonomy_state_label = models.CharField(max_length=100, blank=True, verbose_name="الوصف النصي للاستقلالية")
    manager_name = models.CharField(max_length=255, blank=True, verbose_name="اسم المدير")

    balance = models.IntegerField(default=0, db_index=True, verbose_name="الرصيد المعروض")
    status = models.CharField(
        max_length=20,
        choices=SchoolStatus.choices,
        default=SchoolStatus.BALANCED,
        db_index=True,
        verbose_name="الحالة المعروضة",
    )

    # =====================================================
    # مؤشرات المدرسة من ملف المعيارية
    # =====================================================
    student_rate = models.DecimalField(
        max_digits=10,
        decimal_places=2,
        null=True,
        blank=True,
        verbose_name="معدل الطلاب",
    )
    required_agents_count = models.IntegerField(
        null=True,
        blank=True,
        verbose_name="اللازم وكيل",
    )
    existing_agents_count = models.IntegerField(
        null=True,
        blank=True,
        verbose_name="الموجود وكيل",
    )
    needed_agents_count = models.IntegerField(
        null=True,
        blank=True,
        verbose_name="الاحتياج وكيل",
    )

    notes = models.TextField(blank=True, verbose_name="ملاحظات")

    class Meta:
        verbose_name = "مدرسة"
        verbose_name_plural = "المدارس"
        ordering = ["name"]
        indexes = [
            models.Index(fields=["sector", "status"]),
            models.Index(fields=["sector", "balance"]),
            models.Index(fields=["sector", "gender"]),
            models.Index(fields=["name"]),
            models.Index(fields=["ministry_number"]),
            models.Index(fields=["school_unit"]),
            models.Index(fields=["independence_status"]),
            models.Index(fields=["gender"]),
        ]

    def __str__(self) -> str:
        return self.name

    def sync_from_unit(self):
        if self.school_unit_id:
            self.balance = self.school_unit.balance
            self.status = self.school_unit.status

    @property
    def surplus_value(self) -> int:
        return self.balance if self.balance > 0 else 0

    @property
    def deficit_value(self) -> int:
        return abs(self.balance) if self.balance < 0 else 0

    @property
    def gender_label(self) -> str:
        if self.gender:
            try:
                return self.get_gender_display()
            except Exception:
                return self.gender
        return "—"

    def save(self, *args, **kwargs):
        if self.school_unit_id:
            self.sync_from_unit()
        super().save(*args, **kwargs)


class Agent(TimeStampedModel, ActiveModel):
    employee_number = models.CharField(
        max_length=50,
        unique=True,
        db_index=True,
        verbose_name="الرقم الوزاري للوكيل",
    )
    full_name = models.CharField(max_length=255, db_index=True, verbose_name="اسم الوكيل")
    school = models.ForeignKey(
        School,
        on_delete=models.PROTECT,
        related_name="agents",
        verbose_name="المدرسة الحالية",
    )
    school_unit = models.ForeignKey(
        SchoolUnit,
        on_delete=models.PROTECT,
        related_name="agents",
        null=True,
        blank=True,
        verbose_name="الوحدة المدرسية",
    )
    sector = models.ForeignKey(
        Sector,
        on_delete=models.PROTECT,
        related_name="agents",
        verbose_name="القطاع",
    )

    national_id = models.CharField(
        max_length=20,
        blank=True,
        db_index=True,
        verbose_name="رقم الهوية",
    )
    gender = models.CharField(
        max_length=10,
        choices=AgentGender.choices,
        blank=True,
        default="",
        db_index=True,
        verbose_name="الجنس",
    )
    mobile = models.CharField(max_length=20, blank=True, verbose_name="الجوال")
    email = models.EmailField(blank=True, verbose_name="البريد الإلكتروني")

    source_type = models.CharField(
        max_length=30,
        choices=AgentSourceType.choices,
        default=AgentSourceType.PRIMARY_IMPORT,
        db_index=True,
        verbose_name="مصدر الوكيل",
    )

    transfer_state = models.CharField(
        max_length=20,
        choices=AgentTransferState.choices,
        default=AgentTransferState.AVAILABLE,
        db_index=True,
        verbose_name="حالة المعالجة",
    )
    is_available_for_transfer = models.BooleanField(default=True, db_index=True, verbose_name="متاح للمعالجة")
    transfer_count = models.PositiveIntegerField(default=0, verbose_name="عدد مرات المعالجة")

    notes = models.TextField(blank=True, verbose_name="ملاحظات")

    class Meta:
        verbose_name = "وكيل"
        verbose_name_plural = "الوكلاء"
        ordering = ["full_name"]
        indexes = [
            models.Index(fields=["employee_number"]),
            models.Index(fields=["national_id"]),
            models.Index(fields=["gender"]),
            models.Index(fields=["full_name"]),
            models.Index(fields=["school", "transfer_state"]),
            models.Index(fields=["school_unit", "transfer_state"]),
            models.Index(fields=["sector", "is_available_for_transfer"]),
            models.Index(fields=["sector", "gender"]),
            models.Index(fields=["source_type"]),
        ]

    def __str__(self) -> str:
        return f"{self.full_name} ({self.employee_number})"

    @property
    def gender_label(self) -> str:
        if self.gender:
            try:
                return self.get_gender_display()
            except Exception:
                return self.gender
        return "—"

    def save(self, *args, **kwargs):
        if self.school_id:
            if self.sector_id != self.school.sector_id:
                self.sector = self.school.sector
            if self.school.school_unit_id and self.school_unit_id != self.school.school_unit_id:
                self.school_unit = self.school.school_unit
            if getattr(self.school, "gender", "") and self.gender != self.school.gender:
                self.gender = self.school.gender
        super().save(*args, **kwargs)


# =========================================================
# Import Batches
# =========================================================
class ImportBatch(TimeStampedModel):
    batch_type = models.CharField(
        max_length=30,
        choices=ImportBatchType.choices,
        db_index=True,
        verbose_name="نوع الدفعة",
    )
    mode = models.CharField(
        max_length=20,
        choices=ImportMode.choices,
        default=ImportMode.REBUILD,
        verbose_name="وضع الاستيراد",
    )
    status = models.CharField(
        max_length=20,
        choices=ImportBatchStatus.choices,
        default=ImportBatchStatus.PENDING,
        db_index=True,
        verbose_name="حالة الاستيراد",
    )

    file = models.FileField(upload_to="imports/%Y/%m/%d/", verbose_name="الملف")
    file_name = models.CharField(max_length=255, blank=True, verbose_name="اسم الملف")
    uploaded_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="portal_import_batches",
        verbose_name="رفع بواسطة",
    )

    total_rows = models.PositiveIntegerField(default=0, verbose_name="إجمالي الصفوف")
    success_rows = models.PositiveIntegerField(default=0, verbose_name="الصفوف الناجحة")
    failed_rows = models.PositiveIntegerField(default=0, verbose_name="الصفوف الفاشلة")

    summary = models.TextField(blank=True, verbose_name="ملخص")
    error_report = models.JSONField(default=list, blank=True, verbose_name="تقرير الأخطاء")

    class Meta:
        verbose_name = "دفعة استيراد"
        verbose_name_plural = "دفعات الاستيراد"
        ordering = ["-created_at"]

    def __str__(self) -> str:
        label = self.get_batch_type_display()
        return f"{label} - {self.file_name or 'ملف'}"

    def save(self, *args, **kwargs):
        if self.file and not self.file_name:
            self.file_name = self.file.name.split("/")[-1]
        super().save(*args, **kwargs)


class SchoolBalanceImportRow(TimeStampedModel):
    batch = models.ForeignKey(
        ImportBatch,
        on_delete=models.CASCADE,
        related_name="school_rows",
        verbose_name="دفعة الاستيراد",
    )

    row_number = models.PositiveIntegerField(verbose_name="رقم الصف")
    school_name = models.CharField(max_length=255, blank=True, verbose_name="اسم المدرسة")
    ministry_number = models.CharField(max_length=50, blank=True, verbose_name="الرقم الوزاري")
    sector_name = models.CharField(max_length=150, blank=True, verbose_name="اسم القطاع")
    gender = models.CharField(max_length=50, blank=True, verbose_name="الجنس الخام")

    independence_status = models.CharField(max_length=50, blank=True, verbose_name="حالة الاستقلالية")
    parent_school_name = models.CharField(max_length=255, blank=True, verbose_name="اسم المدرسة الأساسية")
    parent_school_ministry_number = models.CharField(max_length=50, blank=True, verbose_name="رقم المدرسة الأساسية")
    manager_name = models.CharField(max_length=255, blank=True, verbose_name="اسم المدير")
    educational_stage = models.CharField(max_length=100, blank=True, verbose_name="المرحلة")

    surplus_value = models.IntegerField(default=0, verbose_name="الزيادة")
    deficit_value = models.IntegerField(default=0, verbose_name="العجز")
    balance_value = models.IntegerField(default=0, verbose_name="الرصيد النهائي")

    row_status = models.CharField(max_length=20, default="pending", db_index=True, verbose_name="حالة الصف")
    row_errors = models.TextField(blank=True, verbose_name="أخطاء الصف")

    class Meta:
        verbose_name = "صف استيراد معيارية"
        verbose_name_plural = "صفوف استيراد المعيارية"
        ordering = ["batch_id", "row_number"]

    def __str__(self) -> str:
        return f"صف {self.row_number} - {self.school_name}"


class AgentImportRow(TimeStampedModel):
    batch = models.ForeignKey(
        ImportBatch,
        on_delete=models.CASCADE,
        related_name="agent_rows",
        verbose_name="دفعة الاستيراد",
    )

    row_number = models.PositiveIntegerField(verbose_name="رقم الصف")

    employee_number = models.CharField(max_length=50, blank=True, verbose_name="الرقم الوزاري للوكيل")
    national_id = models.CharField(max_length=20, blank=True, verbose_name="رقم الهوية")
    full_name = models.CharField(max_length=255, blank=True, verbose_name="اسم الوكيل")
    gender = models.CharField(max_length=50, blank=True, verbose_name="الجنس الخام")

    school_name = models.CharField(max_length=255, blank=True, verbose_name="اسم المدرسة")
    ministry_school_number = models.CharField(max_length=50, blank=True, verbose_name="رقم المدرسة الوزاري")
    school_unit_code = models.CharField(max_length=50, blank=True, verbose_name="رمز الوحدة المدرسية")

    sector_name = models.CharField(max_length=150, blank=True, verbose_name="اسم القطاع")
    mobile = models.CharField(max_length=20, blank=True, verbose_name="الجوال")
    email = models.EmailField(blank=True, verbose_name="البريد الإلكتروني")
    educational_stage = models.CharField(max_length=100, blank=True, verbose_name="المرحلة الحالية")

    row_status = models.CharField(max_length=20, default="pending", db_index=True, verbose_name="حالة الصف")
    row_errors = models.TextField(blank=True, verbose_name="أخطاء الصف")

    class Meta:
        verbose_name = "صف استيراد وكيل"
        verbose_name_plural = "صفوف استيراد الوكلاء"
        ordering = ["batch_id", "row_number"]
        indexes = [
            models.Index(fields=["batch", "row_number"]),
            models.Index(fields=["employee_number"]),
            models.Index(fields=["national_id"]),
            models.Index(fields=["ministry_school_number"]),
            models.Index(fields=["school_unit_code"]),
            models.Index(fields=["row_status"]),
            models.Index(fields=["gender"]),
        ]

    def __str__(self) -> str:
        return f"صف {self.row_number} - {self.full_name}"


class ExternalAgentImportRow(TimeStampedModel):
    batch = models.ForeignKey(
        ImportBatch,
        on_delete=models.CASCADE,
        related_name="external_agent_rows",
        verbose_name="دفعة الاستيراد",
    )

    row_number = models.PositiveIntegerField(verbose_name="رقم الصف")
    employee_number = models.CharField(max_length=50, blank=True, verbose_name="الرقم الوزاري")
    national_id = models.CharField(max_length=20, blank=True, verbose_name="رقم الهوية")
    full_name = models.CharField(max_length=255, blank=True, verbose_name="الاسم")
    gender = models.CharField(max_length=50, blank=True, verbose_name="الجنس الخام")
    sector_name = models.CharField(max_length=150, blank=True, verbose_name="اسم القطاع")
    preferred_school_name = models.CharField(max_length=255, blank=True, verbose_name="المدرسة المرغوبة")
    preferred_school_number = models.CharField(max_length=50, blank=True, verbose_name="رقم المدرسة المرغوبة")
    preferred_unit_code = models.CharField(max_length=50, blank=True, verbose_name="رمز الوحدة المرغوبة")
    mobile = models.CharField(max_length=20, blank=True, verbose_name="الجوال")
    email = models.EmailField(blank=True, verbose_name="البريد الإلكتروني")

    row_status = models.CharField(max_length=20, default="pending", db_index=True, verbose_name="حالة الصف")
    row_errors = models.TextField(blank=True, verbose_name="أخطاء الصف")

    class Meta:
        verbose_name = "صف استيراد وكيل سد عجز"
        verbose_name_plural = "صفوف استيراد وكلاء سد العجز"
        ordering = ["batch_id", "row_number"]


class ExternalAgentSupply(TimeStampedModel, ActiveModel):
    employee_number = models.CharField(
        max_length=50,
        blank=True,
        db_index=True,
        verbose_name="الرقم الوزاري",
    )
    national_id = models.CharField(
        max_length=20,
        blank=True,
        db_index=True,
        verbose_name="رقم الهوية",
    )
    full_name = models.CharField(
        max_length=255,
        db_index=True,
        verbose_name="اسم الوكيل/الوكيلة",
    )
    gender = models.CharField(
        max_length=10,
        choices=AgentGender.choices,
        blank=True,
        default="",
        db_index=True,
        verbose_name="الجنس",
    )
    sector = models.ForeignKey(
        Sector,
        on_delete=models.PROTECT,
        related_name="external_agent_supplies",
        verbose_name="القطاع",
    )

    preferred_school = models.ForeignKey(
        School,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="preferred_external_supplies",
        verbose_name="المدرسة المرغوبة",
    )
    preferred_unit = models.ForeignKey(
        SchoolUnit,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="preferred_external_supplies",
        verbose_name="الوحدة المرغوبة",
    )

    mobile = models.CharField(max_length=20, blank=True, verbose_name="الجوال")
    email = models.EmailField(blank=True, verbose_name="البريد الإلكتروني")
    notes = models.TextField(blank=True, verbose_name="ملاحظات")

    source_batch = models.ForeignKey(
        ImportBatch,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="external_agents",
        verbose_name="دفعة الاستيراد",
    )

    is_distributed = models.BooleanField(default=False, db_index=True, verbose_name="تم التوزيع")
    distributed_at = models.DateTimeField(null=True, blank=True, verbose_name="تاريخ التوزيع")
    distributed_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="distributed_external_agents",
        verbose_name="وُزّع بواسطة",
    )

    distributed_school = models.ForeignKey(
        School,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="received_external_supplies",
        verbose_name="المدرسة المسند إليها",
    )
    distributed_unit = models.ForeignKey(
        SchoolUnit,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="received_external_supplies",
        verbose_name="الوحدة المسند إليها",
    )

    linked_agent = models.ForeignKey(
        Agent,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="linked_external_supplies",
        verbose_name="الوكيل الناتج",
    )

    class Meta:
        verbose_name = "وكيل سد عجز"
        verbose_name_plural = "وكلاء سد العجز"
        ordering = ["is_distributed", "full_name"]
        indexes = [
            models.Index(fields=["sector", "gender"]),
            models.Index(fields=["sector", "is_distributed"]),
            models.Index(fields=["national_id"]),
            models.Index(fields=["employee_number"]),
        ]

    def __str__(self) -> str:
        return self.full_name or "وكيل سد عجز"

    @property
    def gender_label(self) -> str:
        if self.gender:
            try:
                return self.get_gender_display()
            except Exception:
                return self.gender
        return "—"


# =========================================================
# Transfer Actions
# =========================================================
class TransferAction(TimeStampedModel):
    agent = models.ForeignKey(
        Agent,
        on_delete=models.PROTECT,
        related_name="transfer_actions",
        verbose_name="الوكيل",
    )

    external_supply = models.ForeignKey(
        ExternalAgentSupply,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="transfer_actions",
        verbose_name="مصدر خارجي",
    )

    from_school = models.ForeignKey(
        School,
        on_delete=models.PROTECT,
        related_name="outgoing_transfers",
        verbose_name="مدرسة المصدر",
        null=True,
        blank=True,
    )
    to_school = models.ForeignKey(
        School,
        on_delete=models.PROTECT,
        related_name="incoming_transfers",
        verbose_name="مدرسة الهدف",
    )

    from_unit = models.ForeignKey(
        SchoolUnit,
        on_delete=models.PROTECT,
        related_name="outgoing_transfers",
        verbose_name="وحدة المصدر",
        null=True,
        blank=True,
    )
    to_unit = models.ForeignKey(
        SchoolUnit,
        on_delete=models.PROTECT,
        related_name="incoming_transfers",
        verbose_name="وحدة الهدف",
    )

    sector = models.ForeignKey(
        Sector,
        on_delete=models.PROTECT,
        related_name="transfer_actions",
        verbose_name="القطاع",
    )

    action_type = models.CharField(
        max_length=30,
        choices=TransferActionType.choices,
        default=TransferActionType.TRANSFER_TO_DEFICIT,
        verbose_name="نوع المعالجة",
    )
    status = models.CharField(
        max_length=20,
        choices=TransferActionStatus.choices,
        default=TransferActionStatus.DONE,
        db_index=True,
        verbose_name="الحالة",
    )

    balance_before_from = models.IntegerField(null=True, blank=True, verbose_name="رصيد وحدة المصدر قبل")
    balance_after_from = models.IntegerField(null=True, blank=True, verbose_name="رصيد وحدة المصدر بعد")
    balance_before_to = models.IntegerField(verbose_name="رصيد وحدة الهدف قبل")
    balance_after_to = models.IntegerField(verbose_name="رصيد وحدة الهدف بعد")

    executed_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="executed_portal_transfers",
        verbose_name="نفذ بواسطة",
    )
    executed_at = models.DateTimeField(auto_now_add=True, db_index=True, verbose_name="تاريخ التنفيذ")

    is_reverted = models.BooleanField(default=False, db_index=True, verbose_name="تم التراجع")
    reverted_at = models.DateTimeField(null=True, blank=True, verbose_name="تاريخ التراجع")
    reverted_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="reverted_portal_transfers",
        verbose_name="تم التراجع بواسطة",
    )

    notes = models.TextField(blank=True, verbose_name="ملاحظات")

    class Meta:
        verbose_name = "معالجة نقل"
        verbose_name_plural = "معالجات النقل"
        ordering = ["-executed_at"]
        indexes = [
            models.Index(fields=["sector", "status"]),
            models.Index(fields=["agent", "status"]),
            models.Index(fields=["from_school", "to_school"]),
            models.Index(fields=["from_unit", "to_unit"]),
            models.Index(fields=["executed_at"]),
            models.Index(fields=["action_type"]),
        ]

    def __str__(self) -> str:
        if self.from_school_id:
            return f"{self.agent.full_name} | {self.from_school} ←→ {self.to_school}"
        return f"{self.agent.full_name} | إسناد خارجي إلى {self.to_school}"


class TransferActionLog(TimeStampedModel):
    transfer_action = models.ForeignKey(
        TransferAction,
        on_delete=models.CASCADE,
        related_name="logs",
        verbose_name="المعالجة",
    )
    user = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="portal_transfer_logs",
        verbose_name="المستخدم",
    )
    action = models.CharField(max_length=100, verbose_name="الإجراء")
    description = models.TextField(blank=True, verbose_name="الوصف")
    meta_data = models.JSONField(default=dict, blank=True, verbose_name="بيانات إضافية")

    class Meta:
        verbose_name = "سجل معالجة"
        verbose_name_plural = "سجل المعالجات"
        ordering = ["-created_at"]

    def __str__(self) -> str:
        return f"{self.action} - {self.transfer_action_id}"


# =========================================================
# Activity Log
# =========================================================
class ActivityLog(TimeStampedModel):
    user = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="portal_activity_logs",
        verbose_name="المستخدم",
    )
    action_name = models.CharField(max_length=150, verbose_name="اسم الإجراء")
    object_type = models.CharField(max_length=100, verbose_name="نوع الكائن")
    object_id = models.CharField(max_length=100, blank=True, verbose_name="معرف الكائن")
    description = models.TextField(blank=True, verbose_name="الوصف")
    extra_data = models.JSONField(default=dict, blank=True, verbose_name="بيانات إضافية")

    class Meta:
        verbose_name = "سجل نشاط"
        verbose_name_plural = "سجل الأنشطة"
        ordering = ["-created_at"]

    def __str__(self) -> str:
        return f"{self.action_name} - {self.object_type}"


# =========================================================
# Report Exports
# =========================================================
class ReportExport(TimeStampedModel):
    report_name = models.CharField(max_length=150, verbose_name="اسم التقرير")
    report_type = models.CharField(max_length=100, verbose_name="نوع التقرير")
    file = models.FileField(upload_to="reports/%Y/%m/%d/", verbose_name="الملف")
    created_by = models.ForeignKey(
        settings.AUTH_USER_MODEL,
        on_delete=models.SET_NULL,
        null=True,
        blank=True,
        related_name="portal_report_exports",
        verbose_name="أنشئ بواسطة",
    )
    filters_json = models.JSONField(default=dict, blank=True, verbose_name="فلاتر التقرير")

    class Meta:
        verbose_name = "تصدير تقرير"
        verbose_name_plural = "تصديرات التقارير"
        ordering = ["-created_at"]

    def __str__(self) -> str:
        return self.report_name