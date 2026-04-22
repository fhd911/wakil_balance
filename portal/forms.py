from __future__ import annotations

from django import forms

from .models import (
    Agent,
    ExternalAgentSupply,
    ImportBatch,
    ImportBatchType,
    ImportMode,
    School,
)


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


class ImportBatchForm(forms.ModelForm):
    class Meta:
        model = ImportBatch
        fields = ["batch_type", "mode", "file"]
        widgets = {
            "batch_type": forms.Select(attrs={"class": "select"}),
            "mode": forms.Select(attrs={"class": "select"}),
            "file": forms.ClearableFileInput(
                attrs={
                    "class": "input",
                    "accept": ".xlsx,.xlsm,.xltx,.xltm",
                }
            ),
        }

    def clean_file(self):
        file = self.cleaned_data.get("file")
        if not file:
            raise forms.ValidationError("يرجى اختيار ملف Excel.")

        name = (file.name or "").lower()
        allowed_extensions = (".xlsx", ".xlsm", ".xltx", ".xltm")
        if not name.endswith(allowed_extensions):
            raise forms.ValidationError("يسمح فقط بملفات Excel الحديثة مثل xlsx.")
        return file

    def clean_batch_type(self):
        value = self.cleaned_data.get("batch_type")
        if value not in {choice[0] for choice in ImportBatchType.choices}:
            raise forms.ValidationError("نوع الدفعة غير صالح.")
        return value

    def clean_mode(self):
        value = self.cleaned_data.get("mode")
        if value not in {choice[0] for choice in ImportMode.choices}:
            raise forms.ValidationError("وضع الاستيراد غير صالح.")
        return value


class TransferExecuteForm(forms.Form):
    sector_id = forms.IntegerField(widget=forms.HiddenInput())
    from_school_id = forms.IntegerField(widget=forms.HiddenInput())
    gender = forms.CharField(required=False, widget=forms.HiddenInput())

    to_school_id = forms.ChoiceField(
        choices=[],
        widget=forms.Select(attrs={"class": "select"}),
    )
    agent_id = forms.ChoiceField(
        choices=[],
        widget=forms.Select(attrs={"class": "select"}),
    )
    notes = forms.CharField(
        required=False,
        widget=forms.Textarea(
            attrs={
                "class": "input",
                "rows": 3,
                "placeholder": "ملاحظات اختيارية على المعالجة",
            }
        ),
    )

    def __init__(self, *args, surplus_school: School | None = None, **kwargs):
        super().__init__(*args, **kwargs)
        self.source_school = surplus_school

        if self.is_bound:
            selected_gender = (self.data.get("gender") or "").strip()
        else:
            selected_gender = str(self.initial.get("gender", "") or "").strip()

        self.selected_gender = selected_gender
        self.has_agent_gender = _agent_has_gender_field()
        self.has_school_gender = _school_has_gender_field()

        self.fields["agent_id"].choices = [("", "اختر الوكيل")]
        self.fields["to_school_id"].choices = [("", "اختر المدرسة الهدف")]

        if self.source_school is not None:
            agents_qs = (
                Agent.objects.select_related("school", "school_unit", "sector")
                .filter(
                    school=self.source_school,
                    is_active=True,
                    is_available_for_transfer=True,
                )
                .order_by("full_name")
            )

            if self.selected_gender and self.has_agent_gender:
                agents_qs = agents_qs.filter(gender=self.selected_gender)

            self.fields["agent_id"].choices += [
                (str(a.pk), self._build_agent_label(a))
                for a in agents_qs
            ]

            target_schools_qs = (
                School.objects.select_related("sector", "school_unit", "parent_school")
                .filter(
                    sector=self.source_school.sector,
                    is_active=True,
                    school_unit__is_active=True,
                )
                .exclude(pk=self.source_school.pk)
                .order_by("name")
            )

            if self.selected_gender and self.has_school_gender:
                target_schools_qs = target_schools_qs.filter(gender=self.selected_gender)

            self.fields["to_school_id"].choices += [
                (str(s.pk), self._build_school_label(s))
                for s in target_schools_qs
            ]

    def _build_agent_label(self, agent: Agent) -> str:
        if self.has_agent_gender and hasattr(agent, "get_gender_display"):
            gender_display = agent.get_gender_display() or ""
        else:
            gender_display = getattr(agent, "gender", "") or ""

        return f"{agent.full_name} — {agent.employee_number} — {gender_display or '—'}"

    def _build_school_label(self, school: School) -> str:
        unit_name = school.school_unit.name if getattr(school, "school_unit", None) else "بدون وحدة"
        status_display = school.get_status_display() if hasattr(school, "get_status_display") else (school.status or "")

        if self.has_school_gender and hasattr(school, "get_gender_display"):
            gender_display = school.get_gender_display() or ""
        else:
            gender_display = getattr(school, "gender", "") or ""

        balance_value = ""

        if getattr(school, "school_unit_id", None) and getattr(school.school_unit, "balance", None) is not None:
            balance_value = school.school_unit.balance
        elif getattr(school, "balance", None) is not None:
            balance_value = school.balance

        parts = [school.name]
        extra = []

        if gender_display:
            extra.append(gender_display)
        if unit_name:
            extra.append(unit_name)
        if status_display:
            extra.append(status_display)
        if balance_value != "":
            extra.append(f"الرصيد: {balance_value}")

        if extra:
            parts.append(f"({' - '.join(str(x) for x in extra)})")

        return " ".join(parts)

    def clean_agent_id(self):
        value = self.cleaned_data.get("agent_id")
        if not value:
            raise forms.ValidationError("يرجى اختيار الوكيل.")
        try:
            return int(value)
        except (TypeError, ValueError):
            raise forms.ValidationError("قيمة الوكيل غير صالحة.")

    def clean_to_school_id(self):
        value = self.cleaned_data.get("to_school_id")
        if not value:
            raise forms.ValidationError("يرجى اختيار المدرسة الهدف.")
        try:
            return int(value)
        except (TypeError, ValueError):
            raise forms.ValidationError("قيمة المدرسة الهدف غير صالحة.")

    def clean(self):
        cleaned_data = super().clean()

        source_school = self.source_school
        if source_school is None:
            raise forms.ValidationError("تعذر تحديد المدرسة المصدر.")

        if not source_school.school_unit_id:
            raise forms.ValidationError("المدرسة المصدر غير مرتبطة بوحدة مدرسية صحيحة.")

        agent_id = cleaned_data.get("agent_id")
        to_school_id = cleaned_data.get("to_school_id")
        from_school_id = cleaned_data.get("from_school_id")
        sector_id = cleaned_data.get("sector_id")
        gender = (cleaned_data.get("gender") or self.selected_gender or "").strip()

        if not from_school_id or source_school.id != from_school_id:
            raise forms.ValidationError("المدرسة المصدر غير متطابقة مع المدرسة المحددة.")

        if not sector_id or source_school.sector_id != sector_id:
            raise forms.ValidationError("القطاع المحدد غير متطابق مع المدرسة المصدر.")

        if gender and self.has_school_gender:
            source_gender = getattr(source_school, "gender", "") or ""
            if source_gender and source_gender != gender:
                raise forms.ValidationError("الجنس المحدد لا يطابق جنس المدرسة المصدر.")

        selected_agent = None

        if agent_id:
            agent_qs = Agent.objects.filter(
                pk=agent_id,
                school=source_school,
                is_active=True,
                is_available_for_transfer=True,
            )

            if gender and self.has_agent_gender:
                agent_qs = agent_qs.filter(gender=gender)

            selected_agent = agent_qs.first()

            if selected_agent is None:
                self.add_error(
                    "agent_id",
                    "الوكيل المحدد غير متاح للمعالجة من هذه المدرسة ضمن النطاق الحالي."
                )

        if to_school_id:
            target_school_qs = (
                School.objects.select_related("sector", "school_unit")
                .filter(
                    pk=to_school_id,
                    is_active=True,
                    school_unit__is_active=True,
                    sector_id=source_school.sector_id,
                )
                .exclude(pk=source_school.pk)
            )

            if gender and self.has_school_gender:
                target_school_qs = target_school_qs.filter(gender=gender)

            target_school = target_school_qs.first()

            if target_school is None:
                self.add_error(
                    "to_school_id",
                    "المدرسة الهدف المحددة غير موجودة أو غير فعالة أو لا تطابق نطاق المعالجة الحالي."
                )
                return cleaned_data

            if not target_school.school_unit_id:
                self.add_error("to_school_id", "المدرسة الهدف غير مرتبطة بوحدة مدرسية صحيحة.")
                return cleaned_data

            if target_school.pk == source_school.pk:
                self.add_error("to_school_id", "لا يمكن اختيار نفس المدرسة كمدرسة هدف.")
                return cleaned_data

            if gender and self.has_school_gender:
                source_gender = getattr(source_school, "gender", "") or ""
                target_gender = getattr(target_school, "gender", "") or ""

                if source_gender and source_gender != gender:
                    self.add_error("to_school_id", "المدرسة المصدر لا تطابق الجنس المحدد.")
                    return cleaned_data

                if target_gender and target_gender != gender:
                    self.add_error("to_school_id", "المدرسة الهدف لا تطابق الجنس المحدد.")
                    return cleaned_data

                if source_gender and target_gender and source_gender != target_gender:
                    self.add_error("to_school_id", "لا يمكن المعالجة بين مدرستين مختلفتي الجنس.")
                    return cleaned_data

            if selected_agent and gender and self.has_agent_gender and self.has_school_gender:
                agent_gender = getattr(selected_agent, "gender", "") or ""
                target_gender = getattr(target_school, "gender", "") or ""
                if agent_gender and target_gender and agent_gender != target_gender:
                    self.add_error("agent_id", "جنس الوكيل لا يطابق جنس المدرسة الهدف.")
                    return cleaned_data

        return cleaned_data


class ExternalDistributionForm(forms.Form):
    sector_id = forms.IntegerField(widget=forms.HiddenInput())
    gender = forms.CharField(required=False, widget=forms.HiddenInput())

    external_supply_id = forms.ChoiceField(
        choices=[],
        widget=forms.Select(attrs={"class": "select"}),
    )
    to_school_id = forms.ChoiceField(
        choices=[],
        widget=forms.Select(attrs={"class": "select"}),
    )
    notes = forms.CharField(
        required=False,
        widget=forms.Textarea(
            attrs={
                "class": "input",
                "rows": 3,
                "placeholder": "ملاحظات اختيارية على الإسناد الخارجي",
            }
        ),
    )

    def __init__(self, *args, sector=None, gender: str = "", **kwargs):
        super().__init__(*args, **kwargs)

        if self.is_bound:
            selected_gender = (self.data.get("gender") or "").strip()
        else:
            selected_gender = str(gender or self.initial.get("gender", "") or "").strip()

        if self.is_bound:
            selected_sector_id = self.data.get("sector_id")
        else:
            selected_sector_id = self.initial.get("sector_id")

        self.selected_gender = selected_gender
        self.selected_sector_id = int(selected_sector_id) if str(selected_sector_id or "").isdigit() else None
        self.selected_sector = sector
        self.has_school_gender = _school_has_gender_field()

        self.fields["external_supply_id"].choices = [("", "اختر وكيل/وكيلة سد العجز")]
        self.fields["to_school_id"].choices = [("", "اختر المدرسة الهدف")]

        supplies_qs = (
            ExternalAgentSupply.objects.select_related(
                "sector",
                "preferred_school",
                "preferred_unit",
            )
            .filter(
                is_active=True,
                is_distributed=False,
            )
            .order_by("full_name")
        )

        schools_qs = (
            School.objects.select_related("sector", "school_unit", "parent_school")
            .filter(
                is_active=True,
                school_unit__is_active=True,
                school_unit__status__in=["deficit", "balanced"],
            )
            .order_by("name")
        )

        if sector is not None:
            supplies_qs = supplies_qs.filter(sector=sector)
            schools_qs = schools_qs.filter(sector=sector)
        elif self.selected_sector_id:
            supplies_qs = supplies_qs.filter(sector_id=self.selected_sector_id)
            schools_qs = schools_qs.filter(sector_id=self.selected_sector_id)

        if self.selected_gender:
            supplies_qs = supplies_qs.filter(gender=self.selected_gender)
            if self.has_school_gender:
                schools_qs = schools_qs.filter(gender=self.selected_gender)

        self.fields["external_supply_id"].choices += [
            (str(item.pk), self._build_supply_label(item))
            for item in supplies_qs
        ]

        self.fields["to_school_id"].choices += [
            (str(item.pk), self._build_target_school_label(item))
            for item in schools_qs
        ]

    def _build_supply_label(self, item: ExternalAgentSupply) -> str:
        gender_display = item.get_gender_display() if getattr(item, "gender", "") else "—"
        sector_name = item.sector.name if item.sector_id else "—"
        preferred_school = item.preferred_school.name if item.preferred_school_id else ""
        preferred_unit = item.preferred_unit.name if item.preferred_unit_id else ""

        extra = [gender_display, sector_name]
        if preferred_school:
            extra.append(f"مدرسة مفضلة: {preferred_school}")
        if preferred_unit:
            extra.append(f"وحدة مفضلة: {preferred_unit}")

        return f"{item.full_name} — {item.employee_number or item.national_id or 'بدون رقم'} — {' | '.join(extra)}"

    def _build_target_school_label(self, school: School) -> str:
        unit_name = school.school_unit.name if school.school_unit_id else "بدون وحدة"
        status_display = school.get_status_display() if hasattr(school, "get_status_display") else (school.status or "")
        balance_value = school.school_unit.balance if school.school_unit_id else school.balance

        if self.has_school_gender and hasattr(school, "get_gender_display"):
            gender_display = school.get_gender_display() or ""
        else:
            gender_display = getattr(school, "gender", "") or ""

        extra = []
        if gender_display:
            extra.append(gender_display)
        extra.append(unit_name)
        if status_display:
            extra.append(status_display)
        extra.append(f"الرصيد: {balance_value}")

        return f"{school.name} ({' - '.join(extra)})"

    def clean_external_supply_id(self):
        value = self.cleaned_data.get("external_supply_id")
        if not value:
            raise forms.ValidationError("يرجى اختيار وكيل/وكيلة سد العجز.")
        try:
            return int(value)
        except (TypeError, ValueError):
            raise forms.ValidationError("قيمة وكيل سد العجز غير صالحة.")

    def clean_to_school_id(self):
        value = self.cleaned_data.get("to_school_id")
        if not value:
            raise forms.ValidationError("يرجى اختيار المدرسة الهدف.")
        try:
            return int(value)
        except (TypeError, ValueError):
            raise forms.ValidationError("قيمة المدرسة الهدف غير صالحة.")

    def clean(self):
        cleaned_data = super().clean()

        sector_id = cleaned_data.get("sector_id")
        gender = (cleaned_data.get("gender") or self.selected_gender or "").strip()
        external_supply_id = cleaned_data.get("external_supply_id")
        to_school_id = cleaned_data.get("to_school_id")

        if not sector_id:
            raise forms.ValidationError("يرجى اختيار القطاع أولًا.")

        supply = None
        target_school = None

        if external_supply_id:
            supply_qs = ExternalAgentSupply.objects.select_related("sector").filter(
                pk=external_supply_id,
                is_active=True,
                is_distributed=False,
                sector_id=sector_id,
            )
            if gender:
                supply_qs = supply_qs.filter(gender=gender)

            supply = supply_qs.first()
            if supply is None:
                self.add_error(
                    "external_supply_id",
                    "سجل وكيل سد العجز غير متاح ضمن النطاق الحالي."
                )

        if to_school_id:
            school_qs = School.objects.select_related("school_unit", "sector").filter(
                pk=to_school_id,
                is_active=True,
                school_unit__is_active=True,
                sector_id=sector_id,
            )

            if gender and self.has_school_gender:
                school_qs = school_qs.filter(gender=gender)

            target_school = school_qs.first()
            if target_school is None:
                self.add_error(
                    "to_school_id",
                    "المدرسة الهدف غير متاحة ضمن النطاق الحالي."
                )
                return cleaned_data

            if not target_school.school_unit_id:
                self.add_error("to_school_id", "المدرسة الهدف غير مرتبطة بوحدة مدرسية صحيحة.")
                return cleaned_data

        if supply and target_school:
            if supply.sector_id != target_school.sector_id:
                self.add_error("to_school_id", "لا يمكن الإسناد خارج نفس القطاع.")
                return cleaned_data

            if gender and self.has_school_gender:
                school_gender = getattr(target_school, "gender", "") or ""
                if school_gender and school_gender != gender:
                    self.add_error("to_school_id", "جنس المدرسة الهدف لا يطابق نطاق التصفية الحالي.")
                    return cleaned_data

            supply_gender = getattr(supply, "gender", "") or ""
            school_gender = getattr(target_school, "gender", "") or ""
            if supply_gender and school_gender and supply_gender != school_gender:
                self.add_error("external_supply_id", "جنس السجل الخارجي لا يطابق جنس المدرسة الهدف.")
                return cleaned_data

        return cleaned_data