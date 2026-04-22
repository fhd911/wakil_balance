from django.urls import path

from . import views

app_name = "portal"

urlpatterns = [
    # الرئيسية
    path("", views.dashboard_view, name="dashboard"),
    path("entry/", views.entry_gate_view, name="entry_gate"),

    # المدارس
    path("schools/", views.school_list_view, name="school_list"),
    path("schools/<int:pk>/", views.school_detail_view, name="school_detail"),

    # الوكلاء
    path("agents/", views.agent_list_view, name="agent_list"),
    path("agents/<int:pk>/", views.agent_detail_view, name="agent_detail"),

    # وكلاء سد العجز
    path("external-agents/", views.external_agent_list_view, name="external_agent_list"),
    path("external-agents/distribute/", views.external_distribution_view, name="external_distribution"),

    # المعالجات
    path("transfers/", views.transfer_history_view, name="transfer_history"),
    path("transfers/process/", views.transfer_process_view, name="transfer_process"),
    path("transfers/<int:pk>/", views.transfer_detail_view, name="transfer_detail"),

    # الاستيراد
    path("imports/", views.import_center_view, name="import_center"),

    # التقارير
    path("reports/", views.reports_home_view, name="reports_home"),

    # طباعة التقارير
    path("reports/print/schools/", views.schools_print_view, name="schools_print"),
    path("reports/print/agents/", views.agents_print_view, name="agents_print"),
    path("reports/print/transfers/", views.transfers_print_view, name="transfers_print"),

    # تصدير Excel
    path("reports/excel/schools/", views.schools_excel_view, name="schools_excel"),
    path("reports/excel/agents/", views.agents_excel_view, name="agents_excel"),
    path("reports/excel/transfers/", views.transfers_excel_view, name="transfers_excel"),
]