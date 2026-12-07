from django.http import JsonResponse
from django.shortcuts import render

from rates.permissions import is_trc_admin, module_access_required, trc_access_required
from rates.selectors import (
    BULK_SHEET_CONFIG,
    NRE_NRO_SHEET_CONFIG,
    SAVINGS_SHEET_CONFIG,
    get_bulk_workbook_path,
    get_nre_nro_workbook_path,
    get_retail_workbook_status,
    get_savings_workbook_path,
    load_comparison_dashboard_data,
    load_retail_dashboard_data,
    load_summary_dashboard_data,
)


@module_access_required("retail", "Retail TD Comparison")
def retail_comparison(request):
    """Display the Retail comparison workbook as a TRC dashboard."""
    retail_data = load_retail_dashboard_data()

    return render(
        request,
        "rates/comparison/retail.html",
        {
            "is_admin": is_trc_admin(request.user),
            "workbook_available": retail_data["available"],
            "workbook_error": retail_data["error"],
            "workbook_updated_at": retail_data["updated_at"],
            "workbook_size": retail_data["size"],
            "retail_sheets": retail_data["sheets"],
        },
    )


@module_access_required("bulk", "Bulk TD Comparison")
def bulk_comparison(request):
    """Display the Bulk comparison workbook as a TRC dashboard."""
    bulk_data = load_comparison_dashboard_data(
        workbook_path=get_bulk_workbook_path(),
        sheet_config=BULK_SHEET_CONFIG,
        module_label="Bulk TD",
    )

    return render(
        request,
        "rates/comparison/bulk.html",
        {
            "is_admin": is_trc_admin(request.user),
            "workbook_available": bulk_data.get("available", False),
            "workbook_error": bulk_data.get("error"),
            "workbook_updated_at": bulk_data.get("updated_at"),
            "workbook_size": bulk_data.get("size"),
            "bulk_sheets": bulk_data.get("sheets", []),
        },
    )


@module_access_required("nre_nro", "NRE/NRO TD Comparison")
def nre_nro_comparison(request):
    """Display the NRE/NRO comparison workbook as a TRC dashboard."""
    nre_nro_data = load_comparison_dashboard_data(
        workbook_path=get_nre_nro_workbook_path(),
        sheet_config=NRE_NRO_SHEET_CONFIG,
        module_label="NRE/NRO TD",
    )

    return render(
        request,
        "rates/comparison/nre_nro.html",
        {
            "is_admin": is_trc_admin(request.user),
            "workbook_available": nre_nro_data.get("available", False),
            "workbook_error": nre_nro_data.get("error"),
            "workbook_updated_at": nre_nro_data.get("updated_at"),
            "workbook_size": nre_nro_data.get("size"),
            "nre_nro_sheets": nre_nro_data.get("sheets", []),
        },
    )


@module_access_required("summary", "Summary Dashboard")
def summary_comparison(request):
    """Display the combined Retail & Bulk Summary comparison dashboard."""
    summary_result = load_summary_dashboard_data()

    return render(
        request,
        "rates/comparison/summary.html",
        {
            "is_admin": is_trc_admin(request.user),
            "workbook_available": summary_result.get("available", False),
            "workbook_error": summary_result.get("error"),
            "workbook_updated_at": summary_result.get("updated_at"),
            "summary": summary_result.get("summary") or {},
        },
    )


@trc_access_required
def retail_comparison_status(request):
    """Return the current Retail workbook status."""
    return JsonResponse(get_retail_workbook_status())


@module_access_required("savings", "Savings Account Interest Rate")
def savings_comparison(request):
    """Display the Savings Account comparison workbook as a TRC dashboard."""
    savings_data = load_comparison_dashboard_data(
        workbook_path=get_savings_workbook_path(),
        sheet_config=SAVINGS_SHEET_CONFIG,
        module_label="Savings Account",
    )

    return render(
        request,
        "rates/comparison/savings.html",
        {
            "is_admin": is_trc_admin(request.user),
            "workbook_available": savings_data.get("available", False),
            "workbook_error": savings_data.get("error"),
            "workbook_updated_at": savings_data.get("updated_at"),
            "workbook_size": savings_data.get("size"),
            "savings_sheets": savings_data.get("sheets", []),
        },
    )

