from django.http import FileResponse, JsonResponse

from rates.permissions import module_api_access_required
from rates.selectors import (
    get_bulk_workbook_path,
    get_nre_nro_workbook_path,
    get_retail_workbook_path,
    get_savings_workbook_path,
    get_summary_workbook_path,
    load_summary_dashboard_data,
)


XLSX_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument."
    "spreadsheetml.sheet"
)


def _serve_workbook_file(workbook_path, missing_error):
    if not workbook_path.exists():
        return JsonResponse(
            {
                "ok": False,
                "errors": [missing_error],
            },
            status=404,
        )

    return FileResponse(
        workbook_path.open("rb"),
        as_attachment=True,
        filename=workbook_path.name,
        content_type=XLSX_CONTENT_TYPE,
    )


@module_api_access_required("retail")
def download_retail_comparison(request):
    """Download the latest generated Retail comparison workbook."""
    return _serve_workbook_file(
        get_retail_workbook_path(),
        "Retail comparison workbook has not been generated yet.",
    )


@module_api_access_required("bulk")
def download_bulk_comparison(request):
    """Download the latest generated Bulk comparison workbook."""
    return _serve_workbook_file(
        get_bulk_workbook_path(),
        "Bulk comparison workbook has not been generated yet.",
    )


@module_api_access_required("nre_nro")
def download_nre_nro_comparison(request):
    """Download the latest generated NRE/NRO comparison workbook."""
    return _serve_workbook_file(
        get_nre_nro_workbook_path(),
        "NRE/NRO comparison workbook has not been generated yet.",
    )


@module_api_access_required("summary")
def download_summary_comparison(request):
    """Download the latest generated Summary comparison workbook."""
    summary_result = load_summary_dashboard_data()
    workbook_path = get_summary_workbook_path()
    if not summary_result.get("available") or not workbook_path.exists():
        return JsonResponse(
            {
                "ok": False,
                "errors": [
                    summary_result.get("error")
                    or "Summary comparison workbook has not been generated yet."
                ],
            },
            status=404,
        )

    return _serve_workbook_file(
        workbook_path,
        "Summary comparison workbook has not been generated yet.",
    )


@module_api_access_required("savings")
def download_savings_comparison(request):
    """Download the latest generated Savings Account comparison workbook."""
    return _serve_workbook_file(
        get_savings_workbook_path(),
        "Savings Account comparison workbook has not been generated yet.",
    )

