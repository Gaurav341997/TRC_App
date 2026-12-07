import json

from django.http import JsonResponse
from django.views.decorators.http import require_POST

from rates.permissions import (
    trc_access_required,
    trc_draft_required,
    trc_edit_published_required,
)
from rates.selectors import get_api_rates_data
from rates.services import save_published_sheet, save_working_draft


@trc_access_required
def get_rates_api(request):
    """Return latest published and working rates for authorized TRC users."""
    data = get_api_rates_data()
    return JsonResponse(
        {
            "ok": True,
            "data": data,
        }
    )


@trc_draft_required
@require_POST
def save_draft(request, slug):
    """Save working draft. Persist the working draft for Admin review."""
    try:
        payload = json.loads(request.body or "{}")
    except json.JSONDecodeError:
        return JsonResponse(
            {
                "ok": False,
                "errors": ["Invalid JSON payload."],
            },
            status=400,
        )

    sheet_data = payload.get("sheet", {})
    ok, result = save_working_draft(slug, sheet_data)

    if not ok:
        return JsonResponse(
            {
                "ok": False,
                "errors": result,
            },
            status=400,
        )

    return JsonResponse(
        {
            "ok": True,
            "message": "File saved - Draft sent to Admin",
            "working": result,
        }
    )


@trc_edit_published_required
@require_POST
def save_published(request, slug):
    """Save manual changes to published rates."""
    try:
        payload = json.loads(request.body or "{}")
    except json.JSONDecodeError:
        return JsonResponse(
            {
                "ok": False,
                "errors": ["Invalid JSON payload."],
            },
            status=400,
        )

    sheet_data = payload.get("sheet", {})
    ok, result = save_published_sheet(slug, sheet_data)

    if not ok:
        return JsonResponse(
            {
                "ok": False,
                "errors": result,
            },
            status=400,
        )

    return JsonResponse(
        {
            "ok": True,
            "published": result,
        }
    )

