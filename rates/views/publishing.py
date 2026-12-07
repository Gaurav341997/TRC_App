import json

from django.http import JsonResponse
from django.views.decorators.http import require_POST

from rates.permissions import trc_publish_required, trc_upload_required
from rates.services import publish_rate_sheet, upload_published_csv


# Maximum allowed CSV upload size = 1 MB
MAX_UPLOAD_SIZE = 1 * 1024 * 1024


@trc_publish_required
@require_POST
def publish(request, slug):
    """
    Publish rates.

    Restricted to staff/admin or user with publish permission.
    Validates the working draft, copies it to published rates,
    saves historical snapshot, generates BOTH CSV files (Quarterly + Nominal Monthly),
    saves local copies to server /Input directory (cleaning same-day old files for this product),
    and uploads BOTH CSV files to Amazon S3 and GameFT SFTP.
    """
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

    try:
        sheet_data = payload.get("sheet", {})
        _, body, status_code = publish_rate_sheet(slug, sheet_data)
        return JsonResponse(body, status=status_code)
    except Exception as exc:
        return JsonResponse(
            {
                "ok": False,
                "errors": [
                    str(exc) or "Unable to publish rates."
                ],
            },
            status=500,
        )


@trc_upload_required
@require_POST
def upload_published(request, slug):
    """
    Upload published rate CSV.

    Security:
    - Authentication
    - RBAC
    - POST only
    - Maximum 1 MB file size
    - CSV extension validation
    """
    if "file" not in request.FILES:
        return JsonResponse(
            {
                "ok": False,
                "errors": ["No CSV file was uploaded."],
            },
            status=400,
        )

    csv_file = request.FILES["file"]

    if csv_file.size > MAX_UPLOAD_SIZE:
        return JsonResponse(
            {
                "ok": False,
                "errors": [
                    "File size exceeds the maximum allowed limit of 1 MB."
                ],
            },
            status=400,
        )

    if csv_file.size == 0:
        return JsonResponse(
            {
                "ok": False,
                "errors": ["Uploaded file is empty."],
            },
            status=400,
        )

    filename = csv_file.name or ""

    if not filename.lower().endswith(".csv"):
        return JsonResponse(
            {
                "ok": False,
                "errors": ["Only CSV files are allowed."],
            },
            status=400,
        )

    try:
        _, body, status_code = upload_published_csv(slug, csv_file.read())
        return JsonResponse(body, status=status_code)
    except Exception as exc:
        return JsonResponse(
            {
                "ok": False,
                "errors": [
                    str(exc) or "Unable to process the uploaded CSV file."
                ],
            },
            status=400,
        )

