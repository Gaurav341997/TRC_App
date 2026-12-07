from django.shortcuts import get_object_or_404

from common.utilities.dates import eff_stamp, format_to_yyyy_mm_dd
from rates.integrations.s3 import upload_to_s3
from rates.integrations.sftp import upload_to_gameft_sftp
from rates.models import Product, Sheet

from .export_service import (
    export_csv,
    export_nominal_csv,
    parse_csv_to_dict,
    save_csvs_to_server_dir,
)
from .history_service import save_history_snapshot
from .sheet_service import rebuild_sheet, sheet_to_dict
from .validation_service import validate_dict


def _get_sheet(slug, kind):
    product = get_object_or_404(Product, slug=slug)
    return get_object_or_404(Sheet, product=product, kind=kind)


def save_working_draft(slug, sheet_data):
    """Validate and persist working draft sheet; returns (ok, payload_or_errors)."""
    errors = validate_dict(sheet_data)
    if errors:
        return False, errors

    working_sheet = _get_sheet(slug, Sheet.WORKING)
    rebuild_sheet(working_sheet, sheet_data)

    updated_working_sheet = _get_sheet(slug, Sheet.WORKING)
    return True, sheet_to_dict(updated_working_sheet)


def save_published_sheet(slug, sheet_data):
    """Validate and save manual edits to the published sheet and record history."""
    errors = validate_dict(sheet_data)
    if errors:
        return False, errors

    product = get_object_or_404(Product, slug=slug)
    rebuild_sheet(_get_sheet(slug, Sheet.PUBLISHED), sheet_data)

    published_dict = sheet_to_dict(_get_sheet(slug, Sheet.PUBLISHED))
    save_history_snapshot(product, published_dict)
    return True, published_dict


def publish_rate_sheet(slug, sheet_data):
    """
    Validate sheet data, update working + published sheets, record history,
    generate quarterly & nominal monthly CSVs, export locally, and upload to S3 and GameFT SFTP.
    """
    errors = validate_dict(sheet_data)
    if errors:
        return False, {"ok": False, "errors": errors}, 400

    product = get_object_or_404(Product, slug=slug)

    # Update working sheet
    rebuild_sheet(_get_sheet(slug, Sheet.WORKING), sheet_data)

    # Update published sheet
    rebuild_sheet(_get_sheet(slug, Sheet.PUBLISHED), sheet_data)

    published_sheet = _get_sheet(slug, Sheet.PUBLISHED)
    published_dict = sheet_to_dict(published_sheet)

    working_sheet = _get_sheet(slug, Sheet.WORKING)
    working_dict = sheet_to_dict(working_sheet)

    # Save historical snapshot
    save_history_snapshot(product, published_dict)

    # Format EffectiveDate to YYYY-MM-DD (e.g. 2026-09-25) for BOTH exports
    d_export = dict(sheet_data)
    d_export["effectiveDate"] = format_to_yyyy_mm_dd(sheet_data.get("effectiveDate"))

    clean_label = (
        sheet_data
        .get("productLabel", "rates")
        .replace(" ", "_")
        .replace("/", "_")
    )

    timestamp_str = eff_stamp(sheet_data.get("effectiveDate"))

    # Generate CSV 1 (Quarterly CSV - EffectiveDate: YYYY-MM-DD)
    content1 = export_csv(d_export)
    filename1 = f"{clean_label}_rates_{timestamp_str}.csv"

    # Generate CSV 2 (Nominal Monthly CSV - EffectiveDate: YYYY-MM-DD)
    content2 = export_nominal_csv(d_export)
    filename2 = f"{clean_label}_Nominal_Monthly_Rates_{timestamp_str}.csv"

    # Extract date part (YYYYMMDD) from timestamp_str
    date_part = timestamp_str.split("_")[0]

    # Save local server copy (Delete same-day older files ONLY for THIS product)
    save_csvs_to_server_dir(
        [(filename1, content1), (filename2, content2)],
        clean_label=clean_label,
        date_part=date_part,
    )

    # Upload BOTH generated CSV files to S3
    s3_success1 = False
    s3_success2 = False

    try:
        s3_success1 = upload_to_s3(filename1, content1)
        s3_success2 = upload_to_s3(filename2, content2)

        if s3_success1 and s3_success2:
            print(f"[S3 SUCCESS] Both files uploaded to S3: {filename1}, {filename2}")
        else:
            print(f"[S3 WARNING] S3 Upload status - File1: {s3_success1}, File2: {s3_success2}")

    except Exception as exc:
        print(f"[S3 WARNING] S3 upload failed: {exc}")

    # Upload BOTH generated CSV files to GameFT SFTP (with same-day overwrite)
    gameft_uploaded = False
    try:
        gameft_uploaded = upload_to_gameft_sftp(
            [(filename1, content1), (filename2, content2)],
            clean_label=clean_label,
            date_part=date_part,
        )
        if gameft_uploaded:
            print(f"[GAMEFT SUCCESS] Both files uploaded to GameFT SFTP: {filename1}, {filename2}")
        else:
            print("[GAMEFT WARNING] GameFT SFTP upload failed or disabled.")
    except Exception as exc:
        print(f"[GAMEFT WARNING] GameFT SFTP upload failed: {exc}")

    return (
        True,
        {
            "ok": True,
            "filename": filename1,
            "content": content1,
            "nom_filename": filename2,
            "nom_content": content2,
            "s3_uploaded": (s3_success1 and s3_success2),
            "gameft_uploaded": gameft_uploaded,
            "published": published_dict,
            "working": working_dict,
        },
        200,
    )


def upload_published_csv(slug, csv_bytes):
    """Parse, validate, and apply an uploaded CSV to published and working sheets."""
    try:
        csv_text = csv_bytes.decode("utf-8-sig")
    except UnicodeDecodeError:
        csv_text = csv_bytes.decode("utf-8-sig", errors="ignore")

    product = get_object_or_404(Product, slug=slug)

    sheet_data = parse_csv_to_dict(
        csv_text,
        product.slug,
        product.label,
    )

    errors = validate_dict(sheet_data)
    if errors:
        return False, {"ok": False, "errors": errors}, 400

    # Update published sheet
    rebuild_sheet(_get_sheet(slug, Sheet.PUBLISHED), sheet_data)

    # Update working sheet
    rebuild_sheet(_get_sheet(slug, Sheet.WORKING), sheet_data)

    published_dict = sheet_to_dict(_get_sheet(slug, Sheet.PUBLISHED))
    working_dict = sheet_to_dict(_get_sheet(slug, Sheet.WORKING))

    # Maintain history
    save_history_snapshot(product, published_dict)

    return (
        True,
        {
            "ok": True,
            "published": published_dict,
            "working": working_dict,
        },
        200,
    )

