from rates.models import RateCardHistory


def save_history_snapshot(product, sheet_dict):
    """Save or update historical rate-card snapshot for a product and effective date."""
    if not product or not sheet_dict:
        return

    eff_date = sheet_dict.get("effectiveDate") or "Default"

    RateCardHistory.objects.update_or_create(
        product=product,
        effective_date=eff_date,
        defaults={
            "snapshot": sheet_dict,
        },
    )

