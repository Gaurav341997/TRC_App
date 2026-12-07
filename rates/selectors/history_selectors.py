from django.shortcuts import get_object_or_404

from rates.models import Product, RateCardHistory, Sheet
from rates.services.history_service import save_history_snapshot
from rates.services.sheet_service import sheet_to_dict


def get_product_history_list(slug):
    """Return historical effective dates for a product, backfilling initial snapshot if needed."""
    product = get_object_or_404(Product, slug=slug)
    histories = product.history.all()

    if not histories.exists():
        published_sheet = product.sheets.filter(kind=Sheet.PUBLISHED).first()
        if published_sheet:
            published_dict = sheet_to_dict(published_sheet)
            save_history_snapshot(product, published_dict)
            histories = product.history.all()

    return [
        {
            "id": history.id,
            "effective_date": history.effective_date,
            "updated_at": history.created_at.strftime("%d-%b-%Y %H:%M"),
        }
        for history in histories
    ]


def get_history_detail(history_id):
    """Return a RateCardHistory record by id."""
    return get_object_or_404(RateCardHistory, id=history_id)

