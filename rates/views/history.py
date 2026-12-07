from django.http import JsonResponse

from rates.permissions import trc_access_required
from rates.selectors import get_history_detail as fetch_history_detail
from rates.selectors import get_product_history_list


@trc_access_required
def get_history_list(request, slug):
    """Return historical effective dates for a product."""
    data = get_product_history_list(slug)
    return JsonResponse(
        {
            "ok": True,
            "history": data,
        }
    )


@trc_access_required
def get_history_detail(request, history_id):
    """Return historical rate-card snapshot."""
    history = fetch_history_detail(history_id)
    return JsonResponse(
        {
            "ok": True,
            "snapshot": history.snapshot,
            "effective_date": history.effective_date,
        }
    )

