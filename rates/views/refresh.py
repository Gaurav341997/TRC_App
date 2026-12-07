import logging
from pathlib import Path

from django.conf import settings
from django.contrib import messages
from django.shortcuts import redirect
from django.views.decorators.http import require_GET

from rates.permissions import trc_access_required
from rates.services import start_background_refresh


logger = logging.getLogger(__name__)


@trc_access_required
@require_GET
def refresh_all_rates(request):
    """Run Retail, Bulk and NRE/NRO comparison scripts in a detached background process."""
    requested_page = request.GET.get("next", "home")
    allowed_redirects = {
        "retail": "retail_comparison",
        "bulk": "bulk_comparison",
        "nre_nro": "nre_nro_comparison",
        "savings": "savings_comparison",
        "summary": "summary_comparison",
        "home": "home",
    }
    redirect_url_name = allowed_redirects.get(requested_page, "home")
    project_dir = Path(settings.BASE_DIR)

    try:
        started, warning_message = start_background_refresh(requested_page, project_dir)
    except Exception as exc:
        logger.exception("Failed to spawn detached refresh process: %s", exc)
        messages.error(
            request,
            f"Failed to start rate refresh in background: {exc}",
        )
        return redirect(redirect_url_name)

    if not started:
        messages.warning(request, warning_message)
        return redirect(redirect_url_name)

    module_title = (
        "Bulk TD"
        if requested_page == "bulk"
        else "Retail TD"
        if requested_page == "retail"
        else "NRE/NRO TD"
        if requested_page == "nre_nro"
        else "Savings Account"
        if requested_page == "savings"
        else "Summary"
        if requested_page == "summary"
        else "Rate"
    )
    messages.info(
        request,
        f"{module_title} refresh has started in the background. "
        "Please reload the page in about 30-60 seconds.",
    )
    return redirect(redirect_url_name)

