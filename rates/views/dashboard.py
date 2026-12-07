import json

from django.contrib.auth import logout
from django.shortcuts import redirect, render

from rates.permissions import (
    is_trc_admin,
    module_access_required,
    trc_page_access_required,
    user_has_module_access,
)
from rates.selectors import get_dashboard_rates_data


def sso_logout(request):
    """Clear the Django session and redirect to the UAT SSO logout endpoint."""
    logout(request)
    return redirect("https://ssouat.aubankuat.in/oam/server/logout")


@trc_page_access_required
def home(request):
    """Main TRC landing page displayed after successful SSO login."""
    return render(
        request,
        "rates/home.html",
        {
            "is_admin": is_trc_admin(request.user),
            "can_access_console": user_has_module_access(request.user, "console"),
            "can_access_retail": user_has_module_access(request.user, "retail"),
            "can_access_bulk": user_has_module_access(request.user, "bulk"),
            "can_access_nre_nro": user_has_module_access(request.user, "nre_nro"),
            "can_access_summary": user_has_module_access(request.user, "summary"),
            "can_access_savings": user_has_module_access(request.user, "savings"),
        },
    )


@module_access_required("console", "Rate Console")
def dashboard(request):
    """Main TRC dashboard."""
    data = get_dashboard_rates_data()

    return render(
        request,
        "rates/dashboard.html",
        {
            "data_json": json.dumps(data),
            "is_admin": is_trc_admin(request.user),
        },
    )

