from functools import wraps

from django.conf import settings
from django.http import JsonResponse
from django.shortcuts import redirect, render


# ============================================================
# SECURITY CONFIGURATION
# ============================================================

TRC_APP_LABEL = "rates"

PERM_ACCESS_TRC = f"{TRC_APP_LABEL}.access_trc"
PERM_SAVE_DRAFT = f"{TRC_APP_LABEL}.save_trc_draft"
PERM_PUBLISH = f"{TRC_APP_LABEL}.publish_trc_rates"
PERM_UPLOAD = f"{TRC_APP_LABEL}.upload_trc_rates"
PERM_EDIT_PUBLISHED = f"{TRC_APP_LABEL}.edit_trc_published"

# Granular Module Permissions
PERM_ACCESS_RATE_CONSOLE = f"{TRC_APP_LABEL}.access_rate_console"
PERM_ACCESS_RETAIL_TD = f"{TRC_APP_LABEL}.access_retail_td"
PERM_ACCESS_BULK_TD = f"{TRC_APP_LABEL}.access_bulk_td"
PERM_ACCESS_NRE_NRO_TD = f"{TRC_APP_LABEL}.access_nre_nro_td"
PERM_ACCESS_SUMMARY_TD = f"{TRC_APP_LABEL}.access_summary_td"
PERM_ACCESS_SAVINGS_TD = f"{TRC_APP_LABEL}.access_savings_td"


def is_trc_admin(user):
    """Return True when the current user has TRC administrative access."""
    return (
        user.is_superuser
        or user.is_staff
        or user.has_perm(PERM_PUBLISH)
        or user.has_perm(PERM_UPLOAD)
        or user.has_perm(PERM_EDIT_PUBLISHED)
    )


_is_trc_admin = is_trc_admin


def permission_required_json(permission):
    """
    Server-side Role-Based Access Control.

    Rules:
    1. User must be authenticated.
    2. Superuser is allowed.
    3. Staff/Admin is allowed.
    4. Normal user must have required permission.
    5. Otherwise HTTP 403 is returned.
    """

    def decorator(view_func):

        @wraps(view_func)
        def _wrapped_view(request, *args, **kwargs):

            # Authentication check
            if not request.user.is_authenticated:
                return JsonResponse(
                    {
                        "ok": False,
                        "errors": ["Authentication required."],
                    },
                    status=401,
                )

            # Superuser access
            if request.user.is_superuser:
                return view_func(request, *args, **kwargs)

            # Existing staff/admin access
            if request.user.is_staff:
                return view_func(request, *args, **kwargs)

            # Explicit permission-based authorization
            if request.user.has_perm(permission):
                return view_func(request, *args, **kwargs)

            # User is authenticated but not authorized
            return JsonResponse(
                {
                    "ok": False,
                    "errors": [
                        "Forbidden: You are not authorized to perform this operation."
                    ],
                },
                status=403,
            )

        return _wrapped_view

    return decorator


def trc_page_access_required(view_func):
    """
    Protect HTML pages through SAML SSO.

    Anonymous users are redirected to the configured SAML login route.
    Authenticated users require TRC access permission.
    """

    @wraps(view_func)
    def _wrapped_view(request, *args, **kwargs):
        if not request.user.is_authenticated:
            login_url = settings.LOGIN_URL
            next_url = request.get_full_path()
            separator = "&" if "?" in login_url else "?"
            return redirect(f"{login_url}{separator}next={next_url}")

        if (
            request.user.is_superuser
            or request.user.is_staff
            or request.user.has_perm(PERM_ACCESS_TRC)
            or request.user.has_perm(PERM_ACCESS_RATE_CONSOLE)
            or request.user.has_perm(PERM_ACCESS_RETAIL_TD)
            or request.user.has_perm(PERM_ACCESS_BULK_TD)
            or request.user.has_perm(PERM_ACCESS_NRE_NRO_TD)
            or request.user.has_perm(PERM_ACCESS_SUMMARY_TD)
            or request.user.has_perm(PERM_ACCESS_SAVINGS_TD)
        ):
            return view_func(request, *args, **kwargs)

        return render(
            request,
            "rates/permission_denied.html",
            {
                "module_name": "Treasury Rate Modules",
                "is_admin": is_trc_admin(request.user),
            },
            status=403,
        )

    return _wrapped_view


def user_has_module_access(user, module_key):
    """
    Check if a user has permission to access a specific module.

    Admins, superusers, and staff have access to all modules.
    For standard users, checks the specific module permission:
      - 'console': rates.access_rate_console (or legacy rates.access_trc)
      - 'retail': rates.access_retail_td (or legacy rates.access_trc)
      - 'bulk': rates.access_bulk_td (or legacy rates.access_trc)
      - 'nre_nro': rates.access_nre_nro_td (or legacy rates.access_trc)
      - 'summary': rates.access_summary_td (or legacy rates.access_trc)
    """
    if not user.is_authenticated:
        return False
    if user.is_superuser or user.is_staff:
        return True

    perm_map = {
        "console": PERM_ACCESS_RATE_CONSOLE,
        "retail": PERM_ACCESS_RETAIL_TD,
        "bulk": PERM_ACCESS_BULK_TD,
        "nre_nro": PERM_ACCESS_NRE_NRO_TD,
        "summary": PERM_ACCESS_SUMMARY_TD,
        "savings": PERM_ACCESS_SAVINGS_TD,
    }
    required_perm = perm_map.get(module_key)
    if not required_perm:
        return False

    return user.has_perm(required_perm) or user.has_perm(PERM_ACCESS_TRC)


def module_access_required(module_key, module_label):
    """Protect HTML module pages with granular per-module permissions."""
    def decorator(view_func):
        @wraps(view_func)
        def _wrapped_view(request, *args, **kwargs):
            if not request.user.is_authenticated:
                login_url = settings.LOGIN_URL
                next_url = request.get_full_path()
                separator = "&" if "?" in login_url else "?"
                return redirect(f"{login_url}{separator}next={next_url}")

            if user_has_module_access(request.user, module_key):
                return view_func(request, *args, **kwargs)

            return render(
                request,
                "rates/permission_denied.html",
                {
                    "module_name": module_label,
                    "is_admin": is_trc_admin(request.user),
                },
                status=403,
            )

        return _wrapped_view

    return decorator


def module_api_access_required(module_key):
    """Protect API/download endpoints with granular per-module permissions."""
    def decorator(view_func):
        @wraps(view_func)
        def _wrapped_view(request, *args, **kwargs):
            if not request.user.is_authenticated:
                return JsonResponse(
                    {"ok": False, "errors": ["Authentication required."]},
                    status=401,
                )
            if user_has_module_access(request.user, module_key):
                return view_func(request, *args, **kwargs)

            return JsonResponse(
                {
                    "ok": False,
                    "errors": [
                        f"Forbidden: You do not have permission for the {module_key} module."
                    ],
                },
                status=403,
            )

        return _wrapped_view

    return decorator


def trc_access_required(view_func):
    """Permission required for dashboard, rates API and history."""
    return permission_required_json(PERM_ACCESS_TRC)(view_func)


def trc_draft_required(view_func):
    """Permission required for saving working draft."""
    return permission_required_json(PERM_SAVE_DRAFT)(view_func)


def trc_publish_required(view_func):
    """Permission required for publishing rates."""
    return permission_required_json(PERM_PUBLISH)(view_func)


def trc_upload_required(view_func):
    """Permission required for uploading published CSV."""
    return permission_required_json(PERM_UPLOAD)(view_func)


def trc_edit_published_required(view_func):
    """Permission required for editing published rates."""
    return permission_required_json(PERM_EDIT_PUBLISHED)(view_func)

