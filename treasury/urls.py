from django.conf import settings
from django.contrib import admin
from django.urls import include, path


urlpatterns = [
    # Django Admin
    path("admin/", admin.site.urls),

    # Standard Django authentication
    path("accounts/", include("django.contrib.auth.urls")),
]

if getattr(settings, "SAML_AVAILABLE", False):
    urlpatterns.append(path("saml2/", include("djangosaml2.urls")))

urlpatterns.append(path("", include("rates.urls")))