from django.shortcuts import get_object_or_404

from rates.models import Product, Sheet
from rates.services.history_service import save_history_snapshot
from rates.services.sheet_service import sheet_to_dict


ORDERED_PRODUCT_SLUGS = [
    "fin_callable",
    "callable",
    "noncallable",
    "ib_callable",
    "ib_noncallable",
]


def get_sheet(slug, kind):
    """Get required Sheet object for a product."""
    product = get_object_or_404(Product, slug=slug)
    return get_object_or_404(Sheet, product=product, kind=kind)


def _serialize_products_rates(products, ensure_initial_history=False):
    """Serialize published and working sheets for an iterable of Products."""
    data = {}
    for product in products:
        published_sheet = product.sheets.filter(kind=Sheet.PUBLISHED).first()
        working_sheet = product.sheets.filter(kind=Sheet.WORKING).first()

        published_dict = sheet_to_dict(published_sheet) if published_sheet else {}
        working_dict = sheet_to_dict(working_sheet) if working_sheet else {}

        data[product.slug] = {
            "published": published_dict,
            "working": working_dict,
        }

        if ensure_initial_history and not product.history.exists() and published_dict:
            save_history_snapshot(product, published_dict)

    return data


def get_dashboard_rates_data():
    """Return ordered product sheets for the TRC Rate Console dashboard."""
    products = list(Product.objects.all())
    products.sort(
        key=lambda p: (
            ORDERED_PRODUCT_SLUGS.index(p.slug)
            if p.slug in ORDERED_PRODUCT_SLUGS
            else 99
        )
    )
    return _serialize_products_rates(products, ensure_initial_history=True)


def get_api_rates_data():
    """Return published and working sheets ordered by product id for API callers."""
    products = Product.objects.all().order_by("id")
    return _serialize_products_rates(products, ensure_initial_history=False)

