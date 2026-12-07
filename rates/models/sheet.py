from django.db import models

from .product import Product


class Sheet(models.Model):
    PUBLISHED = "published"
    WORKING = "working"

    product = models.ForeignKey(
        Product,
        on_delete=models.CASCADE,
        related_name="sheets",
    )

    kind = models.CharField(max_length=10)
    effective_date = models.CharField(
        max_length=20,
        default="06-Aug-26",
    )

    class Meta:
        unique_together = ("product", "kind")
        permissions = [
            ("access_trc", "Can access Treasury Rate Console"),
            ("save_trc_draft", "Can save TRC draft rates"),
            ("publish_trc_rates", "Can publish TRC rates"),
            ("upload_trc_rates", "Can upload TRC rates"),
            ("edit_trc_published", "Can edit TRC published rates"),
            ("access_rate_console", "Can access Module: Rate Console"),
            ("access_retail_td", "Can access Module: Retail TD Comparison"),
            ("access_bulk_td", "Can access Module: Bulk TD Comparison"),
            ("access_nre_nro_td", "Can access Module: NRE/NRO TD Comparison"),
            ("access_summary_td", "Can access Module: Summary Dashboard"),
            ("access_savings_td", "Can access Module: Savings Account Comparison"),
        ]

    def __str__(self):
        return f"{self.product.slug}:{self.kind}"

