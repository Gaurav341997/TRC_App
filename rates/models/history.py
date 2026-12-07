from django.db import models

from .product import Product


class RateCardHistory(models.Model):
    product = models.ForeignKey(
        Product,
        on_delete=models.CASCADE,
        related_name="history",
    )

    effective_date = models.CharField(
        max_length=50,
    )

    snapshot = models.JSONField()

    created_at = models.DateTimeField(
        auto_now=True,
    )

    class Meta:
        ordering = ["-created_at"]
        unique_together = ("product", "effective_date")

    def __str__(self):
        return f"{self.product.slug}:{self.effective_date}"

