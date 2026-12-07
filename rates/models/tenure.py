from django.db import models

from .sheet import Sheet


class Tenure(models.Model):
    sheet = models.ForeignKey(
        Sheet,
        on_delete=models.CASCADE,
        related_name="tenures",
    )

    from_month = models.IntegerField(default=0)
    to_days = models.IntegerField(default=0)
    order = models.IntegerField(default=0)

