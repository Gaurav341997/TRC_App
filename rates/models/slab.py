from django.db import models

from .group import Group
from .sheet import Sheet


class Slab(models.Model):
    sheet = models.ForeignKey(
        Sheet,
        on_delete=models.CASCADE,
        related_name="slabs",
    )

    group = models.ForeignKey(
        Group,
        on_delete=models.CASCADE,
        related_name="slabs",
    )

    label = models.CharField(max_length=120)
    amt_from = models.BigIntegerField(
        null=True,
        blank=True,
    )

    amt_to = models.BigIntegerField(
        null=True,
        blank=True,
    )

    tint = models.BooleanField(default=False)

    sub = models.CharField(
        max_length=40,
        default="Callable",
    )

    order = models.IntegerField(default=0)

