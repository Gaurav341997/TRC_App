from django.db import models

from .sheet import Sheet
from .slab import Slab
from .tenure import Tenure


class Rate(models.Model):
    sheet = models.ForeignKey(
        Sheet,
        on_delete=models.CASCADE,
        related_name="rates",
    )

    tenure = models.ForeignKey(
        Tenure,
        on_delete=models.CASCADE,
    )

    slab = models.ForeignKey(
        Slab,
        on_delete=models.CASCADE,
    )

    value = models.CharField(
        max_length=10,
        blank=True,
    )

