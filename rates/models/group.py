from django.db import models

from .sheet import Sheet


class Group(models.Model):
    sheet = models.ForeignKey(
        Sheet,
        on_delete=models.CASCADE,
        related_name="groups",
    )

    label = models.CharField(max_length=100)
    order = models.IntegerField(default=0)

