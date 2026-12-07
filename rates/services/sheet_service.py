from django.db import transaction

from common.utilities.numbers import amt_str, to_int
from rates.models import Group, Rate, Slab, Tenure


def sheet_to_dict(sheet):
    """Serialize a Sheet ORM object and its related groups, slabs, tenures, and rates."""
    groups = list(
        sheet.groups.order_by(
            "order",
            "id",
        )
    )

    slabs = list(
        sheet.slabs.order_by(
            "order",
            "id",
        )
    )

    tenures = list(
        sheet.tenures.order_by(
            "order",
            "id",
        )
    )

    group_id_map = {
        g.id: f"g{i + 1}"
        for i, g in enumerate(groups)
    }

    s_idx_map = {
        s.id: i
        for i, s in enumerate(slabs)
    }

    t_idx_map = {
        t.id: i
        for i, t in enumerate(tenures)
    }

    rates = sheet.rates.all()

    rates_dict = {}

    for r in rates:

        ti = t_idx_map.get(
            r.tenure_id
        )

        si = s_idx_map.get(
            r.slab_id
        )

        if (
            ti is not None
            and si is not None
        ):
            rates_dict[
                f"idx_{ti}_{si}"
            ] = r.value

        rates_dict[
            f"t{r.tenure_id}|s{r.slab_id}"
        ] = r.value

    slabs_serialized = []

    for i, s in enumerate(slabs):

        at = s.amt_to or 0

        if (
            at <= 100000000
            and len(groups) >= 1
        ):
            grp_id = group_id_map.get(
                groups[0].id,
                "g1",
            )

        elif (
            at <= 500000000
            and len(groups) >= 2
        ):
            grp_id = group_id_map.get(
                groups[1].id,
                "g2",
            )

        elif (
            at <= 1050000000
            and len(groups) >= 3
        ):
            grp_id = group_id_map.get(
                groups[2].id,
                "g3",
            )

        elif len(groups) >= 4:
            grp_id = group_id_map.get(
                groups[3].id,
                "g4",
            )

        else:
            grp_id = group_id_map.get(
                s.group_id,
                "g1",
            )

        slabs_serialized.append({
            "id": f"s{s.id}",
            "groupId": grp_id,
            "label": s.label,
            "amtFrom": amt_str(s.amt_from),
            "amtTo": amt_str(s.amt_to),
            "tint": s.tint,
            "sub": s.sub,
        })

    return {
        "product": sheet.product.slug,
        "kind": sheet.kind,
        "effectiveDate": sheet.effective_date,
        "productLabel": sheet.product.label,

        "groups": [
            {
                "id": f"g{i + 1}",
                "label": g.label,
            }
            for i, g in enumerate(groups)
        ],

        "slabs": slabs_serialized,

        "tenures": [
            {
                "id": f"t{t.id}",
                "fromMonth": t.from_month,
                "toDays": t.to_days,
            }
            for t in tenures
        ],

        "rates": rates_dict,
    }


@transaction.atomic
def rebuild_sheet(sheet, d):
    """Replace all groups, slabs, tenures, and rates on a Sheet from payload dict."""
    sheet.effective_date = d.get(
        "effectiveDate",
        sheet.effective_date,
    )

    sheet.save()

    sheet.rates.all().delete()
    sheet.slabs.all().delete()
    sheet.tenures.all().delete()
    sheet.groups.all().delete()

    gmap = {}
    g_list = []

    for i, g in enumerate(
        d.get("groups", [])
    ):
        grp_obj = Group.objects.create(
            sheet=sheet,
            label=g.get(
                "label",
                "",
            ),
            order=i,
        )

        gmap[g["id"]] = grp_obj
        gmap[f"g{i + 1}"] = grp_obj

        g_list.append(grp_obj)

    fallback_group = (
        g_list[0]
        if g_list
        else Group.objects.create(
            sheet=sheet,
            label="3 -10 crs",
            order=0,
        )
    )

    smap = {}

    for i, s in enumerate(
        d.get("slabs", [])
    ):

        at = (
            to_int(
                s.get("amtTo")
            )
            or 0
        )

        grp = None

        if (
            at <= 100000000
            and len(g_list) >= 1
        ):
            grp = g_list[0]

        elif (
            at <= 500000000
            and len(g_list) >= 2
        ):
            grp = g_list[1]

        elif (
            at <= 1050000000
            and len(g_list) >= 3
        ):
            grp = g_list[2]

        elif len(g_list) >= 4:
            grp = g_list[3]

        if grp is None:

            grp = (
                gmap.get(
                    s.get("groupId")
                )
                or fallback_group
            )

        smap[s["id"]] = (
            Slab.objects.create(
                sheet=sheet,
                group=grp,
                label=s.get(
                    "label",
                    "",
                ),
                amt_from=to_int(
                    s.get("amtFrom")
                ),
                amt_to=to_int(
                    s.get("amtTo")
                ),
                tint=bool(
                    s.get("tint")
                ),
                sub=s.get(
                    "sub",
                    "Callable",
                ),
                order=i,
            )
        )

    tmap = {}
    ordered_tenures = []

    for i, t in enumerate(
        d.get("tenures", [])
    ):

        ten_obj = (
            Tenure.objects.create(
                sheet=sheet,

                from_month=int(
                    float(
                        t.get(
                            "fromMonth"
                        )
                        or 0
                    )
                ),

                to_days=int(
                    float(
                        t.get(
                            "toDays"
                        )
                        or 0
                    )
                ),

                order=i,
            )
        )

        tmap[t["id"]] = ten_obj

        ordered_tenures.append(
            ten_obj
        )

    s_list = list(
        sheet.slabs.order_by(
            "order",
            "id",
        )
    )

    bulk = []
    seen = set()

    for key, val in (
        d.get(
            "rates",
            {},
        ).items()
    ):

        tt = None
        ss = None

        if key.startswith("idx_"):

            parts = key.split("_")

            if len(parts) == 3:

                try:
                    ti = int(parts[1])
                    si = int(parts[2])

                    if (
                        ti < len(
                            ordered_tenures
                        )
                        and si < len(
                            s_list
                        )
                    ):
                        tt = ordered_tenures[ti]
                        ss = s_list[si]

                except ValueError:
                    pass

        elif "|" in key:

            tid, sid = key.split(
                "|",
                1,
            )

            tt = tmap.get(tid)
            ss = smap.get(sid)

        if tt and ss:

            pair = (
                tt.id,
                ss.id,
            )

            if pair not in seen:

                seen.add(pair)

                bulk.append(
                    Rate(
                        sheet=sheet,
                        tenure=tt,
                        slab=ss,
                        value=str(val),
                    )
                )

    Rate.objects.bulk_create(
        bulk
    )

