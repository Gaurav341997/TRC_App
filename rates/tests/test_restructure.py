from datetime import datetime

from django.apps import apps
from django.test import SimpleTestCase
from django.urls import resolve, reverse

from rates.comparison_engine import bulk_main, nre_nro_main, retail_main, savings_main, summary_main
from rates.models import Group, Product, Rate, RateCardHistory, Sheet, Slab, Tenure
from rates.services import (
    convert_to_nominal_monthly_dict,
    export_csv,
    export_nominal_csv,
    parse_csv_to_dict,
    rebuild_sheet,
    sheet_to_dict,
    upload_to_gameft_sftp,
    upload_to_s3,
    validate_dict,
)


class StructureAndCompatibilityTests(SimpleTestCase):
    def test_models_registered_under_rates_app(self):
        expected = {
            "product": Product,
            "sheet": Sheet,
            "group": Group,
            "slab": Slab,
            "tenure": Tenure,
            "rate": Rate,
            "ratecardhistory": RateCardHistory,
        }
        for model_name, model_cls in expected.items():
            self.assertIs(apps.get_model("rates", model_name), model_cls)

    def test_url_names_resolve(self):
        named_urls = [
            ("home", {}),
            ("dashboard", {}),
            ("get_rates_api", {}),
            ("save_draft", {"slug": "callable"}),
            ("publish", {"slug": "callable"}),
            ("save_published", {"slug": "callable"}),
            ("upload_published", {"slug": "callable"}),
            ("get_history_list", {"slug": "callable"}),
            ("get_history_detail", {"history_id": 1}),
            ("retail_comparison", {}),
            ("bulk_comparison", {}),
            ("nre_nro_comparison", {}),
            ("summary_comparison", {}),
            ("savings_comparison", {}),
            ("retail_comparison_status", {}),
            ("download_retail_comparison", {}),
            ("download_bulk_comparison", {}),
            ("download_nre_nro_comparison", {}),
            ("download_summary_comparison", {}),
            ("download_savings_comparison", {}),
            ("refresh_all_rates", {}),
        ]
        for name, kwargs in named_urls:
            url = reverse(name, kwargs=kwargs)
            match = resolve(url)
            self.assertEqual(match.url_name, name)

    def test_backward_compatible_service_exports(self):
        for symbol in (
            sheet_to_dict,
            rebuild_sheet,
            validate_dict,
            export_csv,
            export_nominal_csv,
            convert_to_nominal_monthly_dict,
            parse_csv_to_dict,
            upload_to_s3,
            upload_to_gameft_sftp,
        ):
            self.assertTrue(callable(symbol))

    def test_comparison_engine_wrappers_expose_expected_entrypoints(self):
        self.assertTrue(callable(retail_main.main))
        self.assertTrue(callable(bulk_main.main))
        self.assertTrue(callable(bulk_main.build_workbook))
        self.assertTrue(callable(nre_nro_main.main))
        self.assertTrue(callable(savings_main.main))
        self.assertTrue(callable(savings_main.build_workbook))
        self.assertTrue(callable(summary_main.main))
        self.assertTrue(callable(summary_main.build_summary_data))

    def test_validation_and_csv_round_trip(self):
        sample = {
            "product": "callable",
            "productLabel": "Non Fin Callable",
            "effectiveDate": "01-Sep-26",
            "groups": [{"id": "g1", "label": "3 -10 crs"}],
            "slabs": [
                {
                    "id": "s1",
                    "groupId": "g1",
                    "label": "3cr to <3.25cr",
                    "amtFrom": "30000000",
                    "amtTo": "32499999",
                    "tint": False,
                    "sub": "Callable",
                },
                {
                    "id": "s2",
                    "groupId": "g1",
                    "label": "Above 200 cr",
                    "amtFrom": "32500000",
                    "amtTo": "99999999999",
                    "tint": True,
                    "sub": "Callable",
                },
            ],
            "tenures": [
                {"id": "t1", "fromMonth": 0, "toDays": 7},
                {"id": "t2", "fromMonth": 1, "toDays": 1},
            ],
            "rates": {
                "t1|s1": "5.00",
                "t1|s2": "5.25",
                "t2|s1": "5.50",
                "t2|s2": "5.75",
            },
        }
        self.assertEqual(validate_dict(sample), [])
        csv_text = export_csv(sample)
        parsed = parse_csv_to_dict(csv_text, "callable", "Non Fin Callable")
        self.assertEqual(len(parsed["slabs"]), 2)
        self.assertEqual(len(parsed["tenures"]), 2)
        self.assertEqual(validate_dict(parsed), [])

    def test_format_retail_excel_value_formats_dates_readably(self):
        from common.utilities.excel import format_retail_excel_value

        self.assertEqual(
            format_retail_excel_value(datetime(2026, 11, 30, 0, 0), 18, 1),
            "30-Nov-26",
        )

