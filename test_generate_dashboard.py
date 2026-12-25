import io
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import generate_dashboard as dashboard


class Source:
    def __init__(self, name, modified):
        self.name = name
        self.modified = modified

    def exists(self):
        return True

    def stat(self):
        return SimpleNamespace(st_mtime=self.modified)


class DataSourceTests(unittest.TestCase):
    def test_purchase_objective_is_not_a_country_code(self):
        self.assertEqual(
            dashboard.classify('AliExpress_rmkt_android_app_purchase_ROAS_1p1c_ENG', '06-US'),
            ('country', '多国未拆分'))
        self.assertEqual(
            dashboard.classify('AliExpress_rmkt_android_app_GB_purchase_ROAS'),
            ('country', 'GB'))

    def test_campaign_detail_keeps_id_and_daily_gmv_through_rename(self):
        rows = [dict(ds=day, cid='stable', name='android_app_GB_' + name, spend=amount,
                     gmv=gmv) for day, name, amount, gmv in [
                         ('20261221', 'original', 100, 560),
                         ('20261223', 'latest', 40, 320)]]
        bars = [s for s in dashboard.build_data(rows)['all']['camp_ds']['GB']
                if s['type'] == 'bar']
        self.assertEqual(len(bars), 1)
        self.assertEqual(bars[0]['label'], 'GB_latest')
        self.assertEqual(bars[0]['campaignId'], 'stable')
        self.assertEqual(bars[0]['gmv'], [560, 320])
        self.assertEqual(bars[0]['data'], [100, 40])

    def test_stale_spend_snapshot_rejected_before_mutating_rows(self):
        records = [{'ds': '20261216', 'cid': 'a', 'name': 'AliExpress_rmkt',
                    'source_sheet': '最新', 'spend': 100, 'gmv': 800}]
        cached = ('date_local,campaign_id,campaign_name,country,spend_usd\n'
                  '2026-12-14,a,AliExpress_rmkt,GB,120\n')
        with patch.object(Path, 'open', return_value=io.StringIO(cached)):
            with self.assertRaisesRegex(ValueError, '20261216'):
                dashboard._apply_moloco_local_spend(records, 'test.csv')
        self.assertEqual(records[0]['spend'], 100)

    def test_blank_name_spend_row_uses_matched_campaign_name(self):
        records = [
            {'ds': '20261213', 'cid': 'a', 'name': name, 'source_sheet': '最新',
             'spend': cost, 'gmv': gmv, 'rebate_spend': cost}
            for name, cost, gmv in [('AliExpress_rmkt', 0, 500), ('', 100, 0)]
        ]
        cached = ('date_local,campaign_id,campaign_name,country,spend_usd\n'
                  '2026-12-13,a,AliExpress_rmkt,GB,120\n')
        with patch.object(Path, 'open', return_value=io.StringIO(cached)):
            result = dashboard._apply_moloco_local_spend(records, 'test.csv')
        result = [row for row in result if not dashboard.is_other_channel(row['name'])]
        self.assertEqual(sum(row['spend'] for row in result), 120)
        self.assertEqual(sum(row['gmv'] for row in result), 500)

    def test_exact_duplicates_removed_but_country_detail_preserved(self):
        import pandas as pd

        header = ['ds', 'campaign_id', 'campaign_name', 'cost',
                  '24h成交额', '24h成交额ROI', '国家DSP']
        gb = [20261213, 'a', 'AliExpress_rmkt', 100, 500, 5, 'GB']
        fr = [20261213, 'a', 'AliExpress_rmkt', 100, 500, 5, 'FR']
        raw = pd.DataFrame([header, gb, header, gb, fr])
        with patch.object(pd, 'read_excel', return_value=raw):
            records = dashboard._load_xlsx_sheet(Path('detail.xlsx'), '最新')
        self.assertEqual(len(records), 2)
        self.assertEqual({row['geo'] for row in records}, {'GB', 'FR'})
        self.assertEqual(sum(row['gmv'] for row in records), 1000)

    def test_chinese_24h_headers_do_not_use_session_metrics(self):
        from openpyxl import Workbook

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = 'Moloco分campaign明细'
        sheet.append(['ds', 'campaign_id', 'campaign_name', 'cost',
                      '24h成交额', '24h成交额ROI', 'DAC', 'DAC成本',
                      'site_mbr_uv', 'Session成交额', 'SessionROI'])
        for index in range(3):
            sheet.append([20261213, str(index), 'AliExpress_rmkt_android_app_GB',
                          80, 400, 5, 20, 4, 1000, 800, 10])
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'detail.xlsx'
            workbook.save(path)
            records = dashboard._load_xlsx(path)
        self.assertEqual(len(records), 3)
        self.assertEqual([row['gmv'] for row in records], [400, 400, 400])
        self.assertEqual([row['roi'] for row in records], [5, 5, 5])
        self.assertEqual([row['dac'] for row in records], [20, 20, 20])
        self.assertEqual([row['dau'] for row in records], [1000, 1000, 1000])

    def load_sources(self, master_modified, detail_modified):
        master = Source('master.xlsx', master_modified)
        detail = Source('detail.xlsx', detail_modified)
        datasets = {
            'master.xlsx': [{'ds':'20261122', 'cid':'a', 'name':'AliExpress_new', 'gmv':20}],
            'detail.xlsx': [
                {'ds':'20261122', 'cid':'a', 'name':'AliExpress_old', 'gmv':10},
                {'ds':'20261121', 'cid':'a', 'name':'AliExpress_old', 'gmv':5},
            ],
        }
        with patch.multiple(
            dashboard,
            XLSX_FILE=master,
            DOWNLOADS=SimpleNamespace(glob=lambda pattern:[detail]),
            HISTORY_FILE=SimpleNamespace(exists=lambda:False),
            _load_xlsx=lambda source:[dict(row) for row in datasets[source.name]],
            _apply_moloco_local_spend=lambda rows:rows,
        ):
            return dashboard.load_data()

    def test_new_master_overrides_old_details(self):
        rows = self.load_sources(2, 1)
        latest = [row for row in rows if row['ds']=='20261122']
        self.assertEqual(len(latest), 1)
        self.assertEqual(latest[0]['gmv'], 20)
        self.assertTrue(any(row['ds']=='20261121' for row in rows))

    def test_new_detail_overrides_old_master(self):
        rows = self.load_sources(1, 2)
        self.assertEqual(next(row for row in rows if row['ds']=='20261122')['gmv'], 10)

    def test_explicit_rebate_zero_negative_and_missing(self):
        records = [
            {'ds':'20261122', 'cid':cid, 'name':'AliExpress_rmkt',
             'source_sheet':'最新', 'spend':100, 'gmv':200, 'rebate_spend':rebate}
            for cid,rebate in [('a',80), ('b',0), ('c',-5), ('d',None)]
        ]
        cached = 'date_local,campaign_id,campaign_name,country,spend_usd\n'
        cached += ''.join(f'2026-11-22,{cid},AliExpress_rmkt,GB,120\n' for cid in 'abcd')
        with patch.object(Path, 'open', return_value=io.StringIO(cached)):
            result = dashboard._apply_moloco_local_spend(records, 'test.csv')
        self.assertEqual([row['rebate_spend'] for row in result], [80,0,-5,100])
        self.assertEqual(sum(row['spend'] for row in result), 480)
        self.assertEqual(result[0]['rebate_roi'], 2.5)
        self.assertIsNone(result[1]['rebate_roi'])


if __name__ == '__main__':
    unittest.main()
