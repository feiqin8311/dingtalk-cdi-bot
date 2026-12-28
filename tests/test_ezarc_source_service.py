from pathlib import Path
from unittest.mock import MagicMock, patch

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook

from Invoice_Data import CustomsDeclaration
from app.core.workbook_staging import WorkbookStagingCancelled, WorkbookStagingTimeout

from app.services.ezarc_source_service import (
    ALLOCATION_FIELDS, HANGZHOU_SOURCE, SHEET_NAME, SourceAllocation,
    ezarc_maintenance_path, plan_ezarc_sources, split_ezarc_rows, write_ezarc_deductions,
)


NANJING = '32019 南京其他'
JIAXING = '33049 嘉兴'


def make_table(tmp_path, existing=False):
    path = tmp_path / 'maintenance.xlsx'
    book = Workbook()
    sheet = book.active
    sheet.title = SHEET_NAME
    sheet.append(['SKU', '供应商名称', '货源地', '结余需报关数量', '26EA1' if existing else 'old'])
    sheet.append([100, '南京供应商', NANJING, 550, 300 if existing else None])
    sheet.append(['200N', '南京供应商', NANJING, 1840, 1840 if existing else None])
    sheet.append(['300N', '嘉兴供应商', JIAXING, 0, None])
    book.save(path)
    book.close()
    return path


def test_plan_allocates_by_sku_and_only_deducts_hangzhou(tmp_path):
    path = make_table(tmp_path)
    allocations, update = plan_ezarc_sources(path, '26EA1', {'100': 300, '200N': 2000, '300N': 40, 'missing': 90})
    assert allocations == {
        '100': SourceAllocation(300, 0, NANJING, '南京供应商'),
        '200N': SourceAllocation(1840, 160, NANJING, '南京供应商'),
        '300N': SourceAllocation(0, 40, JIAXING, '嘉兴供应商'),
    }
    assert update.insert_column == 6
    assert update.deductions == ((2, 550, 300), (3, 1840, 1840))


def test_existing_ticket_replays_saved_numbers_instead_of_current_balances(tmp_path):
    path = make_table(tmp_path, existing=True)
    allocations, update = plan_ezarc_sources(path, '26EA1', {'100': 300, '200N': 2000, '300N': 40})
    assert allocations['200N'].hangzhou == 1840
    assert allocations['300N'].external == 40
    assert not update.deductions
    with patch('app.services.ezarc_source_service.start_isolated_office_application') as start:
        write_ezarc_deductions(update)
        start.assert_not_called()
    with pytest.raises(ValueError, match='超过本次发货'):
        plan_ezarc_sources(path, '26EA1', {'100': 299, '200N': 2000, '300N': 40})


def test_nothing_to_deduct_does_not_create_a_column(tmp_path):
    path = make_table(tmp_path)
    before = path.read_bytes()
    allocations, update = plan_ezarc_sources(path, '26EA1', {'300N': 40, 'missing': 90})
    write_ezarc_deductions(update)
    assert allocations['300N'].external == 40
    assert path.read_bytes() == before


def test_split_keeps_physical_and_financial_totals():
    row = {'SKU': '200N', '发货数量': 300, '境内货源地': HANGZHOU_SOURCE,
           '境内货源地显示': '杭州其他', '供应商名称': '原供应商', '箱数': 2,
           **dict.fromkeys(ALLOCATION_FIELDS, 300)}
    result = split_ezarc_rows(pd.DataFrame([row]), {'200N': SourceAllocation(250, 50, NANJING, '南京供应商')})
    assert list(result['发货数量']) == [250, 50]
    assert list(result['境内货源地']) == [HANGZHOU_SOURCE, NANJING]
    assert list(result['供应商名称']) == ['原供应商', '南京供应商']
    assert list(result['报关箱数']) == [2, 0]
    assert (result[list(ALLOCATION_FIELDS)].sum() == 300).all()
    assert result['箱数'].sum() == 2


def test_changed_workbook_is_not_saved(tmp_path):
    path = make_table(tmp_path)
    _, update = plan_ezarc_sources(path, '26EA1', {'100': 300})
    path.touch()
    path.write_bytes(path.read_bytes() + b'changed')
    with patch('app.services.ezarc_source_service.start_isolated_office_application') as start:
        with pytest.raises(RuntimeError, match='已被修改'):
            write_ezarc_deductions(update)
    start.assert_not_called()


def test_office_owner_file_prevents_opening_workbook_for_write(tmp_path):
    path = make_table(tmp_path)
    _, update = plan_ezarc_sources(path, '26EA1', {'100': 300})
    before = path.read_bytes()
    owner = path.with_name(f'~${path.name}')
    owner.write_bytes(b'Office owner data')
    with patch('app.services.ezarc_source_service.start_isolated_office_application') as start:
        with pytest.raises(RuntimeError, match='Office 占用标记'):
            write_ezarc_deductions(update)
    start.assert_not_called()
    assert path.read_bytes() == before
    assert owner.read_bytes() == b'Office owner data'
    assert set(tmp_path.iterdir()) == {path, owner}


def test_change_during_local_calculation_preserves_newer_shared_file(tmp_path):
    path = make_table(tmp_path)
    _, update = plan_ezarc_sources(path, '26EA1', {'100': 300})
    newer = path.read_bytes() + b'newer workbook'

    def calculate(local_path, _update):
        assert local_path.parent != path.parent
        assert local_path.read_bytes() == path.read_bytes()
        path.write_bytes(newer)

    with patch('app.services.ezarc_source_service._calculate_local_deductions', side_effect=calculate), \
            patch('app.services.ezarc_source_service._verify_saved_deductions'):
        with pytest.raises(RuntimeError, match='已被修改'):
            write_ezarc_deductions(update)
    assert path.read_bytes() == newer
    assert set(tmp_path.iterdir()) == {path}


def test_failed_atomic_replace_preserves_the_original(tmp_path):
    path = make_table(tmp_path)
    _, update = plan_ezarc_sources(path, '26EA1', {'100': 300})
    before = path.read_bytes()
    with patch('app.services.ezarc_source_service._calculate_local_deductions'), \
            patch('app.services.ezarc_source_service._verify_saved_deductions'), \
            patch('app.services.ezarc_source_service.os.replace', side_effect=PermissionError):
        with pytest.raises(RuntimeError, match='原表未更新'):
            write_ezarc_deductions(update)
    assert path.read_bytes() == before
    assert set(tmp_path.iterdir()) == {path}


def test_invalid_balance_formula_prevents_save(tmp_path):
    path = make_table(tmp_path)
    _, update = plan_ezarc_sources(path, '26EA1', {'100': 300})
    office = MagicMock()
    book = office.Workbooks.Open.return_value
    book.ReadOnly = False
    balance = book.Worksheets.return_value.Cells.return_value
    balance.HasFormula = True
    balance.Value2 = 550
    with patch('app.services.ezarc_source_service.start_isolated_office_application', return_value=office):
        with pytest.raises(ValueError, match='未正确包含本票扣减'):
            write_ezarc_deductions(update)
    book.Save.assert_not_called()
    book.Close.assert_called_once_with(False)


def test_pdf_error_does_not_deduct(tmp_path):
    from app.flows import invoice_flow

    path = make_table(tmp_path)
    _, update = plan_ezarc_sources(path, '26EA1', {'100': 300})
    generator = MagicMock(shipping_details={'invoice_number': '26EA1'})

    def process_invoice(*args):
        generator.ezarc_maintenance_update = update

    generator.process_invoice.side_effect = process_invoice
    with patch.multiple(
            invoice_flow,
            render_detailed_list=MagicMock(), render_packing_list=MagicMock(), render_bill=MagicMock(),
            render_contract=MagicMock(), render_customs_declaration=MagicMock(), render_elements_sheet=MagicMock(),
            ensure_default_sheet_removed=MagicMock(), finalize_workbook_page_setup=MagicMock(),
            export_workbook_to_pdf=MagicMock(), export_worksheet_to_pdf=MagicMock(side_effect=RuntimeError('PDF failed')),
    ), patch.object(invoice_flow, 'write_ezarc_deductions') as write:
        with pytest.raises(RuntimeError, match='PDF failed'):
            invoice_flow.InvoiceFlow(generator).generate_all_documents(
                'invoice', 'product', 'names', 'sites', 'elements', str(tmp_path), 'pictures', False, False,
            )
    write.assert_not_called()


def test_register_all_documents_writes_split_quantity_to_both_ezarc_sheets(tmp_path):
    register_path = tmp_path / '1.易达报关明细.xlsx'
    internal_sheet, external_sheet = '2026（内部开票）', '2026（外部开票）'
    book = Workbook()
    book.active.title = internal_sheet
    book.create_sheet(external_sheet)
    for sheet in book:
        sheet.append(['报关渠道', '合同号'])
        sheet.append(['亚马逊', 'OLD'])
    book.save(register_path)
    book.close()

    shared = {'报关中文品名': '锯片', '是否含金刚石': False, 'HS CODE': '8202911000',
              '英文品名': 'Saw Blade', '单位': '件', '采购员': '', '申报单价': 2}
    g = CustomsDeclaration()
    g.lcl_flag = False
    g.company_info_index = 0
    g.shipping_details.update(brand='EZARC', invoice_number='26EA1', currency='USD')
    g.ezarc_source_rows = pd.DataFrame([
        dict(shared, SKU='200N', 发货数量=250, 境内货源地=HANGZHOU_SOURCE, 境内货源地显示='杭州其他',
             外部开票=False, 申报总价=500, 供应商名称='内部供应商'),
        dict(shared, SKU='200N', 发货数量=50, 境内货源地=NANJING, 境内货源地显示='南京其他',
             外部开票=True, 申报总价=100, 供应商名称='南京供应商'),
        dict(shared, SKU='unmatched', 发货数量=25, 境内货源地=HANGZHOU_SOURCE, 境内货源地显示='杭州其他',
             外部开票=False, 申报总价=50, 供应商名称='其他供应商'),
        dict(shared, SKU='with-diamond', 是否含金刚石=True, 发货数量=15, 境内货源地=HANGZHOU_SOURCE,
             境内货源地显示='杭州其他', 外部开票=False, 申报总价=45, 供应商名称='内部供应商'),
    ])
    g.result_df = pd.DataFrame([
        dict(shared, 是否含金刚石=True, 发货数量=15, 申报单价=3, 总价=45,
             境内货源地=HANGZHOU_SOURCE, 境内货源地显示='杭州其他'),
        dict(shared, 发货数量=50, 总价=100, 境内货源地=NANJING, 境内货源地显示='南京其他'),
        dict(shared, 发货数量=275, 总价=550, 境内货源地=HANGZHOU_SOURCE, 境内货源地显示='杭州其他'),
    ])
    with patch('Invoice_Data.append_call_record'), patch.object(Workbook, 'save', autospec=True, side_effect=Workbook.save) as save:
        g.flow.register_all_documents('shipment.xlsx', 'unused', 'products.xlsx', 'unused', str(register_path),
                                      'unused', 'unused', 'unused', register_shipping=False, register_customs=True)
    save.assert_called_once()
    assert set(tmp_path.iterdir()) == {register_path}

    book = load_workbook(register_path, read_only=True)
    try:
        internal = list(book[internal_sheet].values)
        external = list(book[external_sheet].values)
        assert internal[2][1] == external[2][1] == '26EA1'
        assert [(row[8], row[9]) for row in internal[2:]] == [('200N', 250), ('unmatched', 25), ('with-diamond', 15)]
        assert [row[10:18] for row in internal[2:]] == [
            ('锯片', 'Saw Blade', '8202911000', 15, '件', 3, 45, 'USD'),
            ('锯片', 'Saw Blade', '8202911000', 275, '件', 2, 550, 'USD'),
            (None,) * 8,
        ]
        assert [(row[7], row[9], row[11], row[12], row[14]) for row in external[2:]] == [
            ('200N', 50, 2, 100, '南京供应商'),
        ]
    finally:
        book.close()


@pytest.mark.parametrize('mode', ['non_lcl', 'lcl', 'us_lcl'])
def test_all_internal_register_keeps_detail_and_declaration_columns_separate(mode):
    generator = CustomsDeclaration()
    generator.company_info_index = 0
    generator.shipping_details.update(generator.company_info[0])
    generator.shipping_details.update(brand='EZARC', invoice_number='26EA1', currency='USD', freight=0)
    packing = pd.DataFrame([
        {'发货单号': order, 'SKU': sku, '品名': '锯片', '发货数量': qty, '单箱数量': qty,
         '箱数': 1, '箱子毛重（kg）': 15., '总重量（kg）-箱子': 15., 'CBM（m³）-箱子': .048,
         '总体积（m³）-箱子': .048, '箱子长度（cm）': 40., '箱子宽度（cm）': 30., '箱子高度（cm）': 40.}
        for order, sku, qty in [('A', 'X', 10), ('B', 'X', 10), ('C', 'Y', 20)]
    ])
    details = pd.DataFrame({'SKU': ['X', 'Y'], '店铺': 'EZARC'})
    products = pd.DataFrame({
        '*SKU': details['SKU'], '报关中文品名': '锯片', '单品毛重(g)': 1, '材质': '钢',
        '外箱规格长(cm)': 40, '外箱规格宽(cm)': 30, '外箱规格高(cm)': 40, '单箱数量(pcs)': 20,
        '货源地': HANGZHOU_SOURCE, '供应商名称': '内部供应商', '报关用采购成本(CNY)': 10,
    })
    names = pd.DataFrame([{'报关品名': '锯片', '英文品名': 'Saw Blade', 'HS CODE': '8202911000', '单位': '套'}])
    prices = pd.DataFrame({'*SKU': details['SKU'], '申报单价': [5.20, 5.32]})
    args = ('invoice.xlsx', 'products.xlsx', 'names.xlsx', 'sites.xlsx')
    with patch.object(generator, 'get_basic_information', return_value=(packing, details, products)), \
            patch.object(generator, '_get_product_name_df', return_value=names), \
            patch.object(generator, 'process_declared_unit_price', return_value=prices), \
            patch.object(generator, 'calculate_shipping_costs'), \
            patch('Invoice_Data.plan_ezarc_sources', return_value=({}, None)):
        if mode == 'non_lcl':
            generator.process_invoice(*args)
        else:
            generator.lcl_situation(*args, lcl_us=mode == 'us_lcl')

    register_source = packing.assign(店铺='EZARC', 物流商单号='26EA1')
    with patch.object(generator, 'register_combined_invoice', return_value=register_source), \
            patch.object(generator, '_read_excel_cached', return_value=products):
        [(internal, path, sheet, _, _)] = generator.build_invoicing_register_entries(*args[:2], '', 'ezarc.xlsx', '', '', '')
    assert (path, sheet) == ('ezarc.xlsx', '2026（内部开票）')
    assert list(internal[['SKU', '发货数量']].itertuples(index=False, name=None)) == [('X', 10), ('X', 10), ('Y', 20)]
    assert internal['数量'].dropna().tolist() == [40]
    assert internal['申报单价'].dropna().tolist() == [5.26]
    assert internal['总价'].dropna().tolist() == [210.4]


@pytest.mark.parametrize(('prices', 'expected_unit_price', 'expected_total'), [
    ([0.8348, 0.8351], 1.01, 3.03),  # Exact average 1.005; rounding SKU subtotals gives 1.00.
    ([0.829, 0.8351], 1.00, 3.00),   # Rounding freight-inclusive SKU unit prices first gives 1.01.
])
def test_us_lcl_rounds_declaration_unit_price_only_after_grouping(prices, expected_unit_price, expected_total):
    generator = CustomsDeclaration()
    generator.company_info_index = 0
    generator.shipping_details.update(generator.company_info[0])
    packing = pd.DataFrame({'SKU': ['A', 'B'], '品名': '锯片', '单箱数量': [1, 2], '箱数': 1})
    details = pd.DataFrame({'SKU': packing['SKU'], '店铺': 'test'})
    products = pd.DataFrame({
        '*SKU': packing['SKU'], '报关中文品名': '锯片', '单品毛重(g)': 100, '材质': '钢',
    })
    names = pd.DataFrame([{'报关品名': '锯片', '英文品名': 'Saw Blade', 'HS CODE': '8202911000', '单位': '套'}])
    declared_prices = pd.DataFrame({'*SKU': packing['SKU'], '申报单价': prices})

    with patch.object(generator, 'get_basic_information', return_value=(packing, details, products)), \
            patch.object(generator, '_get_product_name_df', return_value=names), \
            patch.object(generator, 'process_declared_unit_price', return_value=declared_prices):
        generator.lcl_situation('invoice.xlsx', 'products.xlsx', 'names.xlsx', 'sites.xlsx', lcl_us=True)

    assert generator.result_df[['发货数量', '申报单价', '总价']].values.tolist() == [
        [3, expected_unit_price, expected_total],
    ]
    assert generator.shipping_details['TOTAL_PRICE'] == expected_total


def test_us_lcl_sums_sku_quantities_before_splitting_shared_cartons(tmp_path):
    path = make_table(tmp_path)
    original = path.read_bytes()
    generator = CustomsDeclaration(maintenance_path=path)
    generator.company_info_index = 0
    generator.shipping_details.update(generator.company_info[0])
    generator.shipping_details.update(brand='EZARC', invoice_number='26EA1', freight=0)
    packing = pd.DataFrame([
        {'发货单号': order, 'SKU': sku, '发货数量': qty, '箱数': 1, '品名': '锯片',
         '箱子毛重（kg）': 15., '总重量（kg）-箱子': 15., 'CBM（m³）-箱子': .048,
         '总体积（m³）-箱子': .048, '箱子长度（cm）': 40., '箱子宽度（cm）': 30.,
         '箱子高度（cm）': 40., '单箱数量': qty}
        for order, sku, qty in [
            ('A', '200N', 1000), ('A', '100.0', 300), ('A', 'missing', 90),
            ('B', '200N', 1000), ('C', '300N', 40),
        ]
    ])
    details = pd.DataFrame({'SKU': packing['SKU'].unique(), '店铺': 'EZARC'})
    details.loc[len(details)] = ['200N', 'OTHER']  # Multiple shop labels must not duplicate a declaration line.
    products = pd.DataFrame({
        '*SKU': ['100', '200N', '300N', 'missing'], '报关中文品名': '锯片', '单品毛重(g)': [10.05, 10, 10, 10],
        '外箱规格长(cm)': 40, '外箱规格宽(cm)': 30, '外箱规格高(cm)': 40,
        '单箱数量(pcs)': 300, '材质': ['金刚石', '钢', '钢', '钢'], '供应商名称': '原供应商',
    })
    names = pd.DataFrame([{'报关品名': '锯片', '英文品名': 'Saw Blade', 'HS CODE': '8202911000', '单位': '套'}])
    prices = pd.DataFrame({'*SKU': products['*SKU'], '申报单价': 2})
    packing.loc[packing['SKU'] == '100.0', '发货数量'] = 123  # A single row must also be recalculated.
    with patch.object(generator, 'get_basic_information',
                      side_effect=lambda *_: (packing.copy(), details.copy(), products.copy())), \
            patch.object(generator, '_get_product_name_df', return_value=names), \
            patch.object(generator, 'process_declared_unit_price', return_value=prices), \
            patch.object(generator, 'calculate_shipping_costs'):
        generator.lcl_situation('invoice.xlsx', 'products.xlsx', 'names.xlsx', 'sites.xlsx', lcl_us=True)
        result = generator.result_df.set_index(['境内货源地', '是否含金刚石'])
        assert result['发货数量'].to_dict() == {
            (HANGZHOU_SOURCE, False): 1930, (HANGZHOU_SOURCE, True): 300,
            (NANJING, False): 160, (JIAXING, False): 40,
        }
        assert result['箱数'].isna().all()
        generator.apply_us_lcl_packing_totals(3, 0.15)
        assert generator.shipping_details['TOTAL_PACKED_IN'] == 3
        assert generator.shipping_details['TOTAL_MEAS'] == 0.15
        assert generator.shipping_details['TOTAL_QUANTITY'] == 2430
        assert generator.shipping_details['TOTAL_PRICE'] == 4908.60
        assert generator.shipping_details['freight'] == 41.34
        assert result['共重净重KGS'].to_dict() == {
            (HANGZHOU_SOURCE, False): 19.3, (HANGZHOU_SOURCE, True): 3.02,
            (NANJING, False): 1.6, (JIAXING, False): 0.4,
        }
        assert generator.shipping_details['TOTAL_N.W'] == 24.32
        assert generator.shipping_details['TOTAL_G.W'] == 25.87
        assert generator.ezarc_maintenance_update.deductions == ((2, 550, 300), (3, 1840, 1840))
        assert path.read_bytes() == original  # Data preparation never writes the shared workbook.
        entries = generator.build_invoicing_register_entries('invoice.xlsx', 'products.xlsx', '', 'ezarc.xlsx', '', '', '')
        assert entries[0][0].set_index('SKU')['发货数量'].to_dict() == {'100': 300, '200N': 1840, 'missing': 90}
        internal = entries[0][0]
        assert sorted(internal['数量'].dropna()) == [300, 1930]
        assert sorted(internal['总价'].dropna()) == [606, 3898.6]
        assert entries[1][0].set_index('SKU')['数量'].to_dict() == {'200N': 160, '300N': 40}

        # The default path neither reads maintenance nor retains any preceding US state.
        with patch('Invoice_Data.plan_ezarc_sources') as plan:
            packing.loc[packing['SKU'] == '100.0', ['SKU', '发货数量']] = ['100', 300]
            details.loc[details['SKU'] == '100.0', 'SKU'] = '100'
            details = details.loc[details['店铺'] == 'EZARC']
            generator.lcl_situation('invoice.xlsx', 'products.xlsx', 'names.xlsx', 'sites.xlsx')
        plan.assert_not_called()
        assert generator.ezarc_maintenance_update is None
        assert generator.ezarc_source_rows is None
        assert generator.packing_list_df is None
        assert set(generator.result_df['境内货源地']) == {HANGZHOU_SOURCE}
        assert generator.result_df.set_index('是否含金刚石')['发货数量'].to_dict() == {False: 2130, True: 300}
        assert generator.shipping_details['TOTAL_PACKED_IN'] == 3


def test_ezarc_split_uses_rounded_unit_price_in_the_detailed_list():
    generator = CustomsDeclaration()
    generator.company_info_index = 0
    generator.shipping_details.update(generator.company_info[0])
    generator.shipping_details.update(
        brand='EZARC', invoice_number='26EA307', country_zh='美国', country='USA',
        transportation_method='海卡', logistics_provider='龙舟', Logistics_center='ONT6',
        recipient='Amazon', today='Nov.25,2026', mark='FBA',
    )
    items = [
        ('80923003', '切割片', 15, 4.81, .01, 1),
        ('80923007', '切割片', 32, 6.25, .02, 1),
        ('80926011', '切割片', 84, 9.61, .13, 7),
        ('801621', '锯片', 10, 12.05, .01, 2),
    ]
    packing = pd.DataFrame([
        {'SKU': sku, '品名': name, '发货数量': qty, '箱数': boxes, '箱子毛重（kg）': 15,
         '总重量（kg）-箱子': 15 * boxes, '总体积（m³）-箱子': volume,
         '箱子长度（cm）': 33, '箱子宽度（cm）': 32}
        for sku, name, qty, _, volume, boxes in items
    ])
    details = pd.DataFrame({'SKU': packing['SKU'], '店铺': 'EZARC'})
    products = pd.DataFrame({
        '*SKU': packing['SKU'], '报关中文品名': packing['品名'], '货源地': HANGZHOU_SOURCE,
        '供应商名称': '内部供应商', '报关用采购成本(CNY)': 10, '材质': '氧化铝',
    })
    names = pd.DataFrame({'报关品名': ['切割片', '锯片'], '英文品名': ['Cut Off Wheel', 'Saw Blade'],
                          'HS CODE': ['6804221000', '8202911000'], '单位': '套'})
    prices = pd.DataFrame({'*SKU': packing['SKU'], '申报单价': [item[3] for item in items]})
    allocations = {'801621': SourceAllocation(1, 9, JIAXING, '外部供应商')}
    with patch.object(generator, 'get_basic_information', return_value=(packing, details, products)), \
            patch.object(generator, '_get_product_name_df', return_value=names), \
            patch.object(generator, 'process_declared_unit_price', return_value=prices), \
            patch('Invoice_Data.shared_calculate_shipping_costs', return_value=(29.52, 'volume')), \
            patch('Invoice_Data.plan_ezarc_sources', return_value=(allocations, None)):
        generator.process_invoice('invoice.xlsx', 'products.xlsx', 'names.xlsx', 'sites.xlsx')

    assert generator.ezarc_source_rows is not None
    group = generator.result_df.set_index(['报关中文品名', '境内货源地'])
    columns = ['发货数量', '申报单价', '总价']
    assert group.loc[('切割片', HANGZHOU_SOURCE), columns].tolist() == [131, 8.45, 1106.95]
    assert group.loc[('锯片', JIAXING), columns].tolist() == [9, 12.22, 109.98]
    assert generator.shipping_details['TOTAL_PRICE'] == 1229.15

    book = Workbook()
    try:
        with patch.object(generator, 'add_images'):
            generator.add_detailed_list_sheet('unused.xlsx', 'pictures', wb=book)
        sheet = book['明细单']
        assert [sheet[cell].value for cell in ('A15', 'E15', 'I15', 'J15')] == ['80926011', 131, 8.45, 1106.95]
    finally:
        book.close()


def test_ezarc_packing_list_splits_by_source_without_double_counting_cartons():
    generator = CustomsDeclaration()
    generator.company_info_index = 0
    generator.shipping_details.update(generator.company_info[0])
    generator.shipping_details.update(
        brand='EZARC', invoice_number='26EA1', recipient='Amazon', today='Nov.25,2026', mark='FBA',
    )
    packing = pd.DataFrame([
        {'SKU': sku, '品名': '往复锯条', '发货数量': qty, '箱数': 1, '箱子毛重（kg）': weight,
         '总重量（kg）-箱子': weight, '总体积（m³）-箱子': volume,
         '箱子长度（cm）': 40, '箱子宽度（cm）': 25}
        for sku, qty, weight, volume in [('MIXED', 200, 10.001, .05), ('EXTERNAL', 30, 5, .02)]
    ])
    details = pd.DataFrame({'SKU': packing['SKU'], '店铺': 'EZARC'})
    products = pd.DataFrame({
        '*SKU': packing['SKU'], '报关中文品名': '往复锯条', '货源地': HANGZHOU_SOURCE,
        '供应商名称': '原供应商', '报关用采购成本(CNY)': 10, '材质': '钢',
    })
    names = pd.DataFrame([{'报关品名': '往复锯条', '英文品名': 'Reciprocating Saw Blade',
                           'HS CODE': '8202911000', '单位': '套'}])
    prices = pd.DataFrame({'*SKU': packing['SKU'], '申报单价': 2})
    allocations = {
        'MIXED': SourceAllocation(161, 39, NANJING, '南京供应商'),
        'EXTERNAL': SourceAllocation(0, 30, JIAXING, '嘉兴供应商'),
    }
    with patch.object(generator, 'get_basic_information', return_value=(packing, details, products)), \
            patch.object(generator, '_get_product_name_df', return_value=names), \
            patch.object(generator, 'process_declared_unit_price', return_value=prices), \
            patch.object(generator, 'calculate_shipping_costs'), \
            patch('Invoice_Data.plan_ezarc_sources', return_value=(allocations, None)):
        generator.shipping_details['freight'] = 0
        generator.process_invoice('invoice.xlsx', 'products.xlsx', 'names.xlsx', 'sites.xlsx')

    book = Workbook()
    try:
        with patch.object(generator, 'add_images'):
            generator.add_packing_list_sheet('unused.xlsx', 'pictures', wb=book)
        rows = list(book['装箱单'].values)
        items = [(row[1], row[3], row[5], row[7], row[8]) for row in rows if row[2] == 'Reciprocating Saw Blade']
        assert items == [('MIXED', 39, 0, 1.95, 1.76), ('MIXED', 161, 1, 8.05, 7.25), ('EXTERNAL', 30, 1, 5, 4)]
        footer = {row[2]: row[3] for row in rows
                  if row[2] in {'TOTAL QUANTITY:', 'TOTAL PACKED IN:', 'TOTAL G.W.:', 'TOTAL N.W.:'}}
        assert footer == {'TOTAL QUANTITY:': 230, 'TOTAL PACKED IN:': 2, 'TOTAL G.W.:': 15, 'TOTAL N.W.:': 13.01}
        assert footer['TOTAL N.W.:'] == round(sum(item[4] for item in items), 2)
    finally:
        book.close()


def test_external_register_expands_skus_and_matches_the_declaration_totals():
    g = CustomsDeclaration()
    g.company_info_index = 0
    g.lcl_flag = False
    g.shipping_details.update(g.company_info[0])
    g.shipping_details.update(brand='EZARC', invoice_number='26EA304', currency='USD', country_zh='日本',
                              TOTAL_PACKED_IN=6, freight=0, **{'TOTAL_G.W': 12, 'TOTAL_N.W': 6})
    common = {
        '报关中文品名': '锯片', '箱数': 1, '总PCS': 1, '总重量（kg）-箱子': 2, '箱子总毛重（kg）': 2,
        '总体积（m³）-箱子': .02, '箱子长度（cm）': 40, '箱子宽度（cm）': 20, '报关箱数': 1,
    }
    specifications = [
        ('801401', 80, 834.224, JIAXING, '嘉兴', False, '供应商甲', '采购甲'),
        ('801612', 54, 225.844, JIAXING, '嘉兴', False, '供应商甲', '采购甲'),
        ('801905N', 40, 647.242, JIAXING, '嘉兴', False, '供应商乙', None),
        ('802062', 100, 740.22, NANJING, '南京其他', False, '供应商丙', '采购乙'),
        ('D1', 5, 33.33, JIAXING, '嘉兴', True, '供应商甲', '采购甲'),
        ('HZ', 20, 100, HANGZHOU_SOURCE, '杭州其他', False, '内部供应商', ''),
    ]
    g.ezarc_source_rows = pd.DataFrame([
        dict(common, SKU=sku, 发货数量=quantity, 申报总价=amount, 境内货源地=source, 境内货源地显示=display,
             是否含金刚石=diamond, 外部开票=source != HANGZHOU_SOURCE, 供应商名称=supplier, 采购员=buyer)
        for sku, quantity, amount, source, display, diamond, supplier, buyer in specifications
    ])
    products = pd.DataFrame({'*SKU': g.ezarc_source_rows['SKU'], '英文品名': 'Saw Blade',
                             'HS CODE': '8202911000', '单位': '套'})
    g.result_df = g._summarize_non_lcl(g.ezarc_source_rows, products)
    book = Workbook()
    with patch.object(g, 'add_images'):
        g.add_customs_declaration_sheet('unused.xlsx', 'pictures', wb=book)
    declaration = book['报关单']
    external_lines = [
        (row[1], row[4], row[5], row[6], row[7])
        for row in declaration.iter_rows(min_row=18, max_row=17 + len(g.result_df), values_only=True)
        if row[13] != HANGZHOU_SOURCE
    ]
    book.close()

    entries = {sheet: frame for frame, _, sheet, _, _ in g._build_ezarc_register_entries('unused.xlsx')}
    external = entries['2026（外部开票）']
    grouped = external.groupby(['HS编码', '单位', '单价'], as_index=False)[['数量', '总价']].sum()
    columns = ['HS编码', '数量', '单位', '单价', '总价']
    assert sorted(grouped[columns].round({'总价': 2}).itertuples(index=False, name=None)) == sorted(external_lines)
    columns = ['数量', '单价', '总价', '供应商名称', '采购员']
    assert external.set_index('SKU')[columns].to_dict('index') == {
        '801401': dict(zip(columns, (80, 9.81, 784.80, '供应商甲', '采购甲'))),
        '801612': dict(zip(columns, (54, 9.81, 529.74, '供应商甲', '采购甲'))),
        '801905N': dict(zip(columns, (40, 9.81, 392.40, '供应商乙', ''))),
        '802062': dict(zip(columns, (100, 7.40, 740.00, '供应商丙', '采购乙'))),
        'D1': dict(zip(columns, (5, 6.67, 33.35, '供应商甲', '采购甲'))),
    }
    assert list(entries['2026（内部开票）']['SKU']) == ['HZ']


@pytest.mark.parametrize('second_sheet, old_contract, error', [
    (False, '', '缺少工作表'),
    (True, '26EA1 & 26EA2', '发票号已登记'),
])
def test_invalid_second_register_sheet_does_not_save_first(tmp_path, second_sheet, old_contract, error):
    path = tmp_path / 'registration.xlsx'
    book = Workbook()
    book.active.title = 'internal'
    book.active.append(['报关渠道', '合同号'])
    if second_sheet:
        external = book.create_sheet('external')
        external.append(['报关渠道', '合同号'])
        external.append(['亚马逊', old_contract])
    book.save(path)
    book.close()
    before = path.read_bytes()

    generator = CustomsDeclaration()
    generator.shipping_details['invoice_number'] = '26EA1'
    rows = pd.DataFrame([['亚马逊', '26EA1']])
    entries = [(rows, str(path), name, 'EZARC', 1) for name in ('internal', 'external')]
    with patch.object(Workbook, 'save', autospec=True, side_effect=Workbook.save) as save:
        with pytest.raises(ValueError, match=error):
            generator._write_ezarc_register_batch(entries)
    save.assert_not_called()
    assert path.read_bytes() == before
    assert set(tmp_path.iterdir()) == {path}


def test_registration_refuses_to_overwrite_concurrent_changes(tmp_path):
    path = tmp_path / 'registration.xlsx'
    book = Workbook()
    book.active.append(['报关渠道', '合同号'])
    book.save(path)
    book.close()
    original = path.read_bytes()
    generator = CustomsDeclaration()
    generator.shipping_details['invoice_number'] = '26EA1'
    entry = (pd.DataFrame([['亚马逊', '26EA1']]), str(path), 'Sheet', 'EZARC', 1)
    original_save = Workbook.save

    def save_and_update_target(book, result):
        original_save(book, result)
        other = load_workbook(path)
        try:
            other.active['A1'] = 'Concurrent update'
            original_save(other, path)
        finally:
            other.close()

    with patch.object(Workbook, 'save', autospec=True, side_effect=save_and_update_target):
        with pytest.raises(RuntimeError, match='登记期间已被修改'):
            generator._write_ezarc_register_batch([entry])
    assert path.read_bytes() != original
    assert set(tmp_path.iterdir()) == {path}
    book = load_workbook(path, read_only=True)
    try:
        assert book.active['A1'].value == 'Concurrent update'
        assert book.active['B2'].value is None
    finally:
        book.close()


@pytest.mark.parametrize('stop_at_handoff', [False, True])
def test_customs_staging_abort_preserves_original_and_reports_completed_shipping(tmp_path, stop_at_handoff):
    path = tmp_path / 'registration.xlsx'
    book = Workbook()
    book.active.append(['报关渠道', '合同号'])
    book.save(path)
    book.close()
    original = path.read_bytes()
    generator = CustomsDeclaration()
    generator.shipping_details.update(brand='EZARC', invoice_number='26EA1')
    generator.ezarc_source_rows = pd.DataFrame()
    entry = (pd.DataFrame([['亚马逊', '26EA1']]), str(path), 'Sheet', 'EZARC', 1)
    stages = []
    staging_states = []

    def stage_workbook(*args, **kwargs):
        if stop_at_handoff:
            return tmp_path / '.ezarc-register-unpublished.tmp'
        raise WorkbookStagingTimeout('开票刷盘超时，原表未更新')

    with patch.object(generator, 'build_invoicing_register_entries', return_value=[entry]), \
            patch.object(generator, 'register_shipping_invoice_number') as shipping, \
            patch('Invoice_Data.stage_customs_workbook', side_effect=stage_workbook), \
            patch('Invoice_Data.workbook_write_lock') as lock, patch('Invoice_Data.os.replace') as replace, \
            patch('Invoice_Data.log_message') as log, patch('Invoice_Data.append_call_record') as metrics:
        error = WorkbookStagingCancelled if stop_at_handoff else WorkbookStagingTimeout
        with pytest.raises(error, match='原表未更新.*出运明细已登记'):
            generator.register_all_documents(
                'invoice', 'shipping', 'product', 'a', str(path), 'c', 'd', 'e', progress=stages.append,
                staging_state=staging_states.append, staging_cancelled=lambda: stop_at_handoff and staging_states[-1] is False,
            )
    assert staging_states == [True, False]
    shipping.assert_called_once()
    lock.assert_not_called()
    replace.assert_not_called()
    metrics.assert_not_called()
    assert path.read_bytes() == original
    assert stages == ['报关开票：检查登记表', '报关开票：读取登记表', '报关开票：本地查重并生成工作簿',
                      '报关开票：校验新增行', '报关开票：写入并刷盘临时文件']
    assert any('写入并刷盘临时文件耗时' in call.args[0] for call in log.call_args_list)


def test_test_mode_points_to_only_the_test_subdirectory():
    assert ezarc_maintenance_path(True) == ezarc_maintenance_path().parent / '测试' / ezarc_maintenance_path().name
    assert isinstance(ezarc_maintenance_path(), Path)
