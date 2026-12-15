from unittest.mock import Mock

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook

from app.services.warehouse_packing_service import generate_warehouse_packing_excel, read_warehouse_packing_totals
from app.flows import invoice_flow


def write_invoice(path, items):
    details = []
    packing = []
    for shipment, warehouse, sku, quantity, per_box, weight in items:
        details.append({
            '发货单号': shipment, '发货仓库（单据）': warehouse,
            'SKU': sku, '品名': 'Test product', '发货量': quantity,
            '包装规格': '10x5x2', '单品毛重': 500,
        })
        packing.append({
            '发货单号': shipment, 'SKU': sku, '单箱数量': per_box,
            '箱子毛重（kg）': weight, '总重量（kg）-箱子': weight * quantity / per_box,
            '箱子长度（cm）': 25, '箱子宽度（cm）': 25, '箱子高度（cm）': 20,
            'CBM（m³）-箱子': 0.0125,
        })
    with pd.ExcelWriter(path, engine='openpyxl') as writer:
        pd.DataFrame(details).to_excel(writer, sheet_name='发货单详情', index=False)
        pd.DataFrame(packing).to_excel(writer, sheet_name='装箱信息', index=False)


def test_packs_by_warehouse_and_writes_merged_group_fields(tmp_path):
    invoice = tmp_path / 'invoice.xlsx'
    output = tmp_path / 'packing.xlsx'
    write_invoice(invoice, [
        ('SP1', 'Warehouse A', 'SKU-A', 40, 10, 9.25),
        (None, None, 'SKU-B', 40, 10, 9.1875),
        ('SP2', 'Warehouse B', 'SKU-A', 100, 10, 11),
    ])
    original = invoice.read_bytes()

    result = generate_warehouse_packing_excel(invoice, output)

    assert invoice.read_bytes() == original
    assert result[['SKU', '发货仓库（单据）', '发货数量', '是否拼箱']].values.tolist() == [
        ['SKU-A', 'Warehouse A', 40, '拼箱'],
        ['SKU-B', 'Warehouse A', 40, '拼箱'],
        ['SKU-A', 'Warehouse B', 100, '不拼箱'],
    ]
    assert result['小组名称'].tolist() == ['Warehouse A-第1组'] * 2 + ['Warehouse B-单独装箱']
    assert result['实际箱数'].tolist() == [5, 5, 10]
    assert result['单箱重量'].tolist() == pytest.approx([14750, 14750, 11000])

    book = load_workbook(output)
    try:
        assert book.sheetnames == ['拼箱计算结果']
        sheet = book['拼箱计算结果']
        assert [cell.value for cell in sheet[1]] == list(result.columns)
        assert {str(area) for area in sheet.merged_cells.ranges} == {
            'F2:F3', 'G2:G3', 'H2:H3', 'I2:I3', 'J2:J3', 'K2:K3',
        }
        assert [sheet[f'G{row}'].value for row in (2, 3, 4)] == [5, None, 10]
    finally:
        book.close()


def test_preserves_repacking_error_without_writing_a_result(tmp_path):
    invoice = tmp_path / 'invoice.xlsx'
    output = tmp_path / 'packing.xlsx'
    write_invoice(invoice, [('SP1', 'Warehouse A', 'SKU-A', 61, 10, 15)])

    with pytest.raises(ValueError, match='无法自动重算为整数箱规'):
        generate_warehouse_packing_excel(invoice, output)

    assert not output.exists()


def test_refuses_to_overwrite_source_workbook(tmp_path):
    invoice = tmp_path / 'invoice.xlsx'
    write_invoice(invoice, [('SP1', 'Warehouse A', 'SKU-A', 100, 10, 11)])
    original = invoice.read_bytes()

    with pytest.raises(ValueError, match='不能覆盖原始发货单'):
        generate_warehouse_packing_excel(str(invoice), invoice)

    assert invoice.read_bytes() == original


@pytest.fixture
def declaration_generator(monkeypatch):
    from Invoice_Data import CustomsDeclaration

    generator = CustomsDeclaration()
    generator.shipping_details['invoice_number'] = 'INV-001'
    for name in ('lcl_situation', 'process_invoice', 'set_excel_page_view', 'log_message', 'append_call_record'):
        monkeypatch.setattr(generator, name, Mock())
    for name in ('render_detailed_list', 'render_packing_list', 'render_bill', 'render_contract',
                 'render_customs_declaration', 'render_elements_sheet', 'ensure_default_sheet_removed',
                 'finalize_workbook_page_setup', 'export_workbook_to_pdf', 'export_worksheet_to_pdf'):
        monkeypatch.setattr(invoice_flow, name, Mock())
    return generator


def run_invoice_flow(generator, invoice, output_dir, *, lcl, us=False, packing_file=None, manual_totals=None):
    generator.flow.generate_all_documents(
        str(invoice), 'product.xlsx', 'names.xlsx', 'sites.xlsx', 'elements.xlsx',
        str(output_dir), 'pictures', lcl, False, lcl_us=us, lcl_packing_filepath=packing_file,
        lcl_packing_totals=manual_totals,
    )


def test_us_lcl_uses_manual_totals_without_generating_packing_excel(tmp_path, declaration_generator):
    invoice = tmp_path / 'invoice.xlsx'
    output_dir = tmp_path / 'out'

    def prepare_declaration(*args, **kwargs):
        declaration_generator.shipping_details.update(TOTAL_PACKED_IN=99, TOTAL_MEAS=9.99)

    declaration_generator.lcl_situation.side_effect = prepare_declaration
    run_invoice_flow(declaration_generator, invoice, output_dir, lcl=True, us=True, manual_totals=(117, 4.36))

    assert not list(output_dir.glob('*拼箱数据*.xlsx'))
    assert declaration_generator.shipping_details['TOTAL_PACKED_IN'] == 117
    assert declaration_generator.shipping_details['TOTAL_MEAS'] == 4.36
    invoice_flow.render_detailed_list.assert_called_once()


def test_us_lcl_uses_selected_packing_workbook_without_regenerating(tmp_path, declaration_generator):
    invoice = tmp_path / 'invoice.xlsx'
    write_invoice(invoice, [('SP1', 'Warehouse A', 'SKU-A', 100, 10, 11)])
    selected = tmp_path / 'selected.xlsx'
    generate_warehouse_packing_excel(invoice, selected)
    output_dir = tmp_path / 'out'

    run_invoice_flow(declaration_generator, invoice, output_dir, lcl=True, us=True, packing_file=str(selected))

    declaration_generator.lcl_situation.assert_called_once()
    assert declaration_generator.shipping_details['TOTAL_PACKED_IN'] == 10
    assert not list(output_dir.glob('*拼箱数据*.xlsx'))


@pytest.mark.parametrize(('lcl', 'us', 'expected'), [(True, False, 'lcl_situation'), (False, True, 'process_invoice')])
def test_other_invoice_modes_do_not_require_packing_totals(tmp_path, declaration_generator, lcl, us, expected):
    run_invoice_flow(declaration_generator, tmp_path / 'unused.xlsx', tmp_path, lcl=lcl, us=us)

    getattr(declaration_generator, expected).assert_called_once()
    assert not list(tmp_path.glob('*拼箱数据*.xlsx'))


def test_us_lcl_stops_before_declaration_if_packing_excel_is_invalid(tmp_path, declaration_generator):
    invoice = tmp_path / 'invoice.xlsx'
    selected = tmp_path / 'invalid.xlsx'
    book = Workbook()
    try:
        book.save(selected)
    finally:
        book.close()

    with pytest.raises(ValueError, match='缺少「拼箱计算结果」'):
        run_invoice_flow(declaration_generator, invoice, tmp_path, lcl=True, us=True, packing_file=selected)

    declaration_generator.lcl_situation.assert_not_called()
    invoice_flow.render_detailed_list.assert_not_called()


@pytest.mark.parametrize(('packing_file', 'manual_totals', 'message'), [
    (None, None, '请上传拼箱 Excel'),
    ('packing.xlsx', (10, 0.5), '请只选择'),
    (None, (0, 0.5), '实际箱数'),
    (None, (1.5, 0.5), '实际箱数'),
    (None, (1, 0), '总体积'),
    (None, (1, float('nan')), '总体积'),
])
def test_us_lcl_requires_one_valid_source(tmp_path, declaration_generator, packing_file, manual_totals, message):
    with pytest.raises(ValueError, match=message):
        run_invoice_flow(declaration_generator, tmp_path / 'invoice.xlsx', tmp_path, lcl=True, us=True,
                         packing_file=packing_file, manual_totals=manual_totals)

    assert not list(tmp_path.iterdir())
    declaration_generator.lcl_situation.assert_not_called()
    invoice_flow.render_detailed_list.assert_not_called()


def test_packing_totals_round_after_summing_merged_groups_and_skip_zero_boxes(tmp_path):
    path = tmp_path / 'packing.xlsx'
    with_workbook = Workbook()
    sheet = with_workbook.active
    sheet.title = '拼箱计算结果'
    sheet.append(['SKU', '实际箱数', '单箱理论长', '单箱理论宽', '单箱理论高'])
    sheet.append(['one', 2, 10, 10, 20])  # 0.004 m³
    sheet.append(['two'])
    for column in 'BCDE':
        sheet.merge_cells(f'{column}2:{column}3')
    sheet.append(['three', 1, 20, 10, 20])  # 0.004 m³
    sheet.append(['zero', 0])
    with_workbook.save(path)
    assert read_warehouse_packing_totals(path) == (3, 0.01)

    sheet['E4'] = None
    with_workbook.save(path)
    with_workbook.close()
    with pytest.raises(ValueError, match='E4.+单箱理论高'):
        read_warehouse_packing_totals(path)
