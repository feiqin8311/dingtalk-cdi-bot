import pandas as pd


def ezarc_internal_declarations(items, keys, summaries, quantity_column, currency):
    """Return the internal declaration summaries in the original declaration order."""
    internal_keys = pd.MultiIndex.from_frame(items[keys].drop_duplicates())
    matched = summaries.loc[summaries.index.isin(internal_keys)].reset_index()
    if len(matched) != len(internal_keys):
        raise ValueError('易达内部开票缺少对应的报关汇总行')
    columns = ['报关中文品名', '英文品名', 'HS CODE', quantity_column, '单位', '申报单价', '总价']
    return matched[columns].rename(columns={'报关中文品名': '开票/报关品名', quantity_column: '数量'}).assign(币别=currency)


def build_ezarc_external_register(items, keys, summaries, quantity_column, *, channel, invoice, brand, currency):
    """Expand external declaration groups into SKU rows at the original group price."""
    def join_labels(values):
        labels = values.dropna().astype(str).str.strip()
        return '、'.join(dict.fromkeys(label for label in labels if label))

    rows = []
    for group, sku_rows in items.groupby([*keys, 'SKU'], dropna=False):
        *declaration_key, sku = group
        key = tuple(declaration_key)
        if key not in summaries.index:
            raise ValueError(f'易达外部开票缺少对应的报关汇总行，请核对 SKU：{sku}')
        summary = summaries.loc[key, :]
        quantity = sku_rows[quantity_column].sum()
        price = summary['申报单价']
        rows.append([
            channel, invoice, '', '', 9710, brand, key[0], sku, summary['HS CODE'], quantity, summary['单位'],
            price, round(quantity * price, 2), currency,
            join_labels(sku_rows['供应商名称']), join_labels(sku_rows['采购员']),
        ])
    columns = ['报关渠道', '合同号', '出口日期', '预录单编号', '报关方式', '品牌', '品名', 'SKU',
               'HS编码', '数量', '单位', '单价', '总价', '币别', '供应商名称', '采购员']
    return pd.DataFrame(rows, columns=columns)


def check_invoice_number_in_sheet(ws, invoice_number: str, column_name: str) -> int:
    col_idx = None
    for cell in ws[1]:
        if str(cell.value).strip() == column_name:
            col_idx = cell.column
            break
    if col_idx is None:
        raise ValueError(f"登记表未找到列：{column_name}")

    invoice_number = str(invoice_number).strip()
    if not invoice_number:
        return 0

    for row_idx in range(2, ws.max_row + 1):
        value = ws.cell(row=row_idx, column=col_idx).value
        value_str = str(value) if value is not None else ""
        if value_str == invoice_number or invoice_number in value_str:
            raise Exception("发票号已登记")

    return 0


def find_last_data_row_ws(ws) -> int:
    max_row = ws.max_row
    max_col = ws.max_column
    for row_idx in range(max_row, 0, -1):
        row = ws[row_idx]
        for cell in row[:max_col]:
            value = cell.value
            if value is not None and str(value).strip() != "":
                return row_idx
    return 0
