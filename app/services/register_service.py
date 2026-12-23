def expand_ezarc_internal_skus(items, keys, summaries, quantity_column):
    """Keep each declaration group's unit price when expanding it to SKU lines."""
    rows = (items.groupby(['SKU', *keys], as_index=False, dropna=False)[quantity_column]
            .sum().sort_values('SKU'))
    rows = rows.join(summaries[['英文品名', 'HS CODE', '单位', '申报单价']], on=keys, validate='many_to_one')
    missing_price = rows['申报单价'].isna()
    if missing_price.any():
        skus = '、'.join(rows.loc[missing_price, 'SKU'].astype(str).unique())
        raise ValueError(f'易达内部开票缺少对应的报关组单价，请核对 SKU：{skus}')
    rows['总价'] = (rows[quantity_column] * rows['申报单价']).round(2)
    return rows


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
