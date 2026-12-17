from pathlib import Path

import openpyxl
from fixtures_build import (FBA_HEADER, FBM_HEADER, _patch, make_agreements_csv,
                            make_agreements_xlsx, make_dlm_file, make_inbound_file_with_tax,
                            make_fba_file, make_fbm_file, make_inbound_file,
                            make_inspection_file, make_inspection_summary_file)

from engine import loaders


def test_load_fba_maps_columns(tmp_path):
    p = make_fba_file(tmp_path / "fba.xlsx", [
        ("A1", "SKU001", 2, "DEFECTIVE(存在瑕疵)", "2026-07-05", "破了"),
        ("A2", "SKU002", 1, "NOT_COMPATIBLE(不兼容)", "2026-07-06", ""),
    ])
    rows = loaders.load_fba(p)
    assert len(rows) == 2
    assert rows[0].order_id == "A1" and rows[0].sku == "SKU001"
    assert rows[0].qty == 2 and rows[0].buyer_comment == "破了"
    assert rows[1].reason_raw == "NOT_COMPATIBLE(不兼容)"   # 非质量行也保留


def test_load_fbm_maps_columns_and_note_as_comment(tmp_path):
    p = make_fbm_file(tmp_path / "fbm.xlsx", [
        ("B1", "SKU001", 1, "CR-MISSING_PARTS(客户退货-缺失零部件)", "2026-07-09", "缺件"),
    ])
    rows = loaders.load_fbm(p)
    assert rows[0].sku == "SKU001" and rows[0].buyer_comment == "缺件"


def test_load_dlm_two_row_header_and_values(tmp_path):
    p = make_dlm_file(tmp_path / "dlm.xlsx", [
        ("SKU001", "东莞市甲五金制品有限公司", "", 100, 10),
        ("SKU001", "东莞市甲五金制品有限公司", "", 50, 5),
        ("SKU002", "台州乙塑料制品有限公司", "宁波丙塑业有限公司", 30, 3),
    ])
    rows = loaders.load_dlm(p)
    assert len(rows) == 3            # 未聚合，聚合是 rules.aggregate_dlm 的事
    assert rows[0].default_supplier == "东莞市甲五金制品有限公司"
    assert rows[2].other_supplier == "宁波丙塑业有限公司"
    assert rows[0].sales_qty == 100 and rows[2].return_qty == 3


def test_load_inbound_price_is_untaxed_and_date_normalized(tmp_path):
    p = make_inbound_file(tmp_path / "inb.xlsx", [
        ("2026/8/4", "台州欧堡塑料制品有限公司", "DLM902001", 588, 27.2743),
        ("2026-07-31", "台州欧堡塑料制品有限公司", "DLM902001", 100, 25.5),
    ])
    rows = loaders.load_inbound(p)
    assert rows[0].date == "2026-08-04"        # '2026/8/4' 归一为 ISO
    assert rows[0].unit_price == 27.2743       # 单价列（不含税），非含税单价
    assert rows[1].date == "2026-07-31" and rows[1].qty == 100


def test_load_inbound_skips_grand_total_row(tmp_path):
    """真实采购入库单末行是「合计」总计行（入库日期列=『合计』）：不得崩溃，整行跳过。"""
    p = make_inbound_file(tmp_path / "inb.xlsx", [
        ("2026-07-31", "台州欧堡塑料制品有限公司", "DLM902001", 100, 25.5),
        ("合计", "合计", "合计", 688, 0),
    ])
    rows = loaders.load_inbound(p)
    assert len(rows) == 1 and rows[0].date == "2026-07-31"
    assert rows[0].supplier == "台州欧堡塑料制品有限公司" and rows[0].qty == 100


def test_load_inspection_strips_supplier_and_month(tmp_path):
    p = make_inspection_file(tmp_path / "insp.xlsx", [
        (" 东莞市畅艺鑫五金制品有限公司 ", "2026-03", "合格"),
        ("东莞市畅艺鑫五金制品有限公司", "2026-03", "不合格"),
    ])
    rows = loaders.load_inspection(p)
    assert rows[0].supplier == "东莞市畅艺鑫五金制品有限公司"
    assert rows[0].month == "2026-03" and rows[1].result == "不合格"


def test_load_inspection_summary_reads_counts_by_month(tmp_path):
    """wiki「供应商」汇总页：每家 总批数/不合格批数 × 月列 → 合成带 count 的批次记录。"""
    p = make_inspection_summary_file(
        tmp_path / "insp.xlsx", [("铧胜", {10: (77, 12), 11: (77, 6)})])
    rows = loaders.load_inspection(p)
    got = {(r.month, r.result): r.count for r in rows}
    assert got == {("2026-10", "合格"): 65, ("2026-10", "不合格"): 12,
                   ("2026-11", "合格"): 71, ("2026-11", "不合格"): 6}
    assert {r.supplier for r in rows} == {"铧胜"}


def test_load_inspection_summary_ignores_grand_total_row(tmp_path):
    """真实事故（2026-11）：汇总页末尾的「总计」行（供应商名称留空、序号列写『总计』）
    被算到上一家供应商头上，把最后一家的批数整列覆盖成全公司合计。"""
    p = make_inspection_summary_file(
        tmp_path / "insp.xlsx",
        [("铧胜", {10: (77, 12), 11: (77, 6)}), ("振博", {10: (6, 1), 11: (4, 3)})],
        total={10: (720, 38), 11: (693, 66)})
    rows = loaders.load_inspection(p)

    def counts(sup, month):
        return {(r.result, r.count) for r in rows if r.supplier == sup and r.month == month}

    assert counts("振博", "2026-11") == {("合格", 1), ("不合格", 3)}   # 真实 4 批 3 不合格
    assert counts("振博", "2026-10") == {("合格", 5), ("不合格", 1)}   # 不是合计 720/38
    assert counts("铧胜", "2026-11") == {("合格", 71), ("不合格", 6)}   # 前面的供应商不受影响
    assert not counts("总计", "2026-11")                               # 总计不当成一家供应商


def test_load_agreements_csv_cleans_row_prefix_and_blank_version_header(tmp_path):
    p = make_agreements_csv(tmp_path / "agree.csv", [
        ("深圳市云晴云佑科技贸易有限公司", "是", "V3版"),
        ("惠州市诺尔塑胶五金有限公司", "是", "V2版本"),
        ("某未签公司", "否", ""),
        ("某脏数据公司", "是", "是"),      # 版本列误填"是" → version ''
    ])
    rows = loaders.load_agreements(p)
    assert (rows[0].supplier, rows[0].signed, rows[0].version) == (
        "深圳市云晴云佑科技贸易有限公司", True, "V3版")
    assert (rows[1].version, rows[1].signed) == ("V2版本", True)
    assert (rows[2].version, rows[2].signed) == ("", False)
    assert (rows[3].version, rows[3].signed) == ("", True)


def test_load_agreements_xlsx_variant(tmp_path):
    p = make_agreements_xlsx(tmp_path / "agree.xlsx", [("甲公司", "是", "V4版")])
    rows = loaders.load_agreements(p)
    assert rows[0].version == "V4版"


def test_load_agreements_splits_multi_name_cell(tmp_path):
    """真实协议表（2026-11）：「供应商名称」一格内用换行写着两个名字
    （江西纳冠家居用品有限公司 ⏎ 义乌市川涌日用品有限公司）→ 拆成两条协议记录，
    每个名字都能各自按全名匹配到协议版本，而不是留下一条带换行的假供应商。"""
    p = make_agreements_xlsx(tmp_path / "agree.xlsx", [
        ("江西纳冠家居用品有限公司\n义乌市川涌日用品有限公司", "是", "V3版"),
        ("东莞市千岛家居有限公司\r\n惠州市臻千岛家居有限公司", "是", "V3版")])
    rows = loaders.load_agreements(p)
    assert [a.supplier for a in rows] == [
        "江西纳冠家居用品有限公司", "义乌市川涌日用品有限公司",
        "东莞市千岛家居有限公司", "惠州市臻千岛家居有限公司"]
    assert {a.version for a in rows} == {"V3版"} and all(a.signed for a in rows)


def test_load_agreements_csv_splits_multi_name_cell(tmp_path):
    """csv 版同理（带引号的换行字段）。"""
    p = make_agreements_csv(tmp_path / "agree.csv", [("甲公司\n乙公司", "是", "V4版")])
    rows = loaders.load_agreements(p)
    assert [(a.supplier, a.version) for a in rows] == [("甲公司", "V4版"), ("乙公司", "V4版")]


def test_load_inbound_prefers_tax_included_price(tmp_path):
    """单价口径=含税单价：同一条记录 含税单价 优先于 不含税「单价」列。"""
    f = make_inbound_file_with_tax(tmp_path / "inb.xlsx", [
        ("2026-06-01", "甲", "S1", 10, 19.87, 22.45)])
    rows = loaders.load_inbound(f)
    assert rows[0].unit_price == 22.45


def test_load_fba_picks_detail_sheet_when_pivot_sheet_is_first(tmp_path):
    """真实事故（2026-08）：领星导出把「退货原因」透视小表排在第一个 sheet，
    明细在后面的 sheet1。loader 必须按必需列定位明细页，不能按位置取第一个 sheet。"""
    p = tmp_path / "fba.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet2"
    ws.append(["类型:退货原因", "退货原因"])
    ws.append(["退货订单", "UNWANTED_ITEM(不想要的商品)"])
    ws.append(["退货订单", "DEFECTIVE(存在瑕疵)"])
    ws2 = wb.create_sheet("sheet1")
    ws2.append(FBA_HEADER)
    ws2.append(_patch(FBA_HEADER, ("订单号", "sku", "退货数量", "退货原因", "退货时间", "买家备注"),
                      ("A1", "SKU001", 2, "DEFECTIVE(存在瑕疵)", "2026-08-05", "破了")))
    wb.save(p)
    rows = loaders.load_fba(p)
    assert len(rows) == 1 and rows[0].sku == "SKU001" and rows[0].qty == 2


def test_load_fbm_picks_detail_sheet_when_pivot_sheet_is_first(tmp_path):
    """同 load_fba：FBM 也不得依赖 sheet 顺序。"""
    p = tmp_path / "fbm.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet2"
    ws.append(["类型:退货原因", "退货原因"])
    ws.append(["退货订单", "CR-DEFECTIVE(存在瑕疵)"])
    ws2 = wb.create_sheet("sheet1")
    ws2.append(FBM_HEADER)
    ws2.append(_patch(FBM_HEADER, ("订单号", "SKU", "退货数量", "退货原因", "退货时间", "备注"),
                      ("B1", "SKU001", 1, "CR-DEFECTIVE(存在瑕疵)", "2026-08-08", "缺件")))
    wb.save(p)
    rows = loaders.load_fbm(p)
    assert len(rows) == 1 and rows[0].sku == "SKU001"
