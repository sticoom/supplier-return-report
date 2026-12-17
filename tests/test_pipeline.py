"""T5：engine/pipeline.py —— 编排 + SQLite 历史 + CLI。黄金用例数字全部可手推。"""
import json

from fixtures_build import (make_agreements_csv, make_dlm_file, make_fba_file,
                            make_fbm_file, make_inbound_file, make_inspection_file,
                            make_inspection_summary_file)

from engine import pipeline
from engine.models import ReferenceData

JIA = "东莞市甲五金制品有限公司"
YI = "台州乙塑料制品有限公司"
BING = "宁波丙塑业有限公司"


def _golden_inputs(tmp):
    fba = make_fba_file(tmp / "fba.xlsx", [
        ("A1", "SKU001", 2, "DEFECTIVE(存在瑕疵)", "2026-07-05", "破了"),
        ("A2", "SKU001", 1, "MISSING_PARTS(部分零件缺失)", "2026-07-06", ""),
        ("A3", "SKU001", 3, "NOT_COMPATIBLE(不兼容)", "2026-07-07", ""),
        ("A4", "SKU002", 1, "QUALITY_UNACCEPTABLE(质量未达到期望)", "2026-07-08", "晃"),
        ("A5", "SKU003", 1, "DEFECTIVE(存在瑕疵)", "2026-07-09", ""),
    ])
    fbm = make_fbm_file(tmp / "fbm.xlsx", [
        ("B1", "SKU001", 1, "CR-DEFECTIVE(客户退货-存在瑕疵)", "2026-07-09", ""),
        ("B2", "SKU002", 1, "CR-DAMAGED_BY_CARRIER(客户退货-被承运人损坏)", "2026-07-10", ""),
    ])
    dlm = make_dlm_file(tmp / "dlm.xlsx", [
        ("SKU001", JIA, "", 100, 10),
        ("SKU002", YI, BING, 50, 5),
    ])
    inbound = make_inbound_file(tmp / "inb.xlsx", [
        ("2026-06-01", JIA, "SKU001", 10, 60.0),
        ("2026-07-10", JIA, "SKU001", 10, 70.0),
        ("2026-08-02", JIA, "SKU001", 5, 99.0),
        ("2026-05-01", YI, "SKU002", 20, 30.0),
        ("2026-06-01", BING, "SKU002", 20, 40.0),
    ])
    return fba, fbm, dlm, inbound


def _golden_ref(tmp):
    insp = make_inspection_file(tmp / "insp.xlsx",
                                [(JIA, "2026-07", "合格")] * 19 + [(JIA, "2026-07", "不合格")]
                                + [(YI, "2026-07", "合格")] * 10
                                + [(BING, "2026-07", "合格")] * 3 + [(BING, "2026-07", "不合格")] * 2)
    agree = make_agreements_csv(tmp / "agree.csv", [(JIA, "是", "V3版"), (YI, "否", "")])
    return insp, agree


def _golden_reference(tmp):
    from engine import loaders
    insp, agree = _golden_ref(tmp)
    return ReferenceData(loaders.load_inspection(insp), loaders.load_agreements(agree))


def _run(tmp_path):
    fba, fbm, dlm, inbound = _golden_inputs(tmp_path)
    ref = _golden_reference(tmp_path)
    store = pipeline.Store(str(tmp_path / "app.db"))
    summary = pipeline.run_month("2026-07", fba, fbm, dlm, inbound, ref,
                                 str(tmp_path / "reports"), store=store)
    return summary, store


def test_run_month_golden_numbers(tmp_path):
    summary, store = _run(tmp_path)
    assert summary.supplier_count == 3 and summary.low200_count == 2
    assert summary.review_count == 2 and summary.missing_price_count == 0
    assert summary.missing_price_skus == []
    assert summary.validation_count == 3   # 未匹配协议(丙) + DLM缺失SKU + 口径差异
    assert summary.file_name == "2026年7月供应商质量退货金额汇总表.xlsx"
    assert (tmp_path / "reports" / summary.file_name).exists()

    rows = {(r["supplier"]): r for r in store.month_suppliers("2026-07")}
    jia = rows[JIA]
    assert jia["deduction"] == 280.0 and jia["coefficient"] == 0.2
    assert jia["undertaken"] == 56 and jia["under_200"] == 0
    yi = rows[YI]
    assert yi["deduction"] == 30.0 and yi["undertaken"] == 30 and yi["under_200"] == 1
    bing = rows[BING]
    assert bing["deduction"] == 40.0 and bing["undertaken"] == 40
    assert bing["agreement"] == "未匹配协议"


def test_run_month_report_data_contents(tmp_path):
    fba, fbm, dlm, inbound = _golden_inputs(tmp_path)
    ref = _golden_reference(tmp_path)
    from engine import loaders
    data = pipeline.build_report_data(
        "2026-07", loaders.load_fba(fba), loaders.load_fbm(fbm),
        loaders.load_dlm(dlm), loaders.load_inbound(inbound), ref)
    # SKU001 只列质量>0；SKU002 拆两行；数量小数保留
    jia_lines = data.suppliers[0].skus
    assert jia_lines[0].sku == "SKU001"
    assert (jia_lines[0].qty_defective, jia_lines[0].qty_missing_parts) == (3.0, 1.0)
    assert jia_lines[0].rate == 0.04 and jia_lines[0].amount == 280.0
    yi_line = [s for s in data.low200 if s.supplier == YI][0].skus[0]
    assert yi_line.qty_quality_unacceptable == 1 and yi_line.amount == 30.0   # ceil 分摊
    assert yi_line.note == "按交货比例分摊"
    # 复核清单
    assert {r.order_id for r in data.review} == {"A1", "A4"}
    # 校验种类
    kinds = {v.kind for v in data.validation}
    assert kinds == {"供应商未匹配协议", "DLM缺失SKU", "口径差异"}
    # 批次合格率矩阵（第 4 节「供应商批次合格率」sheet 数据源）
    assert data.batch_matrix[JIA]["2026-07"] == (20, 1)
    assert data.batch_matrix[YI]["2026-07"] == (10, 0)
    assert data.batch_matrix[BING]["2026-07"] == (5, 2)


def test_run_month_without_fbm(tmp_path):
    """FBM 可选（2026-10）：不传照常出报告，校验页留痕且不误报口径差异。"""
    fba, fbm, dlm, inbound = _golden_inputs(tmp_path)
    ref = _golden_reference(tmp_path)
    store = pipeline.Store(str(tmp_path / "app.db"))
    summary = pipeline.run_month("2026-07", fba, None, dlm, inbound, ref,
                                 str(tmp_path / "reports"), store=store)
    assert (tmp_path / "reports" / summary.file_name).exists()
    assert len(store.month_suppliers("2026-07")) == 3
    from engine import loaders
    data = pipeline.build_report_data(
        "2026-07", loaders.load_fba(fba), [], loaders.load_dlm(dlm),
        loaders.load_inbound(inbound), ref, fbm_uploaded=False)
    kinds = {v.kind for v in data.validation}
    assert "FBM未上传" in kinds and "口径差异" not in kinds


def test_quarter_rows_detail_and_subtotal(tmp_path):
    _, store = _run(tmp_path)
    q = store.quarter_rows("2026-07")
    details = [r for r in q if not r.is_subtotal]
    subs = {r.supplier: r for r in q if r.is_subtotal}
    assert {(r.month, r.supplier) for r in details} == {("2026-07", YI), ("2026-07", BING)}
    assert subs[YI].deduction == 30.0 and subs[BING].undertaken == 40


def test_rerun_same_month_replaces_not_accumulates(tmp_path):
    _run(tmp_path)
    summary2, store2 = _run(tmp_path)     # 同库同月重跑
    q = [r for r in store2.quarter_rows("2026-07") if not r.is_subtotal]
    assert len(q) == 2                    # 仍是 2 行，没有翻倍
    assert len(store2.month_suppliers("2026-07")) == 3


def test_store_reference_roundtrip(tmp_path):
    ref_in = _golden_reference(tmp_path)
    store = pipeline.Store(str(tmp_path / "ref.db"))
    store.save_reference(ref_in)
    ref = store.load_reference()
    assert len(ref.inspections) == 35 and len(ref.agreements) == 2
    assert ref.agreements[0].supplier == JIA and ref.agreements[0].version == "V3版"
    assert ref.inspections[0].month == "2026-07"


def test_cli_golden_end_to_end(tmp_path, capsys):
    fba, fbm, dlm, inbound = _golden_inputs(tmp_path)
    insp, agree = _golden_ref(tmp_path)
    db = str(tmp_path / "cli.db")
    out = str(tmp_path / "cli_reports")
    rc = pipeline.main(["--month", "2026-07", "--fba", fba, "--fbm", fbm, "--dlm", dlm,
                        "--inbound", inbound, "--inspection", insp, "--agreements", agree,
                        "--db", db, "--out", out])
    assert rc == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["supplier_count"] == 3 and payload["low200_count"] == 2
    store = pipeline.Store(db)
    assert len(store.month_suppliers("2026-07")) == 3
    assert len(store.load_reference().inspections) == 35   # CLI 已把参考库存进 db

def test_no_receipt_sku_dropped_entirely(tmp_path):
    """无交货记录的 SKU（老品）整体剔除：不计算、不出现空名/未匹配供应商、不出校验项。"""
    fba, fbm, dlm, inbound = _golden_inputs(tmp_path)
    fba2 = make_fba_file(tmp_path / "fba2.xlsx", [
        ("A1", "SKU001", 2, "DEFECTIVE(存在瑕疵)", "2026-07-05", "破了"),
        ("A6", "SKU004", 1, "DEFECTIVE(存在瑕疵)", "2026-07-06", ""),
    ])
    dlm2 = make_dlm_file(tmp_path / "dlm2.xlsx", [
        ("SKU001", JIA, "", 100, 10),
        ("SKU004", "", "", 40, 3),
    ])
    ref = _golden_reference(tmp_path)
    store = pipeline.Store(str(tmp_path / "app2.db"))
    summary = pipeline.run_month("2026-07", fba2, fbm, dlm2, inbound, ref,
                                 str(tmp_path / "reports2"), store=store)
    rows = {r["supplier"] for r in store.month_suppliers("2026-07")}
    assert "" not in rows and "（未匹配供应商）" not in rows
    import openpyxl
    wb = openpyxl.load_workbook(tmp_path / "reports2" / summary.file_name)
    ws = wb["数据校验"]
    kinds = {str(r[0].value) for r in ws.iter_rows(min_row=2) if r[0].value}
    assert "无交货数据" not in kinds and "供应商未匹配" not in kinds
    all_cells = " ".join(str(c.value) for sh in wb.worksheets
                         for row in sh.iter_rows() for c in row if c.value)
    assert "SKU004" not in all_cells          # 彻底不出现


def test_run_month_rejects_empty_fba_detail(tmp_path):
    """防线（2026-08 真实事故）：FBA 明细读到 0 行 → 报错提示重新导出，不得静默出空报告。"""
    import openpyxl
    import pytest
    p = tmp_path / "fba_pivot.xlsx"          # 第一个 sheet 是透视小表、无明细页
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet2"
    ws.append(["类型:退货原因", "退货原因"])
    ws.append(["退货订单", "UNWANTED_ITEM(不想要的商品)"])
    wb.save(p)
    fba, fbm, dlm, inbound = _golden_inputs(tmp_path)
    ref = _golden_reference(tmp_path)
    store = pipeline.Store(str(tmp_path / "guard.db"))
    with pytest.raises(ValueError, match="FBA"):
        pipeline.run_month("2026-07", p, fbm, dlm, inbound, ref,
                           str(tmp_path / "reports3"), store=store)


def test_ambiguous_inspection_alias_rates_each_entity_and_flags_it(tmp_path):
    """真实事故（2026-11）：wiki 验货简称「云晴」同时像两家公司，旧逻辑判不了就两家都不套 →
    两家都显示「本月无验货」、系数 0（当月 96% 的合格率被丢掉）。
    新口径：两家各按自己的协议版本套同一合格率，并在校验页写明「一个简称对多个主体」。"""
    import pytest
    from engine import loaders
    dongguan, shenzhen = "东莞市云晴云佑电子实业有限公司", "深圳市云晴云佑科技贸易有限公司"
    fba = make_fba_file(tmp_path / "fba.xlsx", [
        ("A1", "SKU001", 2, "DEFECTIVE(存在瑕疵)", "2026-07-05", ""),
        ("A2", "SKU002", 1, "DEFECTIVE(存在瑕疵)", "2026-07-06", "")])
    dlm = make_dlm_file(tmp_path / "dlm.xlsx", [
        ("SKU001", dongguan, "", 100, 2),      # 两家都在 DLM 里 → 每一层都不唯一（同 11 月真实数据）
        ("SKU002", shenzhen, "", 50, 1)])
    inbound = make_inbound_file(tmp_path / "inb.xlsx", [
        ("2026-07-10", dongguan, "SKU001", 10, 70.0),
        ("2026-03-01", shenzhen, "SKU002", 10, 60.0)])
    insp = make_inspection_summary_file(tmp_path / "insp.xlsx", [("云晴", {7: (10, 1)})])
    agree = make_agreements_csv(tmp_path / "agree.csv",
                                [(dongguan, "是", "V4版"), (shenzhen, "是", "V3版")])
    ref = ReferenceData(loaders.load_inspection(insp), loaders.load_agreements(agree))

    data = pipeline.build_report_data(
        "2026-07", loaders.load_fba(fba), [], loaders.load_dlm(dlm),
        loaders.load_inbound(inbound), ref, fbm_uploaded=False)

    by = {s.supplier: s for s in data.suppliers + data.low200}
    assert by[dongguan].pass_rate == pytest.approx(0.9)
    assert by[dongguan].coefficient == 0.8          # V4：90%≤合格率<95% → ×80%
    assert by[shenzhen].pass_rate == pytest.approx(0.9)
    assert by[shenzhen].coefficient == 0.5          # V3：90%≤合格率<95% → ×50%
    assert "验货简称未匹配" not in {v.kind for v in data.validation}
    note = [v for v in data.validation if v.kind == "验货简称对应多个主体"]
    assert len(note) == 1 and note[0].detail.count("云晴云佑") == 2   # 两家都点名


def test_renamed_supplier_uses_confirmed_agreement_and_flags_it(tmp_path):
    """真实数据（2026-11）：政和县安悦工贸有限公司 在协议表里查不到（表里写的是 政和县安悦竹业有限公司），
    旧逻辑按「未匹配协议」×1.0。用户确认两家是同一家 → 按 V3 算，并在校验页写明是按别名对上的。"""
    import pytest
    from engine import loaders
    gongmao = "政和县安悦工贸有限公司"
    fba = make_fba_file(tmp_path / "fba.xlsx",
                        [("A1", "SKU001", 2, "DEFECTIVE(存在瑕疵)", "2026-07-05", "")])
    dlm = make_dlm_file(tmp_path / "dlm.xlsx", [("SKU001", gongmao, "", 100, 2)])
    inbound = make_inbound_file(tmp_path / "inb.xlsx", [("2026-07-10", gongmao, "SKU001", 10, 70.0)])
    insp = make_inspection_summary_file(tmp_path / "insp.xlsx", [("政和安悦", {7: (4, 2)})])
    agree = make_agreements_csv(tmp_path / "agree.csv", [("政和县安悦竹业有限公司", "是", "V3版")])
    ref = ReferenceData(loaders.load_inspection(insp), loaders.load_agreements(agree))

    data = pipeline.build_report_data(
        "2026-07", loaders.load_fba(fba), [], loaders.load_dlm(dlm),
        loaders.load_inbound(inbound), ref, fbm_uploaded=False)

    (s,) = data.suppliers + data.low200
    assert s.supplier == gongmao and s.agreement == "V3版"
    assert s.pass_rate == pytest.approx(0.5)
    assert s.coefficient == 1.2              # V3：合格率低于 80% → ×120%（旧逻辑是按未匹配 ×1.0）
    assert s.undertaken == 168               # 140.00 × 1.2
    kinds = {v.kind for v in data.validation}
    assert "协议按别名匹配" in kinds and "供应商未匹配协议" not in kinds
