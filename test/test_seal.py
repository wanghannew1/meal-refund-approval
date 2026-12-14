"""
Tests for the 3 seal/stamp batch-approval flows (用章/用印批量申请).

- 补签派遣员工合同用章申请   parse_seal_reseal_excel / build_seal_reseal_form_widgets
- 解除（终止）劳动合同证明书用印申请 parse_seal_terminate_cert_excel /
  build_seal_terminate_cert_form_widgets
- 新签/续签派遣员工合同批量用章用印申请 parse_seal_contract_batch_excel /
  build_seal_contract_batch_form_widgets

Widget IDs and radio option values were verified against the live
approval definitions on 2026-11-25; the row-radio widget display name
(用印主体) and per-flow option text suffixes (合同章/公章) were
re-verified after the online rename on 2026-11-26. The per-flow row
doc-type checkboxes (解除 2026-12-02, 新签/续签 2026-12-11) were
verified against the live definitions on their respective dates.
"""

import datetime as dt
import json
from pathlib import Path

import openpyxl
import pytest

from app.excel_parser import (
    detect_seal_kind,
    parse_seal_contract_batch_excel,
    parse_seal_reseal_excel,
    parse_seal_terminate_cert_excel,
)


class TestBatchWidgetStateCleanup:
    """换文件/换类型后，批量编辑控件的 widget 状态必须一并清理。

    否则 Streamlit 按控件 key 保留旧输入，「用章事由（自动生成，
    可修改）」等输入框会显示上一个文件的编辑值而非新默认值。
    """

    def test_clear_batch_items_pops_widget_keys(self):
        import streamlit as st

        from app.app import _clear_batch_items

        st.session_state.batch_items = []
        st.session_state["batch_reason_0"] = "旧文件的事由"
        st.session_state["batch_title_1"] = "旧文件的标题"
        st.session_state["batch_remark_2"] = "旧文件的备注"
        st.session_state["unrelated_key"] = "keep me"

        _clear_batch_items()

        assert "batch_reason_0" not in st.session_state
        assert "batch_title_1" not in st.session_state
        assert "batch_remark_2" not in st.session_state
        assert st.session_state["unrelated_key"] == "keep me"
        assert st.session_state.batch_items == []
from app.form_builder import (
    SEAL_ATTACHMENT,
    SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES,
    SEAL_DETAIL_LIST,
    SEAL_DOC_TYPE_OPTION_VALUES,
    SEAL_ENTITY_OPTION_VALUES,
    SEAL_REASON,
    SEAL_REMARK,
    SEAL_ROW_CONTRACT_DOC_TYPES,
    SEAL_ROW_COPIES,
    SEAL_ROW_DATE_INTERVAL,
    SEAL_ROW_DOC_TYPES,
    SEAL_ROW_NAME,
    SEAL_ROW_OPTION,
    SEAL_ROW_REASON,
    build_seal_contract_batch_form_widgets,
    build_seal_reseal_form_widgets,
    build_seal_terminate_cert_form_widgets,
    resolve_seal_doc_type_texts,
    resolve_seal_option_value,
    seal_option_labels,
)

TEMPLATES_DIR = Path(__file__).resolve().parent.parent / "templates"
RESEAL_TEMPLATE = TEMPLATES_DIR / "补签派遣员工合同用章申请模板.xlsx"
TERM_TEMPLATE = TEMPLATES_DIR / "解除（终止）劳动合同证明书用印申请模板.xlsx"
BATCH_TEMPLATE = TEMPLATES_DIR / "新签／续签派遣员工合同批量用章用印申请模板.xlsx"

FAKE_NAMES = {"李四", "王五", "赵六", "孙七", "周八", "吴九", "张三"}


# ── Workbook builders ────────────────────────────────────────────────

def _make_reseal_xlsx(
    path: Path,
    *,
    start: str = "2026-01-01",
    end: str = "2026-12-31",
    seal: str = "彩虹公司合同章",
    reason_cell: str = "合同到期未及时续签，现补签",
    copies=1,
    omit: str | None = None,
    preamble: bool = False,
    total_copies: int | None = None,
) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    headers = ["序号", "派遣员工姓名", "合同开始时间", "合同结束时间", "用印主体", "补签原因", "合同份数"]
    if omit:
        headers.remove(omit)
    ws.append(headers)
    people = [("1", "李四"), ("2", "王五"), ("3", "赵六")]
    for serial, name in people:
        row = [int(serial), name, start, end, seal, reason_cell, copies]
        if omit:
            idx = ["序号", "派遣员工姓名", "合同开始时间", "合同结束时间", "用印主体", "补签原因", "合同份数"].index(omit)
            row.pop(idx)
        ws.append(row)
    if total_copies is not None:
        ws.append(["合计", None, None, None, None, None, total_copies])
    if preamble:
        ws.insert_rows(1)
        ws["A1"] = "说明：本表由XX单位提供（表前说明行不影响解析）"
    wb.save(path)


def _make_term_xlsx(
    path: Path,
    *,
    seal: str = "吉林分公司公章",
    copies=2,
    doc_types: list[str] | None = None,
    legacy: bool = False,
) -> None:
    """默认生成含「用章文件类型」列的新模板；legacy=True 复刻旧表
    （无该列，解析应默认证明书并提示警告）。"""
    headers = ["序号", "派遣员工姓名", "文件份数", "用印主体"]
    if not legacy:
        headers.insert(2, "用章文件类型")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(headers)
    cell_types = doc_types or ["解除（终止）劳动合同证明书"]
    for serial, name in [("1", "李四"), ("2", "王五")]:
        row = [int(serial), name]
        if not legacy:
            row.append("、".join(cell_types))
        row += [copies, seal]
        ws.append(row)
    wb.save(path)


def _make_batch_xlsx(
    path: Path,
    *,
    entity: str = "彩虹公司合同章或公章",
    doc_types: list[str] | None = None,
    legacy: bool = False,
    id_copies: str = "1",
) -> None:
    """默认生成含「文件类型」列的新模板；legacy=True 复刻旧表
    （身份证复印件盖公章份数列，无文件类型列，解析应默认劳动合同
    并提示警告）。"""
    headers = ["序号", "派遣员工姓名", "合同份数", "用印主体"]
    if not legacy:
        headers.insert(2, "文件类型")
    else:
        headers.append("身份证复印件盖公章份数")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(headers)
    cell_types = doc_types or ["劳动合同"]
    for serial, name in [("1", "李四"), ("2", "王五"), ("3", "赵六")]:
        row = [int(serial), name]
        if not legacy:
            row.append("、".join(cell_types))
        row += [2, entity]
        if legacy:
            row.append(id_copies)
        ws.append(row)
    wb.save(path)


@pytest.fixture
def reseal_xlsx(tmp_path: Path) -> Path:
    path = tmp_path / "reseal.xlsx"
    _make_reseal_xlsx(path)
    return path


@pytest.fixture
def term_xlsx(tmp_path: Path) -> Path:
    path = tmp_path / "term.xlsx"
    _make_term_xlsx(path)
    return path


@pytest.fixture
def batch_xlsx(tmp_path: Path) -> Path:
    path = tmp_path / "batch.xlsx"
    _make_batch_xlsx(path)
    return path


# ── Parser: 补签 ─────────────────────────────────────────────────────

class TestParseSealReseal:
    def test_rows(self, reseal_xlsx: Path):
        sheet = parse_seal_reseal_excel(reseal_xlsx)
        assert len(sheet.rows) == 3
        first = sheet.rows[0]
        assert first.serial == "1"
        assert first.name == "李四"
        assert first.copies == 1
        assert first.option_text == "彩虹公司合同章"
        assert first.option_value == SEAL_ENTITY_OPTION_VALUES["彩虹公司"]
        assert first.start_date == "2026-01-01T00:00:00+08:00"
        assert first.end_date == "2026-12-31T00:00:00+08:00"
        assert first.interval_days == "364"
        assert first.reason == "合同到期未及时续签，现补签"

    def test_auto_reason_and_empty_remark(self, reseal_xlsx: Path):
        """用章事由按明细自动生成；备注留空（界面填写）。"""
        sheet = parse_seal_reseal_excel(reseal_xlsx)
        assert sheet.reason == "补签派遣员工合同用章，共3人，合同份数合计3份"
        assert sheet.remark == ""
        assert sheet.copies_label == "合同份数"
        assert sheet.option_label == "用印主体"
        assert sheet.total_copies == 3
        assert sheet.warnings == []

    def test_preamble_row_above_header(self, tmp_path: Path):
        """表前说明行不影响解析（表头按列名识别）。"""
        path = tmp_path / "preamble.xlsx"
        _make_reseal_xlsx(path, preamble=True)
        sheet = parse_seal_reseal_excel(path)
        assert len(sheet.rows) == 3
        assert sheet.warnings == []

    def test_date_string_formats(self, tmp_path: Path):
        for start, end, days in [
            ("2026/1/1", "2026.12.31", 364),
            ("2026年1月1日", "2026-1-31", 30),
        ]:
            path = tmp_path / f"d{days}.xlsx"
            _make_reseal_xlsx(path, start=start, end=end)
            sheet = parse_seal_reseal_excel(path)
            assert sheet.rows[0].start_date == "2026-01-01T00:00:00+08:00"
            assert sheet.rows[0].interval_days == str(days)

    def test_seal_text_without_suffix(self, tmp_path: Path):
        path = tmp_path / "nosuffix.xlsx"
        _make_reseal_xlsx(path, seal="白城分公司")
        sheet = parse_seal_reseal_excel(path)
        assert sheet.rows[0].option_value == SEAL_ENTITY_OPTION_VALUES["白城分公司"]

    def test_end_before_start_rejected(self, tmp_path: Path):
        path = tmp_path / "reversed.xlsx"
        _make_reseal_xlsx(path, start="2026-12-31", end="2026-01-01")
        with pytest.raises(ValueError, match="结束时间需晚于合同开始时间"):
            parse_seal_reseal_excel(path)

    def test_bad_date_rejected(self, tmp_path: Path):
        path = tmp_path / "baddate.xlsx"
        _make_reseal_xlsx(path, start="不是日期")
        with pytest.raises(ValueError, match="合同开始时间"):
            parse_seal_reseal_excel(path)

    def test_bad_copies_rejected(self, tmp_path: Path):
        for bad in (0, -1, 1.5, "abc"):
            path = tmp_path / f"c{bad}.xlsx"
            _make_reseal_xlsx(path, copies=bad)
            with pytest.raises(ValueError, match="合同份数"):
                parse_seal_reseal_excel(path)

    def test_unknown_seal_rejected(self, tmp_path: Path):
        path = tmp_path / "unknown.xlsx"
        _make_reseal_xlsx(path, seal="海淀分公司公章")
        with pytest.raises(ValueError, match="用印主体无法识别"):
            parse_seal_reseal_excel(path)

    def test_empty_reason_column_rejected(self, tmp_path: Path):
        path = tmp_path / "noreason.xlsx"
        _make_reseal_xlsx(path, reason_cell="")
        with pytest.raises(ValueError, match="补签原因为空"):
            parse_seal_reseal_excel(path)

    def test_missing_column_rejected(self, tmp_path: Path):
        path = tmp_path / "nocol.xlsx"
        _make_reseal_xlsx(path, omit="合同结束时间")
        with pytest.raises(ValueError, match="未找到表头行"):
            parse_seal_reseal_excel(path)

    def test_interleaved_blank_row_warning(self, tmp_path: Path):
        path = tmp_path / "blank.xlsx"
        _make_reseal_xlsx(path)
        wb = openpyxl.load_workbook(path)
        ws = wb.active
        ws.insert_rows(3)  # 数据行之间（李四与王五之间）插入空行
        wb.save(path)
        sheet = parse_seal_reseal_excel(path)
        assert any("跳过 1 行" in w for w in sheet.warnings)

    def test_total_row_validation(self, tmp_path: Path):
        path = tmp_path / "total.xlsx"
        _make_reseal_xlsx(path, total_copies=5)  # 明细合计 3
        sheet = parse_seal_reseal_excel(path)
        assert any("合同份数明细合计" in w for w in sheet.warnings)

    def test_total_row_matches(self, tmp_path: Path):
        path = tmp_path / "total_ok.xlsx"
        _make_reseal_xlsx(path, total_copies=3)
        sheet = parse_seal_reseal_excel(path)
        assert sheet.warnings == []

    def test_no_title_in_preview_only(self, reseal_xlsx: Path):
        sheet = parse_seal_reseal_excel(reseal_xlsx)
        assert isinstance(sheet.title, str)


# ── Parser: 解除（终止）劳动合同证明书 ────────────────────────

class TestParseSealTerminateCert:
    def test_rows(self, term_xlsx: Path):
        sheet = parse_seal_terminate_cert_excel(term_xlsx)
        assert len(sheet.rows) == 2
        row = sheet.rows[0]
        assert row.name == "李四"
        assert row.copies == 2
        assert row.doc_type_texts == ("解除（终止）劳动合同证明书",)
        assert row.option_value == SEAL_ENTITY_OPTION_VALUES["吉林分公司"]
        assert row.start_date == "" and row.end_date == ""
        assert row.reason == "" and row.interval_days == ""
        assert sheet.copies_label == "文件份数"
        assert sheet.warnings == []

    def test_doc_types_multi(self, tmp_path: Path):
        """一行可填多个文件类型（顿号等分隔），按出现顺序保留。"""
        path = tmp_path / "multi.xlsx"
        _make_term_xlsx(path, doc_types=["证明书", "告知书", "经济补偿协议"])
        sheet = parse_seal_terminate_cert_excel(path)
        assert sheet.rows[0].doc_type_texts == (
            "解除（终止）劳动合同证明书",
            "解除劳动合同告知书",
            "经济补偿协议书",
        )
        assert sheet.warnings == []

    def test_doc_types_new_options(self, tmp_path: Path):
        """2026-12-14 新增选项：解除劳务合同协议书 / 离职前工资明细。"""
        path = tmp_path / "new_options.xlsx"
        _make_term_xlsx(path, doc_types=["劳务协议", "离职工资"])
        sheet = parse_seal_terminate_cert_excel(path)
        assert sheet.rows[0].doc_type_texts == (
            "解除劳务合同协议书",
            "离职前工资明细",
        )
        assert sheet.warnings == []

    def test_legacy_no_column_defaults_with_warning(self, tmp_path: Path):
        """旧表无「用章文件类型」列：默认证明书并提示警告。"""
        path = tmp_path / "legacy.xlsx"
        _make_term_xlsx(path, legacy=True)
        sheet = parse_seal_terminate_cert_excel(path)
        assert all(
            r.doc_type_texts == ("解除（终止）劳动合同证明书",)
            for r in sheet.rows
        )
        assert sheet.warnings == ["未找到用章文件类型列，全部行已默认「解除（终止）劳动合同证明书」"]

    def test_blank_doc_type_cell_defaults_with_warning(self, tmp_path: Path):
        path = tmp_path / "blank.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["序号", "派遣员工姓名", "用章文件类型", "文件份数", "用印主体"])
        ws.append([1, "李四", None, 2, "吉林分公司公章"])
        wb.save(path)
        sheet = parse_seal_terminate_cert_excel(path)
        assert sheet.rows[0].doc_type_texts == ("解除（终止）劳动合同证明书",)
        assert sheet.warnings == ["第2行用章文件类型为空，已默认「解除（终止）劳动合同证明书」"]

    def test_unknown_doc_type_rejected(self, tmp_path: Path):
        path = tmp_path / "unknown.xlsx"
        _make_term_xlsx(path, doc_types=["离职证明"])
        with pytest.raises(ValueError, match="用章文件类型无法识别"):
            parse_seal_terminate_cert_excel(path)


# ── Parser: 新签／续签批量 ───────────────────────────────────────────

class TestParseSealContractBatch:
    def test_rows(self, batch_xlsx: Path):
        sheet = parse_seal_contract_batch_excel(batch_xlsx)
        assert len(sheet.rows) == 3
        row = sheet.rows[1]
        assert row.name == "王五"
        assert row.copies == 2
        assert row.doc_type_texts == ("劳动合同",)
        assert row.option_text == "彩虹公司合同章或公章"
        assert row.option_value == SEAL_ENTITY_OPTION_VALUES["彩虹公司"]
        assert sheet.option_label == "用印主体"
        assert sheet.copies_label == "合同份数"
        assert sheet.total_copies == 6
        assert sheet.warnings == []

    def test_doc_types_multi(self, tmp_path: Path):
        """一行可填多个文件类型（顿号等分隔），按出现顺序保留。"""
        path = tmp_path / "multi.xlsx"
        _make_batch_xlsx(path, doc_types=["身份证复印件", "劳动合同"])
        sheet = parse_seal_contract_batch_excel(path)
        assert sheet.rows[0].doc_type_texts == ("身份证复印件", "劳动合同")
        assert sheet.warnings == []

    def test_doc_types_new_options(self, tmp_path: Path):
        """2026-12-14 新增选项：劳务合同 / 超龄用工合同（含简写）。"""
        path = tmp_path / "new_options.xlsx"
        _make_batch_xlsx(path, doc_types=["劳务合同", "超龄合同"])
        sheet = parse_seal_contract_batch_excel(path)
        assert sheet.rows[0].doc_type_texts == ("劳务合同", "超龄用工合同")
        assert sheet.warnings == []

    def test_doc_types_shorthand(self, tmp_path: Path):
        """简写（身份证 / 岗位）由包含匹配兜底；「合同」含新增劳务合同、
        超龄用工合同后不再唯一命中，改为拒绝。"""
        path = tmp_path / "shorthand.xlsx"
        _make_batch_xlsx(path, doc_types=["身份证", "岗位清单"])
        sheet = parse_seal_contract_batch_excel(path)
        assert sheet.rows[0].doc_type_texts == ("身份证复印件", "岗位清单")
        path2 = tmp_path / "ambiguous.xlsx"
        _make_batch_xlsx(path2, doc_types=["合同"])
        with pytest.raises(ValueError, match="文件类型无法识别"):
            parse_seal_contract_batch_excel(path2)

    def test_missing_doc_type_column_defaults_with_warning(self, tmp_path: Path):
        """文件类型列省略 → 默认劳动合同并提示警告（2026-12-11 新模板）。"""
        path = tmp_path / "nocol.xlsx"
        _make_batch_xlsx(path, legacy=False)
        wb = openpyxl.load_workbook(path)
        ws = wb.active
        ws.delete_cols(3)
        wb.save(path)
        sheet = parse_seal_contract_batch_excel(path)
        assert all(
            r.doc_type_texts == ("劳动合同",) for r in sheet.rows
        )
        assert sheet.warnings == ["未找到文件类型列，全部行已默认「劳动合同」"]

    def test_legacy_id_copies_column_defaults_with_warning(self, tmp_path: Path):
        """旧版文件（身份证复印件盖公章份数列）→ 默认劳动合同 + 改用新模板提示。"""
        path = tmp_path / "legacy.xlsx"
        _make_batch_xlsx(path, legacy=True)
        sheet = parse_seal_contract_batch_excel(path)
        assert all(
            r.doc_type_texts == ("劳动合同",) for r in sheet.rows
        )
        assert sheet.warnings == [
            "未找到文件类型列，全部行已默认「劳动合同」",
            "检测到旧版「身份证复印件盖公章份数」列（线上表单已于"
            "2026-12-11 移除该字段），请改用新版模板核对文件类型",
        ]

    def test_blank_doc_type_cell_defaults_with_warning(self, tmp_path: Path):
        path = tmp_path / "blank.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["序号", "派遣员工姓名", "文件类型", "合同份数", "用印主体"])
        ws.append([1, "李四", None, 2, "彩虹公司合同章"])
        wb.save(path)
        sheet = parse_seal_contract_batch_excel(path)
        assert sheet.rows[0].doc_type_texts == ("劳动合同",)
        assert sheet.warnings == ["第2行文件类型为空，已默认「劳动合同」"]

    def test_unknown_doc_type_rejected(self, tmp_path: Path):
        path = tmp_path / "unknown.xlsx"
        _make_batch_xlsx(path, doc_types=["离职证明"])
        with pytest.raises(ValueError, match="文件类型无法识别"):
            parse_seal_contract_batch_excel(path)

    def test_unknown_entity_rejected(self, tmp_path: Path):
        path = tmp_path / "unknown.xlsx"
        _make_batch_xlsx(path, entity="海淀分公司")
        with pytest.raises(ValueError, match="用印主体无法识别"):
            parse_seal_contract_batch_excel(path)


# ── Blind-upload kind detection ──────────────────────────────────────

class TestDetectSealKind:
    """盲传识别：按表头列签名判定文件属于哪个流程（三者互斥）。"""

    def test_fixtures_detected(self, reseal_xlsx, term_xlsx, batch_xlsx):
        """term 夹具含「用章文件类型」列（新模板），仍识别为解除流程。"""
        assert detect_seal_kind(reseal_xlsx) == "seal_reseal"
        assert detect_seal_kind(term_xlsx) == "seal_terminate_cert"
        assert detect_seal_kind(batch_xlsx) == "seal_contract_batch"

    def test_multi_doc_types_detected(self, tmp_path: Path):
        path = tmp_path / "multi.xlsx"
        _make_term_xlsx(path, doc_types=["证明书", "告知书"])
        assert detect_seal_kind(path) == "seal_terminate_cert"

    def test_new_batch_template_detected_by_copies_header(self, tmp_path: Path):
        """2026-12-11 起新签模板与解除列签名相同，靠份数表头文字区分。"""
        path = tmp_path / "batch_new.xlsx"
        _make_batch_xlsx(path)  # 合同份数 + 文件类型列，与解除签名一致
        assert detect_seal_kind(path) == "seal_contract_batch"

    def test_legacy_batch_detected_by_id_copies(self, tmp_path: Path):
        """旧版批量表（身份证复印件盖公章份数列）仍识别为新签/续签。"""
        path = tmp_path / "batch_legacy.xlsx"
        _make_batch_xlsx(path, legacy=True)
        assert detect_seal_kind(path) == "seal_contract_batch"

    def test_shipped_templates_detected(self):
        assert detect_seal_kind(RESEAL_TEMPLATE) == "seal_reseal"
        assert detect_seal_kind(TERM_TEMPLATE) == "seal_terminate_cert"
        assert detect_seal_kind(BATCH_TEMPLATE) == "seal_contract_batch"

    def test_legacy_headers_detected(self, tmp_path: Path):
        """旧表头（印章类型/签约主体）同样可识别。"""
        path = tmp_path / "legacy_term.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["序号", "派遣员工姓名", "证明份数", "印章类型"])
        ws.append([1, "李四", 4, "彩虹公司公章"])
        wb.save(path)
        assert detect_seal_kind(path) == "seal_terminate_cert"

    def test_preamble_row_above_header(self, tmp_path: Path):
        path = tmp_path / "preamble.xlsx"
        _make_reseal_xlsx(path, preamble=True)
        assert detect_seal_kind(path) == "seal_reseal"

    def test_partial_columns_still_detected(self, tmp_path: Path):
        """识别只需列签名；缺列的文件由解析器按必需列报错。"""
        path = tmp_path / "partial.xlsx"
        _make_reseal_xlsx(path, omit="合同结束时间")
        assert detect_seal_kind(path) == "seal_reseal"
        with pytest.raises(ValueError, match="未找到表头行"):
            parse_seal_reseal_excel(path)

    def test_unrecognized_returns_none(self, tmp_path: Path):
        """无用章特征列（如普通费用表）返回 None。"""
        path = tmp_path / "other.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["姓名", "金额一", "金额二"])
        ws.append(["李四", 100, 200])
        wb.save(path)
        assert detect_seal_kind(path) is None


# ── 审批类型选择器跟随盲传识别 ────────────────────────────────────────

class TestUniformDetectedKind:
    """全部文件识别为同一流程且与所选类型不同时，选择器跟随切换。"""

    def _fn(self):
        from app.app import _uniform_detected_kind

        return _uniform_detected_kind

    def test_uniform_mismatch_switches(self):
        items = [{"kind": "seal_terminate_cert"}, {"kind": "seal_terminate_cert"}]
        assert self._fn()(items, "seal_contract_batch") == "seal_terminate_cert"

    def test_single_file_mismatch_switches(self):
        assert self._fn()([{"kind": "seal_contract_batch"}], "seal_terminate_cert") == (
            "seal_contract_batch"
        )

    def test_same_as_selected_no_switch(self):
        assert (
            self._fn()([{"kind": "seal_contract_batch"}], "seal_contract_batch") is None
        )

    def test_mixed_kinds_no_switch(self):
        items = [{"kind": "seal_contract_batch"}, {"kind": "seal_terminate_cert"}]
        assert self._fn()(items, "seal_contract_batch") is None

    def test_unrecognized_keeps_selected_kind_no_switch(self):
        """识别失败的文件保持所选类型 → 视为混传，不切换。"""
        items = [{"kind": "seal_contract_batch"}, {"kind": "seal_terminate_cert"}]
        assert self._fn()(items, "seal_terminate_cert") is None

    def test_non_seal_items_no_switch(self):
        assert self._fn()([{"kind": "bonus"}, {"kind": "meal2"}], "bonus") is None

    def test_empty_items_no_switch(self):
        assert self._fn()([], "seal_contract_batch") is None


class TestHiddenKindGating:
    """已下线流程（补签 2026-12-11 隐藏）不得出现在界面或参与切换。"""

    def test_reseal_flag_off(self):
        from app.app import KIND_ENABLED_FLAGS

        assert KIND_ENABLED_FLAGS["seal_reseal"] is False
        assert KIND_ENABLED_FLAGS["seal_contract_batch"] is True
        assert KIND_ENABLED_FLAGS["seal_terminate_cert"] is True

    def test_reseal_not_in_visible_options(self):
        from app.app import visible_kind_options

        kinds = [k for _, k in visible_kind_options()]
        assert "seal_reseal" not in kinds
        assert kinds == ["seal_contract_batch", "seal_terminate_cert"]

    def test_hidden_kind_never_switches(self):
        """统一识别为隐藏流程时返回 None——选择器没有该选项。"""
        from app.app import _uniform_detected_kind

        items = [{"kind": "seal_reseal"}, {"kind": "seal_reseal"}]
        assert _uniform_detected_kind(items, "seal_contract_batch") is None

    def test_hidden_mixed_visible_switches_to_visible_remainder(self):
        """隐藏流程不参与判定：其余可见流程统一时仍可切换。

        （实际上传路径中含隐藏文件的批次已整批拒收，本用例仅兜底
        验证隐藏 kind 不会成为切换目标。）
        """
        from app.app import _uniform_detected_kind

        items = [{"kind": "seal_reseal"}, {"kind": "seal_terminate_cert"}]
        assert _uniform_detected_kind(items, "seal_contract_batch") == (
            "seal_terminate_cert"
        )


# ── 附件锁定 / 清空 / 路由展示 ────────────────────────────────────────

class TestAttachmentLock:
    """有附件即锁定审批类型选择器；锁定流程取唯一识别流程。"""

    def _fn(self):
        from app.app import _attachment_lock

        return _attachment_lock

    def test_no_items_unlocked(self):
        assert self._fn()([]) == (False, None)

    def test_uniform_items_locked_to_kind(self):
        items = [{"kind": "seal_reseal", "status": "pending"}]
        assert self._fn()(items) == (True, "seal_reseal")

    def test_error_items_excluded_from_kind(self):
        items = [{"kind": "seal_reseal", "status": "error"}]
        assert self._fn()(items) == (True, None)

    def test_mixed_kinds_locked_without_kind(self):
        items = [
            {"kind": "seal_reseal", "status": "pending"},
            {"kind": "seal_terminate_cert", "status": "pending"},
        ]
        assert self._fn()(items) == (True, None)


class TestClearAttachments:
    def test_clears_items_and_bumps_generation(self):
        import streamlit as st

        from app.app import _clear_attachments

        st.session_state.batch_items = [{"tmp_path": None, "kind": "seal_reseal"}]
        st.session_state.uploader_generation = 3
        _clear_attachments()
        assert st.session_state.batch_items == []
        assert st.session_state.uploader_generation == 4


class TestSealRoutingSummary:
    def _fn(self):
        from app.app import _seal_routing_summary

        return _seal_routing_summary

    def test_groups_by_flow_label(self):
        items = [
            {"kind": "seal_reseal", "status": "pending", "filename": "a.xlsx"},
            {"kind": "seal_reseal", "status": "success", "filename": "b.xlsx"},
        ]
        assert self._fn()(items) == {"补签派遣员工合同用章申请": ["a.xlsx", "b.xlsx"]}

    def test_error_items_excluded(self):
        items = [{"kind": "seal_reseal", "status": "error", "filename": "a.xlsx"}]
        assert self._fn()(items) == {}

    def test_non_seal_excluded(self):
        items = [{"kind": "bonus", "status": "pending", "filename": "a.xlsx"}]
        assert self._fn()(items) == {}

    def test_mixed_flows(self):
        items = [
            {"kind": "seal_reseal", "status": "pending", "filename": "a.xlsx"},
            {
                "kind": "seal_terminate_cert",
                "status": "pending",
                "filename": "b.xlsx",
            },
        ]
        assert self._fn()(items) == {
            "补签派遣员工合同用章申请": ["a.xlsx"],
            "解除（终止）劳动合同证明书用印申请": ["b.xlsx"],
        }


class TestManualSwitchClearsUploader:
    """手动切换审批类型：上传控件换代数 +1（等效清空附件）。

    file_uploader key 只读无法直接清空，靠换 key 重建实现；
    盲传自动切换不改代数（文件保留）。AppTest 走真实 app.py。
    """

    APP_PATH = Path(__file__).resolve().parent.parent / "app" / "app.py"

    def _login(self, at):
        at.session_state["logged_in"] = True
        at.session_state["open_id"] = "ou_test"
        at.session_state["user_name"] = "测试"
        at.session_state["name_lookup_failed"] = False

    def test_manual_switch_bumps_generation(self, monkeypatch):
        from streamlit.testing.v1 import AppTest

        # 置空凭证：.env 已在导入时加载，但 load_dotenv 不覆盖已有环境变量，
        # 侧边栏走「缺凭证」分支，避免测试发起真实网络请求。
        monkeypatch.setenv("FEISHU_APP_ID", "")
        monkeypatch.setenv("FEISHU_APP_SECRET", "")

        at = AppTest.from_file(str(self.APP_PATH), default_timeout=30)
        at.run()
        assert not at.exception
        self._login(at)
        at.run()

        gen0 = at.session_state["uploader_generation"]
        at.radio[0].set_value("解除（终止）劳动合同证明书用印申请").run()
        assert not at.exception
        assert at.session_state["uploader_generation"] == gen0 + 1
        assert at.radio[0].value == "解除（终止）劳动合同证明书用印申请"

    def test_switch_rerun_stable_no_crash(self, monkeypatch):
        from streamlit.testing.v1 import AppTest

        monkeypatch.setenv("FEISHU_APP_ID", "")
        monkeypatch.setenv("FEISHU_APP_SECRET", "")

        at = AppTest.from_file(str(self.APP_PATH), default_timeout=30)
        at.run()
        self._login(at)
        at.run()
        # 补签已下线（不在选项里），改用在选的解除流程验证切换稳定性
        at.radio[0].set_value("解除（终止）劳动合同证明书用印申请").run()
        at.run()
        assert not at.exception


# ── Option value resolution ──────────────────────────────────────────

class TestResolveSealOptionValue:
    def test_all_flow_suffixes(self):
        """各流程选项文本（主体名+本流程后缀）均可解析。"""
        for suffix in ("合同章", "公章", "合同章或公章"):
            for entity, value in SEAL_ENTITY_OPTION_VALUES.items():
                assert resolve_seal_option_value(f"{entity}{suffix}", suffix) == value

    def test_bare_entity_and_cross_suffix_tolerant(self):
        """省略后缀、后缀写错（跨流程）均按主体名解析。"""
        value = SEAL_ENTITY_OPTION_VALUES["彩虹公司"]
        assert resolve_seal_option_value("彩虹公司", "合同章") == value
        assert resolve_seal_option_value("彩虹公司公章", "合同章") == value
        assert resolve_seal_option_value("彩虹公司合同章", "公章") == value

    def test_double_suffix_2026_12_14(self):
        """新签/续签流程选项文本「合同章或公章」（2026-12-14 线上改）
        及其简写「合同章」「公章」均可解析。"""
        value = SEAL_ENTITY_OPTION_VALUES["吉林分公司"]
        assert resolve_seal_option_value("吉林分公司合同章或公章", "合同章或公章") == value
        assert resolve_seal_option_value("吉林分公司合同章", "合同章或公章") == value
        assert resolve_seal_option_value("吉林分公司公章", "合同章或公章") == value
        assert resolve_seal_option_value("吉林分公司", "合同章或公章") == value

    def test_whitespace_tolerant(self):
        assert (
            resolve_seal_option_value(" 彩虹公司公章 ", "公章")
            == SEAL_ENTITY_OPTION_VALUES["彩虹公司"]
        )

    def test_error_lists_allowed(self):
        with pytest.raises(ValueError, match="公主岭分公司公章"):
            resolve_seal_option_value("不存在公章", "公章")

    def test_label_helper(self):
        assert seal_option_labels("公章") == [
            f"{entity}公章" for entity in SEAL_ENTITY_OPTION_VALUES
        ]
        assert seal_option_labels("合同章") == [
            f"{entity}合同章" for entity in SEAL_ENTITY_OPTION_VALUES
        ]
        assert seal_option_labels("合同章或公章") == [
            f"{entity}合同章或公章" for entity in SEAL_ENTITY_OPTION_VALUES
        ]


class TestResolveSealDocTypeTexts:
    """用章文件类型（checkboxV2 多选）单元格文本解析。"""

    def test_canonical_texts(self):
        for text in SEAL_DOC_TYPE_OPTION_VALUES:
            assert resolve_seal_doc_type_texts(text) == [text]

    def test_common_aliases(self):
        assert resolve_seal_doc_type_texts("证明书") == [
            "解除（终止）劳动合同证明书"
        ]
        assert resolve_seal_doc_type_texts("告知书") == ["解除劳动合同告知书"]
        assert resolve_seal_doc_type_texts("经济补偿协议") == ["经济补偿协议书"]
        assert resolve_seal_doc_type_texts("补偿协议书") == ["经济补偿协议书"]
        # 全角括号写成半角、缺「（终止）」均兼容
        assert resolve_seal_doc_type_texts("解除(终止)劳动合同证明书") == [
            "解除（终止）劳动合同证明书"
        ]
        assert resolve_seal_doc_type_texts("解除劳动合同证明书") == [
            "解除（终止）劳动合同证明书"
        ]

    def test_new_options_2026_12_14(self):
        """2026-12-14 新增：解除劳务合同协议书 / 离职前工资明细。"""
        assert resolve_seal_doc_type_texts("劳务协议") == ["解除劳务合同协议书"]
        assert resolve_seal_doc_type_texts("劳务合同") == ["解除劳务合同协议书"]
        assert resolve_seal_doc_type_texts("离职工资") == ["离职前工资明细"]
        assert resolve_seal_doc_type_texts("工资明细") == ["离职前工资明细"]
        # 新增解除劳务合同协议书后「协议书」命中 2 个 → 拒绝
        with pytest.raises(ValueError, match="用章文件类型无法识别"):
            resolve_seal_doc_type_texts("协议书")

    def test_multi_value_separators(self):
        assert resolve_seal_doc_type_texts("证明书、告知书") == [
            "解除（终止）劳动合同证明书",
            "解除劳动合同告知书",
        ]
        assert resolve_seal_doc_type_texts("证明书，补偿协议") == [
            "解除（终止）劳动合同证明书",
            "经济补偿协议书",
        ]
        assert resolve_seal_doc_type_texts("证明书/告知书＋经济补偿协议") == [
            "解除（终止）劳动合同证明书",
            "解除劳动合同告知书",
            "经济补偿协议书",
        ]

    def test_whitespace_and_dedup(self):
        assert resolve_seal_doc_type_texts(" 证明书 、 告知书 ") == [
            "解除（终止）劳动合同证明书",
            "解除劳动合同告知书",
        ]
        assert resolve_seal_doc_type_texts("证明书、解除（终止）劳动合同证明书") == [
            "解除（终止）劳动合同证明书"
        ]

    def test_unknown_rejected_listing_options(self):
        with pytest.raises(ValueError, match="经济补偿协议书"):
            resolve_seal_doc_type_texts("离职证明")

    def test_ambiguous_rejected(self):
        # 单字「书」同时命中三个选项 → 无法唯一确定，拒绝
        with pytest.raises(ValueError, match="用章文件类型无法识别"):
            resolve_seal_doc_type_texts("书")

    def test_empty_rejected(self):
        with pytest.raises(ValueError, match="用章文件类型为空"):
            resolve_seal_doc_type_texts("、")


class TestResolveSealContractDocTypeTexts:
    """新签/续签流程「文件类型」（独立选项集，2026-12-11 新增）。"""

    def test_canonical_texts(self):
        for text in SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES:
            assert resolve_seal_doc_type_texts(
                text, SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES
            ) == [text]

    def test_shorthand_fallback(self):
        # 简写无别名表，靠唯一包含匹配兜底
        assert resolve_seal_doc_type_texts("身份证", SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES) == [
            "身份证复印件"
        ]
        assert resolve_seal_doc_type_texts("岗位", SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES) == [
            "岗位清单"
        ]
        # 2026-12-14 新增选项：劳务合同 / 超龄用工合同
        assert resolve_seal_doc_type_texts("劳务合同", SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES) == [
            "劳务合同"
        ]
        assert resolve_seal_doc_type_texts("超龄", SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES) == [
            "超龄用工合同"
        ]

    def test_shorthand_ambiguous_after_new_options(self):
        # 「合同」自 2026-12-14 起同时命中 劳动合同/劳务合同/超龄用工合同
        # 三个选项 → 无法唯一确定，拒绝
        with pytest.raises(ValueError, match="文件类型无法识别"):
            resolve_seal_doc_type_texts("合同", SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES)

    def test_multi_value_and_dedup(self):
        assert resolve_seal_doc_type_texts(
            "劳动合同、身份证复印件", SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES
        ) == ["劳动合同", "身份证复印件"]
        assert resolve_seal_doc_type_texts(
            "身份证复印件、劳动合同", SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES
        ) == ["身份证复印件", "劳动合同"]
        assert resolve_seal_doc_type_texts(
            "劳动合同/劳动合同", SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES
        ) == ["劳动合同"]

    def test_terminate_aliases_do_not_leak(self):
        # 解除流程的简写别名（证明书等）对新签选项集无效
        with pytest.raises(ValueError, match="文件类型无法识别"):
            resolve_seal_doc_type_texts("证明书", SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES)

    def test_unknown_rejected(self):
        with pytest.raises(ValueError, match="文件类型无法识别"):
            resolve_seal_doc_type_texts("离职证明", SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES)

    def test_empty_rejected(self):
        with pytest.raises(ValueError, match="文件类型为空"):
            resolve_seal_doc_type_texts("、", SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES)


# ── Form builders ────────────────────────────────────────────────────

class TestBuildSealReseal:
    def test_structure(self, reseal_xlsx: Path):
        sheet = parse_seal_reseal_excel(reseal_xlsx)
        widgets = build_seal_reseal_form_widgets(sheet, file_code="FAKE")
        assert [w["id"] for w in widgets] == [
            SEAL_REASON, SEAL_DETAIL_LIST, SEAL_REMARK, SEAL_ATTACHMENT,
        ]
        assert widgets[0]["type"] == "textarea"
        assert widgets[0]["value"] == sheet.reason
        assert widgets[2]["value"] == sheet.remark
        assert widgets[3]["value"] == ["FAKE"]
        # 无标题控件
        assert all(w["id"] != "widget17811628753290001" for w in widgets)

        row = widgets[1]["value"][0]
        assert [c["id"] for c in row] == [
            SEAL_ROW_NAME, SEAL_ROW_DATE_INTERVAL, SEAL_ROW_COPIES,
            SEAL_ROW_OPTION, SEAL_ROW_REASON,
        ]
        interval = row[1]
        assert interval["type"] == "dateInterval"
        assert interval["value"] == {
            "start": "2026-01-01T00:00:00+08:00",
            "end": "2026-12-31T00:00:00+08:00",
            "interval": 364.0,
        }
        assert row[2]["type"] == "number"
        assert row[2]["value"] == 1
        assert row[3]["type"] == "radioV2"
        assert row[3]["value"] == SEAL_ENTITY_OPTION_VALUES["彩虹公司"]
        assert row[4]["value"] == "合同到期未及时续签，现补签"
        json.dumps(widgets, ensure_ascii=False)

    def test_reason_remark_override(self, reseal_xlsx: Path):
        sheet = parse_seal_reseal_excel(reseal_xlsx)
        widgets = build_seal_reseal_form_widgets(
            sheet, file_code="FAKE", reason="改后事由", remark="改后备注"
        )
        assert widgets[0]["value"] == "改后事由"
        assert widgets[2]["value"] == "改后备注"


class TestBuildSealTerminateCert:
    def test_structure(self, term_xlsx: Path):
        """2026-12-02 起明细行 4 个子控件：姓名→用章文件类型→份数→主体。"""
        sheet = parse_seal_terminate_cert_excel(term_xlsx)
        widgets = build_seal_terminate_cert_form_widgets(sheet, file_code="FAKE")
        assert [w["id"] for w in widgets] == [
            SEAL_REASON, SEAL_DETAIL_LIST, SEAL_REMARK, SEAL_ATTACHMENT,
        ]
        row = widgets[1]["value"][0]
        assert [c["id"] for c in row] == [
            SEAL_ROW_NAME, SEAL_ROW_DOC_TYPES, SEAL_ROW_COPIES, SEAL_ROW_OPTION,
        ]
        doc_types = row[1]
        assert doc_types["type"] == "checkboxV2"
        # checkboxV2 传选项 value 列表
        assert doc_types["value"] == [
            SEAL_DOC_TYPE_OPTION_VALUES["解除（终止）劳动合同证明书"]
        ]
        assert row[2]["value"] == 2
        assert row[3]["value"] == SEAL_ENTITY_OPTION_VALUES["吉林分公司"]
        assert SEAL_ROW_DATE_INTERVAL not in [c["id"] for c in row]
        json.dumps(widgets, ensure_ascii=False)

    def test_multi_doc_types_value_order(self, tmp_path: Path):
        """多选按 Excel 出现顺序生成 value 列表。"""
        path = tmp_path / "multi.xlsx"
        _make_term_xlsx(path, doc_types=["告知书", "证明书"])
        sheet = parse_seal_terminate_cert_excel(path)
        widgets = build_seal_terminate_cert_form_widgets(sheet, file_code="FAKE")
        value = widgets[1]["value"][0][1]["value"]
        assert value == [
            SEAL_DOC_TYPE_OPTION_VALUES["解除劳动合同告知书"],
            SEAL_DOC_TYPE_OPTION_VALUES["解除（终止）劳动合同证明书"],
        ]

    def test_new_options_value_2026_12_14(self, tmp_path: Path):
        """2026-12-14 新增选项的选项 value 正确进表单。"""
        path = tmp_path / "new_options.xlsx"
        _make_term_xlsx(path, doc_types=["劳务合同", "工资明细"])
        sheet = parse_seal_terminate_cert_excel(path)
        widgets = build_seal_terminate_cert_form_widgets(sheet, file_code="FAKE")
        value = widgets[1]["value"][0][1]["value"]
        assert value == [
            SEAL_DOC_TYPE_OPTION_VALUES["解除劳务合同协议书"],
            SEAL_DOC_TYPE_OPTION_VALUES["离职前工资明细"],
        ]


class TestBuildSealContractBatch:
    def test_structure(self, batch_xlsx: Path):
        sheet = parse_seal_contract_batch_excel(batch_xlsx)
        widgets = build_seal_contract_batch_form_widgets(sheet, file_code="FAKE")
        row = widgets[1]["value"][0]
        assert [c["id"] for c in row] == [
            SEAL_ROW_NAME, SEAL_ROW_CONTRACT_DOC_TYPES, SEAL_ROW_COPIES,
            SEAL_ROW_OPTION,
        ]
        # 文件类型在表单中是 checkboxV2 多选控件，value 为选项 value 列表
        assert row[1]["type"] == "checkboxV2"
        assert row[1]["value"] == [
            SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES["劳动合同"]
        ]
        assert row[2]["value"] == 2
        assert row[3]["value"] == SEAL_ENTITY_OPTION_VALUES["彩虹公司"]
        json.dumps(widgets, ensure_ascii=False)

    def test_new_options_value_2026_12_14(self, tmp_path: Path):
        """2026-12-14 新增选项的选项 value 正确进表单。"""
        path = tmp_path / "new_options.xlsx"
        _make_batch_xlsx(path, doc_types=["劳务合同", "超龄用工合同"])
        sheet = parse_seal_contract_batch_excel(path)
        widgets = build_seal_contract_batch_form_widgets(sheet, file_code="FAKE")
        value = widgets[1]["value"][0][1]["value"]
        assert value == [
            SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES["劳务合同"],
            SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES["超龄用工合同"],
        ]

    def test_multi_doc_types_value_order(self, tmp_path: Path):
        """多选按 Excel 出现顺序生成 value 列表。"""
        path = tmp_path / "multi.xlsx"
        _make_batch_xlsx(path, doc_types=["身份证复印件", "劳动合同"])
        sheet = parse_seal_contract_batch_excel(path)
        widgets = build_seal_contract_batch_form_widgets(sheet, file_code="FAKE")
        value = widgets[1]["value"][0][1]["value"]
        assert value == [
            SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES["身份证复印件"],
            SEAL_CONTRACT_DOC_TYPE_OPTION_VALUES["劳动合同"],
        ]


# ── Shipped templates ────────────────────────────────────────────────

class TestShippedSealTemplates:
    def test_templates_exist(self):
        for p in (RESEAL_TEMPLATE, TERM_TEMPLATE, BATCH_TEMPLATE):
            assert p.exists(), f"Missing: {p}"

    def test_reseal_template_parses_cleanly(self):
        sheet = parse_seal_reseal_excel(RESEAL_TEMPLATE)
        assert len(sheet.rows) == 5
        assert sheet.total_copies == 20  # 5 行 × 默认 4 份
        assert all(r.copies == 4 for r in sheet.rows)
        assert sheet.reason == "补签派遣员工合同用章，共5人，合同份数合计20份"
        assert sheet.remark == ""
        assert sheet.warnings == []

    def test_term_template_parses_cleanly(self):
        sheet = parse_seal_terminate_cert_excel(TERM_TEMPLATE)
        assert len(sheet.rows) == 5
        assert sheet.total_copies == 20  # 5 行 × 默认 4 份
        assert all(r.copies == 4 for r in sheet.rows)
        # 前 3 行仅证明书，第 4 行演示多选（告知书+经济补偿协议书），
        # 第 5 行演示 2026-12-14 新增选项（解除劳务合同协议书+离职前工资明细）
        assert all(
            "解除（终止）劳动合同证明书" in r.doc_type_texts for r in sheet.rows[:3]
        )
        assert sheet.rows[3].doc_type_texts == (
            "解除劳动合同告知书",
            "经济补偿协议书",
        )
        assert sheet.rows[4].doc_type_texts == (
            "解除劳务合同协议书",
            "离职前工资明细",
        )
        # 含非证明书文件类型 → 事由改用通用文案
        assert sheet.reason == "解除（终止）劳动合同文件用印，共5人，文件份数合计20份"
        assert sheet.warnings == []

    def test_batch_template_parses_cleanly(self):
        sheet = parse_seal_contract_batch_excel(BATCH_TEMPLATE)
        assert len(sheet.rows) == 6
        assert sheet.total_copies == 24  # 6 行 × 默认 4 份
        assert all(r.copies == 4 for r in sheet.rows)
        # 前 4 行仅劳动合同，第 5 行演示多选（劳动合同+身份证复印件），
        # 第 6 行演示 2026-12-14 新增选项（劳务合同+超龄用工合同）
        assert all(r.doc_type_texts == ("劳动合同",) for r in sheet.rows[:4])
        assert sheet.rows[4].doc_type_texts == ("劳动合同", "身份证复印件")
        assert sheet.rows[5].doc_type_texts == ("劳务合同", "超龄用工合同")
        # 含非劳动合同文件类型 → 事由改用通用文案（2026-12-14 起同解除流程）
        assert sheet.reason == "新签/续签派遣员工合同文件批量用章用印，共6人，合同份数合计24份"
        assert sheet.warnings == []

    def test_templates_no_real_pii(self):
        for parser, path in [
            (parse_seal_reseal_excel, RESEAL_TEMPLATE),
            (parse_seal_terminate_cert_excel, TERM_TEMPLATE),
            (parse_seal_contract_batch_excel, BATCH_TEMPLATE),
        ]:
            sheet = parser(path)
            for row in sheet.rows:
                assert row.name in FAKE_NAMES, f"Real name leaked: {row.name}"

    def test_builders_accept_templates(self):
        cases = [
            (build_seal_reseal_form_widgets, parse_seal_reseal_excel, RESEAL_TEMPLATE, SEAL_ROW_DATE_INTERVAL),
            (build_seal_terminate_cert_form_widgets, parse_seal_terminate_cert_excel, TERM_TEMPLATE, SEAL_ROW_DOC_TYPES),
            (build_seal_contract_batch_form_widgets, parse_seal_contract_batch_excel, BATCH_TEMPLATE, SEAL_ROW_CONTRACT_DOC_TYPES),
        ]
        for builder, parser, path, extra_id in cases:
            widgets = builder(parser(path), file_code="fake_code")
            assert len(widgets) == 4
            detail = widgets[1]["value"]
            if extra_id:
                assert extra_id in [c["id"] for c in detail[0]]
            json.dumps(widgets, ensure_ascii=False)
