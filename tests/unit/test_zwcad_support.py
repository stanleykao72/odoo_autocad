# -*- coding: utf-8 -*-
"""
ZWCAD / AutoCAD 雙相容 COM 支援測試（TDD）。

驗證：
1. detect_autocad_versions() 同時偵測 ZWCAD 與 AutoCAD，預設項目為自動偵測
2. connect_autocad() 在 auto 模式下優先連 ZWCAD，未啟動時自動回退 AutoCAD
3. 指定特定 ProgID（ZWCAD.Application.2026 / AutoCAD.Application.19）時只連該目標，不混連
4. cad_name 屬性依實際連線結果回報 "ZWCAD" / "AutoCAD"
5. Dispatcher 預設為自動偵測並正確轉發 cad_name 與版本切換
6. add_dimension(radial / diameter) 第 3 參數傳 float (LeaderLength) 而非 3D 點 VARIANT
"""
from unittest.mock import MagicMock, patch
import pytest


@pytest.fixture(autouse=True)
def mock_com_handles():
    import utility.util_autocad as ua
    with patch.object(ua, 'pythoncom', MagicMock()) as mock_pythoncom, \
            patch.object(ua, 'client', MagicMock()) as mock_client, \
            patch.object(ua, 'time', MagicMock()):
        mock_pythoncom.com_error = type('com_error', (Exception,), {})
        yield mock_pythoncom, mock_client


def _make_working_raw(mock_client, app_name="ZWCAD", doc_name="test.dwg"):
    raw = MagicMock()
    idisp = MagicMock()
    doc_idisp = MagicMock()
    raw.QueryInterface.return_value = idisp
    idisp.GetIDsOfNames.return_value = 1
    idisp.Invoke.return_value = doc_idisp

    app = MagicMock()
    app.Name = app_name
    doc = MagicMock()
    doc.Name = doc_name
    doc.FullName = f"C:\\drawings\\{doc_name}"
    layout = MagicMock()
    layout.Name = "P-01"
    doc.ActiveLayout = layout
    doc.Layouts = [layout]

    def _dispatch_side_effect(obj):
        return app if obj is idisp else doc

    mock_client.Dispatch.side_effect = _dispatch_side_effect
    return raw, app, doc


class TestDetectVersions:
    def test_detects_both_zwcad_and_autocad(self):
        """登錄檔同時存在 ZWCAD 2026 與 AutoCAD 2014 時皆應列出，且首項為自動偵測"""
        from utility.util_autocad import detect_autocad_versions, AUTO_DETECT_PROGID

        installed = {
            "ZWCAD.Application.2026\\CLSID",
            "AutoCAD.Application.19\\CLSID",
        }

        def fake_open_key(root, subkey):
            if subkey in installed:
                return MagicMock()
            raise FileNotFoundError(subkey)

        with patch("winreg.OpenKey", side_effect=fake_open_key), \
                patch("winreg.CloseKey"):
            versions = detect_autocad_versions()

        assert versions[0]["progid"] == AUTO_DETECT_PROGID
        progids = [v["progid"] for v in versions]
        assert "ZWCAD.Application.2026" in progids
        assert "AutoCAD.Application.19" in progids
        # ZWCAD 應排在 AutoCAD 之前
        assert progids.index("ZWCAD.Application.2026") < progids.index("AutoCAD.Application.19")

    def test_detects_only_zwcad(self):
        from utility.util_autocad import detect_autocad_versions, AUTO_DETECT_PROGID

        def fake_open_key(root, subkey):
            if subkey == "ZWCAD.Application.2026\\CLSID":
                return MagicMock()
            raise FileNotFoundError(subkey)

        with patch("winreg.OpenKey", side_effect=fake_open_key), \
                patch("winreg.CloseKey"):
            versions = detect_autocad_versions()

        progids = [v["progid"] for v in versions]
        assert progids == [AUTO_DETECT_PROGID, "ZWCAD.Application.2026"]
        assert versions[1]["name"] == "ZWCAD 2026"
        assert versions[1]["vendor"] == "zwcad"

    def test_detects_only_autocad(self):
        from utility.util_autocad import detect_autocad_versions, AUTO_DETECT_PROGID

        def fake_open_key(root, subkey):
            if subkey == "AutoCAD.Application.24\\CLSID":
                return MagicMock()
            raise FileNotFoundError(subkey)

        with patch("winreg.OpenKey", side_effect=fake_open_key), \
                patch("winreg.CloseKey"):
            versions = detect_autocad_versions()

        progids = [v["progid"] for v in versions]
        assert progids == [AUTO_DETECT_PROGID, "AutoCAD.Application.24"]
        assert versions[1]["vendor"] == "autocad"

    def test_detects_none_still_returns_auto(self):
        from utility.util_autocad import detect_autocad_versions, AUTO_DETECT_PROGID

        with patch("winreg.OpenKey", side_effect=FileNotFoundError):
            versions = detect_autocad_versions()

        assert len(versions) == 1
        assert versions[0]["progid"] == AUTO_DETECT_PROGID


class TestDualCadConnection:
    def test_default_progid_is_auto(self, mock_odoo_util, mock_log_util):
        from utility.util_autocad import UtilAutoCAD, AUTO_DETECT_PROGID
        util = UtilAutoCAD(mock_odoo_util, mock_log_util)
        assert util.autocad_progid == AUTO_DETECT_PROGID

    def test_auto_connects_zwcad_first(self, mock_odoo_util, mock_log_util, mock_com_handles):
        """auto 模式下若 ZWCAD 執行中，優先連接 ZWCAD"""
        mock_pythoncom, mock_client = mock_com_handles
        raw, _, _ = _make_working_raw(mock_client, app_name="ZWCAD")

        called = []

        def fake_get_active(progid):
            called.append(progid)
            if progid == "ZWCAD.Application":
                return raw
            raise mock_pythoncom.com_error(-2147221021, "unavailable")

        mock_pythoncom.GetActiveObject.side_effect = fake_get_active

        from utility.util_autocad import UtilAutoCAD
        util = UtilAutoCAD(mock_odoo_util, mock_log_util)
        util.process_pr_no = MagicMock()
        util.connect_autocad(MagicMock())

        assert called == ["ZWCAD.Application"]
        assert util.connected_autocad() is True
        assert util.cad_name == "ZWCAD"
        assert util.connected_progid == "ZWCAD.Application"

    def test_auto_falls_back_to_autocad_when_zwcad_not_running(
        self, mock_odoo_util, mock_log_util, mock_com_handles
    ):
        """auto 模式下 ZWCAD 未啟動時，自動回退連接 AutoCAD"""
        mock_pythoncom, mock_client = mock_com_handles
        raw, _, _ = _make_working_raw(mock_client, app_name="AutoCAD")

        called = []

        def fake_get_active(progid):
            called.append(progid)
            if progid == "AutoCAD.Application":
                return raw
            raise mock_pythoncom.com_error(-2147221021, "unavailable")

        mock_pythoncom.GetActiveObject.side_effect = fake_get_active

        from utility.util_autocad import UtilAutoCAD
        util = UtilAutoCAD(mock_odoo_util, mock_log_util)
        util.process_pr_no = MagicMock()
        util.connect_autocad(MagicMock())

        assert called == ["ZWCAD.Application", "AutoCAD.Application"]
        assert util.connected_autocad() is True
        assert util.cad_name == "AutoCAD"
        assert util.connected_progid == "AutoCAD.Application"

    def test_explicit_zwcad_progid_does_not_fallback_to_autocad(
        self, mock_odoo_util, mock_log_util, mock_com_handles
    ):
        """使用者明確指定 ZWCAD.Application.2026 時，失敗不可偷連 AutoCAD"""
        mock_pythoncom, _ = mock_com_handles
        mock_pythoncom.GetActiveObject.side_effect = mock_pythoncom.com_error(
            -2147221021, "unavailable"
        )

        from utility.util_autocad import UtilAutoCAD
        util = UtilAutoCAD(mock_odoo_util, mock_log_util)
        util.autocad_progid = "ZWCAD.Application.2026"
        util.connect_autocad(MagicMock())

        calls = [c.args[0] for c in mock_pythoncom.GetActiveObject.call_args_list]
        assert calls == ["ZWCAD.Application.2026"]
        assert util.connected_autocad() is False
        assert util.cad_name == "ZWCAD"

    def test_explicit_autocad_progid_does_not_try_zwcad(
        self, mock_odoo_util, mock_log_util, mock_com_handles
    ):
        """使用者明確指定 AutoCAD.Application.19 時，只嘗試 AutoCAD.Application.19"""
        mock_pythoncom, mock_client = mock_com_handles
        raw, _, _ = _make_working_raw(mock_client, app_name="AutoCAD")
        mock_pythoncom.GetActiveObject.return_value = raw

        from utility.util_autocad import UtilAutoCAD
        util = UtilAutoCAD(mock_odoo_util, mock_log_util)
        util.autocad_progid = "AutoCAD.Application.19"
        util.process_pr_no = MagicMock()
        util.connect_autocad(MagicMock())

        calls = [c.args[0] for c in mock_pythoncom.GetActiveObject.call_args_list]
        assert calls == ["AutoCAD.Application.19"]
        assert util.connected_autocad() is True
        assert util.cad_name == "AutoCAD"


class TestDispatcherDualCad:
    def test_dispatcher_default_progid_and_cad_name(self, mock_odoo_util, mock_log_util):
        from utility.util_autocad import AUTO_DETECT_PROGID
        from utility.util_autocad_dispatcher import UtilAutoCADDispatcher

        d = UtilAutoCADDispatcher(mock_odoo_util, mock_log_util, mode="com")
        assert d._com_progid == AUTO_DETECT_PROGID
        assert d._com_backend.autocad_progid == AUTO_DETECT_PROGID

        d.set_autocad_version(progid="ZWCAD.Application.2026")
        assert d._com_backend.autocad_progid == "ZWCAD.Application.2026"
        assert d.cad_name == "ZWCAD"


class TestDimensionLeaderLength:
    """迴歸測試：AddDimRadial / AddDimDiametric 第 3 參數必須是 float (LeaderLength)。

    ZWCAD 2026 TypeLib 與 VBA 指南皆定義為：
      AddDimRadial(Center, ChordPoint, LeaderLength: Double)
      AddDimDiametric(ChordPoint, FarChordPoint, LeaderLength: Double)
    舊版傳入 VARIANT 3D 點，在 ZWCAD 2026 實測直接拋 TypeError。
    """

    @pytest.fixture
    def connected_util(self, mock_odoo_util, mock_log_util):
        from utility.util_autocad import UtilAutoCAD
        util = UtilAutoCAD(mock_odoo_util, mock_log_util)
        util.acad = MagicMock()
        util.doc = MagicMock()
        layout = MagicMock()
        layout.Name = "P-01"
        util.doc.ActiveLayout = layout
        util._ensure_layer_exists = MagicMock()
        return util

    def test_radial_dimension_passes_float_leader_length(self, connected_util):
        connected_util.add_dimension(
            dimension_type="radial",
            definition_points=[[50, 50, 0], [75, 50, 0]],
            text_position=None,
            text_override=None,
            dim_style="Standard",
            layer="0",
            angle=0,
        )
        args = connected_util.doc.ActiveLayout.Block.AddDimRadial.call_args.args
        assert len(args) == 3
        assert isinstance(args[2], float), f"第 3 參數應為 float LeaderLength，實際為 {type(args[2])}"

    def test_radial_dimension_with_text_position_computes_leader_length(self, connected_util):
        connected_util.add_dimension(
            dimension_type="radial",
            definition_points=[[50, 50, 0], [75, 50, 0]],
            text_position=[85, 50, 0],
            text_override=None,
            dim_style="Standard",
            layer="0",
            angle=0,
        )
        args = connected_util.doc.ActiveLayout.Block.AddDimRadial.call_args.args
        assert isinstance(args[2], float)
        assert args[2] == pytest.approx(10.0)

    def test_diameter_dimension_passes_float_leader_length(self, connected_util):
        connected_util.add_dimension(
            dimension_type="diameter",
            definition_points=[[25, 50, 0], [75, 50, 0]],
            text_position=None,
            text_override=None,
            dim_style="Standard",
            layer="0",
            angle=0,
        )
        args = connected_util.doc.ActiveLayout.Block.AddDimDiametric.call_args.args
        assert len(args) == 3
        assert isinstance(args[2], float), f"第 3 參數應為 float LeaderLength，實際為 {type(args[2])}"
