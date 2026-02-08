\
# ui_app.py
# UDS TC Authoring Tool (GUI) - Dynamic form generation (Option B)
#
# Requirements:
#   python -m pip install PySide6 pyyaml openpyxl
#
# Place these files in the same folder:
#   - services.yaml
#   - models.py
#   - excel_loader.py
#   - excel_writer.py
#   - (optional) UDS_TC_Template_v3.xlsx (for Save New)
#
# Run:
#   python ui_app.py

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any, Dict, Optional

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QHBoxLayout, QVBoxLayout,
    QListWidget, QListWidgetItem, QLabel, QLineEdit, QPushButton,
    QFileDialog, QMessageBox, QComboBox, QCheckBox, QGroupBox,
    QFormLayout, QTextEdit, QSplitter, QScrollArea
)

# YAML loader
try:
    import yaml  # type: ignore
except Exception:
    yaml = None

from models import TestCase, TestCaseSet, RequestSpec, ExpectationSpec, TimingSpec, normalize_enum

# Optional integrations (enable if files exist in same folder)
try:
    from excel_loader import load_testcases_from_excel
except Exception:
    load_testcases_from_excel = None  # type: ignore

try:
    from excel_writer import write_all_to_new_excel, append_or_update_excel
except Exception:
    write_all_to_new_excel = None  # type: ignore
    append_or_update_excel = None  # type: ignore


def _msg(parent, title: str, text: str, icon=QMessageBox.Information):
    m = QMessageBox(parent)
    m.setWindowTitle(title)
    m.setText(text)
    m.setIcon(icon)
    m.exec()


def load_services_yaml(path: Path) -> Dict[str, Any]:
    if yaml is None:
        raise RuntimeError("PyYAML is not installed. Run: python -m pip install pyyaml")
    data = yaml.safe_load(path.read_text(encoding="utf-8"))
    if not isinstance(data, dict) or "services" not in data:
        raise ValueError("Invalid services.yaml (missing top-level 'services').")
    return data


def canonical_service_id(svc: str) -> str:
    s = str(svc).strip()
    if not s:
        return ""
    if s.lower().startswith("0x"):
        return "0x" + s[2:].upper()
    return s.upper()


class MainWindow(QMainWindow):
    def __init__(self, base_dir: Path):
        super().__init__()
        self.base_dir = base_dir
        self.setWindowTitle("UDS TC Authoring Tool (Option B - Dynamic Form)")
        # Compact styling to fit within one screen
        self.setStyleSheet("""
            QGroupBox { margin-top: 6px; }
            QGroupBox::title { subcontrol-origin: margin; left: 8px; padding: 0 4px; }
            QFormLayout { spacing: 4px; }
            QLabel { padding-top: 1px; padding-bottom: 1px; }
        """)
        self.resize(1100, 680)
        self.setMinimumSize(960, 620)

        self.services_path = base_dir / "services.yaml"
        self.template_xlsx_default = base_dir / "UDS_TC_Template_v3.xlsx"

        self.services_doc: Dict[str, Any] = {}
        self.tcs = TestCaseSet()
        self.loaded_excel_path: Optional[Path] = None
        self.selected_tc_id: Optional[str] = None

        # UI
        root = QWidget()
        self.setCentralWidget(root)
        root_layout = QVBoxLayout(root)

        splitter = QSplitter(Qt.Horizontal)
        root_layout.addWidget(splitter)
        splitter.setSizes([420, 680])

        # Left
        left = QWidget()
        left_layout = QVBoxLayout(left)
        splitter.addWidget(left)

        left_layout.addWidget(QLabel("Test Cases"))
        self.tc_list = QListWidget()
        self.tc_list.itemSelectionChanged.connect(self.on_tc_selected)
        left_layout.addWidget(self.tc_list)

        row1 = QHBoxLayout()
        self.btn_add = QPushButton("Add")
        self.btn_update = QPushButton("Update")
        self.btn_delete = QPushButton("Delete")
        self.btn_add.clicked.connect(self.on_add)
        self.btn_update.clicked.connect(self.on_update)
        self.btn_delete.clicked.connect(self.on_delete)
        row1.addWidget(self.btn_add)
        row1.addWidget(self.btn_update)
        row1.addWidget(self.btn_delete)
        left_layout.addLayout(row1)

        row2 = QHBoxLayout()
        self.btn_load = QPushButton("Load Excel")
        self.btn_save_new = QPushButton("Save New Excel")
        self.btn_append = QPushButton("Append/Update Excel")
        self.btn_load.clicked.connect(self.on_load_excel)
        self.btn_save_new.clicked.connect(self.on_save_new)
        self.btn_append.clicked.connect(self.on_append_save)
        row2.addWidget(self.btn_load)
        row2.addWidget(self.btn_save_new)
        row2.addWidget(self.btn_append)
        left_layout.addLayout(row2)

        left_layout.addWidget(QLabel("Log"))
        self.log = QTextEdit()
        self.log.setMinimumHeight(140)
        self.log.setMaximumHeight(200)
        self.log.setReadOnly(True)
        left_layout.addWidget(self.log, 1)

        # Right
        right = QWidget()
        right_layout = QVBoxLayout(right)
        splitter.addWidget(right)
        splitter.setStretchFactor(1, 2)

        top = QHBoxLayout()
        top.addWidget(QLabel("Service"))
        self.service_combo = QComboBox()
        self.service_combo.currentTextChanged.connect(self.on_service_changed)
        top.addWidget(self.service_combo, 1)
        right_layout.addLayout(top)

        self.form_container = QWidget()
        self.form_container_layout = QVBoxLayout(self.form_container)
        self.form_container_layout.setContentsMargins(0, 0, 0, 0)

        # Make the right-side form scrollable so the window stays within one screen.
        self.form_scroll = QScrollArea()
        self.form_scroll.setWidgetResizable(True)
        self.form_scroll.setFrameShape(QScrollArea.NoFrame)
        self.form_scroll.setWidget(self.form_container)
        right_layout.addWidget(self.form_scroll, 1)

        self.field_widgets: Dict[str, Any] = {}

        # These TC link fields should be selectable from loaded TC_IDs
        self.link_field_keys = {"PreCondition_TC_ID", "Followup_TC_ID", "Cleanup_TC_ID"}

        # Init
        self._load_services()
        self._populate_service_combo()
        self._build_form_for_service(self.service_combo.currentText() or "")
        self._update_io_buttons_availability()

    def _log(self, s: str):
        self.log.append(s)

    def _load_services(self):
        if not self.services_path.exists():
            raise FileNotFoundError(f"Missing services.yaml at: {self.services_path}")
        self.services_doc = load_services_yaml(self.services_path)
        self._log(f"Loaded services.yaml: {self.services_path}")

    def _populate_service_combo(self):
        self.service_combo.blockSignals(True)
        self.service_combo.clear()
        services = self.services_doc.get("services", {})
        svc_ids = sorted([canonical_service_id(k) for k in services.keys()])
        self.service_combo.addItems(svc_ids)
        self.service_combo.blockSignals(False)
        if svc_ids:
            self.service_combo.setCurrentText(svc_ids[0])

    def _get_service_def(self, service_id_ui: str) -> Dict[str, Any]:
        services = self.services_doc.get("services", {})
        candidates = [service_id_ui, service_id_ui.lower(), service_id_ui.replace("0X", "0x")]
        for c in candidates:
            if c in services:
                return services[c] or {}
        for k, v in services.items():
            if str(k).strip().lower() == str(service_id_ui).strip().lower():
                return v or {}
        return {}

    def _clear_form(self):
        while self.form_container_layout.count():
            item = self.form_container_layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.deleteLater()
        self.field_widgets.clear()

    def _add_field(self, form: QFormLayout, key: str, allowed: Optional[list], default: Any):
        label = QLabel(key)

        # TC link fields: choose from existing TC_IDs
        if key in getattr(self, "link_field_keys", set()):
            w = QComboBox()
            w.setEditable(True)
            w.addItem("")
            if default not in (None, ""):
                w.setCurrentText(str(default))

        elif key == "ENABLE":
            w = QCheckBox()
            w.setChecked(bool(default) if default != "" else True)
        elif allowed and isinstance(allowed, list):
            w = QComboBox()
            w.addItems([str(x) for x in allowed])
            if default not in (None, ""):
                idx = w.findText(str(default))
                if idx >= 0:
                    w.setCurrentIndex(idx)
                else:
                    w.setEditable(True)
                    w.setCurrentText(str(default))
        else:
            w = QLineEdit()
            if default not in (None, ""):
                w.setText(str(default))

        form.addRow(label, w)
        self.field_widgets[key] = w

        if key == "CONTROL_OPTION" and isinstance(w, QComboBox):
            w.currentTextChanged.connect(self._apply_subfunction_from_control_option)

    def _get_widget_value(self, key: str) -> Any:
        w = self.field_widgets.get(key)
        if w is None:
            return ""
        if isinstance(w, QLineEdit):
            return w.text().strip()
        if isinstance(w, QComboBox):
            return w.currentText().strip()
        if isinstance(w, QCheckBox):
            return w.isChecked()
        return ""

    def _set_widget_value(self, key: str, value: Any):
        w = self.field_widgets.get(key)
        if w is None:
            return
        if isinstance(w, QLineEdit):
            w.setText("" if value is None else str(value))
        elif isinstance(w, QComboBox):
            s = "" if value is None else str(value)
            idx = w.findText(s)
            if idx >= 0:
                w.setCurrentIndex(idx)
            else:
                w.setEditable(True)
                w.setCurrentText(s)
        elif isinstance(w, QCheckBox):
            w.setChecked(bool(value))

    def _build_form_for_service(self, service_id_ui: str):
        self._clear_form()
        svc_def = self._get_service_def(service_id_ui)

        common = self.services_doc.get("common", {}) or {}
        common_defaults = common.get("defaults", {}) or {}
        common_enums = common.get("enums", {}) or {}
        allowed = svc_def.get("allowed", {}) or {}
        defaults = svc_def.get("defaults", {}) or {}

        # --- Meta group ---
        gb_meta = QGroupBox("TC Meta")
        meta_form = QFormLayout(gb_meta)
        self._add_field(meta_form, "TC_ID", None, "")
        self._add_field(meta_form, "TC_TYPE", ["IMPLEMENTATION", "REGRESSION", "EXAMPLE"], "IMPLEMENTATION")
        self._add_field(meta_form, "TC_ROLE", ["TEST", "UTILITY", "NEGATIVE", "CLEANUP"], "TEST")
        self._add_field(meta_form, "ENABLE", None, True)
        self._add_field(meta_form, "PreCondition_TC_ID", None, "")
        self._add_field(meta_form, "Followup_TC_ID", None, "")
        self._add_field(meta_form, "Cleanup_TC_ID", None, "")
        self.form_container_layout.addWidget(gb_meta)

        # --- Request group (service-driven) ---
        gb_req = QGroupBox(f"Request - {svc_def.get('name','')} ({service_id_ui})")
        req_form = QFormLayout(gb_req)

        required_fields = [normalize_enum(x) for x in (svc_def.get("required_fields", []) or [])]
        optional_fields = [normalize_enum(x) for x in (svc_def.get("optional_fields", []) or [])]
        hidden_fields = set([normalize_enum(x) for x in (svc_def.get("hidden_fields", []) or [])])

        visible_fields = ["SERVICE_ID"] + required_fields + optional_fields
        seen = set()
        vf = []
        for f in visible_fields:
            f2 = normalize_enum(f)
            if f2 and f2 not in hidden_fields and f2 not in seen:
                seen.add(f2)
                vf.append(f2)

        # SERVICE_ID always present
        self._add_field(req_form, "SERVICE_ID", None, normalize_enum(service_id_ui))

        for f in vf:
            if f == "SERVICE_ID":
                continue
            f_allowed = None
            if isinstance(allowed.get(f), list):
                f_allowed = allowed.get(f)
            elif isinstance(common_enums.get(f), list):
                f_allowed = common_enums.get(f)
            f_default = defaults.get(f, common_defaults.get(f, ""))
            self._add_field(req_form, f, f_allowed, f_default)

        self.form_container_layout.addWidget(gb_req)

        # --- Expectation group ---
        gb_exp = QGroupBox("Expectation")
        exp_form = QFormLayout(gb_exp)
        self._add_field(exp_form, "EXPECTED_RESPONSE_TYPE", common_enums.get("EXPECTED_RESPONSE_TYPE"), common_defaults.get("EXPECTED_RESPONSE_TYPE", "POSITIVE"))
        self._add_field(exp_form, "EXPECTED_NRC", None, common_defaults.get("EXPECTED_NRC", ""))
        self._add_field(exp_form, "EXPECTED_DATA_LENGTH", None, common_defaults.get("EXPECTED_DATA_LENGTH", ""))
        self._add_field(exp_form, "EXPECTED_DATA_PATTERN", allowed.get("EXPECTED_DATA_PATTERN") if isinstance(allowed.get("EXPECTED_DATA_PATTERN"), list) else None, common_defaults.get("EXPECTED_DATA_PATTERN", ""))
        self._add_field(exp_form, "EXPECTED_VALUE_RULE", allowed.get("EXPECTED_VALUE_RULE") if isinstance(allowed.get("EXPECTED_VALUE_RULE"), list) else None, common_defaults.get("EXPECTED_VALUE_RULE", ""))
        self._add_field(exp_form, "ALLOW_RESPONSE_PENDING", None, common_defaults.get("ALLOW_RESPONSE_PENDING", ""))
        self.form_container_layout.addWidget(gb_exp)

        self._apply_subfunction_from_control_option()
        self._refresh_link_field_options()
        self.form_container_layout.addStretch(1)

    def _apply_subfunction_from_control_option(self):
        service_id_ui = self.service_combo.currentText().strip()
        svc_def = self._get_service_def(service_id_ui)
        allowed = svc_def.get("allowed", {}) or {}
        mapping = allowed.get("SUBFUNCTION_BY_CONTROL_OPTION", {}) or {}
        if not mapping:
            return
        ctrl = normalize_enum(self._get_widget_value("CONTROL_OPTION"))
        sub = mapping.get(ctrl)
        if sub and "SUBFUNCTION" in self.field_widgets:
            self._set_widget_value("SUBFUNCTION", sub)
            w = self.field_widgets["SUBFUNCTION"]
            if isinstance(w, QLineEdit):
                w.setReadOnly(True)
            elif isinstance(w, QComboBox):
                w.setEnabled(False)

    def form_to_testcase(self) -> TestCase:
        timing = TimingSpec(
            hold_time_ms=self._get_widget_value("HOLD_TIME_MS"),
            poll_interval_ms=self._get_widget_value("POLL_INTERVAL_MS"),
            max_wait_ms=self._get_widget_value("MAX_WAIT_MS"),
        )
        req = RequestSpec(
            service_id=self._get_widget_value("SERVICE_ID"),
            subfunction=self._get_widget_value("SUBFUNCTION"),
            identifier_type=self._get_widget_value("IDENTIFIER_TYPE"),
            identifier=self._get_widget_value("IDENTIFIER"),
            write_data=self._get_widget_value("WRITE_DATA"),
            addressing=self._get_widget_value("ADDRESSING") or "PHYSICAL",
            control_option=self._get_widget_value("CONTROL_OPTION"),
            required_session=self._get_widget_value("REQUIRED_SESSION"),
            required_security=self._get_widget_value("REQUIRED_SECURITY"),
            timing=timing,
        )
        exp = ExpectationSpec(
            expected_response_type=self._get_widget_value("EXPECTED_RESPONSE_TYPE") or "POSITIVE",
            expected_nrc=self._get_widget_value("EXPECTED_NRC"),
            expected_data_length=self._get_widget_value("EXPECTED_DATA_LENGTH"),
            expected_data_pattern=self._get_widget_value("EXPECTED_DATA_PATTERN"),
            expected_value_rule=self._get_widget_value("EXPECTED_VALUE_RULE"),
            allow_response_pending=self._get_widget_value("ALLOW_RESPONSE_PENDING"),
        )
        tc = TestCase(
            tc_id=self._get_widget_value("TC_ID"),
            tc_type=self._get_widget_value("TC_TYPE") or "IMPLEMENTATION",
            tc_role=self._get_widget_value("TC_ROLE") or "TEST",
            enable=bool(self._get_widget_value("ENABLE")),
            precondition_tc_id=self._get_widget_value("PreCondition_TC_ID"),
            followup_tc_id=self._get_widget_value("Followup_TC_ID"),
            cleanup_tc_id=self._get_widget_value("Cleanup_TC_ID"),
            request=req,
            expectation=exp,
        )
        tc.normalize()
        return tc

    def testcase_to_form(self, tc: TestCase):
        self.service_combo.setCurrentText(canonical_service_id(tc.request.service_id))
        self._build_form_for_service(self.service_combo.currentText())

        self._set_widget_value("TC_ID", tc.tc_id)
        self._set_widget_value("TC_TYPE", tc.tc_type)
        self._set_widget_value("TC_ROLE", tc.tc_role)
        self._set_widget_value("ENABLE", tc.enable)
        self._set_widget_value("PreCondition_TC_ID", tc.precondition_tc_id)
        self._set_widget_value("Followup_TC_ID", tc.followup_tc_id)
        self._set_widget_value("Cleanup_TC_ID", tc.cleanup_tc_id)

        for k, v in {
            "SERVICE_ID": tc.request.service_id,
            "SUBFUNCTION": tc.request.subfunction,
            "IDENTIFIER_TYPE": tc.request.identifier_type,
            "IDENTIFIER": tc.request.identifier,
            "WRITE_DATA": tc.request.write_data,
            "ADDRESSING": tc.request.addressing,
            "CONTROL_OPTION": tc.request.control_option,
            "REQUIRED_SESSION": tc.request.required_session,
            "REQUIRED_SECURITY": tc.request.required_security,
            "HOLD_TIME_MS": tc.request.timing.hold_time_ms,
            "POLL_INTERVAL_MS": tc.request.timing.poll_interval_ms,
            "MAX_WAIT_MS": tc.request.timing.max_wait_ms,
            "EXPECTED_RESPONSE_TYPE": tc.expectation.expected_response_type,
            "EXPECTED_NRC": tc.expectation.expected_nrc,
            "EXPECTED_DATA_LENGTH": tc.expectation.expected_data_length,
            "EXPECTED_DATA_PATTERN": tc.expectation.expected_data_pattern,
            "EXPECTED_VALUE_RULE": tc.expectation.expected_value_rule,
            "ALLOW_RESPONSE_PENDING": tc.expectation.allow_response_pending,
        }.items():
            self._set_widget_value(k, v)

        self._apply_subfunction_from_control_option()


    def _refresh_link_field_options(self):
        """Populate Pre/Follow/Cleanup combo boxes with loaded TC_IDs."""
        tc_ids = [""] + [tc.tc_id for tc in self.tcs.testcases if getattr(tc, "tc_id", None)]
        for key in getattr(self, "link_field_keys", set()):
            w = self.field_widgets.get(key)
            if not isinstance(w, QComboBox):
                continue
            current = w.currentText()
            w.blockSignals(True)
            w.clear()
            w.addItems(tc_ids)
            # Keep existing value if not in list
            if current and current not in tc_ids:
                w.setEditable(True)
                w.setCurrentText(current)
            else:
                w.setCurrentText(current or "")
            w.blockSignals(False)

    def refresh_tc_list(self):
        self.tc_list.blockSignals(True)
        self.tc_list.clear()
        for tc in self.tcs.testcases:
            text = f"{tc.tc_id} | {tc.tc_role} | {tc.request.service_id} | {tc.request.control_option}"
            item = QListWidgetItem(text)
            item.setData(Qt.UserRole, tc.tc_id)
            self.tc_list.addItem(item)
        self.tc_list.blockSignals(False)
        self._refresh_link_field_options()

    def on_tc_selected(self):
        items = self.tc_list.selectedItems()
        if not items:
            self.selected_tc_id = None
            return
        tc_id = items[0].data(Qt.UserRole)
        self.selected_tc_id = tc_id
        tc = self.tcs.get(tc_id)
        if tc:
            self.testcase_to_form(tc)
            self._log(f"Selected: {tc.summary()}")

    def on_service_changed(self, service_id_ui: str):
        self._build_form_for_service(service_id_ui)

    def on_add(self):
        try:
            tc = self.form_to_testcase()
            if not tc.tc_id:
                _msg(self, "Error", "TC_ID is required.", QMessageBox.Critical)
                return
            self.tcs.add(tc)
            self.refresh_tc_list()
            self._log(f"Added: {tc.summary()}")
        except Exception as e:
            _msg(self, "Error", f"Add failed: {e}", QMessageBox.Critical)

    def on_update(self):
        try:
            if not self.selected_tc_id:
                _msg(self, "Error", "Select a TC to update.", QMessageBox.Critical)
                return
            tc_new = self.form_to_testcase()
            for i, tc in enumerate(self.tcs.testcases):
                if tc.tc_id == self.selected_tc_id:
                    if tc_new.tc_id != self.selected_tc_id and self.tcs.get(tc_new.tc_id):
                        raise ValueError(f"Duplicate TC_ID: {tc_new.tc_id}")
                    self.tcs.testcases[i] = tc_new
                    self.selected_tc_id = tc_new.tc_id
                    break
            self.refresh_tc_list()
            self._log(f"Updated: {tc_new.summary()}")
        except Exception as e:
            _msg(self, "Error", f"Update failed: {e}", QMessageBox.Critical)

    def on_delete(self):
        try:
            if not self.selected_tc_id:
                _msg(self, "Error", "Select a TC to delete.", QMessageBox.Critical)
                return
            self.tcs.testcases = [tc for tc in self.tcs.testcases if tc.tc_id != self.selected_tc_id]
            self._log(f"Deleted: {self.selected_tc_id}")
            self.selected_tc_id = None
            self.refresh_tc_list()
        except Exception as e:
            _msg(self, "Error", f"Delete failed: {e}", QMessageBox.Critical)

    def _update_io_buttons_availability(self):
        if load_testcases_from_excel is None:
            self.btn_load.setEnabled(False)
            self.btn_load.setToolTip("excel_loader.py not available")
        if write_all_to_new_excel is None:
            self.btn_save_new.setEnabled(False)
            self.btn_save_new.setToolTip("excel_writer.py not available")
        if append_or_update_excel is None:
            self.btn_append.setEnabled(False)
            self.btn_append.setToolTip("excel_writer.py not available")

    def on_load_excel(self):
        if load_testcases_from_excel is None:
            _msg(self, "Error", "excel_loader.py is not available in this folder.", QMessageBox.Critical)
            return
        path, _ = QFileDialog.getOpenFileName(self, "Open Excel", str(self.base_dir), "Excel Files (*.xlsx)")
        if not path:
            return
        try:
            self.tcs = load_testcases_from_excel(path)
            self.loaded_excel_path = Path(path)
            self.selected_tc_id = None
            self.refresh_tc_list()
            self._refresh_link_field_options()
            self._log(f"Loaded Excel: {path} ({len(self.tcs.testcases)} TCs)")
        except Exception as e:
            _msg(self, "Error", f"Load failed: {e}", QMessageBox.Critical)

    def on_save_new(self):
        if write_all_to_new_excel is None:
            _msg(self, "Error", "excel_writer.py is not available in this folder.", QMessageBox.Critical)
            return
        if not self.template_xlsx_default.exists():
            _msg(self, "Error", f"Template not found: {self.template_xlsx_default}", QMessageBox.Critical)
            return
        path, _ = QFileDialog.getSaveFileName(self, "Save New Excel", str(self.base_dir / "OUT.xlsx"), "Excel Files (*.xlsx)")
        if not path:
            return
        try:
            write_all_to_new_excel(self.tcs, self.template_xlsx_default, path)
            self._log(f"Saved new Excel: {path}")
            _msg(self, "Saved", f"Saved new Excel:\n{path}")
        except Exception as e:
            _msg(self, "Error", f"Save New failed: {e}", QMessageBox.Critical)

    def on_append_save(self):
        if append_or_update_excel is None:
            _msg(self, "Error", "excel_writer.py is not available in this folder.", QMessageBox.Critical)
            return
        if not self.loaded_excel_path:
            _msg(self, "Error", "Load an Excel first, then Append/Update.", QMessageBox.Critical)
            return
        path, _ = QFileDialog.getSaveFileName(self, "Save Merged Excel", str(self.base_dir / "MERGED.xlsx"), "Excel Files (*.xlsx)")
        if not path:
            return
        dup_mode = "update"
        try:
            append_or_update_excel(self.tcs, self.loaded_excel_path, path, on_duplicate=dup_mode)
            self._log(f"Append/Update saved: {path} (dup={dup_mode})")
            _msg(self, "Saved", f"Append/Update saved:\n{path}\n(dup={dup_mode})")
        except Exception as e:
            _msg(self, "Error", f"Append/Update failed: {e}", QMessageBox.Critical)


def main():
    base_dir = Path(__file__).resolve().parent

    missing = []
    if yaml is None:
        missing.append("pyyaml")
    if missing:
        print("Missing packages:", ", ".join(missing))
        print("Install: python -m pip install " + " ".join(missing))
        sys.exit(1)

    app = QApplication(sys.argv)
    w = MainWindow(base_dir)
    w.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
