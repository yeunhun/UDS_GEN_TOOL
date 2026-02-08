# models.py
# Internal data models for UDS TC Authoring Tool
# - Single source of truth between GUI <-> Excel <-> Execution Engine
# - All enum-like strings MUST be UPPERCASE_WITH_UNDERSCORE
# - Empty string ("") means NOT ENFORCED / NOT USED

from dataclasses import dataclass, field
from typing import Optional, Dict, List


def normalize_enum(value: Optional[str]) -> str:
    """Normalize values for Python comparison (ENUM style)."""
    if value is None:
        return ""
    if not isinstance(value, str):
        return str(value)
    return value.strip().upper().replace(" ", "_")


# -----------------------------
# Timing specification
# -----------------------------
@dataclass
class TimingSpec:
    hold_time_ms: str = ""
    poll_interval_ms: str = ""
    max_wait_ms: str = ""

    def normalize(self):
        self.hold_time_ms = normalize_enum(self.hold_time_ms)
        self.poll_interval_ms = normalize_enum(self.poll_interval_ms)
        self.max_wait_ms = normalize_enum(self.max_wait_ms)


# -----------------------------
# Request specification
# -----------------------------
@dataclass
class RequestSpec:
    service_id: str
    subfunction: str = ""
    identifier_type: str = ""      # DID / RID / IOID
    identifier: str = ""           # DID/RID/IOID value
    write_data: str = ""
    addressing: str = "PHYSICAL"
    control_option: str = ""

    required_session: str = ""
    required_security: str = ""

    timing: TimingSpec = field(default_factory=TimingSpec)

    def normalize(self):
        self.service_id = normalize_enum(self.service_id)
        self.subfunction = normalize_enum(self.subfunction)
        self.identifier_type = normalize_enum(self.identifier_type)
        self.identifier = self.identifier.strip()
        self.write_data = self.write_data.strip()
        self.addressing = normalize_enum(self.addressing)
        self.control_option = normalize_enum(self.control_option)
        self.required_session = normalize_enum(self.required_session)
        self.required_security = normalize_enum(self.required_security)
        self.timing.normalize()


# -----------------------------
# Expectation specification
# -----------------------------
@dataclass
class ExpectationSpec:
    expected_response_type: str = "POSITIVE"
    expected_nrc: str = ""
    expected_data_length: str = ""
    expected_data_pattern: str = ""
    expected_value_rule: str = ""
    allow_response_pending: str = ""

    def normalize(self):
        self.expected_response_type = normalize_enum(self.expected_response_type)
        self.expected_nrc = normalize_enum(self.expected_nrc)
        self.expected_data_length = normalize_enum(self.expected_data_length)
        self.expected_data_pattern = normalize_enum(self.expected_data_pattern)
        self.expected_value_rule = normalize_enum(self.expected_value_rule)
        self.allow_response_pending = normalize_enum(self.allow_response_pending)


# -----------------------------
# Test Case (Top-level model)
# -----------------------------
@dataclass
class TestCase:
    tc_id: str
    tc_type: str = "IMPLEMENTATION"   # IMPLEMENTATION / REGRESSION
    tc_role: str = "TEST"             # TEST / UTILITY / NEGATIVE / CLEANUP
    enable: bool = True

    precondition_tc_id: str = ""
    followup_tc_id: str = ""
    cleanup_tc_id: str = ""

    request: RequestSpec = field(default_factory=RequestSpec)
    expectation: ExpectationSpec = field(default_factory=ExpectationSpec)

    meta: Dict[str, str] = field(default_factory=dict)

    def normalize(self):
        self.tc_id = self.tc_id.strip()
        self.tc_type = normalize_enum(self.tc_type)
        self.tc_role = normalize_enum(self.tc_role)

        self.precondition_tc_id = self.precondition_tc_id.strip()
        self.followup_tc_id = self.followup_tc_id.strip()
        self.cleanup_tc_id = self.cleanup_tc_id.strip()

        self.request.normalize()
        self.expectation.normalize()

        # Enforce UTILITY rules
        if self.tc_role == "UTILITY":
            self.enable = False

    def is_standalone_executable(self) -> bool:
        """UTILITY TCs must not run standalone."""
        if self.tc_role == "UTILITY":
            return False
        return self.enable

    def summary(self) -> str:
        return (
            f"TC_ID={self.tc_id}, TYPE={self.tc_type}, ROLE={self.tc_role}, "
            f"SERVICE={self.request.service_id}, OPTION={self.request.control_option}"
        )


# -----------------------------
# TC Collection Helper
# -----------------------------
@dataclass
class TestCaseSet:
    testcases: List[TestCase] = field(default_factory=list)

    def add(self, tc: TestCase):
        if self.get(tc.tc_id):
            raise ValueError(f"Duplicate TC_ID detected: {tc.tc_id}")
        self.testcases.append(tc)

    def get(self, tc_id: str) -> Optional[TestCase]:
        for tc in self.testcases:
            if tc.tc_id == tc_id:
                return tc
        return None

    def normalize_all(self):
        for tc in self.testcases:
            tc.normalize()

    def list_executable(self) -> List[TestCase]:
        return [tc for tc in self.testcases if tc.is_standalone_executable()]
