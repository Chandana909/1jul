from dataclasses import dataclass, field


@dataclass
class CompanyResult:
    query: str
    matched_name: str = None
    match_type: str = None
    url: str = None

    info: dict = field(default_factory=dict)
    balance_sheet: dict = field(default_factory=dict)
    profit_loss: dict = field(default_factory=dict)
    cash_flow: dict = field(default_factory=dict)
    ratios: dict = field(default_factory=dict)
    quarters: dict = field(default_factory=dict)
    shareholding: dict = field(default_factory=dict)
    peers: dict = field(default_factory=dict)
    pl_growth: dict = field(default_factory=dict)

    section_status: dict = field(default_factory=dict)  # section_name -> "ok" | "missing" | "error: ..."
    fatal_error: str = None

    def mark(self, section_name, status):
        self.section_status[section_name] = status
