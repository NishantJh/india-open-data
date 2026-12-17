"""First-pass tags from RBI's own words: entity from titles and addressees, topic from the
department code and title keywords, document type from the page. A model fills gaps later.
"""

from __future__ import annotations

import re

ENTITIES: dict[str, tuple[str, ...]] = {
    # Addressee lines name commercial banks in several ways: by sector, as authorised dealers, or as members.
    "commercial_banks": (
        "commercial bank",
        "public sector bank",
        "private sector bank",
        "foreign bank",
        "small finance bank",
        "authorised dealer",
        "authorized dealer",
        "member banks",
        "all banks",
        "all scheduled banks",
        "agency banks",
        "banks having currency chest",
    ),
    "small_finance_banks": ("small finance bank",),
    "payments_banks": ("payments bank", "payment bank"),
    "local_area_banks": ("local area bank",),
    "regional_rural_banks": ("regional rural bank", "rrb"),
    "urban_cooperative_banks": ("urban co-operative bank", "urban cooperative bank", "ucb"),
    "rural_cooperative_banks": ("rural co-operative bank", "state co-operative bank", "central co-operative bank"),
    "aifis": ("all india financial institution", "aifi"),
    "nbfcs": ("non-banking financial compan", "nbfc"),
    "arcs": ("asset reconstruction compan",),
    "credit_information_companies": ("credit information compan",),
}

# Department code (after DOR. / DoS. etc.) to topic.
_DEPT_TOPICS = {
    "CAP": "capital_adequacy",
    "STR": "asset_classification_provisioning",
    "CRE": "credit_lending",
    "DIR": "deposits_interest_rates",
    "AML": "kyc_aml",
    "LRG": "liquidity_crr_slr",
    "RET": "liquidity_crr_slr",
    "MRG": "investments_market_risk",
    "ACC": "reporting_returns",
    "GOV": "governance_audit",
    "LIC": "licensing_ownership",
    "CO.FMD": "financial_markets",
    "FMRD": "financial_markets",
    "FED": "foreign_exchange",
    "DPSS": "payments_digital",
    "CEPD": "customer_service",
    "FIDD": "credit_lending",
    "IDMD": "financial_markets",
    "FMOD": "financial_markets",
}

_TOPIC_WORDS: dict[str, tuple[str, ...]] = {
    "licensing_ownership": ("licens", "shareholding", "ownership", "branch authori", "acquisition", "amalgamation"),
    "governance_audit": ("governance", "audit", "board", "compliance function", "remuneration", "directors"),
    "capital_adequacy": (
        "capital adequacy",
        "capital requirement",
        "capital charge",
        "capital regulation",
        "basel",
        "leverage ratio",
        "risk weight",
        "tier 1",
    ),
    "asset_classification_provisioning": (
        "asset classification",
        "provisioning",
        "income recognition",
        "npa",
        "stressed asset",
        "resolution of stressed",
        "expected credit loss",
    ),
    "credit_lending": (
        "credit",
        "loan",
        "lending",
        "advances",
        "priority sector",
        "msme",
        "micro and small",
        "working capital",
        "housing finance",
    ),
    "deposits_interest_rates": ("deposit", "interest rate", "savings account"),
    "kyc_aml": ("know your customer", "kyc", "money laundering", "uapa", "sanctions list"),
    "liquidity_crr_slr": ("liquidity", "cash reserve ratio", "crr", "statutory liquidity", "slr", "lcr", "nsfr"),
    "investments_market_risk": ("investment", "market risk", "derivative", "hedg"),
    "fraud_cyber_it": (
        "fraud",
        "cyber",
        "information technology",
        "outsourcing of it",
        "it governance",
        "digital lending",
    ),
    "customer_service": ("customer service", "grievance", "ombudsman", "fair practices", "customer protection"),
    "payments_digital": ("payment", "prepaid", "rtgs", "neft", "upi", "card"),
    "foreign_exchange": ("foreign exchange", "fema", "remittance", "external commercial", "authorised dealer"),
    "financial_markets": (
        "money market",
        "government securities",
        "government stock",
        "dated securities",
        "treasury bill",
        "repo",
        "call money",
        "commercial paper",
        "interest rate option",
    ),
    "reporting_returns": ("returns", "reporting", "disclosure", "financial statements", "accounting"),
}

_DEPT_CODE = re.compile(r"^(?:DOR|DoR|DBR|DBOD|DoS|DOS|DBS)\.(?:CO\.)?([A-Z]+)", re.IGNORECASE)


def entity_tags(title: str, head: str = "", group: str | None = None) -> set[str]:
    """Entities named in the title, the first lines (addressees) or the list group."""
    text = f"{title} {group or ''} {head[:800]}".lower()
    found = {name for name, words in ENTITIES.items() if any(_word(w, text) for w in words)}
    if "commercial_banks" not in found and "all scheduled commercial banks" in text:
        found.add("commercial_banks")
    return found


# Other kinds of bank. A title that names one of these, and not commercial banks, is a rule for that kind only.
OTHER_BANK_KINDS = frozenset(
    {
        "small_finance_banks",
        "payments_banks",
        "local_area_banks",
        "regional_rural_banks",
        "urban_cooperative_banks",
        "rural_cooperative_banks",
    }
)


def for_commercial_banks(entities: set[str], title: str = "") -> bool:
    """In scope for now: rules for commercial banks, and rules that name no entity at all.

    The title wins over the addressee words: "Small Finance Banks - KYC Directions" is out, even though
    "small finance bank" also counts as a commercial bank word in addressee lines.
    """
    if title and "commercial bank" not in title.lower() and entity_tags(title) & OTHER_BANK_KINDS:
        return False
    return not entities or "commercial_banks" in entities


def topic_tags(title: str, department_ref: str | None = None) -> set[str]:
    topics = {name for name, words in _TOPIC_WORDS.items() if any(_word(w, title.lower()) for w in words)}
    if department_ref:
        match = _DEPT_CODE.match(department_ref)
        code = match.group(1).upper() if match else department_ref.split(".")[0].upper()
        if code in _DEPT_TOPICS:
            topics.add(_DEPT_TOPICS[code])
    return topics or {"miscellaneous"}


def doc_type(url: str, title: str, is_draft: bool = False) -> str:
    lowered = url.lower()
    if is_draft or "draft" in title.lower():
        return "draft"
    if "faqdisplay" in lowered:
        return "faq"
    if "bs_viewmasdirections" in lowered or "notificationpreversion" in lowered:
        return "master_direction"
    if "bs_viewmascirculardetails" in lowered:
        return "master_circular"
    if "amendment" in title.lower():
        return "amendment_direction"
    if "repeal" in title.lower():
        return "repeal_direction"
    return "circular"


def _word(word: str, text: str) -> bool:
    """Short abbreviations (NPA, CRR) must stand alone; longer phrases may start a word (licens-ing)."""
    if len(word) <= 4:
        return re.search(rf"\b{re.escape(word)}\b", text) is not None
    return re.search(rf"\b{re.escape(word)}", text) is not None
