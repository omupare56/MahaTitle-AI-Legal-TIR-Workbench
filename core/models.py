from pydantic import BaseModel, Field
from typing import Any, List, Optional


class Party(BaseModel):
    name: str
    role: str  # "Promoter", "Purchaser", "POA", "Witness"
    age: Optional[int] = None
    pan: Optional[str] = None
    aadhaar_masked: Optional[str] = None
    address: Optional[str] = None


class PropertyDetails(BaseModel):
    flat_no: str
    floor: str
    wing: Optional[str] = None
    building_name: str
    carpet_area_sqmt: float
    carpet_area_sqft: Optional[float] = None
    parking: Optional[str] = None
    plot_no: str
    plot_area_sqmt: Optional[float] = None
    sector_no: str
    node_village: str
    taluka: str
    district: str
    boundaries: Optional[dict] = Field(default_factory=dict)


class RegistrationDetails(BaseModel):
    sub_registrar_office: str
    document_no: str
    receipt_no: Optional[str] = None
    registration_date: str
    execution_date: str
    consideration_amount: float
    market_value: float
    stamp_duty_paid: float
    registration_fee_paid: float
    gras_challan_grn: Optional[str] = None
    gras_bank_name: Optional[str] = None


class ApprovalRecord(BaseModel):
    authority: str  # "CIDCO", "Panvel Municipal Corporation", "MahaRERA", "MMRDA"
    document_type: str  # "Allotment Letter", "Agreement to Lease", "CC", "Amended CC", "RERA Certificate"
    reference_no: str
    date: str
    valid_upto: Optional[str] = None
    notes: Optional[str] = None


class DevolutionStage(BaseModel):
    title: str
    date: str
    description: str


class SearchYearRecord(BaseModel):
    year: int
    entry_summary: str
    records_checked: str = "Available Records Checked"
    has_encumbrance: bool = False


class VerificationCheck(BaseModel):
    check_name: str
    source: str
    status: str  # "VERIFIED", "DISCREPANCY", "WARNING", "PENDING_CAPTCHA", "ERROR"
    details: str
    evidence_url: Optional[str] = None
    screenshot_path: Optional[str] = None


class AuditFinding(BaseModel):
    severity: str  # "HIGH", "MEDIUM", "LOW", "INFO"
    category: str
    title: str
    description: str
    page_ref: Optional[str] = None


class TitleInvestigationData(BaseModel):
    report_format: str = "lic"  # "sbi" or "lic"
    advocate_name: str = "Adv. A. K. Verma (Demo Legal Associates)"
    advocate_details: str = "B.L.S., LL.B., Mob: +91 90000 00001 / 90000 00002, Office No. 101, Demo Chambers, Sec-11, CBD Belapur, Navi Mumbai"
    advocate_email: str = "demo.advocates@example.com"
    bank_name: str = "LIC Housing Finance Ltd."
    bank_branch: str = "Panvel, Tal. Panvel, Dist. Raigad"
    sbi_branch: str = "State Bank of India, RACPC, BELAPUR"
    report_ref_no: str = "DEMO/LIC/10/01/2026"
    report_date: str = "01/12/2026"
    invoice_no: str = "11/100"
    tir_charge: int = 3250
    search_charge: int = 750
    loan_account_no: Optional[str] = "6000000000001"
    ref_no: Optional[str] = "6000000000002"
    loan_type: str = "Home Loan"
    property_type: str = "Flat"
    borrower_capacity: str = "Individual Borrower"
    loan_value_crores: str = "-----"

    # SBI Annexure-B / Annexure-C / Annexure-1 / Search Report specifics
    property_full_description: Optional[str] = None
    survey_or_plot_str: Optional[str] = None
    door_no_str: Optional[str] = None
    extent_area_str: Optional[str] = None
    location_str: Optional[str] = None
    society_name: Optional[str] = None
    tenure_type: str = "Leasehold Right"
    lease_deed_info: str = "Yet to be executed"
    lease_duration: str = "60 years"
    conveyance_info: str = "Yet to be executed"
    oc_info: str = "To be obtained"
    poa_involved: bool = False
    poa_summary: Optional[str] = None
    gift_deed_involved: bool = False
    encumbrance_summary: str = "We have conducted search for 30 years in Sub Registrar office & noticed that there are No Encumbrance on said Property."
    encumbrance_period: str = "1997-2026"
    sub_registrar_short: str = "Panvel"
    sub_registrar_offices: str = "Sub Registrar Assurance at Panvel"
    search_years_count: int = 30
    rera_applicable: bool = False
    rera_details_text: str = "Not Applicable"
    has_prior_mortgage: bool = False
    prior_mortgage_bank: Optional[str] = None
    closure_letter_info: Optional[str] = None
    scrutinized_documents: List[dict] = Field(default_factory=list)
    deposit_documents: List[dict] = Field(default_factory=list)
    flow_of_title_paragraphs: List[str] = Field(default_factory=list)

    property: PropertyDetails
    registration: RegistrationDetails
    promoter: Party
    purchasers: List[Party]
    approvals: List[ApprovalRecord]
    devolution_chain: List[DevolutionStage]
    search_years: List[SearchYearRecord]
    schedule_1_docs_examined: List[str]
    schedule_2_required_originals: List[dict]
    title_certificate_text: str

    verification_checks: List[VerificationCheck] = Field(default_factory=list)
    live_igr_extracts: List[dict] = Field(default_factory=list)
    proof_screenshots: List[dict] = Field(default_factory=list)
    downloaded_files: List[dict] = Field(default_factory=list)
    case_folder: Optional[str] = None
    audit_findings: List[AuditFinding] = Field(default_factory=list)
    missing_documents: List[str] = Field(default_factory=list)
    overall_verdict: str = "CONDITIONALLY VERIFIED — SUBJECT TO PENDING CLEARANCES"
