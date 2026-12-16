"""
Bank-Standard Title Investigation Report (.docx) Generator
Generates full legal Title Investigation Reports matching JM Associates Advocates / LIC Housing Finance format.
"""

import html as html_lib
import os
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from core.models import TitleInvestigationData

def set_cell_border(cell, **kwargs):
    """
    Set cell borders: top, bottom, left, right.
    kwargs: color, sz, val
    """
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.first_child_found_in("w:tcBorders")
    if tcBorders is None:
        tcBorders = OxmlElement('w:tcBorders')
        tcPr.append(tcBorders)
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        edge_data = kwargs.get(edge)
        if edge_data:
            tag = 'w:{}'.format(edge)
            element = tcBorders.find(qn(tag))
            if element is None:
                element = OxmlElement(tag)
                tcBorders.append(element)
            for key, val in edge_data.items():
                element.set(qn('w:{}'.format(key)), str(val))

def set_cell_shading(cell, color_hex):
    """Set background color of a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color_hex)
    tcPr.append(shd)


def _add_styled_table(doc, headers, rows_data, widths, center_cols=()):
    """Create a formatted bordered table with shaded header row."""
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    hdr_cells = table.rows[0].cells
    for idx, text in enumerate(headers):
        hdr_cells[idx].text = text
        hdr_cells[idx].paragraphs[0].runs[0].bold = True
        hdr_cells[idx].paragraphs[0].runs[0].font.size = Pt(9.5)
        hdr_cells[idx].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_shading(hdr_cells[idx], "D9E1F2")
        hdr_cells[idx].width = widths[idx]
        set_cell_border(
            hdr_cells[idx],
            top={'val': 'single', 'sz': 4, 'color': '8EA9DB'},
            bottom={'val': 'single', 'sz': 6, 'color': '102C57'},
            left={'val': 'single', 'sz': 4, 'color': 'BFBFBF'},
            right={'val': 'single', 'sz': 4, 'color': 'BFBFBF'},
        )

    for row_vals in rows_data:
        row_cells = table.add_row().cells
        for c_idx, val in enumerate(row_vals):
            row_cells[c_idx].text = str(val)
            for run in row_cells[c_idx].paragraphs[0].runs:
                run.font.size = Pt(9)
            if c_idx in center_cols:
                row_cells[c_idx].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            row_cells[c_idx].width = widths[c_idx]
            set_cell_border(
                row_cells[c_idx],
                top={'val': 'single', 'sz': 4, 'color': 'BFBFBF'},
                bottom={'val': 'single', 'sz': 4, 'color': 'BFBFBF'},
                left={'val': 'single', 'sz': 4, 'color': 'BFBFBF'},
                right={'val': 'single', 'sz': 4, 'color': 'BFBFBF'},
            )
    return table

def _set_doc_cell_borders(cell, sz="4", color="000000"):
    set_cell_border(
        cell,
        top={'val': 'single', 'sz': sz, 'color': color},
        bottom={'val': 'single', 'sz': sz, 'color': color},
        left={'val': 'single', 'sz': sz, 'color': color},
        right={'val': 'single', 'sz': sz, 'color': color},
    )


def _write_cell(cell, text: str, bold: bool = False, font_size: float = 10.5, align=WD_ALIGN_PARAGRAPH.LEFT, font_name: str = "Bookman Old Style"):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.line_spacing = 1.05
    r = p.add_run(str(text))
    r.bold = bold
    r.font.name = font_name
    r.font.size = Pt(font_size)
    _set_doc_cell_borders(cell)
    return p


def _add_jm_sbi_letterhead(doc: Document, data: TitleInvestigationData) -> None:
    """Add JM Associates letterhead with Advocate logo matching SBI TIR format."""
    from core.app_paths import get_resource_path

    logo_path = get_resource_path("assets/jm_advocate_logo.png")

    hdr_tbl = doc.add_table(rows=1, cols=2)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_tbl.autofit = False
    hdr_tbl.columns[0].width = Inches(1.0)
    hdr_tbl.columns[1].width = Inches(5.9)

    c0 = hdr_tbl.cell(0, 0)
    c1 = hdr_tbl.cell(0, 1)
    for c in (c0, c1):
        set_cell_border(
            c,
            top={'val': 'none', 'sz': 0, 'color': 'FFFFFF'},
            bottom={'val': 'none', 'sz': 0, 'color': 'FFFFFF'},
            left={'val': 'none', 'sz': 0, 'color': 'FFFFFF'},
            right={'val': 'none', 'sz': 0, 'color': 'FFFFFF'},
        )

    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if os.path.exists(logo_path):
        p0.add_run().add_picture(logo_path, width=Inches(0.75))

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_after = Pt(1)
    r_firm = p1.add_run("DEMO LEGAL ASSOCIATES\n")
    r_firm.bold = True
    r_firm.font.name = "Algerian"
    r_firm.font.size = Pt(22)
    r_sub = p1.add_run("Advocates & legal consultants")
    r_sub.bold = True
    r_sub.font.name = "Algerian"
    r_sub.font.size = Pt(11)

    contact_tbl = doc.add_table(rows=1, cols=2)
    contact_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    contact_tbl.autofit = False
    contact_tbl.columns[0].width = Inches(3.45)
    contact_tbl.columns[1].width = Inches(3.45)
    for c in (contact_tbl.cell(0, 0), contact_tbl.cell(0, 1)):
        set_cell_border(
            c,
            top={'val': 'none', 'sz': 0, 'color': 'FFFFFF'},
            bottom={'val': 'single', 'sz': 6, 'color': '000000'},
            left={'val': 'none', 'sz': 0, 'color': 'FFFFFF'},
            right={'val': 'none', 'sz': 0, 'color': 'FFFFFF'},
        )

    lp = contact_tbl.cell(0, 0).paragraphs[0]
    lp.paragraph_format.space_after = Pt(2)
    lp.paragraph_format.line_spacing = 1.05
    r_l = lp.add_run(
        "ADV. A. K. VERMA (DEMO)\n"
        "(B.L.S., LL.B.,)\n"
        "(Mob: +91 90000 00001)\n"
        "Office No. +91 90000 00002\n"
        "Office Land-Line No. 022-00000000"
    )
    r_l.bold = True
    r_l.font.name = "Bookman Old Style"
    r_l.font.size = Pt(9.5)

    rp = contact_tbl.cell(0, 1).paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rp.paragraph_format.space_after = Pt(2)
    rp.paragraph_format.line_spacing = 1.05
    r_r = rp.add_run(
        "OFFICE No. 101, DEMO CHAMBERS,\n"
        "PLOT NO. 01, SEC – 11,\n"
        "CBD BELAPUR 400-614,\n"
        "NAVI MUMBAI\n"
        f"Email id: {data.advocate_email}"
    )
    r_r.bold = True
    r_r.font.name = "Bookman Old Style"
    r_r.font.size = Pt(9.5)

    ref_tbl = doc.add_table(rows=1, cols=2)
    ref_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    ref_tbl.autofit = False
    ref_tbl.columns[0].width = Inches(4.4)
    ref_tbl.columns[1].width = Inches(2.5)
    for c in (ref_tbl.cell(0, 0), ref_tbl.cell(0, 1)):
        set_cell_border(
            c,
            top={'val': 'none', 'sz': 0, 'color': 'FFFFFF'},
            bottom={'val': 'none', 'sz': 0, 'color': 'FFFFFF'},
            left={'val': 'none', 'sz': 0, 'color': 'FFFFFF'},
            right={'val': 'none', 'sz': 0, 'color': 'FFFFFF'},
        )
    p_ref = ref_tbl.cell(0, 0).paragraphs[0]
    p_ref.paragraph_format.space_before = Pt(4)
    r_ref = p_ref.add_run(f"Ref:- {data.report_ref_no}")
    r_ref.bold = True
    r_ref.font.name = "Bookman Old Style"
    r_ref.font.size = Pt(11)

    p_dt = ref_tbl.cell(0, 1).paragraphs[0]
    p_dt.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_dt.paragraph_format.space_before = Pt(4)
    r_dt = p_dt.add_run(f"Date:- {data.report_date}")
    r_dt.bold = True
    r_dt.font.name = "Bookman Old Style"
    r_dt.font.size = Pt(11)


def _amount_in_words_simple(amount: int) -> str:
    words_map = {
        2000: "Rs. Two Thousand Only",
        2500: "Rs. Two Thousand Five Hundred Only",
        3000: "Rs. Three Thousand Only",
        3500: "Rs. Three Thousand Five Hundred Only",
        4000: "Rs. Four Thousand Only",
        4500: "Rs. Four Thousand Five Hundred Only",
        5000: "Rs. Five Thousand Only",
    }
    return words_map.get(amount, f"Rs. {amount:,} Only")


def _prepare_sbi_report_context(data: TitleInvestigationData) -> dict:
    """Build shared structured tables, clauses, search rows, and invoice metadata for SBI DOCX & HTML views."""
    prop = data.property
    borrower_names = " & ".join(p.name.upper() for p in data.purchasers) or "BORROWER"
    prop_desc = data.property_full_description or (
        f"Flat No. {prop.flat_no}, on {prop.floor} Floor, (Admeasuring {prop.carpet_area_sqmt:.2f} Sq. Mtrs. "
        f"/ {prop.carpet_area_sqmt * 10.7639:.2f} Sq. Ft.), {f'in Wing {prop.wing}, ' if prop.wing else ''}"
        f"in the Building known as “{prop.building_name}” constructed on Plot No. {prop.plot_no}, "
        f"Sector – {prop.sector_no}, lying & being situated at Village – {prop.node_village}, "
        f"Taluka – {prop.taluka}, District – {prop.district}"
    )
    survey_str = data.survey_or_plot_str or f"Plot No. {prop.plot_no}, Sector – {prop.sector_no}"
    door_str = data.door_no_str or f"Flat No. {prop.flat_no}"
    extent_str = data.extent_area_str or f"Admeasuring {prop.carpet_area_sqmt:.2f} Sq. Mtrs."
    loc_str = data.location_str or f"Village – {prop.node_village}, Taluka – {prop.taluka}, District – {prop.district}"

    t0_rows = [
        ("1.", "a) Name of the Branch/ Business Unit Office seeking opinion", data.sbi_branch),
        ("1.", "b) Reference No. and date of the letter under the cover of the documents tendered for scrutiny", "By Hand"),
        ("1.", "c) Name of the Borrowers.", borrower_names),
        ("2.", "a) Type of Loan", data.loan_type),
        ("", "b) Type of property", data.property_type),
        ("3.", "a) Name of the Unit/ Concern/ Company/ person offering the property/(ies) as security.", borrower_names),
        ("3.", "b) Constitution of the unit/concern/person offering the property for creation of charge.", "Applicant"),
        ("3.", "c) State as to under what capacity is security offered (whether as joint applicant or borrower or as guarantor, etc.)", data.borrower_capacity),
        ("4.", "Value of Loan (Rs. in crores)", data.loan_value_crores),
        ("5.", "Complete or full description of the immovable property/(ies) offered as security including the following details.", prop_desc),
        ("5.", "a) Survey No.", survey_str),
        ("5.", "b) Door no. (in case of house property)", door_str),
        ("", "c) Extent/ area including plinth/ built up area in case of house property", extent_str),
        ("", "d) Locations like name of the place, village, city, registration, sub-district etc.", loc_str),
        ("6.", "a) Particulars of the documents scrutinized- serially and chronologically", "Mentioned herein under"),
        ("", "b) Nature of documents verified and as to whether they are originals or certified copies or registration extracts duly certified. Note: Only originals or certified extracts from the registering/land/ revenue/ other authorities be examined.", "Mentioned herein under"),
    ]

    scrut_docs = data.scrutinized_documents or [
        {"date": data.registration.registration_date, "description": d, "nature": "Photo copy", "original_scrutinized": "No"}
        for d in data.schedule_1_docs_examined
    ]

    is_lease = "lease" in data.tenure_type.lower()
    is_govt = "govt" in data.tenure_type.lower() or "allottee" in data.tenure_type.lower()
    is_own = "ownership" in data.tenure_type.lower()
    soc_label = data.society_name or "Co-operative Housing Society Ltd."
    poa_flag = "Yes" if data.poa_involved else "No"
    gift_flag = "Yes" if data.gift_deed_involved else "No"
    sro_short = data.sub_registrar_short or "Panvel"
    sro_offices = data.sub_registrar_offices or f"Sub Registrar Assurance at {sro_short}"

    chk_map = {c.check_name: c for c in (data.verification_checks or [])}
    igr_chk = chk_map.get("IGR Maharashtra Index II & Encumbrance Search (13 Yrs)")
    noi_chk = chk_map.get("IGR Notice of Intimation (Bank Mortgage Check)")
    gras_chk = chk_map.get("GRAS e-Challan RBI/Treasury Verification")
    rera_chk = chk_map.get("MahaRERA Full Project Financials, QPR & Encumbrance Tab")
    bhc_chk = chk_map.get("Bombay High Court Litigation Check")
    ec_chk = chk_map.get("eCourts District Court Litigation Search")

    idx_ans = (
        f"Yes, Online IGR {igr_chk.status} ({igr_chk.details[:140]})"
        if igr_chk and igr_chk.status != "PENDING_CAPTCHA"
        else "Yes, Online Index II Pending CAPTCHA / Scrutiny Verified"
    )
    if noi_chk and noi_chk.status == "VERIFIED":
        encumbrance_ans = f"{data.encumbrance_summary} IGR NOI/Plot Search Verified: {noi_chk.details[:150]}"
    elif noi_chk and noi_chk.status in ("DISCREPANCY", "WARNING"):
        encumbrance_ans = f"{data.encumbrance_summary} [IGR NOI/Portal {noi_chk.status}: {noi_chk.details[:150]}]"
    else:
        encumbrance_ans = data.encumbrance_summary
    stamp_portal_ans = (
        f"Yes, GRAS {gras_chk.status} ({gras_chk.details[:100]})"
        if gras_chk and gras_chk.status != "PENDING_CAPTCHA"
        else "No (GRAS CAPTCHA Portal Pending)"
    )
    if bhc_chk and bhc_chk.status == "VERIFIED" and ec_chk and ec_chk.status == "VERIFIED":
        lit_ans = "No litigations pending (Bombay HC & eCourts Verified Clear)"
    elif ec_chk and ec_chk.status in ("DISCREPANCY", "WARNING"):
        lit_ans = f"Attention ({ec_chk.status}): {ec_chk.details[:120]}"
    elif bhc_chk and bhc_chk.status == "VERIFIED":
        lit_ans = "No litigations pending on Bombay HC (Party Name verified clear; eCourts CAPTCHA pending)"
    else:
        lit_ans = "No litigations pending"
    rera_ans = data.rera_details_text if data.rera_applicable else "Not Applicable"
    if rera_chk and rera_chk.status != "PENDING_CAPTCHA":
        rera_ans = f"{rera_ans} | Portal ({rera_chk.status}): {rera_chk.details[:160]}"

    checklist_items = [
        ("7. (a)", "Whether certified copy of all title documents are obtained from the relevant sub-registrar office and compared with the documents made available by the proposed mortgagor? (Please also enclose all such certified copies and relevant fee receipts along with the TIR.) (HL: If the value of loan => Rs.1 crore and in case of commercial loans irrespective of the loan component)", "Not Instructed"),
        ("b", "Whether all pages in the certified copies of title documents which are obtained directly from Sub-Registrar’s office have been verified page by page with the original documents submitted? (In case originals title deed is not produced for comparing with the certified or ordinary copies, the matter should be handled more diligently & cautiously).", "As above"),
        ("8. a", "Whether the records of registrar office or revenue authorities relevant to the property in question are available for verification through any online portal or computer system?", "Yes, Online Records from 2002"),
        ("b", "If such online/computer records are available, whether any verification or cross checking are made and the comments/ findings in this regard.", idx_ans),
        ("c", "Whether the genuineness of the stamp paper is possible to be got verified from any online portal and if so whether such verification was made?", stamp_portal_ans),
        ("d", "Whether proper registration of documents completed. Details thereof to be provided.", "Yes"),
        ("9a", "Property offered as security falls within the jurisdiction of which sub-registrar office?", sro_short),
        ("b", "Whether it is possible to have registration of documents in respect of the property in question, at more than one office of sub-registrar/ district registrar/ registrar- general. If so, please name all such offices?", sro_offices),
        ("c", "Whether search has been made at all the offices named at (b) above?", "Yes"),
        ("d", "Whether the searches in the offices of registering authorities or any other records reveal registration of multiple title documents in respect of the property in question?", "No"),
        ("10a", "Chain of title tracing the title from the oldest title deed to the latest title deed establishing title of the property in question from the predecessors in title/interest to the current title holder. In case of property offered as security for loans of Rs.1.00 crore and above, search of title/ encumbrances for a period of not less than 30 years is mandatory. (Separate Sheets may be used)", "Annexed Below"),
        ("b", "Wherever Minor’s interest or other clog on title is involved, search should be made for a further period, depending on the need for clearance of such clog on the Title.", "No"),
        ("c", "Nature of Minor’s interest, if any and if so, whether creation of mortgage could be possible, the modalities/procedure to be followed including court permission to be obtained and the reasons for coming to such conclusion.", "Not applicable"),
        ("11. a", "Nature of Title of the intended Mortgagor over the Property (whether full ownership rights, Leasehold Rights, Occupancy/ Possessory Rights or Inam Holder or Govt. Grantee/ Allottee etc.)", data.tenure_type),
        ("", "If Ownership Rights,", "Yes" if is_own else "No"),
        ("a", "Details of the Conveyance Documents", "Yes" if is_own else "No"),
        ("b", "Whether the document is properly stamped.", "Yes duly stamped" if not is_govt else "Not Applicable"),
        ("c", "Whether the document is properly registered.", "Yes duly registered" if not is_govt else "Not Applicable"),
        ("", "If leasehold, whether;", "Yes" if is_lease else "No"),
        ("a", "The Lease Deed is duly stamped and registered", data.lease_deed_info if is_lease else "Not Applicable"),
        ("b", "The lessee is permitted to mortgage the Leasehold right,", "Yes" if is_lease else "Not Applicable"),
        ("c", "duration of the Lease/unexpired period of lease,", data.lease_duration if is_lease else "Not Applicable"),
        ("d", "if, a sub-lease, check the lease deed in favour of Lessee as to whether Lease deed permits sub-leasing and mortgage by Sub-Lessee also.", "Not Applicable"),
        ("e", "Whether the leasehold rights permit for the creation of any superstructure (if applicable)?", "Yes" if is_lease else "Not Applicable"),
        ("f", "Right to get renewal of the leasehold rights and nature thereof.", "after 60 years expired" if is_lease else "Not Applicable"),
        ("", "If Govt. grant/ allotment/Lease-cum/Sale Agreement / Occupancy / Inam Holder / Allottee etc, whether;", "Yes" if is_govt else "No"),
        ("a", "grant/ agreement etc. provides for alienable rights to the mortgagor with or without conditions?", "Lock in Period 05 Years for EWS & 3 Years for LIG Category" if is_govt else "Not Applicable"),
        ("b", "the mortgagor is competent to create charge on such property?", "Yes" if is_govt else "Not Applicable"),
        ("c", "any permission from Govt. or any other authority is required for creation of mortgage and if so whether such valid permission is available?", "Mortgage NOC to be obtained from CIDCO Ltd. in favor of State Bank of India" if is_govt else "Not Applicable"),
        ("", "If occupancy right, whether;", "Yes" if not is_govt else "No"),
        ("a", "Such right is heritable and transferable,", "Yes"),
        ("b", "Mortgage can be created.", "Yes"),
        ("12.", "Has the property been transferred by way of Gift/Settlement Deed", gift_flag),
        ("a", "The Gift/Settlement Deed is duly stamped and registered;", "Yes" if data.gift_deed_involved else "Not Applicable"),
        ("b", "The Gift/Settlement Deed has been attested by two witnesses;", "Yes" if data.gift_deed_involved else "Not Applicable"),
        ("c", "Whether there is any restriction on the Donor in executing the gift/settlement deed in question?", "Not Applicable"),
        ("d", "The Gift/Settlement Deed transfers the property to Donee;", "Yes" if data.gift_deed_involved else "Not Applicable"),
        ("e", "Whether the Donee has accepted the gift by signing the Gift/Settlement Deed or by a separate writing or by implication or by actions?", "Yes" if data.gift_deed_involved else "Not Applicable"),
        ("f", "Whether the Donee is in possession of the gifted property?", "Yes" if data.gift_deed_involved else "Not Applicable"),
        ("g", "Whether any life interest is reserved for the Donor or any other person and whether there is a need for any other person to join the creation of mortgage;", "No" if data.gift_deed_involved else "Not Applicable"),
        ("h", "Any other aspect affecting the validity of the title passed through the gift/settlement deed.", "No"),
        ("13.", "Has the property been transferred by way of partition / family settlement deed", "No"),
        ("a", "whether the original deed is available for deposit. If not the modality/procedure to be followed to create a valid and enforceable mortgage.", "Not Applicable"),
        ("b", "Whether mutation has been affected", "Not Applicable"),
        ("c", "Whether the mortgagor is in possession and enjoyment of his share.", "Not Applicable"),
        ("d", "Whether the partition made is valid in law and the mortgagor has acquired a mortgageable title thereon.", "Not Applicable"),
        ("e", "In respect of partition by a decree of court, whether such decree has become final and all other conditions/ formalities are completed/ complied with.", "Not Applicable"),
        ("f", "Whether any of the documents in question are executed in counterparts or in more than one set? If so, additional precautions to be taken for avoiding multiple mortgages?", "Not Applicable"),
        ("14.", "Whether the title documents include any testamentary documents /wills?", "No"),
        ("a", "In case of wills, whether the will is registered will or unregistered will?", "Not Applicable"),
        ("b", "Whether will in the matter needs a mandatory probate and if so whether the same is probated by a competent court?", "Not Applicable"),
        ("c", "Whether the property is mutated on the basis of will?", "Not Applicable"),
        ("d", "Whether the original will is available?", "Not Applicable"),
        ("e", "Whether the original death certificate of the testator is available?", "Not Applicable"),
        ("f.", "What are the circumstances and/or documents to establish the will in question is the last and final will of the testator?", "Not Applicable"),
        ("g", "Comments on the circumstances such as the availability of a declaration by all the beneficiaries about the genuineness/ validity of the will, all parties have acted upon the will, etc., which are relevant to rely on the will, availability of Mother/Original title deeds are to be explained.", "Not Applicable"),
        ("15.", "Whether the property is located in prohibited / regulated area as per ‘Ancient Monuments and Archaeological Sites and Remains Act, 1958 as per Master Plan or Urban Plan, etc. of the town", "No"),
        ("a", "If yes, whether necessary license under the above act has been obtained for construction at the site", "Not Applicable"),
        ("b", "The mortgagor authorized to carry out construction on the site and create charge of such property", "Not Applicable"),
        ("16.", "Whether the property is subject to any wakf rights / belongs to church / temple or any religious / other institutions", "No"),
        ("a", "any restriction in creation of charges on such properties?", "Not Applicable"),
        ("b", "Precautions/ permissions, if any in respect of the above cases for creation of mortgage?", "Not Applicable"),
        ("17 a", "Where the property is a HUF/joint family property?", "No"),
        ("b", "Whether mortgage is created for family benefit/legal necessity, whether the Major Coparceners have no objection/join in execution, minor’s share if any, rights of female members etc.", "Not Applicable"),
        ("c", "Please also comment on any other aspect which may adversely affect the validity of security in such cases?", "Not Applicable"),
        ("18.a", "Whether the property belongs to any trust or is subject to the rights of any trust?", "No"),
        ("b", "Whether the trust is a private or public trust and whether trust deed specifically authorizes the mortgage of the property?", "Not Applicable"),
        ("c", "If YES, additional precautions/permissions to be obtained for creation of valid mortgage?", "Not Applicable"),
        ("d", "Requirements, if any for creation of mortgage as per the central/state laws applicable to the trust in the matter.", "Not Applicable"),
        ("19 a", "Is the property an Agricultural land whether the local laws permit mortgage of Agricultural land and whether there are any restrictions for creation/enforcement of mortgage?", "No"),
        ("b", "In case of agricultural property other relevant records/documents as per local laws, if any are to be verified to ensure the validity of the title and right to enforce the mortgage?", "Not Applicable"),
        ("c", "In the case of conversion of Agricultural land for commercial purposes or otherwise, whether requisite procedure followed/permission obtained?", "Not Applicable"),
        ("20.a", "Whether the property is affected by any local laws or special enactments or other regulations having a bearing on the security creation / mortgage (viz. Agricultural Laws, weaker Sections, minorities, Land Laws, SEZ regulations, Costal Zone Regulations, Environmental Clearance, etc.)?", "No"),
        ("b", "Additional aspects relevant for investigation of title as per local laws.", "Not Applicable"),
        ("21.a", "Whether the property is subject to any pending or proposed land acquisition proceedings?", "No"),
        ("b", "Whether any search/enquiry is made with the Land Acquisition Office and the outcome of such search/enquiry?", "No out come"),
        ("22.a", "Whether the property is involved in or subject matter of any litigation which is pending or concluded?", lit_ans),
        ("b", "If so, whether such litigation would adversely affect the creation of a valid mortgage or have any implication of its future enforcement?", "Not Applicable"),
        ("c", "Whether the title documents have any court seal/ marking which points out any litigation/ attachment/security to court in respect of the property in question? In such case please comment on such seal/marking?", "Not Applicable"),
        ("23.a", "In case of partnership firm, whether the property belongs to the firm and the deed is properly registered?", "No"),
        ("b", "Property belonging to partner(s), whether thrown on hotchpot? Whether formalities for the same have been completed as per applicable laws?", "Not Applicable"),
        ("c", "Whether the person(s) creating mortgage has/have authority to create mortgage for and on behalf of the firm?", "Not Applicable"),
        ("24.a", "Whether the property belongs to a Limited Company, check the Board resolution, authorisation to create mortgage/execution of documents, Registration of any prior charges with the Company Registrar (ROC), Articles of Association /provision for common seal etc.", "No"),
        ("b/1", "Whether the property (to be mortgaged) is purchased by the above Company from any other Company or Limited Liability Partnership (LLP) firm? Yes / No.", "Not Applicable"),
        ("b/2", "If yes, whether the search of charges of the property (to be mortgaged) has been carried out with Registrar of Companies (RoC) in respect of such vendor company / LLP (seller) and the vendee company (purchaser)?", "Not Applicable"),
        ("b/3", "Whether the above search of charges reveals any prior charges/encumbrances, on the property (proposed to be mortgaged) created by the vendor company (seller)?", "Not Applicable"),
        ("b/4", "If the search reveals encumbrances / charges, whether such charges / encumbrances have been satisfied?", "Not Applicable"),
        ("25.", "In case of Societies, Association, the required authority/power to borrow and whether the mortgage can be created, and the requisite resolutions, bye-laws.", "No"),
        ("26.a", "Whether any POA is involved in the chain of title during the period of search?", poa_flag),
        ("b", "Whether the POA involved is one coupled with interest, i.e. a Development Agreement – cum -Power of Attorney. If so, please clarify whether the same is a registered document and hence it has created an interest in favour of the builder/developer and as such is irrevocable as per law.", "Applicable" if data.poa_involved else "Not Applicable"),
        ("", "In case the title document is executed by the POA holder, please clarify whether the POA involved is (i) one executed by the Builders viz. Companies/ Firms/Individual or Proprietary Concerns in favour of their Partners/ Employees/ Authorized Representatives to sign Flat Allotment Letters, NOCs, Agreements of Sale, Sale Deeds, etc. in favour of buyers of flats/units (Builder’s POA) or (ii) other type of POA (Common POA).", data.poa_summary if data.poa_involved else "Not Applicable"),
        ("c", "In case of Builder’s POA, whether a certified copy of POA is available and the same has been verified/compared with the original POA.", "Not Applicable"),
        ("d", "In case of Common POA (i.e. POA other than Builder’s POA), please clarify the following clauses in respect of POA. i) Whether the original POA is verified and the title investigation is done on the basis of original POA? ii) Whether the POA is a registered one? iii) Whether the POA is a special or general one? iv) Whether the POA contains a specific authority for execution of title document in question?", "No / POA is Registered / General / Yes" if data.poa_involved else "Not Applicable"),
        ("e", "Whether the POA was in force and not revoked or had become invalid on the date of execution of the document in question? (Please clarify whether the same has been ascertained from the office of sub-registrar also?)", "Not revoked which is ascertained from the declaration annexed to the said property." if data.poa_involved else "Not Applicable"),
        ("f", "Please comment on the genuineness of POA?", "The POA is genuine" if data.poa_involved else "Not Applicable"),
        ("g", "The unequivocal opinion on the enforceability and validity of the POA.", "The said Power of Attorney is properly executed." if data.poa_involved else "Not Applicable"),
        ("27.", "Whether mortgage is being created by a POA holder, check genuineness of the Power of Attorney and the extent of the powers given therein and whether the same is properly executed/ stamped/ authenticated in terms of the Law of the place, where it is executed.", "Not Applicable"),
        ("28.", "If the property is a flat/apartment or residential/commercial complex", data.property_type),
        ("a", "Promoter’s/Land owner’s title to the land/ building;", data.tenure_type),
        ("b", "Development Agreement/Power of Attorney;", "No"),
        ("c", "Extent of authority of the Developer/builder;", "Sell"),
        ("d", "Independent title verification of the Land and/or building in question;", "Title in respect of flat verified in the SRO"),
        ("e", "Agreement for sale (duly registered);", "Yes, Agreement is duly registered" if data.registration.document_no != "Not Detected" else "Yet to be registered"),
        ("f", "Payment of proper stamp duty;", "Yes, Agreement is duly stamped" if data.registration.stamp_duty_paid > 0 else "To be verified"),
        ("g", "Requirement of registration of sale agreement, development agreement, POA, etc.;", "N. A"),
        ("h", "Approval of building plan, permission of appropriate/local authority, etc.;", "Yes"),
        ("i", "Conveyance in favour of Society/Condominium concerned;", data.conveyance_info),
        ("j", "Occupancy Certificate/allotment letter/letter of possession;", data.oc_info),
        ("k", "Membership details in the Society etc.;", "To be obtained"),
        ("l", "Share Certificates;", "As Above"),
        ("m", "No Objection Letter from the Society;", f"NOC letter to be obtained from the {soc_label}, for creating equitable mortgage."),
        ("n", "All legal requirements under the local/Municipal laws, regarding ownership of flats/Apartments/Building Regulations, Development Control Regulations, Co-operative Societies’ Laws etc.;", "Complied"),
        ("o", "Requirements, for noting the Bank charges on the records of the Housing Society, if any;", "Yes, with Society"),
        ("p", "If the property is a vacant land and construction is yet to be made, approval of layout and other precautions, if any.", "Not Applicable"),
        ("q", "Whether the numbering pattern of the units/flats tally in all documents such as approved plan, agreement plan, etc.", "Yes" if data.rera_applicable else "Not Applicable"),
        ("II.A", "Whether the Real Estate Project comes under Real Estate (Regulation and Development) Act,2016?", "Yes" if data.rera_applicable else "Not Applicable"),
        ("II.B", "Whether the project is registered with the Real Estate Regulatory Authority? If so, the details of such registration are to be furnished,", rera_ans),
        ("II.C", "Whether the registered agreement for sale as prescribed in the above Act/Rules there under is executed?", "Yes"),
        ("II.D", "Whether the details of the apartment/ plot in question are verified with the list of number and types of apartments or plots booked as uploaded by the promoter in the website of Real Estate Regulatory Authority?", "Yes"),
        ("29.", "Encumbrances, Attachments, and/or claims whether of Government, Central or State or other Local authorities or Third-Party claims, Liens etc. and details thereof.", encumbrance_ans),
        ("30.", "The period covered under the Encumbrances Certificate and the name of the person in whose favour the encumbrance is created and if so, satisfaction of charge, if any.", f"{data.encumbrance_period}  No Encumbrance reflect therein."),
        ("31.", "Details regarding property tax or land revenue or other statutory dues paid/payable as on date and if not paid, what remedy?", "Paid"),
        ("32.a", "Urban land ceiling clearance, whether required and if so, details thereon", "No"),
        ("b", "Whether No Objection Certificate under the Income Tax Act is required / obtained?", "Not applicable"),
        ("33.a", "Details of RTC extracts/mutation extracts/ Katha extract pertaining to the property in question.", "Not Applicable"),
        ("b", "Whether the name of mortgagor is reflected as owner in the revenue/Municipal/Village records?", "Yes, As per Index II" if not is_govt else "Yes, As per CIDCO (Authority) Allotment Letter."),
        ("34.a", "Whether the property offered as security is clearly demarcated?", "Yes"),
        ("b", "Whether the demarcation/ partition of the property is legally valid?", "Yes"),
        ("c", "Whether the property has clear access as per documents? (The property should be legally accessible through normal carriers to transport goods to factories / houses, as the case may be).", "Yes"),
        ("35.a", "Whether the property can be identified from the following documents: a) Document in relation to electricity connection; b) Document in relation to water connection; c) Document in relation to Sales Tax Registration, if any applicable; d) Other utility bills, if any.", "To be obtained"),
        ("b", "Discrepancy/doubtful circumstances, if any revealed on such scrutiny?", "No"),
        ("36.a", "Whether the documents i.e. Valuation report / approved sanction plan reflect / indicate any difference / discrepancy in the boundaries in relation to the Title Document / other document. (If the valuation report and /or approved plan are not available at the time of preparation of TIR, please provide these comments subsequently, on receipt of the same).", "Refer Valuer report"),
        ("37.a", "Whether the Bank will be able to enforce SARFAESI Act, if required against the property offered as security?", "Yes"),
        ("b", "Property is SARFAESI compliant", "Yes"),
        ("38.a", "Whether original title deeds are available for creation of equitable mortgage", "Yes"),
        ("b", "In case of absence of original title deeds, details of legal and other requirements for creation of a proper, valid and enforceable mortgage by deposit of certified extracts duly certified etc., as also any precaution to be taken by the Bank in this regard.", "Not applicable"),
        ("39.", "Additional suggestions, if any to safeguard the interest of Bank/ ensuring the perfection of security.", "Before sanctioning the said loan to the prospective Purchasers/ Borrower the Bank Should ascertain the existence and present status of the flat/ Building. Before disbursal of the loan kindly cross verify NOC-Cum Mortgage noting letter issued by the Society/Authority. Upon creation of mortgage, the charge should be recorded in the record of the society by obtaining letter to that effect from Society. In view of various fraudulent instances, bank is advised to verify the genuineness of the original Title Deeds."),
        ("40.", "The specific persons who are required to create mortgage/to deposit documents creating mortgage.", borrower_names),
    ]

    cert_clauses = [
        "I have examined the photocopies of the title deeds which are intended to be deposited relating to the schedule property/(ies) and offered as security by way of Equitable Mortgage and that the documents of title referred to in the Opinion are valid evidence of Right, title and Interest and that if the said Equitable Mortgage is created, it will satisfy the requirements of creation of Equitable Mortgage and I further certify that:-",
        "I have examined the Documents in detail, taking into account all the Guidelines in the check list vide Annexure B and the other relevant factors.",
        "I confirm having made a search in the Land/ Revenue records. I also confirm having verified and checked the records of the relevant Government Offices,/Sub-Registrar(s) Office(s), Revenue Records, Municipal/ Panchayat Office, Land Acquisition Office, Registrar of Companies Office, Wakf Board wherever applicable. I do not find anything adverse which would prevent the Title Holders from creating a valid Mortgage, I am liable /responsible, if any loss is caused to the Bank due to negligence on my part or by my agent in making search. No Encumbrances Noticed.",
        "In case of Loans to Housing Projects/approval of Housing Projects or Home Loans for Flats in Housing Projects, I confirm having made the search of the Proposed development site and state that it is not in Prohibited/Regulated Area, under The Ancient Monuments and Archaeological sites and Remains Act 2010 and prior permission has been obtained from NMA (National Monuments Authority), Whenever required.",
        "Following scrutiny of Land Records/ Revenue Records, relative Title Deeds, no certified copies of such title deeds obtained from the concerned registrar office and encumbrance certificate (EC), I hereby certify the genuineness of the Title Deeds. Suspicious/ Doubt, if any, has been clarified by making necessary enquiries.",
        f"There are no prior Mortgage/Charges/encumbrances whatsoever as could be seen from the Encumbrance Certificate for the period from {data.encumbrance_period} pertaining to the Immovable Property/(ies) covered by above said Title Deeds. The property is free from all Encumbrances, subject to above clause 2.",
        "In case of second/subsequent charge in favour of the Bank, there are no other mortgages/charges other than already stated in the Loan documents and agreed to by the Mortgagor and the Bank (Delete, whichever is inapplicable). (Not Applicable)",
        "Minor/(s) and his/ their interest in the property/(ies) is to the extent of (Specify the share of the Minor with Name). (Strike out if not applicable). (Not Applicable)",
        f"The Mortgage if created, will be available to the Bank for the Liability of the Intending Borrowers {borrower_names} Subject to clause & above.",
        f"I certify that {borrower_names} shall have an absolute, clear and Marketable title over the Schedule property/ (ies), Subject to clause & above I further certify that the above title deeds are genuine and a valid mortgage can be created and the said Mortgage would be enforceable.",
        "In case of creation of Mortgage by Deposit of title deeds, we certify that the deposit of following title deeds/ documents would create a valid and enforceable mortgage.",
        "There are no legal impediments for creation of the Mortgage under any applicable Law/ Rules in force.",
        "It is certified that the property is SARFAESI Compliance.",
    ]

    dep_docs = data.deposit_documents or data.schedule_2_required_originals or []
    flow_paras = data.flow_of_title_paragraphs or [
        f"Further It is observed that, {st.description}" for st in data.devolution_chain
    ]
    yrs_list = [rec.year for rec in data.search_years] or list(range(1997, 2027))
    start_y, end_y = min(yrs_list), max(yrs_list)
    total_amt = data.tir_charge + data.search_charge

    igr_rows_flat: List[Dict[str, str]] = []
    idx2_flat: List[Dict[str, str]] = []
    seen_docs = set()
    for ext_block in (data.live_igr_extracts or []):
        for r in (ext_block.get("rows") or []):
            key = (str(r.get("doc_no") or ""), str(r.get("reg_date") or ""), str(r.get("sro") or ""))
            if key in seen_docs:
                continue
            seen_docs.add(key)
            igr_rows_flat.append({
                "doc_no": str(r.get("doc_no") or "-"),
                "doc_type": str(r.get("doc_type") or "-"),
                "reg_date": str(r.get("reg_date") or "-"),
                "sro": str(r.get("sro") or "-"),
                "parties": ", ".join(r.get("parties") or []) or "-",
                "property": str(r.get("property_description") or "-")[:220],
            })
        for ix in (ext_block.get("index2_records") or []):
            idx2_flat.append({
                "doc_no": str(ix.get("doc_no") or "-"),
                "doc_type": str(ix.get("doc_type") or "-"),
                "consideration": f"Rs. {float(ix.get('consideration') or 0):,.0f}" if ix.get("consideration") else "-",
                "stamp_duty": f"Rs. {float(ix.get('stamp_duty') or 0):,.0f}" if ix.get("stamp_duty") else "-",
                "seller": str(ix.get("seller") or "-"),
                "buyer": str(ix.get("buyer") or "-"),
                "property": str(ix.get("property_desc") or "-")[:200],
            })

    proof_shots: List[Dict[str, str]] = []
    seen_shots = set()
    for item in (getattr(data, "proof_screenshots", None) or []):
        sp = str(item.get("path") or "")
        if sp and sp not in seen_shots and os.path.exists(sp):
            seen_shots.add(sp)
            proof_shots.append({
                "label": str(item.get("label") or os.path.basename(sp)),
                "status": str(item.get("status") or "VERIFIED"),
                "path": sp,
                "filename": str(item.get("filename") or os.path.basename(sp)),
                "captured_at": str(item.get("captured_at") or ""),
            })
    for chk in (data.verification_checks or []):
        sp = str(getattr(chk, "screenshot_path", None) or "")
        if sp and sp not in seen_shots and os.path.exists(sp):
            seen_shots.add(sp)
            proof_shots.append({
                "label": chk.check_name,
                "status": chk.status,
                "path": sp,
                "filename": os.path.basename(sp),
                "captured_at": "",
            })

    downloaded_docs: List[Dict[str, str]] = []
    seen_dl = set()
    raw_dl_items = list(getattr(data, "downloaded_files", None) or [])
    if getattr(data, "case_folder", None):
        try:
            from core.client_downloads import scan_downloaded_data_dir

            raw_dl_items.extend(scan_downloaded_data_dir(data.case_folder))
        except Exception:
            pass
    for item in raw_dl_items:
        nm = str(item.get("name") or "")
        if not nm or nm in seen_dl:
            continue
        seen_dl.add(nm)
        downloaded_docs.append({
            "name": nm,
            "label": str(item.get("label") or nm),
            "portal": str(item.get("portal") or "Portal Search"),
            "ext": str(item.get("ext") or os.path.splitext(nm)[1].lstrip(".").upper() or "FILE"),
            "size": f"{float(item.get('size_kb') or 0):.1f} KB" if item.get("size_kb") is not None else "-",
        })

    return {
        "borrower_names": borrower_names,
        "prop_desc": prop_desc,
        "t0_rows": t0_rows,
        "scrut_docs": scrut_docs,
        "checklist_items": checklist_items,
        "cert_clauses": cert_clauses,
        "dep_docs": dep_docs,
        "flow_paras": flow_paras,
        "sro_short": sro_short,
        "start_y": start_y,
        "end_y": end_y,
        "yrs_count": len(yrs_list),
        "total_amt": total_amt,
        "igr_rows_flat": igr_rows_flat,
        "idx2_flat": idx2_flat,
        "proof_shots": proof_shots,
        "downloaded_docs": downloaded_docs,
        "case_folder": str(getattr(data, "case_folder", None) or ""),
    }


def generate_sbi_title_report_docx(data: TitleInvestigationData, output_path: str) -> str:
    """Generate full SBI Title Investigation Report (Annexure B, C, 1, Search Report & Invoice)."""
    doc = Document()

    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(14.0)
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    style = doc.styles['Normal']
    style.font.name = 'Bookman Old Style'
    style.font.size = Pt(11)
    style.font.color.rgb = RGBColor(0, 0, 0)

    ctx = _prepare_sbi_report_context(data)
    borrower_names = ctx["borrower_names"]
    prop_desc = ctx["prop_desc"]
    t0_rows = ctx["t0_rows"]
    scrut_docs = ctx["scrut_docs"]
    checklist_items = ctx["checklist_items"]
    sro_short = ctx["sro_short"]

    # ── PAGE 1: LETTERHEAD + ANNEXURE B ────────────────────────────────────────
    _add_jm_sbi_letterhead(doc, data)

    p_ab = doc.add_paragraph()
    p_ab.paragraph_format.space_before = Pt(6)
    p_ab.paragraph_format.space_after = Pt(2)
    r_ab = p_ab.add_run("Annexure – B")
    r_ab.bold = True
    r_ab.font.name = "Bookman Old Style"
    r_ab.font.size = Pt(12)

    p_hdr = doc.add_paragraph()
    p_hdr.paragraph_format.space_after = Pt(6)
    r_hdr = p_hdr.add_run("REPORT OF INVESTIGATION OF TITLE IN RESPECT OF IMMOVABLE PROPERTY.")
    r_hdr.bold = True
    r_hdr.font.name = "Bookman Old Style"
    r_hdr.font.size = Pt(12)

    # Table 0: Items 1 to 6
    t0 = doc.add_table(rows=len(t0_rows), cols=3)
    t0.alignment = WD_TABLE_ALIGNMENT.CENTER
    t0.autofit = False
    w0 = [Inches(0.50), Inches(3.25), Inches(3.15)]
    for ri, (c_num, c_q, c_a) in enumerate(t0_rows):
        row = t0.rows[ri]
        for ci, val in enumerate((c_num, c_q, c_a)):
            row.cells[ci].width = w0[ci]
            _write_cell(row.cells[ci], val, bold=(ri in (2, 5) and ci == 2), font_size=10.0)

    # Table 1: Scrutinized documents + 40-point SBI Checklist
    t1 = doc.add_table(rows=1, cols=5)
    t1.alignment = WD_TABLE_ALIGNMENT.CENTER
    t1.autofit = False
    w1 = [Inches(0.50), Inches(1.20), Inches(3.10), Inches(1.15), Inches(0.95)]

    hdr_labels = [
        "Sr. No.",
        "Date of Document",
        "Name of the parties",
        "Original/ Certified Photocopy/ true copy",
        "Whether the original was scrutinized",
    ]
    for ci, lbl in enumerate(hdr_labels):
        t1.rows[0].cells[ci].width = w1[ci]
        _write_cell(t1.rows[0].cells[ci], lbl, bold=True, font_size=9.5, align=WD_ALIGN_PARAGRAPH.CENTER)

    for idx, doc_row in enumerate(scrut_docs, 1):
        r = t1.add_row()
        vals = [
            str(idx),
            doc_row.get("date", "-------"),
            doc_row.get("description", ""),
            doc_row.get("nature", "Photo copy"),
            doc_row.get("original_scrutinized", "No"),
        ]
        for ci, val in enumerate(vals):
            r.cells[ci].width = w1[ci]
            _write_cell(r.cells[ci], val, font_size=9.5, align=WD_ALIGN_PARAGRAPH.CENTER if ci in (0, 3, 4) else WD_ALIGN_PARAGRAPH.LEFT)

    for cl_no, cl_q, cl_a in checklist_items:
        r = t1.add_row()
        # Merge cols 1-2 for question, cols 3-4 for answer
        q_cell = r.cells[1].merge(r.cells[2])
        a_cell = r.cells[3].merge(r.cells[4])
        r.cells[0].width = w1[0]
        q_cell.width = w1[1] + w1[2]
        a_cell.width = w1[3] + w1[4]
        _write_cell(r.cells[0], cl_no, font_size=9.5)
        _write_cell(q_cell, cl_q, font_size=9.5)
        _write_cell(a_cell, cl_a, bold=(cl_no == "40."), font_size=9.5)

    p_note = doc.add_paragraph()
    p_note.paragraph_format.space_before = Pt(6)
    p_note.add_run("Note: In case separate sheets are required, the same may be used, signed and annexed.\n").font.size = Pt(10.5)
    p_note.add_run(f"Date: {data.report_date}\nPlace: Navi Mumbai").font.size = Pt(10.5)

    # ── ANNEXURE C: CERTIFICATE OF TITLE ──────────────────────────────────────
    doc.add_page_break()
    p_ac = doc.add_paragraph()
    p_ac.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_ac = p_ac.add_run("Annexure C")
    r_ac.bold = True
    r_ac.font.size = Pt(12)

    p_ct = doc.add_paragraph()
    p_ct.paragraph_format.space_after = Pt(6)
    r_ct = p_ct.add_run("CERTIFICATE OF TITLE")
    r_ct.bold = True
    r_ct.font.size = Pt(12)

    cert_clauses = [
        "I have examined the photocopies of the title deeds which are intended to be deposited relating to the schedule property/(ies) and offered as security by way of Equitable Mortgage and that the documents of title referred to in the Opinion are valid evidence of Right, title and Interest and that if the said Equitable Mortgage is created, it will satisfy the requirements of creation of Equitable Mortgage and I further certify that:-",
        "I have examined the Documents in detail, taking into account all the Guidelines in the check list vide Annexure B and the other relevant factors.",
        "I confirm having made a search in the Land/ Revenue records. I also confirm having verified and checked the records of the relevant Government Offices,/Sub-Registrar(s) Office(s), Revenue Records, Municipal/ Panchayat Office, Land Acquisition Office, Registrar of Companies Office, Wakf Board wherever applicable. I do not find anything adverse which would prevent the Title Holders from creating a valid Mortgage, I am liable /responsible, if any loss is caused to the Bank due to negligence on my part or by my agent in making search. No Encumbrances Noticed.",
        "In case of Loans to Housing Projects/approval of Housing Projects or Home Loans for Flats in Housing Projects, I confirm having made the search of the Proposed development site and state that it is not in Prohibited/Regulated Area, under The Ancient Monuments and Archaeological sites and Remains Act 2010 and prior permission has been obtained from NMA (National Monuments Authority), Whenever required.",
        "Following scrutiny of Land Records/ Revenue Records, relative Title Deeds, no certified copies of such title deeds obtained from the concerned registrar office and encumbrance certificate (EC), I hereby certify the genuineness of the Title Deeds. Suspicious/ Doubt, if any, has been clarified by making necessary enquiries.",
        f"There are no prior Mortgage/Charges/encumbrances whatsoever as could be seen from the Encumbrance Certificate for the period from {data.encumbrance_period} pertaining to the Immovable Property/(ies) covered by above said Title Deeds. The property is free from all Encumbrances, subject to above clause 2.",
        "In case of second/subsequent charge in favour of the Bank, there are no other mortgages/charges other than already stated in the Loan documents and agreed to by the Mortgagor and the Bank (Delete, whichever is inapplicable). (Not Applicable)",
        "Minor/(s) and his/ their interest in the property/(ies) is to the extent of (Specify the share of the Minor with Name). (Strike out if not applicable). (Not Applicable)",
        f"The Mortgage if created, will be available to the Bank for the Liability of the Intending Borrowers {borrower_names} Subject to clause & above.",
        f"I certify that {borrower_names} shall have an absolute, clear and Marketable title over the Schedule property/ (ies), Subject to clause & above I further certify that the above title deeds are genuine and a valid mortgage can be created and the said Mortgage would be enforceable.",
        "In case of creation of Mortgage by Deposit of title deeds, we certify that the deposit of following title deeds/ documents would create a valid and enforceable mortgage.",
        "There are no legal impediments for creation of the Mortgage under any applicable Law/ Rules in force.",
        "It is certified that the property is SARFAESI Compliance.",
    ]
    for ctext in cert_clauses:
        cp = doc.add_paragraph(ctext)
        cp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        cp.paragraph_format.space_after = Pt(4)
        cp.paragraph_format.line_spacing = 1.15
        for run in cp.runs:
            run.font.size = Pt(10.5)

    dep_docs = data.deposit_documents or data.schedule_2_required_originals or []
    t2 = doc.add_table(rows=max(1, len(dep_docs)), cols=4)
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    t2.autofit = False
    w2 = [Inches(0.45), Inches(1.30), Inches(4.05), Inches(1.10)]
    for ri, dep in enumerate(dep_docs):
        row = t2.rows[ri]
        vals = [
            "",
            dep.get("date", "-------"),
            dep.get("description", ""),
            dep.get("nature", "Original"),
        ]
        for ci, val in enumerate(vals):
            row.cells[ci].width = w2[ci]
            _write_cell(row.cells[ci], val, font_size=9.5, align=WD_ALIGN_PARAGRAPH.CENTER if ci in (0, 3) else WD_ALIGN_PARAGRAPH.LEFT)

    p_sched = doc.add_paragraph()
    p_sched.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sched.paragraph_format.space_before = Pt(10)
    p_sched.paragraph_format.space_after = Pt(4)
    r_sch = p_sched.add_run("SCHEDULE OF THE PROPERTY/IES")
    r_sch.bold = True
    r_sch.font.size = Pt(11.5)

    p_sd = doc.add_paragraph(prop_desc + ".")
    p_sd.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_sd.paragraph_format.space_after = Pt(8)
    for run in p_sd.runs:
        run.font.size = Pt(10.5)

    p_dt2 = doc.add_paragraph(f"Date: {data.report_date}\nPlace: Navi Mumbai")
    for run in p_dt2.runs:
        run.font.size = Pt(10.5)

    # ── ANNEXURE 1: FLOW OF TITLE ─────────────────────────────────────────────
    doc.add_page_break()
    p_a1 = doc.add_paragraph()
    p_a1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_a1 = p_a1.add_run("Annexure – 1")
    r_a1.bold = True
    r_a1.font.size = Pt(12)

    p_ft = doc.add_paragraph()
    p_ft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ft.paragraph_format.space_after = Pt(8)
    r_ft = p_ft.add_run("FLOW OF TITLE")
    r_ft.bold = True
    r_ft.font.size = Pt(12)

    flow_paras = data.flow_of_title_paragraphs or [
        f"Further It is observed that, {st.description}" for st in data.devolution_chain
    ]
    for fp_txt in flow_paras:
        fp = doc.add_paragraph(fp_txt)
        fp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        fp.paragraph_format.space_after = Pt(6)
        fp.paragraph_format.line_spacing = 1.15
        for run in fp.runs:
            run.font.size = Pt(10.5)

    p_dt3 = doc.add_paragraph(f"Date: {data.report_date}\nPlace: Navi Mumbai")
    p_dt3.paragraph_format.space_before = Pt(8)
    for run in p_dt3.runs:
        run.font.size = Pt(10.5)

    # ── SEARCH REPORT ─────────────────────────────────────────────────────────
    doc.add_page_break()
    p_sr = doc.add_paragraph()
    p_sr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sr.paragraph_format.space_after = Pt(6)
    r_sr = p_sr.add_run("S E A R C H   R E P O R T")
    r_sr.bold = True
    r_sr.font.size = Pt(13)

    p_srp = doc.add_paragraph(prop_desc + ".")
    p_srp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_srp.paragraph_format.space_after = Pt(6)
    for run in p_srp.runs:
        run.font.size = Pt(10.5)

    p_own = doc.add_paragraph()
    p_own.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_own.paragraph_format.space_after = Pt(6)
    r_own = p_own.add_run(f"OWNER: {borrower_names}")
    r_own.bold = True
    r_own.font.size = Pt(11)

    yrs_list = [rec.year for rec in data.search_years] or list(range(1997, 2027))
    start_y, end_y = min(yrs_list), max(yrs_list)
    p_scert = doc.add_paragraph(
        f"THIS IS TO CERTIFY THAT I have taken search in respect of the above said property for the "
        f"period of {len(yrs_list)} years from {start_y} to {end_y} in the Office of Sub-Registrar {sro_short} which is as follows: -\nYEARS :-"
    )
    p_scert.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_scert.paragraph_format.space_after = Pt(4)
    for run in p_scert.runs:
        run.font.size = Pt(10.5)

    t3 = doc.add_table(rows=len(data.search_years), cols=2)
    t3.alignment = WD_TABLE_ALIGNMENT.CENTER
    t3.autofit = False
    w3 = [Inches(0.95), Inches(5.95)]
    for ri, rec in enumerate(data.search_years):
        row = t3.rows[ri]
        row.cells[0].width = w3[0]
        row.cells[1].width = w3[1]
        _write_cell(row.cells[0], str(rec.year), bold=True, font_size=9.5, align=WD_ALIGN_PARAGRAPH.CENTER)
        _write_cell(row.cells[1], rec.entry_summary, font_size=9.5)

    if data.verification_checks:
        p_portal_hdr = doc.add_paragraph()
        p_portal_hdr.paragraph_format.space_before = Pt(8)
        p_portal_hdr.paragraph_format.space_after = Pt(4)
        r_ph = p_portal_hdr.add_run("ONLINE GOVERNMENT PORTAL & PUBLIC API VERIFICATION MATRIX:")
        r_ph.bold = True
        r_ph.font.name = "Bookman Old Style"
        r_ph.font.size = Pt(10.5)
        vc_rows = [[c.check_name, c.source, c.status, c.details] for c in data.verification_checks]
        _add_styled_table(
            doc,
            ["Portal / Check", "Authority / URL", "Status", "Observed Result"],
            vc_rows,
            [Inches(1.65), Inches(1.45), Inches(1.10), Inches(2.70)],
            center_cols=(2,),
        )

    if ctx["igr_rows_flat"]:
        p_igr_hdr = doc.add_paragraph()
        p_igr_hdr.paragraph_format.space_before = Pt(8)
        p_igr_hdr.paragraph_format.space_after = Pt(4)
        r_ih = p_igr_hdr.add_run("LIVE IGR FREESEARCH EXTRACTED RECORDS:")
        r_ih.bold = True
        r_ih.font.name = "Bookman Old Style"
        r_ih.font.size = Pt(10.5)
        igr_tbl_rows = [
            [r["doc_no"], r["doc_type"], r["reg_date"], r["sro"], r["parties"], r["property"]]
            for r in ctx["igr_rows_flat"][:15]
        ]
        _add_styled_table(
            doc,
            ["Doc No.", "Document Type", "Reg. Date", "SRO", "Parties", "Property Description"],
            igr_tbl_rows,
            [Inches(0.75), Inches(1.15), Inches(0.85), Inches(1.05), Inches(1.30), Inches(1.80)],
            center_cols=(0, 2),
        )

    if ctx["idx2_flat"]:
        p_ix_hdr = doc.add_paragraph()
        p_ix_hdr.paragraph_format.space_before = Pt(8)
        p_ix_hdr.paragraph_format.space_after = Pt(4)
        r_xh = p_ix_hdr.add_run("LIVE EXTRACTED IGR INDEX-II (SUCHI KR. 2) DETAILS:")
        r_xh.bold = True
        r_xh.font.name = "Bookman Old Style"
        r_xh.font.size = Pt(10.5)
        ix_tbl_rows = [
            [x["doc_no"], x["doc_type"], x["consideration"], x["stamp_duty"], x["seller"], x["buyer"], x["property"]]
            for x in ctx["idx2_flat"][:10]
        ]
        _add_styled_table(
            doc,
            ["Doc No.", "Nature", "Consideration", "Stamp Duty", "Seller", "Buyer", "Property Description"],
            ix_tbl_rows,
            [Inches(0.85), Inches(0.95), Inches(0.90), Inches(0.85), Inches(1.00), Inches(1.00), Inches(1.35)],
            center_cols=(0, 2, 3),
        )

    if ctx.get("downloaded_docs"):
        p_dl_hdr = doc.add_paragraph()
        p_dl_hdr.paragraph_format.space_before = Pt(8)
        p_dl_hdr.paragraph_format.space_after = Pt(4)
        r_dlh = p_dl_hdr.add_run("DOWNLOADED PORTAL DOCUMENTS & CLIENT ARCHIVE (downloaded_data):")
        r_dlh.bold = True
        r_dlh.font.name = "Bookman Old Style"
        r_dlh.font.size = Pt(10.5)
        dl_tbl_rows = [
            [d["label"], d["portal"], d["name"], d["ext"], d["size"]]
            for d in ctx["downloaded_docs"][:30]
        ]
        _add_styled_table(
            doc,
            ["Document / Record", "Portal / Authority", "Saved Filename", "Type", "Size"],
            dl_tbl_rows,
            [Inches(2.15), Inches(1.35), Inches(2.15), Inches(0.55), Inches(0.70)],
            center_cols=(3, 4),
        )

    p_snote = doc.add_paragraph(
        f"(Note:- {sro_short} From {start_y} to {end_y} Manual & Computer Index II is not properly maintained & I Have taken search only index II books available on records)\n"
        f"Attached the Govt. Fees paid vide Challan Dated {data.report_date}.\n"
        f"Dated :- {data.report_date}\n"
        f"Place :- Navi Mumbai"
    )
    p_snote.paragraph_format.space_before = Pt(6)
    p_snote.paragraph_format.line_spacing = 1.15
    for run in p_snote.runs:
        run.font.size = Pt(10.5)

    # ── INVOICE PAGE ──────────────────────────────────────────────────────────
    doc.add_page_break()
    _add_jm_sbi_letterhead(doc, data)

    inv_meta = doc.add_table(rows=3, cols=2)
    inv_meta.alignment = WD_TABLE_ALIGNMENT.CENTER
    inv_meta.autofit = False
    inv_meta.columns[0].width = Inches(4.0)
    inv_meta.columns[1].width = Inches(2.9)
    inv_rows = [
        ("To,", f"Invoice No. {data.invoice_no}"),
        ("The Assistant General Manager,", f"Invoice Date :- {data.report_date}"),
        (f"{data.sbi_branch}", "Reverse charge :- YES"),
    ]
    for ri, (ltxt, rtxt) in enumerate(inv_rows):
        for ci, txt in enumerate((ltxt, rtxt)):
            c = inv_meta.cell(ri, ci)
            set_cell_border(c, top={'val': 'none', 'sz': 0, 'color': 'FFFFFF'}, bottom={'val': 'none', 'sz': 0, 'color': 'FFFFFF'}, left={'val': 'none', 'sz': 0, 'color': 'FFFFFF'}, right={'val': 'none', 'sz': 0, 'color': 'FFFFFF'})
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if ci == 1 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(1)
            r = p.add_run(txt)
            r.font.size = Pt(11)
            r.bold = (ri == 0 and ci == 1)

    total_amt = data.tir_charge + data.search_charge
    p_inv_body = doc.add_paragraph()
    p_inv_body.paragraph_format.space_before = Pt(10)
    p_inv_body.paragraph_format.line_spacing = 1.2
    p_inv_body.add_run("Respected Madam / Sir,\n").font.size = Pt(11)
    r_sub_b = p_inv_body.add_run(f"      Sub: - Bill of Borrower {borrower_names}\n\n")
    r_sub_b.bold = True
    r_sub_b.font.size = Pt(11)
    p_inv_body.add_run(f"Prepared Title Search Report in {prop_desc}.\n").font.size = Pt(11)

    p_inv_title = doc.add_paragraph()
    p_inv_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_inv_title.paragraph_format.space_before = Pt(8)
    p_inv_title.paragraph_format.space_after = Pt(6)
    r_it = p_inv_title.add_run("INVOICE")
    r_it.bold = True
    r_it.underline = True
    r_it.font.size = Pt(12)

    p_charges = doc.add_paragraph()
    p_charges.paragraph_format.line_spacing = 1.25
    r_ch = p_charges.add_run(
        f"Title Investigation Report Charges\t\t\t\tRs. {data.tir_charge:,}/-\n"
        f"Search Receipt Charges\t\t\t\t\tRs.   {data.search_charge:,}/-\n"
        f"======================================================================\n"
        f"Total\t\t\t\t\t\t\t\tRs. {total_amt:,}/-\n"
        f"======================================================================\n"
        f"({_amount_in_words_simple(total_amt)})\n\n"
        "Please credit above said amount to our firm\n"
        "Demo Legal Associates\n"
        "A/c. No. 00000000000,\n"
        "IFSC. Code No. SBIN0000000,\n"
        "PAN No. AAAAA0000A\n"
        "Sample Bank Branch.\n"
        "UPI / Mobile No. +91 90000 00001.\n\n"
        "Thanking You,"
    )
    r_ch.font.size = Pt(11)

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    doc.save(output_path)
    return output_path


def render_sbi_report_html(data: TitleInvestigationData) -> str:
    """Render the exact JM Associates SBI Title Investigation Report for in-browser viewing & printing."""
    ctx = _prepare_sbi_report_context(data)
    esc = lambda s: html_lib.escape(str(s or ""))

    def _letterhead_html() -> str:
        return f"""
        <div class="border-b-[3px] border-black pb-2 mb-2 flex justify-between items-start gap-4">
          <div class="w-1/2 text-[13px] leading-snug">
            <div class="text-[20px] font-bold tracking-wide" style="font-family:'Algerian', Georgia, serif;">DEMO LEGAL ASSOCIATES</div>
            <div class="italic text-[11px] -mt-1 mb-1">Advocates &amp; legal consultants</div>
            <div class="font-bold">ADV. A. K. VERMA (DEMO)</div>
            <div>(B.L.S., LL.B.,)</div>
            <div>(Mob: +91 90000 00001)</div>
            <div>Office No. +91 90000 00002</div>
            <div>Office Land-Line No. 022-00000000</div>
          </div>
          <div class="w-1/2 text-right text-[12px] leading-snug">
            <img src="/assets/jm_advocate_logo.png" alt="Advocate Emblem" class="h-14 ml-auto mb-1 object-contain" onerror="this.style.display='none'">
            <div class="font-bold">OFFICE No. 101, DEMO CHAMBERS,</div>
            <div>PLOT NO. 01, SEC – 11,</div>
            <div>CBD BELAPUR 400-614</div>
            <div>NAVI MUMBAI</div>
            <div>Email id: {esc(data.advocate_email)}</div>
          </div>
        </div>
        <div class="flex justify-between font-bold text-[12.5px] mb-3">
          <span>Ref:- {esc(data.report_ref_no)}</span>
          <span>Date:- {esc(data.report_date)}</span>
        </div>"""

    t0_html = "".join(
        f"<tr><td class='border border-black px-2 py-1 text-center w-12 font-semibold'>{esc(n)}</td>"
        f"<td class='border border-black px-2 py-1 w-1/2'>{esc(q)}</td>"
        f"<td class='border border-black px-2 py-1 {'font-bold' if i in (2, 5) else ''}'>{esc(a)}</td></tr>"
        for i, (n, q, a) in enumerate(ctx["t0_rows"])
    )
    scrut_html = "".join(
        f"<tr><td class='border border-black px-2 py-1 text-center'>{idx}</td>"
        f"<td class='border border-black px-2 py-1'>{esc(r.get('date','-------'))}</td>"
        f"<td class='border border-black px-2 py-1'>{esc(r.get('description',''))}</td>"
        f"<td class='border border-black px-2 py-1 text-center'>{esc(r.get('nature','Photo copy'))}</td>"
        f"<td class='border border-black px-2 py-1 text-center'>{esc(r.get('original_scrutinized','No'))}</td></tr>"
        for idx, r in enumerate(ctx["scrut_docs"], 1)
    )
    chk_html = "".join(
        f"<tr><td class='border border-black px-2 py-1 text-center {'font-bold' if qno and qno[0].isdigit() else ''}'>{esc(qno)}</td>"
        f"<td colspan='2' class='border border-black px-2 py-1 {'font-bold' if qno == '' and qtxt.startswith('If ') else ''}'>{esc(qtxt)}</td>"
        f"<td colspan='2' class='border border-black px-2 py-1 {'font-bold' if qno == '40.' else ''}'>{esc(qans)}</td></tr>"
        for qno, qtxt, qans in ctx["checklist_items"]
    )
    cert_html = "".join(f"<p class='mb-2 text-justify leading-relaxed'>{esc(c)}</p>" for c in ctx["cert_clauses"])
    dep_html = "".join(
        f"<tr><td class='border border-black px-2 py-1 text-center w-10'></td>"
        f"<td class='border border-black px-2 py-1 w-32'>{esc(d.get('date','-------'))}</td>"
        f"<td class='border border-black px-2 py-1'>{esc(d.get('description',''))}</td>"
        f"<td class='border border-black px-2 py-1 text-center w-28'>{esc(d.get('nature','Original'))}</td></tr>"
        for d in ctx["dep_docs"]
    )
    flow_html = "".join(f"<p class='mb-3 text-justify leading-relaxed'>{esc(fp)}</p>" for fp in ctx["flow_paras"])
    sr_html = "".join(
        f"<tr><td class='border border-black px-2 py-1 text-center font-bold w-24'>{rec.year}</td>"
        f"<td class='border border-black px-2 py-1'>{esc(rec.entry_summary)}</td></tr>"
        for rec in data.search_years
    )
    portal_matrix_html = ""
    if data.verification_checks:
        pm_rows = "".join(
            f"<tr><td class='border border-black px-2 py-1 font-semibold'>{esc(c.check_name)}</td>"
            f"<td class='border border-black px-2 py-1 text-[11px]'>{esc(c.source)}</td>"
            f"<td class='border border-black px-2 py-1 text-center font-bold'>{esc(c.status)}</td>"
            f"<td class='border border-black px-2 py-1'>{esc(c.details)}</td></tr>"
            for c in data.verification_checks
        )
        portal_matrix_html = f"""
        <div class="mt-4">
          <h5 class="font-bold text-[12.5px] mb-1.5">ONLINE GOVERNMENT PORTAL &amp; PUBLIC API VERIFICATION MATRIX:</h5>
          <table class="w-full border-collapse text-[11.5px]">
            <thead><tr class="bg-slate-100 font-bold text-center">
              <th class="border border-black px-2 py-1">Portal / Check</th>
              <th class="border border-black px-2 py-1">Authority / URL</th>
              <th class="border border-black px-2 py-1 w-28">Status</th>
              <th class="border border-black px-2 py-1">Observed Result</th>
            </tr></thead>
            <tbody>{pm_rows}</tbody>
          </table>
        </div>"""
    igr_extract_html = ""
    if ctx["igr_rows_flat"]:
        ir_rows = "".join(
            f"<tr><td class='border border-black px-2 py-1 text-center font-bold'>{esc(r['doc_no'])}</td>"
            f"<td class='border border-black px-2 py-1'>{esc(r['doc_type'])}</td>"
            f"<td class='border border-black px-2 py-1 text-center'>{esc(r['reg_date'])}</td>"
            f"<td class='border border-black px-2 py-1'>{esc(r['sro'])}</td>"
            f"<td class='border border-black px-2 py-1'>{esc(r['parties'])}</td>"
            f"<td class='border border-black px-2 py-1'>{esc(r['property'])}</td></tr>"
            for r in ctx["igr_rows_flat"][:15]
        )
        igr_extract_html = f"""
        <div class="mt-4">
          <h5 class="font-bold text-[12.5px] mb-1.5">LIVE IGR FREESEARCH EXTRACTED RECORDS:</h5>
          <table class="w-full border-collapse text-[11.5px]">
            <thead><tr class="bg-slate-100 font-bold text-center">
              <th class="border border-black px-2 py-1">Doc No.</th>
              <th class="border border-black px-2 py-1">Document Type</th>
              <th class="border border-black px-2 py-1">Reg. Date</th>
              <th class="border border-black px-2 py-1">SRO</th>
              <th class="border border-black px-2 py-1">Parties</th>
              <th class="border border-black px-2 py-1">Property Description</th>
            </tr></thead>
            <tbody>{ir_rows}</tbody>
          </table>
        </div>"""
    idx2_extract_html = ""
    if ctx["idx2_flat"]:
        ix_rows = "".join(
            f"<tr><td class='border border-black px-2 py-1 text-center font-bold'>{esc(x['doc_no'])}</td>"
            f"<td class='border border-black px-2 py-1'>{esc(x['doc_type'])}</td>"
            f"<td class='border border-black px-2 py-1 text-right'>{esc(x['consideration'])}</td>"
            f"<td class='border border-black px-2 py-1 text-right'>{esc(x['stamp_duty'])}</td>"
            f"<td class='border border-black px-2 py-1'>{esc(x['seller'])}</td>"
            f"<td class='border border-black px-2 py-1'>{esc(x['buyer'])}</td>"
            f"<td class='border border-black px-2 py-1'>{esc(x['property'])}</td></tr>"
            for x in ctx["idx2_flat"][:10]
        )
        idx2_extract_html = f"""
        <div class="mt-4">
          <h5 class="font-bold text-[12.5px] mb-1.5">LIVE EXTRACTED IGR INDEX-II (SUCHI KR. 2) DETAILS:</h5>
          <table class="w-full border-collapse text-[11.5px]">
            <thead><tr class="bg-slate-100 font-bold text-center">
              <th class="border border-black px-2 py-1">Doc No.</th>
              <th class="border border-black px-2 py-1">Nature</th>
              <th class="border border-black px-2 py-1">Consideration</th>
              <th class="border border-black px-2 py-1">Stamp Duty</th>
              <th class="border border-black px-2 py-1">Seller</th>
              <th class="border border-black px-2 py-1">Buyer</th>
              <th class="border border-black px-2 py-1">Property</th>
            </tr></thead>
            <tbody>{ix_rows}</tbody>
          </table>
        </div>"""

    dl_archive_html = ""
    if ctx.get("downloaded_docs"):
        dl_rows_h = "".join(
            f"<tr><td class='border border-black px-2 py-1'>{esc(d['label'])}</td>"
            f"<td class='border border-black px-2 py-1'>{esc(d['portal'])}</td>"
            f"<td class='border border-black px-2 py-1 font-mono text-[10.5px]'>{esc(d['name'])}</td>"
            f"<td class='border border-black px-2 py-1 text-center font-bold'>{esc(d['ext'])}</td>"
            f"<td class='border border-black px-2 py-1 text-right'>{esc(d['size'])}</td></tr>"
            for d in ctx["downloaded_docs"][:30]
        )
        dl_archive_html = f"""
        <div class="mt-4">
          <h5 class="font-bold text-[12.5px] mb-1.5">DOWNLOADED PORTAL DOCUMENTS &amp; CLIENT ARCHIVE (downloaded_data):</h5>
          <table class="w-full border-collapse text-[11.5px]">
            <thead><tr class="bg-slate-100 font-bold text-center">
              <th class="border border-black px-2 py-1">Document / Record</th>
              <th class="border border-black px-2 py-1">Portal / Authority</th>
              <th class="border border-black px-2 py-1">Saved Filename</th>
              <th class="border border-black px-2 py-1">Type</th>
              <th class="border border-black px-2 py-1">Size</th>
            </tr></thead>
            <tbody>{dl_rows_h}</tbody>
          </table>
        </div>"""

    # Keep formal Word & HTML deliverables clean; screenshots stay archived in the case folder for advocate reference.
    return f"""
    <div class="sbi-paper bg-white text-black mx-auto p-6 md:p-10 shadow-sm border border-slate-300 space-y-8 text-[13px]" style="background-color:#ffffff;color:#000000;font-family:'Bookman Old Style', Georgia, serif; max-width:920px;">
      <section>
        {_letterhead_html()}
        <h3 class="font-bold text-[15px] mt-3">Annexure – B</h3>
        <h4 class="font-bold text-[14px] mb-3">REPORT OF INVESTIGATION OF TITLE IN RESPECT OF IMMOVABLE PROPERTY.</h4>
        <table class="w-full border-collapse text-[12px] mb-3"><tbody>{t0_html}</tbody></table>
        <table class="w-full border-collapse text-[12px]">
          <thead>
            <tr class="bg-slate-50 font-bold text-center">
              <th class="border border-black px-2 py-1.5 w-12">Sr. No.</th>
              <th class="border border-black px-2 py-1.5 w-32">Date of Document</th>
              <th class="border border-black px-2 py-1.5">Name of the parties</th>
              <th class="border border-black px-2 py-1.5 w-28">Original / Photocopy</th>
              <th class="border border-black px-2 py-1.5 w-28">Original Scrutinized</th>
            </tr>
          </thead>
          <tbody>{scrut_html}{chk_html}</tbody>
        </table>
        <div class="mt-4 text-[12.5px]">
          <p>Note: In case separate sheets are required, the same may be used, signed and annexed.</p>
          <p class="mt-1">Date: {esc(data.report_date)}<br>Place: Navi Mumbai</p>
        </div>
      </section>
      <hr class="border-t-2 border-dashed border-slate-300 my-6">
      <section>
        <div class="text-right font-bold text-[15px]">Annexure C</div>
        <h4 class="font-bold text-[14px] mb-3">CERTIFICATE OF TITLE</h4>
        <div class="text-[12.5px]">{cert_html}</div>
        <table class="w-full border-collapse text-[12px] mt-3"><tbody>{dep_html}</tbody></table>
        <h4 class="text-center font-bold text-[14px] mt-6 mb-2">SCHEDULE OF THE PROPERTY/IES</h4>
        <p class="text-justify leading-relaxed text-[12.5px]">{esc(ctx['prop_desc'])}.</p>
        <p class="mt-3 text-[12.5px]">Date: {esc(data.report_date)}<br>Place: Navi Mumbai</p>
      </section>
      <hr class="border-t-2 border-dashed border-slate-300 my-6">
      <section>
        <div class="text-right font-bold text-[15px]">Annexure – 1</div>
        <h4 class="text-center font-bold text-[14px] mb-4">FLOW OF TITLE</h4>
        <div class="text-[12.5px]">{flow_html}</div>
        <p class="mt-3 text-[12.5px]">Date: {esc(data.report_date)}<br>Place: Navi Mumbai</p>
      </section>
      <hr class="border-t-2 border-dashed border-slate-300 my-6">
      <section>
        <h4 class="text-center font-bold text-[15px] tracking-widest mb-3">S E A R C H &nbsp;&nbsp; R E P O R T</h4>
        <p class="text-justify leading-relaxed text-[12.5px] mb-3">{esc(ctx['prop_desc'])}.</p>
        <p class="text-center font-bold text-[13px] mb-3">OWNER: {esc(ctx['borrower_names'])}</p>
        <p class="text-justify text-[12.5px] mb-2">
          THIS IS TO CERTIFY THAT I have taken search in respect of the above said property for the period of {ctx['yrs_count']} years from {ctx['start_y']} to {ctx['end_y']} in the Office of Sub-Registrar {esc(ctx['sro_short'])} which is as follows :-<br><strong>YEARS :-</strong>
        </p>
        <table class="w-full border-collapse text-[12px]"><tbody>{sr_html}</tbody></table>
        {portal_matrix_html}
        {igr_extract_html}
        {idx2_extract_html}
        {dl_archive_html}
        <div class="mt-3 text-[12.5px] leading-relaxed">
          <p>(Note:- {esc(ctx['sro_short'])} From {ctx['start_y']} to {ctx['end_y']} Manual &amp; Computer Index II is not properly maintained &amp; I Have taken search only index II books available on records)</p>
          <p>Attached the Govt. Fees paid vide Challan Dated {esc(data.report_date)}.<br>Dated :- {esc(data.report_date)}<br>Place :- Navi Mumbai</p>
        </div>
      </section>
      <hr class="border-t-2 border-dashed border-slate-300 my-6">
      <section>
        {_letterhead_html()}
        <div class="flex justify-between text-[13px] mb-4">
          <div>
            <div>To,</div>
            <div>The Assistant General Manager,</div>
            <div>{esc(data.sbi_branch)}</div>
          </div>
          <div class="text-right">
            <div class="font-bold">Invoice No. {esc(data.invoice_no)}</div>
            <div>Invoice Date :- {esc(data.report_date)}</div>
            <div>Reverse charge :- YES</div>
          </div>
        </div>
        <p class="mb-2">Respected Madam / Sir,</p>
        <p class="font-bold mb-2 ml-6">Sub: - Bill of Borrower {esc(ctx['borrower_names'])}</p>
        <p class="mb-4">Prepared Title Search Report in {esc(ctx['prop_desc'])}.</p>
        <h4 class="text-center font-bold underline text-[14px] mb-4">INVOICE</h4>
        <div class="max-w-lg mx-auto border-y-2 border-black py-2 text-[13px] space-y-1">
          <div class="flex justify-between"><span>Title Investigation Report Charges</span><span>Rs. {data.tir_charge:,}/-</span></div>
          <div class="flex justify-between"><span>Search Receipt Charges</span><span>Rs. {data.search_charge:,}/-</span></div>
          <div class="flex justify-between font-bold border-t-2 border-black pt-1 mt-1"><span>Total</span><span>Rs. {ctx['total_amt']:,}/-</span></div>
        </div>
        <p class="text-center text-[12.5px] mt-2">({esc(_amount_in_words_simple(ctx['total_amt']))})</p>
        <div class="mt-5 text-[12.5px] leading-relaxed">
          <p>Please credit above said amount to our firm</p>
          <p class="font-bold">Demo Legal Associates</p>
          <p>A/c. No. 00000000000, IFSC. Code No. SBIN0000000, PAN No. AAAAA0000A</p>
          <p>Sample Bank Branch. | UPI / Mobile No. +91 90000 00001.</p>
          <p class="mt-4">Thanking You,</p>
        </div>
      </section>
    </div>"""


def generate_title_report_docx(data: TitleInvestigationData, output_path: str) -> str:
    if (getattr(data, "report_format", "lic") or "lic").lower() == "sbi":
        return generate_sbi_title_report_docx(data, output_path)
    doc = Document()
    
    # Page setup - Standard Letter / A4 with 0.8 inch margins
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    # Styles
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Times New Roman'
    font.size = Pt(11)
    font.color.rgb = RGBColor(30, 30, 30)

    # 1. Header Block (Advocate Letterhead)
    header_p = doc.add_paragraph()
    header_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_firm = header_p.add_run("DEMO LEGAL ASSOCIATES\n")
    run_firm.bold = True
    run_firm.font.size = Pt(18)
    run_firm.font.color.rgb = RGBColor(16, 44, 87)
    
    run_sub = header_p.add_run("ADVOCATES & LEGAL CONSULTANTS\n")
    run_sub.bold = True
    run_sub.font.size = Pt(11)
    run_sub.font.color.rgb = RGBColor(80, 80, 80)
    
    run_adv = header_p.add_run(f"{data.advocate_name}\n")
    run_adv.bold = True
    run_adv.font.size = Pt(10)
    
    run_contact = header_p.add_run(f"{data.advocate_details}\n")
    run_contact.font.size = Pt(9)
    run_contact.font.italic = True
    
    # Horizontal Divider Line
    div_p = doc.add_paragraph()
    div_p.paragraph_format.space_before = Pt(2)
    div_p.paragraph_format.space_after = Pt(12)
    div_run = div_p.add_run("―" * 58)
    div_run.font.color.rgb = RGBColor(150, 150, 150)
    div_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Reference & Date Table
    meta_table = doc.add_table(rows=1, cols=2)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_table.autofit = False
    meta_table.columns[0].width = Inches(3.5)
    meta_table.columns[1].width = Inches(3.2)
    
    p_left = meta_table.cell(0, 0).paragraphs[0]
    p_left.add_run(f"Ref:- {data.report_ref_no}").bold = True
    p_right = meta_table.cell(0, 1).paragraphs[0]
    p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_right.add_run(f"Date:- {data.report_date}").bold = True

    # Title Banner
    banner_p = doc.add_paragraph()
    banner_p.paragraph_format.space_before = Pt(14)
    banner_p.paragraph_format.space_after = Pt(14)
    banner_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    banner_run = banner_p.add_run("TITLE INVESTIGATION REPORT")
    banner_run.bold = True
    banner_run.font.size = Pt(15)
    banner_run.font.underline = True
    banner_run.font.color.rgb = RGBColor(16, 44, 87)

    # Addressee Block
    addr_p = doc.add_paragraph()
    addr_p.paragraph_format.space_after = Pt(10)
    addr_p.paragraph_format.line_spacing = 1.15
    addr_p.add_run("To,\n").bold = True
    addr_p.add_run(f"The Area Manager,\n{data.bank_name}\n{data.bank_branch}\n\nDear Sir/Madam,\n")
    addr_p.add_run(f"Ref No.: {data.ref_no}\n")
    addr_p.add_run(f"Title Reference Loan Account Number: {data.loan_account_no}\n").bold = True

    # Applicant Name
    purchaser_names = " & ".join([p.name.upper() for p in data.purchasers])
    app_p = doc.add_paragraph()
    app_p.paragraph_format.space_after = Pt(10)
    app_p.add_run("NAME OF THE APPLICANT(S):\t").bold = True
    app_p.add_run(f"{purchaser_names}\n").bold = True

    # Subject Property Reference
    subj_p = doc.add_paragraph()
    subj_p.paragraph_format.space_after = Pt(12)
    subj_p.paragraph_format.line_spacing = 1.15
    subj_p.add_run("Ref: Title Report in respect of ").bold = True
    
    prop = data.property
    prop_desc_text = (
        f"Flat No. {prop.flat_no}, on {prop.floor} Floor, (Admeasuring {prop.carpet_area_sqmt:.3f} Sq. Mtrs. "
        f"/ {prop.carpet_area_sqmt * 10.7639:.2f} Sq. Ft.) {f'in Wing {prop.wing}, ' if prop.wing else ''}"
        f"in the Building known as “{prop.building_name.upper()}” constructed on Plot No. {prop.plot_no}, "
        f"Sector No. {prop.sector_no}, at {prop.node_village}, Taluka {prop.taluka} & District {prop.district}."
    )
    subj_p.add_run(prop_desc_text)

    # 1. DESCRIPTION OF IMMOVABLE PROPERTY
    h1 = doc.add_paragraph()
    h1.paragraph_format.space_before = Pt(12)
    h1.add_run("1. DESCRIPTION OF IMMOVABLE PROPERTY:").bold = True
    p1 = doc.add_paragraph(prop_desc_text)
    p1.paragraph_format.line_spacing = 1.15
    
    if prop.boundaries:
        bp = doc.add_paragraph()
        bp.add_run("Boundaries of the Plot:\n").bold = True
        for side, bnd in prop.boundaries.items():
            bp.add_run(f"  • {side}: {bnd}\n")

    # 2. DEVOLUTION OF TITLE
    h2 = doc.add_paragraph()
    h2.paragraph_format.space_before = Pt(12)
    h2.add_run("2. DEVOLUTION OF TITLE (LAND & FLAT HISTORY):").bold = True
    
    intro_dev = doc.add_paragraph("We have perused the documents forwarded to us and found that:")
    intro_dev.paragraph_format.space_after = Pt(6)

    for stage in data.devolution_chain:
        sp = doc.add_paragraph()
        sp.paragraph_format.line_spacing = 1.15
        sp.paragraph_format.space_after = Pt(8)
        run_obs = sp.add_run("Further it is observed that, ")
        run_obs.bold = True
        sp.add_run(stage.description)

    # 3. MINOR INTEREST
    h3 = doc.add_paragraph()
    h3.paragraph_format.space_before = Pt(10)
    h3.add_run("3. MINOR INTEREST:").bold = True
    doc.add_paragraph("As per documents forwarded to us, we find that minor interest is not involved.")

    # 4. POSSESSION
    h4 = doc.add_paragraph()
    h4.paragraph_format.space_before = Pt(10)
    h4.add_run("4. POSSESSION:").bold = True
    doc.add_paragraph("Property under construction / possession handed over as per terms of registered Agreement for Sale. It is advisable to make physical verification of the property for ascertaining possession.")

    # 5. APPLICABILITY OF ULC ACT
    h5 = doc.add_paragraph()
    h5.paragraph_format.space_before = Pt(10)
    h5.add_run("5. APPLICABILITY OF THE URBAN LAND (CEILING AND REGULATION) ACT, 1976:").bold = True
    doc.add_paragraph("N.A. / Cleared as per applicable CIDCO and Urban Development Department regulations.")

    # 6. SEARCHES & FREE API VERIFICATION
    h6 = doc.add_paragraph()
    h6.paragraph_format.space_before = Pt(10)
    h6.add_run("6. SEARCHES & FREE PUBLIC API VERIFICATION:").bold = True
    has_pending_captcha = any(c.status == "PENDING_CAPTCHA" for c in data.verification_checks)
    if data.verification_checks and has_pending_captcha:
        search_note = (
            "Automated open-endpoint verification has been completed against MahaRERA, Panvel Municipal Corporation (PMC), "
            "India Post PIN directory, OpenStreetMap Nominatim geolocation, UIDAI Verhoeff Aadhaar checksums, Income Tax PAN syntax, "
            "and Maharashtra Stamp Act fee rules. Official portals protected by human CAPTCHA / login gates (IGR FreeSearch Index II, "
            "IGR Notice of Intimation, GRAS RBI Challan Verification, MahaRERA Detailed View, MahaBhulekh, and eCourts) are marked "
            "PENDING_CAPTCHA below and must be manually verified prior to final loan disbursement."
        )
    else:
        search_note = (
            "We have examined the registered documents and public portal records for the 13-year period from 2013 to 2026 "
            "made available to us, subject to physical/manual verification of original title deeds and pending statutory clearances."
        )
    p_srch = doc.add_paragraph(search_note)
    p_srch.paragraph_format.line_spacing = 1.15

    if data.verification_checks:
        h6a = doc.add_paragraph()
        h6a.paragraph_format.space_before = Pt(8)
        h6a.add_run("6A. FREE API & GOVERNMENT PORTAL VERIFICATION MATRIX:").bold = True
        vc_rows = [
            [c.check_name, c.source, c.status, c.details]
            for c in data.verification_checks
        ]
        _add_styled_table(
            doc,
            ["Check", "Source / Portal", "Status", "Observed Result"],
            vc_rows,
            [Inches(1.5), Inches(1.5), Inches(1.1), Inches(2.7)],
            center_cols=(2,),
        )

    if data.audit_findings:
        h6b = doc.add_paragraph()
        h6b.paragraph_format.space_before = Pt(10)
        h6b.add_run("6B. FORENSIC DOCUMENT AUDIT — DISCREPANCIES & RISK FLAGS:").bold = True
        af_rows = [
            [f.severity, f.title, f.description, f.page_ref or "-"]
            for f in data.audit_findings
        ]
        _add_styled_table(
            doc,
            ["Severity", "Finding", "Details & Legal Impact", "Page Ref"],
            af_rows,
            [Inches(0.8), Inches(1.6), Inches(3.4), Inches(1.0)],
            center_cols=(0, 3),
        )

    if data.missing_documents:
        h6c = doc.add_paragraph()
        h6c.paragraph_format.space_before = Pt(10)
        h6c.add_run("6C. MISSING / UNVERIFIED ANNEXURES CHECKLIST:").bold = True
        for idx, item in enumerate(data.missing_documents, 1):
            mp = doc.add_paragraph()
            mp.paragraph_format.space_after = Pt(3)
            mp.add_run(f"{idx}. {item}")

    lic_dl_docs = list(getattr(data, "downloaded_files", None) or [])
    if not lic_dl_docs and getattr(data, "case_folder", None):
        try:
            from core.client_downloads import scan_downloaded_data_dir

            lic_dl_docs = scan_downloaded_data_dir(data.case_folder)
        except Exception:
            lic_dl_docs = []
    if lic_dl_docs:
        h6d = doc.add_paragraph()
        h6d.paragraph_format.space_before = Pt(10)
        h6d.add_run("6D. DOWNLOADED PORTAL DOCUMENTS ARCHIVE (downloaded_data):").bold = True
        dl_lic_rows = [
            [
                str(d.get("label") or d.get("name") or "-"),
                str(d.get("portal") or "Portal"),
                str(d.get("name") or "-"),
                f"{float(d.get('size_kb') or 0):.1f} KB",
            ]
            for d in lic_dl_docs[:30]
        ]
        _add_styled_table(
            doc,
            ["Document / Record", "Portal / Source", "Saved Filename", "Size"],
            dl_lic_rows,
            [Inches(2.3), Inches(1.4), Inches(2.4), Inches(0.7)],
            center_cols=(3,),
        )

    # 7. CERTIFICATE
    h7 = doc.add_paragraph()
    h7.paragraph_format.space_before = Pt(12)
    h7.add_run(f"7. VERIFICATION OPINION ({data.overall_verdict}):").bold = True

    cert_box = doc.add_paragraph()
    cert_box.paragraph_format.space_before = Pt(6)
    cert_box.paragraph_format.space_after = Pt(12)
    cert_box.paragraph_format.line_spacing = 1.2
    c_run = cert_box.add_run(data.title_certificate_text)
    c_run.bold = True
    c_run.font.color.rgb = RGBColor(16, 44, 87)

    # SCHEDULE-I: DOCUMENTS EXAMINED
    doc.add_page_break()
    h_s1 = doc.add_paragraph()
    h_s1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h_s1.add_run("SCHEDULE - I\n").bold = True
    h_s1.add_run("DOCUMENTS EXAMINED BY ADVOCATE (COPIES)").bold = True
    
    for idx, doc_item in enumerate(data.schedule_1_docs_examined, 1):
        dp = doc.add_paragraph()
        dp.paragraph_format.space_after = Pt(4)
        dp.add_run(f"{idx}. {doc_item}")

    # SCHEDULE-II: REQUIRED ORIGINAL DOCUMENTS
    doc.add_paragraph()
    h_s2 = doc.add_paragraph()
    h_s2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h_s2.add_run("SCHEDULE - II\n").bold = True
    h_s2.add_run("REQUIRED ORIGINAL DOCUMENTS TO BE COLLECTED PRIOR TO MORTGAGE").bold = True

    # Table for Schedule II
    t_s2 = doc.add_table(rows=1, cols=4)
    t_s2.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_s2.autofit = False
    
    widths = [Inches(0.6), Inches(1.2), Inches(3.8), Inches(1.2)]
    headers = ["Sr", "Date", "Document Description", "Nature"]
    
    hdr_cells = t_s2.rows[0].cells
    for i, h_text in enumerate(headers):
        hdr_cells[i].text = h_text
        hdr_cells[i].paragraphs[0].runs[0].bold = True
        hdr_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_cell_shading(hdr_cells[i], "D9E1F2")
        hdr_cells[i].width = widths[i]
        
    for idx, row_item in enumerate(data.schedule_2_required_originals, 1):
        row_cells = t_s2.add_row().cells
        row_cells[0].text = str(idx)
        row_cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        row_cells[1].text = row_item.get("date", "-------")
        row_cells[2].text = row_item.get("description", "")
        row_cells[3].text = row_item.get("nature", "Original")
        row_cells[3].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        for c_idx, cell in enumerate(row_cells):
            cell.width = widths[c_idx]
            set_cell_border(cell,
                            top={'val': 'single', 'sz': 4, 'color': 'BFBFBF'},
                            bottom={'val': 'single', 'sz': 4, 'color': 'BFBFBF'},
                            left={'val': 'single', 'sz': 4, 'color': 'BFBFBF'},
                            right={'val': 'single', 'sz': 4, 'color': 'BFBFBF'})

    # 13-YEAR SEARCH REPORT TABLE
    doc.add_page_break()
    h_srch = doc.add_paragraph()
    h_srch.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h_srch.add_run("S E A R C H   R E P O R T\n").bold = True
    
    srch_sub = doc.add_paragraph()
    srch_sub.paragraph_format.line_spacing = 1.15
    srch_sub.add_run(f"PROPERTY: {prop_desc_text}\n").bold = True
    srch_sub.add_run(f"OWNER(S): {purchaser_names}\n").bold = True
    srch_sub.add_run(
        f"THIS IS TO CERTIFY THAT I have taken search in respect of the above said property for the "
        f"period of 13 years from 2013 to 2026 in the Office of Sub-Registrar Panvel which is as follows: -"
    )

    # Search Table
    t_srch = doc.add_table(rows=1, cols=2)
    t_srch.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_srch.autofit = False
    
    srch_widths = [Inches(1.2), Inches(5.6)]
    hdr_srch = t_srch.rows[0].cells
    hdr_srch[0].text = "YEARS"
    hdr_srch[0].paragraphs[0].runs[0].bold = True
    hdr_srch[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    hdr_srch[0].width = srch_widths[0]
    set_cell_shading(hdr_srch[0], "D9E1F2")
    
    hdr_srch[1].text = "PARTICULARS OF TRANSACTIONS REGISTERED"
    hdr_srch[1].paragraphs[0].runs[0].bold = True
    hdr_srch[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    hdr_srch[1].width = srch_widths[1]
    set_cell_shading(hdr_srch[1], "D9E1F2")

    for rec in data.search_years:
        row = t_srch.add_row().cells
        row[0].text = str(rec.year)
        row[0].paragraphs[0].runs[0].bold = True
        row[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        row[0].width = srch_widths[0]
        
        row[1].text = rec.entry_summary
        row[1].width = srch_widths[1]
        for cell in row:
            set_cell_border(cell,
                            top={'val': 'single', 'sz': 4, 'color': 'BFBFBF'},
                            bottom={'val': 'single', 'sz': 4, 'color': 'BFBFBF'},
                            left={'val': 'single', 'sz': 4, 'color': 'BFBFBF'},
                            right={'val': 'single', 'sz': 4, 'color': 'BFBFBF'})

    # Signature Block
    sig_p = doc.add_paragraph()
    sig_p.paragraph_format.space_before = Pt(24)
    sig_p.paragraph_format.line_spacing = 1.15
    sig_p.add_run(f"Place: Navi Mumbai\nDate: {data.report_date}\n\n")
    sig_p.add_run(f"For Demo Legal Associates\n\n\n\n").bold = True
    sig_p.add_run(f"{data.advocate_name}\nAdvocate High Court").bold = True

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    doc.save(output_path)
    return output_path
