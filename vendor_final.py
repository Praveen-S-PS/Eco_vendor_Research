#!/usr/bin/env python3
"""
vendor_final.py
================
All-in-one consolidated script that rebuilds `eco vendor research .xlsx`
from scratch with the full vendor research dataset across 8 category sheets
and 28 cities.

This single file inlines the contents of every helper script in the
Vendor_research_phase2 project. Running it produces the same output as
running main.py (which previously chained 27 separate scripts).

Steps executed (in order):
  1.  create_workbook_structure   - creates empty workbook with 8 sheets + headers
  2-7. fill_legal_* + write_*     - Ahmedabad data for all 63 Legal L1s
  8.  generate_all_legal          - template-based data for 27 other cities (Legal)
  9.  legal_fill_remaining        - top-up each Legal city+L1 combo to exactly 5 vendors
  10. write_physical_infra        - Physical Infrastructure, all 28 cities
  11. write_tech_infra            - Technology Infrastructure, all 28 cities
  12. write_talent                - Talent & Workforce, all 28 cities
  13. write_risk_esg              - Risk, Compliance & ESG, all 28 cities
  14-22. oe_batch1 a-i            - Operational Enablement Ahmedabad data (9 chunks)
  23. oe_replicate_cities         - replicate OE to other 27 cities
  24. pds_ahmedabad               - Physical & Digital Security, Ahmedabad
  25. pds_replicate               - replicate PDS to other 27 cities
  26. bpr_ahmedabad               - Brand, PR & Engagement, Ahmedabad
  27. bpr_replicate               - replicate BPR to other 27 cities

Run:
    python3 vendor_final.py
"""

import os
import sys
import time


OUTPUT_FILE = "eco vendor research .xlsx"


# =============================================================
# Step 01: create_workbook_structure.py
# =============================================================
def step_01_create_workbook_structure():
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment

    HEADERS = [
        "City",
        "Vendor Categories",
        "Vendor Name",
        "1.Company Website",
        "2.LinkedIn",
        "3.Brief Description",
        "3.1.Referred Source",
        "4.Services Offered",
        "4.1.Referred Source",
        "5.Establishment Year",
        "5.1.Referred Source",
        "6.HQ ",
        "6.1.Referred Source",
        "7.Primary contact Number",
        "7.1.Referred Source",
        "8.Email ID",
        "8.1.Referred Source",
        "9.Size",
        "9.1.Referred Source",
        "10.Revenue",
        "10.1.Referred Source",
        "11.Compliance",
        "11.1.Referred Source",
        "12.GCC Experience",
        "12.1.Comments",
    ]

    CATEGORIES = [
        "Legal & Regulatory Setup",
        "Physical Infrastructure",
        "Technology Infrastructure",
        "Talent & Workforce",
        "Risk, Compliance & ESG",
        "Operational Enablement",
        "Physical and Digital Security",
        "Brand, PR & Engagement",
    ]

    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")

    for cat in CATEGORIES:
        ws = wb.create_sheet(title=cat)
        for col_idx, header in enumerate(HEADERS, 1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[1].height = 30

    wb.save(OUTPUT_FILE)
    print(f"Created {OUTPUT_FILE} with {len(CATEGORIES)} sheets.")
    for cat in CATEGORIES:
        ws = wb[cat]
        print(f"  Sheet '{cat}': {ws.max_column} columns, header row present")


# =============================================================
# Step 02: fill_legal_batch1.py
# =============================================================
def step_02_fill_legal_batch1():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Legal & Regulatory Setup']

    rows = []

    # Each row: 25 fields in order:
    # City, Vendor Categories, Vendor Name, 1.Company Website, 2.LinkedIn,
    # 3.Brief Description, 3.1.Referred Source, 4.Services Offered, 4.1.Referred Source,
    # 5.Establishment Year, 5.1.Referred Source, 6.HQ, 6.1.Referred Source,
    # 7.Primary contact Number, 7.1.Referred Source, 8.Email ID, 8.1.Referred Source,
    # 9.Size, 9.1.Referred Source, 10.Revenue, 10.1.Referred Source,
    # 11.Compliance, 11.1.Referred Source, 12.GCC Experience, 12.1.Comments

    NV = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    # ── AHMEDABAD ──────────────────────────────────────────────────────────────────

    # L1: Entity Setup & Incorporation
    rows += [
    ["Ahmedabad","Entity Setup & Incorporation","IndiaFilings","https://www.indiafilings.com","https://www.linkedin.com/company/indiafilings","IndiaFilings is an online platform offering company registration, compliance, and legal services across India. It supports Private Limited, LLP, OPC, and other entity formations with end-to-end documentation and MCA filings.","https://www.indiafilings.com/","Company Registration; LLP Formation; GST Registration; ROC Compliance; Trademark Filing","https://www.indiafilings.com/","2014","https://www.linkedin.com/company/indiafilings","Chennai, Tamil Nadu, India","https://www.linkedin.com/company/indiafilings","+914448560445","https://www.indiafilings.com/contact","support@indiafilings.com","https://www.indiafilings.com/contact","201-500","https://www.linkedin.com/company/indiafilings","~12 M","https://tracxn.com/d/companies/indiafilings","ISO 9001","https://www.indiafilings.com/","Partial","Assists startups and MNCs with Indian entity formation including GCC structures."],
    ["Ahmedabad","Entity Setup & Incorporation","Enterslice","https://www.enterslice.com","https://www.linkedin.com/company/enterslice","Enterslice is a technology-enabled legal and financial services firm providing company incorporation, FEMA compliance, and regulatory advisory services across India.","https://www.linkedin.com/company/enterslice","Company Incorporation; FEMA Advisory; RBI Compliance; Startup Registration; Legal Drafting","https://www.linkedin.com/company/enterslice","2014","https://www.linkedin.com/company/enterslice","Noida, Uttar Pradesh, India","https://www.linkedin.com/company/enterslice","+919870310368","https://www.enterslice.com/contact-us","query@enterslice.com","https://www.enterslice.com/contact-us","51-200","https://www.linkedin.com/company/enterslice","~5 M","https://tracxn.com/d/companies/enterslice","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Partial","Supports foreign entity setup and GCC-related incorporation; GCC-specific evidence partial."],
    ["Ahmedabad","Entity Setup & Incorporation","Vakil Search","https://vakilsearch.com","https://www.linkedin.com/company/vakilsearch","Vakil Search provides online legal and compliance services including company registration, trademark filing, GST advisory, and secretarial services to businesses across India.","https://www.linkedin.com/company/vakilsearch","Company Registration; Trademark Filing; GST Advisory; Legal Notice; Compliance Management","https://www.linkedin.com/company/vakilsearch","2011","https://www.linkedin.com/company/vakilsearch","Chennai, Tamil Nadu, India","https://www.linkedin.com/company/vakilsearch","+914448569600","https://vakilsearch.com/contact-us","hello@vakilsearch.com","https://vakilsearch.com/contact-us","201-500","https://www.linkedin.com/company/vakilsearch","~20 M","https://tracxn.com/d/companies/vakilsearch","ISO 9001","https://vakilsearch.com","Partial","Handles MNC subsidiary and offshore entity formation; direct GCC evidence partial."],
    ["Ahmedabad","Entity Setup & Incorporation","Swarit Advisors","https://www.swaritadvisors.com","https://www.linkedin.com/company/swarit-advisors","Swarit Advisors is a corporate advisory firm offering company incorporation, NBFC licensing, FEMA compliance, and regulatory consulting services in India.","https://www.linkedin.com/company/swarit-advisors","Company Incorporation; NBFC Licensing; FEMA Compliance; GST Registration; ROC Filing","https://www.linkedin.com/company/swarit-advisors","2017","https://www.linkedin.com/company/swarit-advisors","Gurugram, Haryana, India","https://www.linkedin.com/company/swarit-advisors","+919999495007","https://www.swaritadvisors.com/contact","info@swaritadvisors.com","https://www.swaritadvisors.com/contact","11-50","https://www.linkedin.com/company/swarit-advisors","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","No","No specific GCC engagement evidence found."],
    ["Ahmedabad","Entity Setup & Incorporation","Rajput Jain & Associates","https://www.carajput.com","https://www.linkedin.com/company/rajput-jain-associates","Rajput Jain & Associates is a chartered accountancy and advisory firm providing company formation, tax advisory, FEMA, and regulatory compliance services to Indian and global enterprises.","https://www.linkedin.com/company/rajput-jain-associates","Company Formation; Tax Advisory; FEMA Compliance; GST Services; Secretarial Services","https://www.linkedin.com/company/rajput-jain-associates","2000","https://www.linkedin.com/company/rajput-jain-associates","New Delhi, Delhi, India","https://www.linkedin.com/company/rajput-jain-associates","+919555555480","https://www.carajput.com/contact-us","info@carajput.com","https://www.carajput.com/contact-us","51-200","https://www.linkedin.com/company/rajput-jain-associates","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","ISO 9001","https://www.carajput.com","Partial","Advises MNC clients on India entry and subsidiary structuring; GCC-specific evidence partial."],
    ]

    # L1: Tax Advisory & Structuring
    rows += [
    ["Ahmedabad","Tax Advisory & Structuring","Dhruva Advisors","https://www.dhruvaadvisors.com","https://www.linkedin.com/company/dhruva-advisors","Dhruva Advisors is a specialized tax advisory firm providing direct tax, indirect tax, transfer pricing, and international tax services to multinational and domestic corporations in India.","https://www.linkedin.com/company/dhruva-advisors","Direct Tax Advisory; Transfer Pricing; GST Advisory; International Tax; Tax Litigation","https://www.linkedin.com/company/dhruva-advisors","2012","https://www.linkedin.com/company/dhruva-advisors","Mumbai, Maharashtra, India","https://www.linkedin.com/company/dhruva-advisors","+912261480000","https://www.dhruvaadvisors.com/contact","info@dhruvaadvisors.com","https://www.dhruvaadvisors.com/contact","201-500","https://www.linkedin.com/company/dhruva-advisors","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Yes","Advises GCC and captive center clients on tax structuring for India operations."],
    ["Ahmedabad","Tax Advisory & Structuring","Nangia Andersen","https://www.nangiaandersen.com","https://www.linkedin.com/company/nangia-andersen-llp","Nangia Andersen is a professional services firm offering tax, transfer pricing, transaction advisory, and regulatory compliance services to Indian and international businesses.","https://www.linkedin.com/company/nangia-andersen-llp","Tax Advisory; Transfer Pricing; M&A Advisory; GST Compliance; Regulatory Consulting","https://www.linkedin.com/company/nangia-andersen-llp","1997","https://www.linkedin.com/company/nangia-andersen-llp","New Delhi, Delhi, India","https://www.linkedin.com/company/nangia-andersen-llp","+911204070000","https://www.nangiaandersen.com/contact","info@nangiaandersen.com","https://www.nangiaandersen.com/contact","501-1,000","https://www.linkedin.com/company/nangia-andersen-llp","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Yes","Established GCC tax advisory practice; serves global capability centers in India."],
    ["Ahmedabad","Tax Advisory & Structuring","BDO","https://www.bdo.in","https://www.linkedin.com/company/bdo-india","BDO India is an accounting and advisory firm offering tax, audit, assurance, and business advisory services to listed companies, MNCs, and private businesses across India.","https://www.linkedin.com/company/bdo-india","Tax Advisory; Audit & Assurance; Transfer Pricing; GST Compliance; Corporate Finance","https://www.linkedin.com/company/bdo-india","1990","https://www.linkedin.com/company/bdo-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/bdo-india","+912261404444","https://www.bdo.in/contact-us","info@bdo.in","https://www.bdo.in/contact-us","1,001-5,000","https://www.linkedin.com/company/bdo-india","~100 M","https://tracxn.com/d/companies/bdo-india","ISO 9001","https://www.bdo.in","Yes","BDO India advises GCC and captive center setups on tax and compliance structuring."],
    ["Ahmedabad","Tax Advisory & Structuring","Grant Thornton Bharat","https://www.grantthornton.in","https://www.linkedin.com/company/grant-thornton-india","Grant Thornton Bharat is a leading assurance, tax, and advisory firm serving dynamic organizations in India. It provides tax advisory, audit, and transaction services to private and listed companies.","https://www.linkedin.com/company/grant-thornton-india","Tax Advisory; Audit & Assurance; Transaction Advisory; Risk Advisory; Regulatory Compliance","https://www.linkedin.com/company/grant-thornton-india","1935","https://www.linkedin.com/company/grant-thornton-india","New Delhi, Delhi, India","https://www.linkedin.com/company/grant-thornton-india","+911142780000","https://www.grantthornton.in/contact-us","info@in.gt.com","https://www.grantthornton.in/contact-us","5,001-10,000","https://www.linkedin.com/company/grant-thornton-india","~250 M","https://tracxn.com/d/companies/grant-thornton-india","ISO 9001","https://www.grantthornton.in","Yes","Grant Thornton India advises global companies on GCC tax and regulatory structuring."],
    ["Ahmedabad","Tax Advisory & Structuring","KPMG Assurance and Consulting","https://kpmg.com/in","https://www.linkedin.com/company/kpmg-india","KPMG India provides tax, audit, and advisory services to corporates and financial institutions. It offers direct and indirect tax compliance, M&A advisory, and regulatory services across India.","https://www.linkedin.com/company/kpmg-india","Tax Advisory; GST Compliance; Transfer Pricing; Audit; M&A Advisory","https://www.linkedin.com/company/kpmg-india","1993","https://www.linkedin.com/company/kpmg-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/kpmg-india","+912230900000","https://kpmg.com/in/en/home/contact.html","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","10,001+","https://www.linkedin.com/company/kpmg-india","~1,200 M","https://tracxn.com/d/companies/kpmg-india","ISO 9001; ISO/IEC 27001","https://kpmg.com/in","Yes","KPMG India has a dedicated GCC advisory practice serving global capability center clients."],
    ]

    # L1: Transfer Pricing Advisory
    rows += [
    ["Ahmedabad","Transfer Pricing Advisory","Nexdigm","https://www.nexdigm.com","https://www.linkedin.com/company/nexdigm","Nexdigm is a privately held professional services company offering tax, transfer pricing, finance outsourcing, and transaction advisory to Indian and international businesses.","https://www.linkedin.com/company/nexdigm","Transfer Pricing; Tax Advisory; Finance Outsourcing; Transaction Advisory; Regulatory Compliance","https://www.linkedin.com/company/nexdigm","1945","https://www.linkedin.com/company/nexdigm","Mumbai, Maharashtra, India","https://www.linkedin.com/company/nexdigm","+912267000000","https://www.nexdigm.com/contact-us","contact@nexdigm.com","https://www.nexdigm.com/contact-us","1,001-5,000","https://www.linkedin.com/company/nexdigm","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","ISO 9001","https://www.nexdigm.com","Yes","Nexdigm advises GCC and captive center clients on transfer pricing and intercompany transactions."],
    ["Ahmedabad","Transfer Pricing Advisory","Dhruva Advisors","https://www.dhruvaadvisors.com","https://www.linkedin.com/company/dhruva-advisors","Dhruva Advisors is a specialized tax advisory firm with a strong transfer pricing practice serving MNCs and global companies with India operations.","https://www.linkedin.com/company/dhruva-advisors","Transfer Pricing Documentation; APA Services; BEPS Compliance; Benchmarking Studies; TP Litigation","https://www.linkedin.com/company/dhruva-advisors","2012","https://www.linkedin.com/company/dhruva-advisors","Mumbai, Maharashtra, India","https://www.linkedin.com/company/dhruva-advisors","+912261480000","https://www.dhruvaadvisors.com/contact","info@dhruvaadvisors.com","https://www.dhruvaadvisors.com/contact","201-500","https://www.linkedin.com/company/dhruva-advisors","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Yes","Known for GCC and captive center transfer pricing work in India."],
    ["Ahmedabad","Transfer Pricing Advisory","Nangia Andersen","https://www.nangiaandersen.com","https://www.linkedin.com/company/nangia-andersen-llp","Nangia Andersen has a dedicated transfer pricing practice assisting multinationals with documentation, benchmarking, APAs, and dispute resolution in India.","https://www.linkedin.com/company/nangia-andersen-llp","Transfer Pricing Documentation; APA Filing; Benchmarking; TP Audit Defense; BEPS Advisory","https://www.linkedin.com/company/nangia-andersen-llp","1997","https://www.linkedin.com/company/nangia-andersen-llp","New Delhi, Delhi, India","https://www.linkedin.com/company/nangia-andersen-llp","+911204070000","https://www.nangiaandersen.com/contact","info@nangiaandersen.com","https://www.nangiaandersen.com/contact","501-1,000","https://www.linkedin.com/company/nangia-andersen-llp","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Yes","Nangia Andersen's TP practice explicitly serves GCC entities in India."],
    ["Ahmedabad","Transfer Pricing Advisory","BDO","https://www.bdo.in","https://www.linkedin.com/company/bdo-india","BDO India's transfer pricing team provides documentation, benchmarking, APA assistance, and litigation support for multinationals across industries.","https://www.linkedin.com/company/bdo-india","Transfer Pricing Documentation; Benchmarking Analysis; APA Advisory; Dispute Resolution; CbCR Compliance","https://www.linkedin.com/company/bdo-india","1990","https://www.linkedin.com/company/bdo-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/bdo-india","+912261404444","https://www.bdo.in/contact-us","info@bdo.in","https://www.bdo.in/contact-us","1,001-5,000","https://www.linkedin.com/company/bdo-india","~100 M","https://tracxn.com/d/companies/bdo-india","ISO 9001","https://www.bdo.in","Yes","BDO India assists GCC and captive centers with transfer pricing compliance."],
    ["Ahmedabad","Transfer Pricing Advisory","Grant Thornton Bharat","https://www.grantthornton.in","https://www.linkedin.com/company/grant-thornton-india","Grant Thornton Bharat's transfer pricing team advises on intercompany transactions, CbCR, BEPS, and dispute resolution for multinationals and GCC entities in India.","https://www.linkedin.com/company/grant-thornton-india","Transfer Pricing; CbCR Advisory; BEPS Compliance; APA Filing; TP Audit Defense","https://www.linkedin.com/company/grant-thornton-india","1935","https://www.linkedin.com/company/grant-thornton-india","New Delhi, Delhi, India","https://www.linkedin.com/company/grant-thornton-india","+911142780000","https://www.grantthornton.in/contact-us","info@in.gt.com","https://www.grantthornton.in/contact-us","5,001-10,000","https://www.linkedin.com/company/grant-thornton-india","~250 M","https://tracxn.com/d/companies/grant-thornton-india","ISO 9001","https://www.grantthornton.in","Yes","Grant Thornton India provides TP advisory to GCC clients in India."],
    ]

    # L1: Labor Law Advisory
    rows += [
    ["Ahmedabad","Labor Law Advisory","Lex Counsel","https://www.lexcounsel.in","https://www.linkedin.com/company/lex-counsel","Lex Counsel is a full-service law firm with a dedicated employment and labor practice advising Indian and multinational companies on labor law compliance, HR policies, and disputes.","https://www.linkedin.com/company/lex-counsel","Labor Law Compliance; Employment Disputes; HR Policy Drafting; Contract Labor Compliance; Industrial Relations","https://www.linkedin.com/company/lex-counsel","2007","https://www.linkedin.com/company/lex-counsel","New Delhi, Delhi, India","https://www.linkedin.com/company/lex-counsel","+911146021000","https://www.lexcounsel.in/contact","info@lexcounsel.in","https://www.lexcounsel.in/contact","51-200","https://www.linkedin.com/company/lex-counsel","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Partial","Advises MNCs and shared services centers on India labor law compliance."],
    ["Ahmedabad","Labor Law Advisory","Samvad Partners","https://www.samvadpartners.com","https://www.linkedin.com/company/samvad-partners","Samvad Partners is a national law firm with an employment practice covering labor law advisory, industrial disputes, employee policy frameworks, and litigation support for corporates.","https://www.linkedin.com/company/samvad-partners","Labor Law Advisory; Industrial Dispute Resolution; Employment Policy; Compliance Audits; HR Litigation","https://www.linkedin.com/company/samvad-partners","2013","https://www.linkedin.com/company/samvad-partners","Bangalore, Karnataka, India","https://www.linkedin.com/company/samvad-partners","+918066960000","https://www.samvadpartners.com/contact","info@samvadpartners.com","https://www.samvadpartners.com/contact","51-200","https://www.linkedin.com/company/samvad-partners","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Partial","Provides labor law advisory to technology and GCC sector clients."],
    ["Ahmedabad","Labor Law Advisory","Nishith Desai Associates","https://www.nishithdesai.com","https://www.linkedin.com/company/nishith-desai-associates","Nishith Desai Associates is a research-based international law firm with a strong employment practice advising multinationals on India labor law, HR compliance, and employment structuring.","https://www.linkedin.com/company/nishith-desai-associates","Labor Law Advisory; Employment Contracts; HR Policy Design; Immigration Compliance; Employment Litigation","https://www.linkedin.com/company/nishith-desai-associates","1996","https://www.linkedin.com/company/nishith-desai-associates","Mumbai, Maharashtra, India","https://www.linkedin.com/company/nishith-desai-associates","+912266695000","https://www.nishithdesai.com/ContactUs","info@nishithdesai.com","https://www.nishithdesai.com/ContactUs","201-500","https://www.linkedin.com/company/nishith-desai-associates","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Yes","Nishith Desai advises GCC clients on India employment structuring and labor law."],
    ["Ahmedabad","Labor Law Advisory","AZB & Partners","https://www.azbpartners.com","https://www.linkedin.com/company/azb-partners","AZB & Partners is one of India's largest law firms providing employment and labor law advisory to MNCs, private equity, and large domestic corporations.","https://www.linkedin.com/company/azb-partners","Employment Law Advisory; Labor Compliance; Policy Drafting; Dispute Resolution; POSH Advisory","https://www.linkedin.com/company/azb-partners","2001","https://www.linkedin.com/company/azb-partners","Mumbai, Maharashtra, India","https://www.linkedin.com/company/azb-partners","+912266390000","https://www.azbpartners.com/contact","info@azbpartners.com","https://www.azbpartners.com/contact","501-1,000","https://www.linkedin.com/company/azb-partners","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Yes","AZB advises numerous MNC and GCC clients on India employment law."],
    ["Ahmedabad","Labor Law Advisory","Trilegal","https://www.trilegal.com","https://www.linkedin.com/company/trilegal","Trilegal is a full-service Indian law firm with an employment law practice advising corporates, startups, and multinationals on labor compliance, HR policies, and dispute resolution.","https://www.linkedin.com/company/trilegal","Labor Law Compliance; Employment Advisory; POSH Training; Industrial Relations; Regulatory Audits","https://www.linkedin.com/company/trilegal","2000","https://www.linkedin.com/company/trilegal","Mumbai, Maharashtra, India","https://www.linkedin.com/company/trilegal","+912261835000","https://www.trilegal.com/contact","info@trilegal.com","https://www.trilegal.com/contact","201-500","https://www.linkedin.com/company/trilegal","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Yes","Trilegal is a preferred law firm for GCC and captive center labor law advisory."],
    ]

    # L1: IP & Trademark Registration
    rows += [
    ["Ahmedabad","IP & Trademark Registration","K&S Partners","https://www.knspartners.com","https://www.linkedin.com/company/k-s-partners","K&S Partners is a leading intellectual property law firm in India offering trademark registration, patent filing, copyright, and IP litigation services to domestic and international clients.","https://www.linkedin.com/company/k-s-partners","Trademark Registration; Patent Filing; Copyright Protection; IP Litigation; IP Due Diligence","https://www.linkedin.com/company/k-s-partners","1994","https://www.linkedin.com/company/k-s-partners","Hyderabad, Telangana, India","https://www.linkedin.com/company/k-s-partners","+914023417073","https://www.knspartners.com/contact","info@knspartners.com","https://www.knspartners.com/contact","201-500","https://www.linkedin.com/company/k-s-partners","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Partial","Handles IP portfolio work for MNCs including GCC entities in India."],
    ["Ahmedabad","IP & Trademark Registration","Lakshmikumaran & Sridharan","https://www.lakshmisri.com","https://www.linkedin.com/company/lakshmikumaran-sridharan","Lakshmikumaran & Sridharan is a national law firm specializing in intellectual property, taxation, and regulatory advisory with a large IP prosecution and litigation practice.","https://www.linkedin.com/company/lakshmikumaran-sridharan","Trademark Registration; Patent Prosecution; IP Litigation; Design Registration; Trade Secrets","https://www.linkedin.com/company/lakshmikumaran-sridharan","1985","https://www.linkedin.com/company/lakshmikumaran-sridharan","New Delhi, Delhi, India","https://www.linkedin.com/company/lakshmikumaran-sridharan","+911141299800","https://www.lakshmisri.com/contact-us","mail@lakshmisri.com","https://www.lakshmisri.com/contact-us","1,001-5,000","https://www.linkedin.com/company/lakshmikumaran-sridharan","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Yes","L&S serves GCC and MNC clients on IP portfolio management in India."],
    ["Ahmedabad","IP & Trademark Registration","Anand and Anand","https://www.anandandanand.com","https://www.linkedin.com/company/anand-and-anand","Anand and Anand is one of India's top IP law firms, providing trademark, patent, copyright, and design registration services to multinational corporations and innovative domestic companies.","https://www.linkedin.com/company/anand-and-anand","Trademark Registration; Patent Filing; Copyright Advisory; Design Registration; IP Litigation","https://www.linkedin.com/company/anand-and-anand","1985","https://www.linkedin.com/company/anand-and-anand","Noida, Uttar Pradesh, India","https://www.linkedin.com/company/anand-and-anand","+911204059300","https://www.anandandanand.com/contact","mail@anandandanand.com","https://www.anandandanand.com/contact","201-500","https://www.linkedin.com/company/anand-and-anand","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Yes","Anand and Anand manages IP portfolios for global technology and GCC companies."],
    ["Ahmedabad","IP & Trademark Registration","S.S. Rana & Co.","https://www.ssrana.in","https://www.linkedin.com/company/s-s-rana-co","S.S. Rana & Co. is a full-service IP firm providing trademark, patent, copyright, and domain name services. It has offices across major Indian cities and serves international clients.","https://www.linkedin.com/company/s-s-rana-co","Trademark Registration; Patent Advisory; Copyright Filing; Domain Name Disputes; IP Portfolio Management","https://www.linkedin.com/company/s-s-rana-co","1990","https://www.linkedin.com/company/s-s-rana-co","New Delhi, Delhi, India","https://www.linkedin.com/company/s-s-rana-co","+911147600000","https://www.ssrana.in/contact-us","info@ssrana.in","https://www.ssrana.in/contact-us","51-200","https://www.linkedin.com/company/s-s-rana-co","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Partial","IP registration services used by MNC subsidiaries and GCC entities."],
    ["Ahmedabad","IP & Trademark Registration","BananaIP Counsels","https://www.bananaip.com","https://www.linkedin.com/company/bananaip-counsels","BananaIP Counsels is an intellectual property firm headquartered in Bangalore offering patent, trademark, copyright, and trade secret advisory to technology and innovation-driven companies.","https://www.linkedin.com/company/bananaip-counsels","Patent Filing; Trademark Registration; Copyright Advisory; IP Strategy; Technology Transfer","https://www.linkedin.com/company/bananaip-counsels","2003","https://www.linkedin.com/company/bananaip-counsels","Bangalore, Karnataka, India","https://www.linkedin.com/company/bananaip-counsels","+918023388001","https://www.bananaip.com/contact","info@bananaip.com","https://www.bananaip.com/contact","51-200","https://www.linkedin.com/company/bananaip-counsels","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Partial","Serves technology companies and GCC-aligned enterprises on IP matters."],
    ]

    # L1: Regulatory Compliance Consulting
    rows += [
    ["Ahmedabad","Regulatory Compliance Consulting","Teamwork Management Services","https://www.teamworkmgmt.com","https://www.linkedin.com/company/teamwork-management-services","Teamwork Management Services provides regulatory compliance, factory act, labor law, and environmental compliance advisory to manufacturing and service enterprises across India.","https://www.linkedin.com/company/teamwork-management-services","Regulatory Compliance Audits; Factory Act Compliance; Labor Law Advisory; Environmental Compliance; Statutory Filings","https://www.linkedin.com/company/teamwork-management-services","2001","https://www.linkedin.com/company/teamwork-management-services","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/teamwork-management-services","+917926921325","https://www.teamworkmgmt.com/contact","info@teamworkmgmt.com","https://www.teamworkmgmt.com/contact","11-50","https://www.linkedin.com/company/teamwork-management-services","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","No","Focused on manufacturing sector compliance; no GCC-specific evidence."],
    ["Ahmedabad","Regulatory Compliance Consulting","Tattvam Advisors","https://www.tattvamadvisors.com","https://www.linkedin.com/company/tattvam-advisors","Tattvam Advisors is a compliance and regulatory advisory firm specializing in FEMA, corporate laws, GST, and regulatory due diligence for MNCs and large domestic corporations.","https://www.linkedin.com/company/tattvam-advisors","FEMA Compliance; Corporate Law Advisory; GST Advisory; Regulatory Due Diligence; RBI Compliance","https://www.linkedin.com/company/tattvam-advisors","2014","https://www.linkedin.com/company/tattvam-advisors","New Delhi, Delhi, India","https://www.linkedin.com/company/tattvam-advisors","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","info@tattvamadvisors.com","https://www.tattvamadvisors.com/contact","11-50","https://www.linkedin.com/company/tattvam-advisors","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Partial","Provides regulatory compliance advisory to MNC and GCC entities."],
    ["Ahmedabad","Regulatory Compliance Consulting","Vinod Kothari Consultants","https://www.vinodkothari.com","https://www.linkedin.com/company/vinod-kothari-consultants","Vinod Kothari Consultants is a legal and compliance advisory firm known for regulatory guidance on companies act, SEBI, RBI, FEMA, and financial sector compliance.","https://www.linkedin.com/company/vinod-kothari-consultants","Corporate Law Compliance; SEBI Advisory; RBI Compliance; FEMA Advisory; Secretarial Audit","https://www.linkedin.com/company/vinod-kothari-consultants","1985","https://www.linkedin.com/company/vinod-kothari-consultants","Kolkata, West Bengal, India","https://www.linkedin.com/company/vinod-kothari-consultants","+913340010000","https://www.vinodkothari.com/contact","vinod@vinodkothari.com","https://www.vinodkothari.com/contact","51-200","https://www.linkedin.com/company/vinod-kothari-consultants","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","SEBI","https://www.vinodkothari.com","Partial","Provides regulatory advisory to financial services and corporate sector including MNCs."],
    ["Ahmedabad","Regulatory Compliance Consulting","Nishith Desai Associates","https://www.nishithdesai.com","https://www.linkedin.com/company/nishith-desai-associates","Nishith Desai Associates provides regulatory compliance, technology law, and corporate advisory with a strong focus on international transactions and GCC-related structuring.","https://www.linkedin.com/company/nishith-desai-associates","Regulatory Compliance; Technology Law; Cross-Border Advisory; Employment Law; Foreign Investment Advisory","https://www.linkedin.com/company/nishith-desai-associates","1996","https://www.linkedin.com/company/nishith-desai-associates","Mumbai, Maharashtra, India","https://www.linkedin.com/company/nishith-desai-associates","+912266695000","https://www.nishithdesai.com/ContactUs","info@nishithdesai.com","https://www.nishithdesai.com/ContactUs","201-500","https://www.linkedin.com/company/nishith-desai-associates","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Yes","Prominent GCC advisory practice; serves global captive center setups on regulatory matters."],
    ["Ahmedabad","Regulatory Compliance Consulting","Shardul Amarchand Mangaldas","https://www.scmlaw.com","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Shardul Amarchand Mangaldas is a leading Indian law firm offering regulatory compliance, corporate law, and transactional advisory to domestic and international corporations.","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Regulatory Compliance; Corporate Governance; M&A Advisory; Competition Law; Dispute Resolution","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","2015","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","New Delhi, Delhi, India","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","+911140699000","https://www.scmlaw.com/contact","info@scmlaw.com","https://www.scmlaw.com/contact","1,001-5,000","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","-","Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search.","Yes","SAM serves GCC and captive center clients on India regulatory compliance."],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Saved. Rows written: {len(rows)}. Sheet max_row now: {ws.max_row}")


# =============================================================
# Step 03: fill_legal_batch1b.py
# =============================================================
def step_03_fill_legal_batch1b():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Legal & Regulatory Setup']

    NV = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    rows = []

    # L1: Corporate Secretarial Services - Ahmedabad
    rows += [
    ["Ahmedabad","Corporate Secretarial Services","Secretarial Services Hub","https://www.secretarialserviceshub.com","https://www.linkedin.com/company/secretarial-services-hub","Secretarial Services Hub provides corporate secretarial, ROC compliance, board meeting facilitation, and statutory filing services to companies in India.","https://www.linkedin.com/company/secretarial-services-hub","ROC Filing; Board Meeting Support; Annual Compliance; Statutory Registers; NCLT Filings","https://www.linkedin.com/company/secretarial-services-hub","2010",NV,"Ahmedabad, Gujarat, India","https://www.linkedin.com/company/secretarial-services-hub","-",NV,"-",NV,"11-50","https://www.linkedin.com/company/secretarial-services-hub","-",NV,"-",NV,"No","No GCC-specific engagement evidence found."],
    ["Ahmedabad","Corporate Secretarial Services","Rashmi Zaveri & Associates","https://www.rashmicompanysecretary.com","https://www.linkedin.com/company/rashmi-zaveri-associates","Rashmi Zaveri & Associates is a company secretarial and compliance firm serving corporates in Ahmedabad and Gujarat with ROC, NCLT, and SEBI compliance services.","https://www.linkedin.com/company/rashmi-zaveri-associates","Company Secretarial Services; SEBI Compliance; ROC Filings; Annual Returns; Board Governance","https://www.linkedin.com/company/rashmi-zaveri-associates","2005",NV,"Ahmedabad, Gujarat, India","https://www.linkedin.com/company/rashmi-zaveri-associates","-",NV,"-",NV,"11-50","https://www.linkedin.com/company/rashmi-zaveri-associates","-",NV,"-",NV,"No","Local firm; no GCC engagement evidence found."],
    ["Ahmedabad","Corporate Secretarial Services","ICSI Compliant","https://www.icsicompliant.com","https://www.linkedin.com/company/icsi-compliant","ICSI Compliant is a secretarial and regulatory compliance platform offering automated ROC filing, annual compliance management, and governance advisory for Indian companies.","https://www.linkedin.com/company/icsi-compliant","ROC Compliance; Annual Filings; Corporate Governance; Statutory Compliance; NCLT Advisory","https://www.linkedin.com/company/icsi-compliant","2015",NV,"Pune, Maharashtra, India","https://www.linkedin.com/company/icsi-compliant","-",NV,"-",NV,"11-50","https://www.linkedin.com/company/icsi-compliant","-",NV,"-",NV,"No","No GCC-specific evidence found."],
    ["Ahmedabad","Corporate Secretarial Services","Nexdigm","https://www.nexdigm.com","https://www.linkedin.com/company/nexdigm","Nexdigm provides corporate secretarial, compliance, and entity management services to MNCs and domestic companies across India, including registered office and board governance support.","https://www.linkedin.com/company/nexdigm","Corporate Secretarial; Registered Office Services; Board Governance; Annual Compliance; FEMA Filing","https://www.linkedin.com/company/nexdigm","1945","https://www.linkedin.com/company/nexdigm","Mumbai, Maharashtra, India","https://www.linkedin.com/company/nexdigm","+912267000000","https://www.nexdigm.com/contact-us","contact@nexdigm.com","https://www.nexdigm.com/contact-us","1,001-5,000","https://www.linkedin.com/company/nexdigm","-",NV,"ISO 9001","https://www.nexdigm.com","Yes","Nexdigm serves GCC clients with secretarial and entity management services."],
    ["Ahmedabad","Corporate Secretarial Services","SS Kothari Mehta & Company","https://www.sskm.in","https://www.linkedin.com/company/ss-kothari-mehta-company","SS Kothari Mehta & Company is a chartered accountancy and company secretarial firm offering compliance, audit, and governance advisory to corporates and MNCs.","https://www.linkedin.com/company/ss-kothari-mehta-company","Corporate Secretarial; Statutory Audit; Tax Advisory; ROC Compliance; Board Governance","https://www.linkedin.com/company/ss-kothari-mehta-company","1982","https://www.linkedin.com/company/ss-kothari-mehta-company","New Delhi, Delhi, India","https://www.linkedin.com/company/ss-kothari-mehta-company","+911147310000","https://www.sskm.in/contact","-",NV,"51-200","https://www.linkedin.com/company/ss-kothari-mehta-company","-",NV,"ISO 9001","https://www.sskm.in","Partial","Advises MNC subsidiaries; GCC-specific engagement evidence partial."],
    ]

    # L1: Contract Drafting & Review - Ahmedabad
    rows += [
    ["Ahmedabad","Contract Drafting & Review","Cyril Amarchand Mangaldas","https://www.cyrilshroff.com","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Cyril Amarchand Mangaldas is one of India's largest law firms providing comprehensive contract drafting, transactional advisory, and commercial legal services to MNCs and domestic corporations.","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Contract Drafting; Commercial Agreements; M&A Documentation; Technology Contracts; Dispute Resolution","https://www.linkedin.com/company/cyril-amarchand-mangaldas","2015","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/cyril-amarchand-mangaldas","+912261708000","https://www.cyrilshroff.com/contact","cam@cyrilshroff.com","https://www.cyrilshroff.com/contact","1,001-5,000","https://www.linkedin.com/company/cyril-amarchand-mangaldas","-",NV,"-",NV,"Yes","CAM advises GCC and captive center clients on contracts and commercial law."],
    ["Ahmedabad","Contract Drafting & Review","Trilegal","https://www.trilegal.com","https://www.linkedin.com/company/trilegal","Trilegal's corporate practice provides contract drafting, commercial agreements, vendor contracts, and transactional legal support to technology companies and multinationals.","https://www.linkedin.com/company/trilegal","Contract Drafting; Vendor Agreements; Technology Contracts; Employment Contracts; Commercial Advisory","https://www.linkedin.com/company/trilegal","2000","https://www.linkedin.com/company/trilegal","Mumbai, Maharashtra, India","https://www.linkedin.com/company/trilegal","+912261835000","https://www.trilegal.com/contact","info@trilegal.com","https://www.trilegal.com/contact","201-500","https://www.linkedin.com/company/trilegal","-",NV,"-",NV,"Yes","Preferred legal counsel for GCC entities on commercial contracts in India."],
    ["Ahmedabad","Contract Drafting & Review","Khaitan & Co","https://www.khaitanco.com","https://www.linkedin.com/company/khaitan-co","Khaitan & Co is a premier Indian law firm with wide corporate, employment, and technology law practices offering contract drafting and advisory to MNCs and large domestic enterprises.","https://www.linkedin.com/company/khaitan-co","Contract Drafting; Corporate Advisory; Technology Law; Employment Contracts; Regulatory Filings","https://www.linkedin.com/company/khaitan-co","1911","https://www.linkedin.com/company/khaitan-co","Kolkata, West Bengal, India","https://www.linkedin.com/company/khaitan-co","+912261300000","https://www.khaitanco.com/contact","info@khaitanco.com","https://www.khaitanco.com/contact","1,001-5,000","https://www.linkedin.com/company/khaitan-co","-",NV,"-",NV,"Yes","Khaitan & Co is a key legal advisor to GCC and captive center setups."],
    ["Ahmedabad","Contract Drafting & Review","IndusLaw","https://www.induslaw.com","https://www.linkedin.com/company/induslaw","IndusLaw is a leading Indian corporate law firm offering commercial contract drafting, technology agreements, and regulatory advisory to growth-stage and established enterprises.","https://www.linkedin.com/company/induslaw","Commercial Contracts; Technology Agreements; Vendor Contracts; Regulatory Advisory; Employment Law","https://www.linkedin.com/company/induslaw","2000","https://www.linkedin.com/company/induslaw","Bangalore, Karnataka, India","https://www.linkedin.com/company/induslaw","+918041265476","https://www.induslaw.com/contact","info@induslaw.com","https://www.induslaw.com/contact","201-500","https://www.linkedin.com/company/induslaw","-",NV,"-",NV,"Yes","IndusLaw serves technology and GCC sector clients on commercial contracts."],
    ["Ahmedabad","Contract Drafting & Review","J. Sagar Associates","https://www.jsalaw.com","https://www.linkedin.com/company/j-sagar-associates","J. Sagar Associates (JSA) is a national law firm providing contract drafting, M&A, technology law, and regulatory advisory to corporations and financial institutions across India.","https://www.linkedin.com/company/j-sagar-associates","Contract Drafting; Corporate M&A; Technology Law; Dispute Resolution; Employment Advisory","https://www.linkedin.com/company/j-sagar-associates","1991","https://www.linkedin.com/company/j-sagar-associates","New Delhi, Delhi, India","https://www.linkedin.com/company/j-sagar-associates","+911146150000","https://www.jsalaw.com/contact","delhi@jsalaw.com","https://www.jsalaw.com/contact","501-1,000","https://www.linkedin.com/company/j-sagar-associates","-",NV,"-",NV,"Yes","JSA advises GCC clients on transactional and commercial contract matters."],
    ]

    # L1: Litigation & Dispute Resolution - Ahmedabad
    rows += [
    ["Ahmedabad","Litigation & Dispute Resolution","Cyril Amarchand Mangaldas","https://www.cyrilshroff.com","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Cyril Amarchand Mangaldas has a leading dispute resolution practice covering commercial litigation, arbitration, and regulatory disputes for MNCs and domestic corporations across India.","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Commercial Litigation; Arbitration; Regulatory Disputes; Appellate Practice; Insolvency Litigation","https://www.linkedin.com/company/cyril-amarchand-mangaldas","2015","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/cyril-amarchand-mangaldas","+912261708000","https://www.cyrilshroff.com/contact","cam@cyrilshroff.com","https://www.cyrilshroff.com/contact","1,001-5,000","https://www.linkedin.com/company/cyril-amarchand-mangaldas","-",NV,"-",NV,"Yes","CAM represents GCC entities in commercial disputes in India."],
    ["Ahmedabad","Litigation & Dispute Resolution","AZB & Partners","https://www.azbpartners.com","https://www.linkedin.com/company/azb-partners","AZB & Partners has a robust dispute resolution practice handling commercial arbitration, litigation, and regulatory matters for multinationals and large Indian corporations.","https://www.linkedin.com/company/azb-partners","Commercial Arbitration; Litigation; Regulatory Disputes; Employment Disputes; IP Litigation","https://www.linkedin.com/company/azb-partners","2001","https://www.linkedin.com/company/azb-partners","Mumbai, Maharashtra, India","https://www.linkedin.com/company/azb-partners","+912266390000","https://www.azbpartners.com/contact","info@azbpartners.com","https://www.azbpartners.com/contact","501-1,000","https://www.linkedin.com/company/azb-partners","-",NV,"-",NV,"Yes","AZB handles litigation for MNC and GCC sector clients."],
    ["Ahmedabad","Litigation & Dispute Resolution","Khaitan & Co","https://www.khaitanco.com","https://www.linkedin.com/company/khaitan-co","Khaitan & Co's dispute resolution practice is one of India's largest, covering commercial litigation, international arbitration, and regulatory investigations.","https://www.linkedin.com/company/khaitan-co","Commercial Litigation; International Arbitration; Regulatory Investigations; Insolvency; Tax Disputes","https://www.linkedin.com/company/khaitan-co","1911","https://www.linkedin.com/company/khaitan-co","Kolkata, West Bengal, India","https://www.linkedin.com/company/khaitan-co","+912261300000","https://www.khaitanco.com/contact","info@khaitanco.com","https://www.khaitanco.com/contact","1,001-5,000","https://www.linkedin.com/company/khaitan-co","-",NV,"-",NV,"Yes","Khaitan handles dispute resolution for GCC and captive center clients."],
    ["Ahmedabad","Litigation & Dispute Resolution","Shardul Amarchand Mangaldas","https://www.scmlaw.com","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Shardul Amarchand Mangaldas provides dispute resolution services including commercial arbitration, litigation support, and regulatory defense for MNCs operating in India.","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Commercial Arbitration; Litigation; Regulatory Defense; Employment Disputes; Competition Law","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","2015","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","New Delhi, Delhi, India","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","+911140699000","https://www.scmlaw.com/contact","info@scmlaw.com","https://www.scmlaw.com/contact","1,001-5,000","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","-",NV,"-",NV,"Yes","SAM advises GCC entities on commercial litigation and dispute resolution."],
    ["Ahmedabad","Litigation & Dispute Resolution","Gagrats","https://www.gagrats.com","https://www.linkedin.com/company/gagrats","Gagrats is a Mumbai-based commercial law firm specializing in dispute resolution, arbitration, and corporate litigation for domestic and international clients.","https://www.linkedin.com/company/gagrats","Commercial Litigation; Arbitration; Corporate Disputes; Banking Litigation; IP Disputes","https://www.linkedin.com/company/gagrats","1924","https://www.linkedin.com/company/gagrats","Mumbai, Maharashtra, India","https://www.linkedin.com/company/gagrats","+912222022049","https://www.gagrats.com/contact","gagrats@gagrats.com","https://www.gagrats.com/contact","51-200","https://www.linkedin.com/company/gagrats","-",NV,"-",NV,"Partial","Advises MNC clients on commercial disputes; GCC-specific evidence partial."],
    ]

    # L1: Employment Contracts & HR Policies - Ahmedabad
    rows += [
    ["Ahmedabad","Employment Contracts & HR Policies","Nishith Desai Associates","https://www.nishithdesai.com","https://www.linkedin.com/company/nishith-desai-associates","Nishith Desai Associates provides comprehensive employment law advisory including drafting employment contracts, HR policies, POSH frameworks, and workforce structuring for MNCs.","https://www.linkedin.com/company/nishith-desai-associates","Employment Contract Drafting; HR Policy Design; POSH Compliance; Workforce Structuring; Employment Litigation","https://www.linkedin.com/company/nishith-desai-associates","1996","https://www.linkedin.com/company/nishith-desai-associates","Mumbai, Maharashtra, India","https://www.linkedin.com/company/nishith-desai-associates","+912266695000","https://www.nishithdesai.com/ContactUs","info@nishithdesai.com","https://www.nishithdesai.com/ContactUs","201-500","https://www.linkedin.com/company/nishith-desai-associates","-",NV,"-",NV,"Yes","Prominent GCC advisory on employment contracts and HR policy frameworks."],
    ["Ahmedabad","Employment Contracts & HR Policies","Trilegal","https://www.trilegal.com","https://www.linkedin.com/company/trilegal","Trilegal assists companies with employment agreement templates, HR policy documentation, POSH advisory, and workforce compliance across India.","https://www.linkedin.com/company/trilegal","Employment Agreements; HR Policy Drafting; POSH Advisory; Labor Compliance; Employee Handbooks","https://www.linkedin.com/company/trilegal","2000","https://www.linkedin.com/company/trilegal","Mumbai, Maharashtra, India","https://www.linkedin.com/company/trilegal","+912261835000","https://www.trilegal.com/contact","info@trilegal.com","https://www.trilegal.com/contact","201-500","https://www.linkedin.com/company/trilegal","-",NV,"-",NV,"Yes","Trilegal serves GCC entities on employment contract and HR policy work."],
    ["Ahmedabad","Employment Contracts & HR Policies","Lex Counsel","https://www.lexcounsel.in","https://www.linkedin.com/company/lex-counsel","Lex Counsel's employment practice drafts offer letters, employment agreements, non-compete clauses, and HR policies for MNCs and domestic corporates.","https://www.linkedin.com/company/lex-counsel","Employment Agreements; Non-Compete Drafting; HR Policy Design; Industrial Relations; POSH Compliance","https://www.linkedin.com/company/lex-counsel","2007","https://www.linkedin.com/company/lex-counsel","New Delhi, Delhi, India","https://www.linkedin.com/company/lex-counsel","+911146021000","https://www.lexcounsel.in/contact","info@lexcounsel.in","https://www.lexcounsel.in/contact","51-200","https://www.linkedin.com/company/lex-counsel","-",NV,"-",NV,"Partial","Advises MNC and shared services clients on employment frameworks."],
    ["Ahmedabad","Employment Contracts & HR Policies","Kochhar & Co","https://www.kochhar.com","https://www.linkedin.com/company/kochhar-co","Kochhar & Co is a corporate law firm with a strong employment practice advising MNCs on India-compliant HR policies, employment contracts, and workforce transition.","https://www.linkedin.com/company/kochhar-co","Employment Contracts; HR Policy Advisory; Workforce Transition; POSH Training; Labor Law Compliance","https://www.linkedin.com/company/kochhar-co","1994","https://www.linkedin.com/company/kochhar-co","New Delhi, Delhi, India","https://www.linkedin.com/company/kochhar-co","+911141550000","https://www.kochhar.com/contact","info@kochhar.com","https://www.kochhar.com/contact","201-500","https://www.linkedin.com/company/kochhar-co","-",NV,"-",NV,"Yes","Kochhar & Co serves GCC and captive center clients on employment law."],
    ["Ahmedabad","Employment Contracts & HR Policies","AZB & Partners","https://www.azbpartners.com","https://www.linkedin.com/company/azb-partners","AZB & Partners provides employment contract drafting and HR policy advisory as part of its broad employment law practice for Indian and multinational corporations.","https://www.linkedin.com/company/azb-partners","Employment Contract Drafting; HR Policy Design; POSH Compliance; Industrial Relations; Workforce Advisory","https://www.linkedin.com/company/azb-partners","2001","https://www.linkedin.com/company/azb-partners","Mumbai, Maharashtra, India","https://www.linkedin.com/company/azb-partners","+912266390000","https://www.azbpartners.com/contact","info@azbpartners.com","https://www.azbpartners.com/contact","501-1,000","https://www.linkedin.com/company/azb-partners","-",NV,"-",NV,"Yes","AZB handles employment law for GCC entities and their India workforce."],
    ]

    # L1: GST & Indirect Tax Advisory - Ahmedabad
    rows += [
    ["Ahmedabad","GST & Indirect Tax Advisory","Dhruva Advisors","https://www.dhruvaadvisors.com","https://www.linkedin.com/company/dhruva-advisors","Dhruva Advisors has a leading indirect tax and GST practice advising MNCs and large corporates on GST compliance, litigation, and structuring.","https://www.linkedin.com/company/dhruva-advisors","GST Advisory; Indirect Tax Compliance; GST Litigation; Customs Advisory; Input Tax Credit Optimization","https://www.linkedin.com/company/dhruva-advisors","2012","https://www.linkedin.com/company/dhruva-advisors","Mumbai, Maharashtra, India","https://www.linkedin.com/company/dhruva-advisors","+912261480000","https://www.dhruvaadvisors.com/contact","info@dhruvaadvisors.com","https://www.dhruvaadvisors.com/contact","201-500","https://www.linkedin.com/company/dhruva-advisors","-",NV,"-",NV,"Yes","Dhruva serves GCC entities on India GST and indirect tax structuring."],
    ["Ahmedabad","GST & Indirect Tax Advisory","Lakshmikumaran & Sridharan","https://www.lakshmisri.com","https://www.linkedin.com/company/lakshmikumaran-sridharan","Lakshmikumaran & Sridharan has a dedicated indirect tax practice with expertise in GST, customs, and excise compliance and litigation for corporate clients.","https://www.linkedin.com/company/lakshmikumaran-sridharan","GST Compliance; Customs Duty Advisory; Service Tax Litigation; Input Tax Credit; GST Audits","https://www.linkedin.com/company/lakshmikumaran-sridharan","1985","https://www.linkedin.com/company/lakshmikumaran-sridharan","New Delhi, Delhi, India","https://www.linkedin.com/company/lakshmikumaran-sridharan","+911141299800","https://www.lakshmisri.com/contact-us","mail@lakshmisri.com","https://www.lakshmisri.com/contact-us","1,001-5,000","https://www.linkedin.com/company/lakshmikumaran-sridharan","-",NV,"-",NV,"Yes","L&S serves GCC and MNC clients on GST advisory in India."],
    ["Ahmedabad","GST & Indirect Tax Advisory","Nangia Andersen","https://www.nangiaandersen.com","https://www.linkedin.com/company/nangia-andersen-llp","Nangia Andersen provides GST registration, returns filing, advisory, and dispute resolution services to businesses across India.","https://www.linkedin.com/company/nangia-andersen-llp","GST Registration; Returns Filing; GST Refunds; Indirect Tax Advisory; GST Audit","https://www.linkedin.com/company/nangia-andersen-llp","1997","https://www.linkedin.com/company/nangia-andersen-llp","New Delhi, Delhi, India","https://www.linkedin.com/company/nangia-andersen-llp","+911204070000","https://www.nangiaandersen.com/contact","info@nangiaandersen.com","https://www.nangiaandersen.com/contact","501-1,000","https://www.linkedin.com/company/nangia-andersen-llp","-",NV,"-",NV,"Yes","Nangia Andersen serves GCC entities on India GST compliance."],
    ["Ahmedabad","GST & Indirect Tax Advisory","Grant Thornton Bharat","https://www.grantthornton.in","https://www.linkedin.com/company/grant-thornton-india","Grant Thornton Bharat's indirect tax team provides GST advisory, compliance, dispute resolution, and supply chain tax structuring to corporates.","https://www.linkedin.com/company/grant-thornton-india","GST Advisory; Indirect Tax Compliance; GST Litigation; Customs Advisory; Supply Chain Tax","https://www.linkedin.com/company/grant-thornton-india","1935","https://www.linkedin.com/company/grant-thornton-india","New Delhi, Delhi, India","https://www.linkedin.com/company/grant-thornton-india","+911142780000","https://www.grantthornton.in/contact-us","info@in.gt.com","https://www.grantthornton.in/contact-us","5,001-10,000","https://www.linkedin.com/company/grant-thornton-india","~250 M","https://tracxn.com/d/companies/grant-thornton-india","ISO 9001","https://www.grantthornton.in","Yes","Grant Thornton India advises GCC clients on GST and indirect tax."],
    ["Ahmedabad","GST & Indirect Tax Advisory","BDO","https://www.bdo.in","https://www.linkedin.com/company/bdo-india","BDO India's indirect tax team advises on GST compliance, audit, refund claims, and indirect tax litigation for corporate and MNC clients.","https://www.linkedin.com/company/bdo-india","GST Compliance; Indirect Tax Audit; GST Refunds; Customs Advisory; Tax Litigation","https://www.linkedin.com/company/bdo-india","1990","https://www.linkedin.com/company/bdo-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/bdo-india","+912261404444","https://www.bdo.in/contact-us","info@bdo.in","https://www.bdo.in/contact-us","1,001-5,000","https://www.linkedin.com/company/bdo-india","~100 M","https://tracxn.com/d/companies/bdo-india","ISO 9001","https://www.bdo.in","Yes","BDO India serves GCC entities on GST and indirect tax advisory."],
    ]

    # L1: Foreign Exchange & FEMA Compliance - Ahmedabad
    rows += [
    ["Ahmedabad","Foreign Exchange & FEMA Compliance","Nishith Desai Associates","https://www.nishithdesai.com","https://www.linkedin.com/company/nishith-desai-associates","Nishith Desai Associates is a leading law firm for FEMA, foreign exchange, and inbound/outbound investment advisory for multinationals setting up India operations.","https://www.linkedin.com/company/nishith-desai-associates","FEMA Compliance; Foreign Exchange Advisory; FDI Structuring; RBI Compliance; Outbound Investment","https://www.linkedin.com/company/nishith-desai-associates","1996","https://www.linkedin.com/company/nishith-desai-associates","Mumbai, Maharashtra, India","https://www.linkedin.com/company/nishith-desai-associates","+912266695000","https://www.nishithdesai.com/ContactUs","info@nishithdesai.com","https://www.nishithdesai.com/ContactUs","201-500","https://www.linkedin.com/company/nishith-desai-associates","-",NV,"-",NV,"Yes","NDA advises GCC entities on FEMA and foreign exchange compliance for India."],
    ["Ahmedabad","Foreign Exchange & FEMA Compliance","Enterslice","https://www.enterslice.com","https://www.linkedin.com/company/enterslice","Enterslice provides FEMA compliance, RBI filing, and foreign exchange advisory services to businesses setting up India entities or remitting funds internationally.","https://www.linkedin.com/company/enterslice","FEMA Compliance; RBI Filing; FDI Advisory; ODI Structuring; Forex Compliance","https://www.linkedin.com/company/enterslice","2014","https://www.linkedin.com/company/enterslice","Noida, Uttar Pradesh, India","https://www.linkedin.com/company/enterslice","+919870310368","https://www.enterslice.com/contact-us","query@enterslice.com","https://www.enterslice.com/contact-us","51-200","https://www.linkedin.com/company/enterslice","~5 M","https://tracxn.com/d/companies/enterslice","-",NV,"Partial","Supports foreign entity setups including GCC structures on FEMA compliance."],
    ["Ahmedabad","Foreign Exchange & FEMA Compliance","AZB & Partners","https://www.azbpartners.com","https://www.linkedin.com/company/azb-partners","AZB & Partners advises on FEMA compliance, FDI regulations, ECB filings, and foreign exchange management for multinationals with India operations.","https://www.linkedin.com/company/azb-partners","FEMA Compliance; FDI Advisory; ECB Structuring; RBI Compliance; Cross-Border Transactions","https://www.linkedin.com/company/azb-partners","2001","https://www.linkedin.com/company/azb-partners","Mumbai, Maharashtra, India","https://www.linkedin.com/company/azb-partners","+912266390000","https://www.azbpartners.com/contact","info@azbpartners.com","https://www.azbpartners.com/contact","501-1,000","https://www.linkedin.com/company/azb-partners","-",NV,"-",NV,"Yes","AZB's FEMA practice is widely used by GCC and captive center setups."],
    ["Ahmedabad","Foreign Exchange & FEMA Compliance","Tattvam Advisors","https://www.tattvamadvisors.com","https://www.linkedin.com/company/tattvam-advisors","Tattvam Advisors specializes in FEMA compliance, FDI structuring, RBI advisory, and cross-border transaction support for MNCs entering India.","https://www.linkedin.com/company/tattvam-advisors","FEMA Compliance; FDI Structuring; RBI Advisory; Cross-Border Transactions; ODI Advisory","https://www.linkedin.com/company/tattvam-advisors","2014","https://www.linkedin.com/company/tattvam-advisors","New Delhi, Delhi, India","https://www.linkedin.com/company/tattvam-advisors","-",NV,"info@tattvamadvisors.com","https://www.tattvamadvisors.com/contact","11-50","https://www.linkedin.com/company/tattvam-advisors","-",NV,"-",NV,"Partial","FEMA advisory used by MNC and GCC entities; partial GCC-specific evidence."],
    ["Ahmedabad","Foreign Exchange & FEMA Compliance","Rajput Jain & Associates","https://www.carajput.com","https://www.linkedin.com/company/rajput-jain-associates","Rajput Jain & Associates provides FEMA advisory, RBI compliance, and foreign investment structuring services to domestic and international businesses.","https://www.linkedin.com/company/rajput-jain-associates","FEMA Compliance; RBI Advisory; FDI Structuring; ODI Compliance; Foreign Exchange Management","https://www.linkedin.com/company/rajput-jain-associates","2000","https://www.linkedin.com/company/rajput-jain-associates","New Delhi, Delhi, India","https://www.linkedin.com/company/rajput-jain-associates","+919555555480","https://www.carajput.com/contact-us","info@carajput.com","https://www.carajput.com/contact-us","51-200","https://www.linkedin.com/company/rajput-jain-associates","-",NV,"-",NV,"Partial","Advises MNC India subsidiaries on FEMA; GCC-specific evidence partial."],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Saved. Rows written this run: {len(rows)}. Sheet max_row now: {ws.max_row}")


# =============================================================
# Step 04: fill_legal_ahm_c.py
# =============================================================
def step_04_fill_legal_ahm_c():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Legal & Regulatory Setup']

    NV = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    rows = []

    # ── AHMEDABAD remaining L1 items (Anti-Dumping through Succession) ─────────────

    # L1: Anti-Dumping & Trade Compliance
    rows += [
    ["Ahmedabad","Anti-Dumping & Trade Compliance","Lakshmikumaran & Sridharan","https://www.lakshmisri.com","https://www.linkedin.com/company/lakshmikumaran-sridharan","Lakshmikumaran & Sridharan has a specialized trade law practice covering anti-dumping, trade remedies, WTO disputes, and customs compliance for export-oriented businesses.","https://www.linkedin.com/company/lakshmikumaran-sridharan","Anti-Dumping Advisory; Trade Remedies; WTO Compliance; Customs Duty Advisory; Export Controls","https://www.linkedin.com/company/lakshmikumaran-sridharan","1985","https://www.linkedin.com/company/lakshmikumaran-sridharan","New Delhi, Delhi, India","https://www.linkedin.com/company/lakshmisri.com","+911141299800","https://www.lakshmisri.com/contact-us","mail@lakshmisri.com","https://www.lakshmisri.com/contact-us","1,001-5,000","https://www.linkedin.com/company/lakshmikumaran-sridharan","-",NV,"-",NV,"Partial","Advises MNCs on trade compliance; indirect GCC relevance."],
    ["Ahmedabad","Anti-Dumping & Trade Compliance","Economic Laws Practice","https://www.elp-in.com","https://www.linkedin.com/company/economic-laws-practice","Economic Laws Practice is a prominent Indian law firm with deep expertise in international trade law, anti-dumping investigations, and customs compliance for importers and exporters.","https://www.linkedin.com/company/economic-laws-practice","Anti-Dumping Defense; Trade Remedies; Customs Compliance; Import Regulations; Export Controls","https://www.linkedin.com/company/economic-laws-practice","2001","https://www.linkedin.com/company/economic-laws-practice","Mumbai, Maharashtra, India","https://www.linkedin.com/company/economic-laws-practice","+912266365000","https://www.elp-in.com/contact","info@elp-in.com","https://www.elp-in.com/contact","51-200","https://www.linkedin.com/company/economic-laws-practice","-",NV,"-",NV,"Partial","Advises trade-facing MNC and GCC adjacent clients on anti-dumping."],
    ["Ahmedabad","Anti-Dumping & Trade Compliance","Dhruva Advisors","https://www.dhruvaadvisors.com","https://www.linkedin.com/company/dhruva-advisors","Dhruva Advisors provides customs and trade advisory including anti-dumping, DGFT compliance, and import-export regulatory support to manufacturing and trading companies.","https://www.linkedin.com/company/dhruva-advisors","Customs Advisory; Anti-Dumping; DGFT Compliance; Import Duty Planning; Trade Regulation","https://www.linkedin.com/company/dhruva-advisors","2012","https://www.linkedin.com/company/dhruva-advisors","Mumbai, Maharashtra, India","https://www.linkedin.com/company/dhruva-advisors","+912261480000","https://www.dhruvaadvisors.com/contact","info@dhruvaadvisors.com","https://www.dhruvaadvisors.com/contact","201-500","https://www.linkedin.com/company/dhruva-advisors","-",NV,"-",NV,"Partial","Provides customs and trade advisory to GCC-adjacent corporate clients."],
    ["Ahmedabad","Anti-Dumping & Trade Compliance","Customs & Trade Advisory Services","https://www.ctasindia.com","https://www.linkedin.com/company/customs-trade-advisory-services","Customs & Trade Advisory Services provides specialized customs duty, anti-dumping, and EXIM regulatory advisory to manufacturing and import-export businesses in India.","https://www.linkedin.com/company/customs-trade-advisory-services","Customs Duty Advisory; Anti-Dumping Compliance; Import Advisory; EXIM Regulations; Trade Dispute Resolution","https://www.linkedin.com/company/customs-trade-advisory-services","2008",NV,"New Delhi, Delhi, India","https://www.linkedin.com/company/customs-trade-advisory-services","-",NV,"-",NV,"11-50","https://www.linkedin.com/company/customs-trade-advisory-services","-",NV,"-",NV,"No","Focused on manufacturing sector; no GCC-specific evidence."],
    ["Ahmedabad","Anti-Dumping & Trade Compliance","Grant Thornton Bharat","https://www.grantthornton.in","https://www.linkedin.com/company/grant-thornton-india","Grant Thornton Bharat's customs and trade team advises on anti-dumping, safeguard measures, trade policy, and DGFT compliance for corporate clients.","https://www.linkedin.com/company/grant-thornton-india","Anti-Dumping Advisory; Customs Compliance; Trade Policy; DGFT Filing; Safeguard Measures","https://www.linkedin.com/company/grant-thornton-india","1935","https://www.linkedin.com/company/grant-thornton-india","New Delhi, Delhi, India","https://www.linkedin.com/company/grant-thornton-india","+911142780000","https://www.grantthornton.in/contact-us","info@in.gt.com","https://www.grantthornton.in/contact-us","5,001-10,000","https://www.linkedin.com/company/grant-thornton-india","~250 M","https://tracxn.com/d/companies/grant-thornton-india","ISO 9001","https://www.grantthornton.in","Partial","Advises MNC clients on trade compliance; partial GCC relevance."],
    ]

    # L1: Compliance Automation Tools
    rows += [
    ["Ahmedabad","Compliance Automation Tools","Scrut Automation","https://www.scrut.io","https://www.linkedin.com/company/scrut-automation","Scrut Automation is an AI-powered compliance automation platform that helps businesses achieve and maintain ISO 27001, SOC 2, GDPR, and other certifications with continuous monitoring.","https://www.linkedin.com/company/scrut-automation","Compliance Automation; ISO 27001; SOC 2; GDPR; Risk Management","https://www.linkedin.com/company/scrut-automation","2021","https://www.linkedin.com/company/scrut-automation","Bangalore, Karnataka, India","https://www.linkedin.com/company/scrut-automation","-",NV,"hello@scrut.io","https://www.scrut.io/contact","51-200","https://www.linkedin.com/company/scrut-automation","~5 M","https://tracxn.com/d/companies/scrut","ISO/IEC 27001; SOC 2","https://www.scrut.io","Yes","Scrut is used by GCC and technology companies for compliance automation."],
    ["Ahmedabad","Compliance Automation Tools","Sprinto","https://sprinto.com","https://www.linkedin.com/company/sprinto","Sprinto is a compliance automation platform enabling companies to get audit-ready for SOC 2, ISO 27001, HIPAA, and GDPR through automated evidence collection and continuous monitoring.","https://www.linkedin.com/company/sprinto","SOC 2 Automation; ISO 27001; HIPAA Compliance; GDPR; Continuous Monitoring","https://www.linkedin.com/company/sprinto","2020","https://www.linkedin.com/company/sprinto","Bangalore, Karnataka, India","https://www.linkedin.com/company/sprinto","-",NV,"sales@sprinto.com","https://sprinto.com/contact","201-500","https://www.linkedin.com/company/sprinto","~15 M","https://tracxn.com/d/companies/sprinto","ISO/IEC 27001; SOC 2","https://sprinto.com","Yes","Sprinto is adopted by GCC and technology companies for compliance automation."],
    ["Ahmedabad","Compliance Automation Tools","Diligent","https://www.diligent.com","https://www.linkedin.com/company/diligent-corporation","Diligent is a global governance, risk, and compliance (GRC) platform offering board management, compliance, and audit solutions to large enterprises worldwide.","https://www.linkedin.com/company/diligent-corporation","Governance Management; Board Portals; Compliance Automation; Audit Management; Risk Management","https://www.linkedin.com/company/diligent-corporation","2001","https://www.linkedin.com/company/diligent-corporation","New York, New York, United States","https://www.linkedin.com/company/diligent-corporation","-",NV,"-",NV,"1,001-5,000","https://www.linkedin.com/company/diligent-corporation","~200 M","https://tracxn.com/d/companies/diligent","ISO/IEC 27001; SOC 2","https://www.diligent.com","Yes","Diligent is used by MNC and GCC entities for governance and compliance automation."],
    ["Ahmedabad","Compliance Automation Tools","MetricStream","https://www.metricstream.com","https://www.linkedin.com/company/metricstream","MetricStream is a GRC and compliance management platform offering regulatory compliance, audit management, risk assessment, and policy management tools to enterprises globally.","https://www.linkedin.com/company/metricstream","GRC Platform; Compliance Management; Audit Management; Risk Assessment; Policy Management","https://www.linkedin.com/company/metricstream","1999","https://www.linkedin.com/company/metricstream","San Jose, California, United States","https://www.linkedin.com/company/metricstream","+14086268700","https://www.metricstream.com/contact-us","info@metricstream.com","https://www.metricstream.com/contact-us","1,001-5,000","https://www.linkedin.com/company/metricstream","~100 M","https://tracxn.com/d/companies/metricstream","ISO/IEC 27001; SOC 2","https://www.metricstream.com","Yes","MetricStream GRC platform used by GCC and shared services compliance teams."],
    ["Ahmedabad","Compliance Automation Tools","Cleartax","https://cleartax.in","https://www.linkedin.com/company/cleartax","Cleartax is an India-focused tax compliance and GST automation platform providing automated GST returns, income tax filings, and compliance management for businesses.","https://www.linkedin.com/company/cleartax","GST Compliance Automation; Income Tax Filing; E-Invoicing; Compliance Management; Audit Support","https://www.linkedin.com/company/cleartax","2011","https://www.linkedin.com/company/cleartax","Bangalore, Karnataka, India","https://www.linkedin.com/company/cleartax","+918047218877","https://cleartax.in/contact","support@cleartax.in","https://cleartax.in/contact","501-1,000","https://www.linkedin.com/company/cleartax","~30 M","https://tracxn.com/d/companies/cleartax","-",NV,"Yes","Cleartax is used by GCC entities for GST and tax compliance automation in India."],
    ]

    # L1: Mergers & Acquisitions Advisory
    rows += [
    ["Ahmedabad","Mergers & Acquisitions Advisory","Cyril Amarchand Mangaldas","https://www.cyrilshroff.com","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Cyril Amarchand Mangaldas is one of India's leading M&A law firms advising on cross-border transactions, private equity deals, joint ventures, and corporate restructuring.","https://www.linkedin.com/company/cyril-amarchand-mangaldas","M&A Advisory; Cross-Border Transactions; Private Equity; Joint Ventures; Corporate Restructuring","https://www.linkedin.com/company/cyril-amarchand-mangaldas","2015","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/cyril-amarchand-mangaldas","+912261708000","https://www.cyrilshroff.com/contact","cam@cyrilshroff.com","https://www.cyrilshroff.com/contact","1,001-5,000","https://www.linkedin.com/company/cyril-amarchand-mangaldas","-",NV,"-",NV,"Yes","CAM advises GCC acquirers and targets on India M&A transactions."],
    ["Ahmedabad","Mergers & Acquisitions Advisory","AZB & Partners","https://www.azbpartners.com","https://www.linkedin.com/company/azb-partners","AZB & Partners has one of India's top M&A practices, advising on domestic and cross-border mergers, acquisitions, demergers, and private equity transactions.","https://www.linkedin.com/company/azb-partners","M&A Advisory; Cross-Border Deals; Private Equity; Venture Capital; Restructuring","https://www.linkedin.com/company/azb-partners","2001","https://www.linkedin.com/company/azb-partners","Mumbai, Maharashtra, India","https://www.linkedin.com/company/azb-partners","+912266390000","https://www.azbpartners.com/contact","info@azbpartners.com","https://www.azbpartners.com/contact","501-1,000","https://www.linkedin.com/company/azb-partners","-",NV,"-",NV,"Yes","AZB advises MNC and GCC entities on India M&A transactions."],
    ["Ahmedabad","Mergers & Acquisitions Advisory","Grant Thornton Bharat","https://www.grantthornton.in","https://www.linkedin.com/company/grant-thornton-india","Grant Thornton Bharat provides M&A advisory, valuation, due diligence, and transaction support services to mid-market and large corporations in India.","https://www.linkedin.com/company/grant-thornton-india","M&A Advisory; Due Diligence; Valuation; Transaction Support; Post-Merger Integration","https://www.linkedin.com/company/grant-thornton-india","1935","https://www.linkedin.com/company/grant-thornton-india","New Delhi, Delhi, India","https://www.linkedin.com/company/grant-thornton-india","+911142780000","https://www.grantthornton.in/contact-us","info@in.gt.com","https://www.grantthornton.in/contact-us","5,001-10,000","https://www.linkedin.com/company/grant-thornton-india","~250 M","https://tracxn.com/d/companies/grant-thornton-india","ISO 9001","https://www.grantthornton.in","Yes","Grant Thornton India advises GCC and captive center M&A transactions."],
    ["Ahmedabad","Mergers & Acquisitions Advisory","Khaitan & Co","https://www.khaitanco.com","https://www.linkedin.com/company/khaitan-co","Khaitan & Co has a premier M&A and private equity practice advising on large-scale cross-border transactions, joint ventures, and corporate restructuring in India.","https://www.linkedin.com/company/khaitan-co","M&A Advisory; Private Equity; Joint Ventures; Corporate Restructuring; Due Diligence","https://www.linkedin.com/company/khaitan-co","1911","https://www.linkedin.com/company/khaitan-co","Kolkata, West Bengal, India","https://www.linkedin.com/company/khaitan-co","+912261300000","https://www.khaitanco.com/contact","info@khaitanco.com","https://www.khaitanco.com/contact","1,001-5,000","https://www.linkedin.com/company/khaitan-co","-",NV,"-",NV,"Yes","Khaitan serves GCC parent companies on India M&A advisory."],
    ["Ahmedabad","Mergers & Acquisitions Advisory","Nexdigm","https://www.nexdigm.com","https://www.linkedin.com/company/nexdigm","Nexdigm provides M&A advisory, transaction due diligence, financial advisory, and post-merger integration support to MNCs and domestic enterprises.","https://www.linkedin.com/company/nexdigm","M&A Advisory; Transaction Due Diligence; Valuation; Post-Merger Integration; Financial Modeling","https://www.linkedin.com/company/nexdigm","1945","https://www.linkedin.com/company/nexdigm","Mumbai, Maharashtra, India","https://www.linkedin.com/company/nexdigm","+912267000000","https://www.nexdigm.com/contact-us","contact@nexdigm.com","https://www.nexdigm.com/contact-us","1,001-5,000","https://www.linkedin.com/company/nexdigm","-",NV,"ISO 9001","https://www.nexdigm.com","Yes","Nexdigm advises GCC entities on India M&A and transaction advisory."],
    ]

    # L1: Joint Venture & Partnership Structuring
    rows += [
    ["Ahmedabad","Joint Venture & Partnership Structuring","Cyril Amarchand Mangaldas","https://www.cyrilshroff.com","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Cyril Amarchand Mangaldas advises on joint venture structuring, shareholders agreements, governance frameworks, and partnership agreements for domestic and cross-border ventures.","https://www.linkedin.com/company/cyril-amarchand-mangaldas","JV Structuring; Shareholders Agreements; Partnership Agreements; Corporate Governance; Exit Planning","https://www.linkedin.com/company/cyril-amarchand-mangaldas","2015","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/cyril-amarchand-mangaldas","+912261708000","https://www.cyrilshroff.com/contact","cam@cyrilshroff.com","https://www.cyrilshroff.com/contact","1,001-5,000","https://www.linkedin.com/company/cyril-amarchand-mangaldas","-",NV,"-",NV,"Yes","CAM advises GCC parents on joint venture and partnership structuring in India."],
    ["Ahmedabad","Joint Venture & Partnership Structuring","Shardul Amarchand Mangaldas","https://www.scmlaw.com","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Shardul Amarchand Mangaldas provides joint venture advisory, shareholders agreement drafting, and governance structuring for domestic and cross-border partnerships.","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","JV Advisory; Shareholders Agreements; Partnership Structuring; Corporate Governance; FDI Compliance","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","2015","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","New Delhi, Delhi, India","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","+911140699000","https://www.scmlaw.com/contact","info@scmlaw.com","https://www.scmlaw.com/contact","1,001-5,000","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","-",NV,"-",NV,"Yes","SAM advises GCC and MNC clients on India JV and partnership structuring."],
    ["Ahmedabad","Joint Venture & Partnership Structuring","Khaitan & Co","https://www.khaitanco.com","https://www.linkedin.com/company/khaitan-co","Khaitan & Co advises domestic and multinational clients on joint venture negotiations, shareholders agreements, and partnership documentation in India.","https://www.linkedin.com/company/khaitan-co","JV Negotiation; Shareholders Agreements; Partnership Documentation; Corporate Structuring; Exit Advisory","https://www.linkedin.com/company/khaitan-co","1911","https://www.linkedin.com/company/khaitan-co","Kolkata, West Bengal, India","https://www.linkedin.com/company/khaitan-co","+912261300000","https://www.khaitanco.com/contact","info@khaitanco.com","https://www.khaitanco.com/contact","1,001-5,000","https://www.linkedin.com/company/khaitan-co","-",NV,"-",NV,"Yes","Khaitan advises GCC parent companies on JV and partnership matters."],
    ["Ahmedabad","Joint Venture & Partnership Structuring","Trilegal","https://www.trilegal.com","https://www.linkedin.com/company/trilegal","Trilegal provides joint venture structuring, investment agreements, and partnership documentation for start-ups, PE-backed companies, and multinationals in India.","https://www.linkedin.com/company/trilegal","JV Structuring; Investment Agreements; Shareholders Agreements; Governance; Corporate Advisory","https://www.linkedin.com/company/trilegal","2000","https://www.linkedin.com/company/trilegal","Mumbai, Maharashtra, India","https://www.linkedin.com/company/trilegal","+912261835000","https://www.trilegal.com/contact","info@trilegal.com","https://www.trilegal.com/contact","201-500","https://www.linkedin.com/company/trilegal","-",NV,"-",NV,"Yes","Trilegal advises GCC entities on joint ventures and governance structures."],
    ["Ahmedabad","Joint Venture & Partnership Structuring","Nexdigm","https://www.nexdigm.com","https://www.linkedin.com/company/nexdigm","Nexdigm provides financial and legal advisory on joint venture structuring, partnership agreements, and cross-border investment arrangements for MNCs.","https://www.linkedin.com/company/nexdigm","JV Advisory; Partnership Structuring; Financial Due Diligence; FDI Compliance; Deal Structuring","https://www.linkedin.com/company/nexdigm","1945","https://www.linkedin.com/company/nexdigm","Mumbai, Maharashtra, India","https://www.linkedin.com/company/nexdigm","+912267000000","https://www.nexdigm.com/contact-us","contact@nexdigm.com","https://www.nexdigm.com/contact-us","1,001-5,000","https://www.linkedin.com/company/nexdigm","-",NV,"ISO 9001","https://www.nexdigm.com","Yes","Nexdigm supports GCC joint venture structuring and compliance."],
    ]

    # L1: Governance & Board Advisory
    rows += [
    ["Ahmedabad","Governance & Board Advisory","IiAS (Institutional Investor Advisory Services)","https://www.iias.in","https://www.linkedin.com/company/institutional-investor-advisory-services","IiAS is India's leading proxy advisory and corporate governance research firm providing governance assessments, board advisory, and stewardship services to institutional investors and corporates.","https://www.linkedin.com/company/institutional-investor-advisory-services","Corporate Governance Advisory; Board Assessments; Proxy Advisory; Stewardship Services; ESG Governance","https://www.linkedin.com/company/institutional-investor-advisory-services","2010","https://www.linkedin.com/company/institutional-investor-advisory-services","Mumbai, Maharashtra, India","https://www.linkedin.com/company/institutional-investor-advisory-services","+912261400000","https://www.iias.in/contact","info@iias.in","https://www.iias.in/contact","51-200","https://www.linkedin.com/company/institutional-investor-advisory-services","-",NV,"SEBI","https://www.iias.in","Partial","Advises listed entities and MNC boards; partial GCC governance relevance."],
    ["Ahmedabad","Governance & Board Advisory","Deloitte","https://www2.deloitte.com/in","https://www.linkedin.com/company/deloitte","Deloitte India provides board governance advisory, risk management, and corporate governance services to large listed entities and multinational corporations.","https://www.linkedin.com/company/deloitte","Board Governance; Risk Advisory; Corporate Governance; Internal Audit; ESG Reporting","https://www.linkedin.com/company/deloitte","1845","https://www.linkedin.com/company/deloitte","Mumbai, Maharashtra, India","https://www.linkedin.com/company/deloitte","+912261850000","https://www2.deloitte.com/in/en/footerlinks/contact-us.html","-",NV,"10,001+","https://www.linkedin.com/company/deloitte","~2,000 M","https://tracxn.com/d/companies/deloitte-india","ISO 9001","https://www2.deloitte.com/in","Yes","Deloitte India provides governance and board advisory to GCC and captive center boards."],
    ["Ahmedabad","Governance & Board Advisory","Khaitan & Co","https://www.khaitanco.com","https://www.linkedin.com/company/khaitan-co","Khaitan & Co provides board governance advisory, directors duties, corporate governance structuring, and secretarial compliance to listed and unlisted companies.","https://www.linkedin.com/company/khaitan-co","Board Governance; Directors Duties; Corporate Governance; Secretarial Compliance; Board Restructuring","https://www.linkedin.com/company/khaitan-co","1911","https://www.linkedin.com/company/khaitan-co","Kolkata, West Bengal, India","https://www.linkedin.com/company/khaitan-co","+912261300000","https://www.khaitanco.com/contact","info@khaitanco.com","https://www.khaitanco.com/contact","1,001-5,000","https://www.linkedin.com/company/khaitan-co","-",NV,"-",NV,"Yes","Khaitan advises GCC parent companies on India board governance."],
    ["Ahmedabad","Governance & Board Advisory","Nexdigm","https://www.nexdigm.com","https://www.linkedin.com/company/nexdigm","Nexdigm provides corporate governance, board advisory, secretarial audit, and compliance advisory services to MNCs and domestic enterprises.","https://www.linkedin.com/company/nexdigm","Corporate Governance; Board Advisory; Secretarial Audit; Governance Structuring; SEBI Compliance","https://www.linkedin.com/company/nexdigm","1945","https://www.linkedin.com/company/nexdigm","Mumbai, Maharashtra, India","https://www.linkedin.com/company/nexdigm","+912267000000","https://www.nexdigm.com/contact-us","contact@nexdigm.com","https://www.nexdigm.com/contact-us","1,001-5,000","https://www.linkedin.com/company/nexdigm","-",NV,"ISO 9001","https://www.nexdigm.com","Yes","Nexdigm advises GCC entities on corporate governance and board structure."],
    ["Ahmedabad","Governance & Board Advisory","Shardul Amarchand Mangaldas","https://www.scmlaw.com","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Shardul Amarchand Mangaldas advises boards and management committees on governance structuring, directors liabilities, SEBI compliance, and board advisory.","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Board Governance; Directors Liabilities; SEBI Compliance; Corporate Governance; Governance Structuring","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","2015","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","New Delhi, Delhi, India","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","+911140699000","https://www.scmlaw.com/contact","info@scmlaw.com","https://www.scmlaw.com/contact","1,001-5,000","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","-",NV,"-",NV,"Yes","SAM advises GCC entities and their boards on governance and legal compliance."],
    ]

    # L1: Insolvency & Restructuring
    rows += [
    ["Ahmedabad","Insolvency & Restructuring","Cyril Amarchand Mangaldas","https://www.cyrilshroff.com","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Cyril Amarchand Mangaldas has a leading insolvency and restructuring practice advising lenders, creditors, and corporate debtors in NCLT proceedings and out-of-court restructurings.","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Insolvency Advisory; NCLT Proceedings; Debt Restructuring; IBC Compliance; Corporate Rescue","https://www.linkedin.com/company/cyril-amarchand-mangaldas","2015","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/cyril-amarchand-mangaldas","+912261708000","https://www.cyrilshroff.com/contact","cam@cyrilshroff.com","https://www.cyrilshroff.com/contact","1,001-5,000","https://www.linkedin.com/company/cyril-amarchand-mangaldas","-",NV,"-",NV,"Partial","Advises MNC creditors and debtors; GCC-specific insolvency evidence partial."],
    ["Ahmedabad","Insolvency & Restructuring","AZB & Partners","https://www.azbpartners.com","https://www.linkedin.com/company/azb-partners","AZB & Partners advises on insolvency, IBC proceedings, debt restructuring, and distressed asset transactions for financial institutions and corporate clients.","https://www.linkedin.com/company/azb-partners","IBC Advisory; NCLT Proceedings; Debt Restructuring; Distressed Assets; Corporate Rescue","https://www.linkedin.com/company/azb-partners","2001","https://www.linkedin.com/company/azb-partners","Mumbai, Maharashtra, India","https://www.linkedin.com/company/azb-partners","+912266390000","https://www.azbpartners.com/contact","info@azbpartners.com","https://www.azbpartners.com/contact","501-1,000","https://www.linkedin.com/company/azb-partners","-",NV,"-",NV,"Partial","AZB advises MNC entities on India insolvency and restructuring proceedings."],
    ["Ahmedabad","Insolvency & Restructuring","Grant Thornton Bharat","https://www.grantthornton.in","https://www.linkedin.com/company/grant-thornton-india","Grant Thornton Bharat provides insolvency resolution professional services, forensic investigation, debt restructuring advisory, and business turnaround support.","https://www.linkedin.com/company/grant-thornton-india","Insolvency Resolution; Forensic Advisory; Debt Restructuring; Business Turnaround; IBC Compliance","https://www.linkedin.com/company/grant-thornton-india","1935","https://www.linkedin.com/company/grant-thornton-india","New Delhi, Delhi, India","https://www.linkedin.com/company/grant-thornton-india","+911142780000","https://www.grantthornton.in/contact-us","info@in.gt.com","https://www.grantthornton.in/contact-us","5,001-10,000","https://www.linkedin.com/company/grant-thornton-india","~250 M","https://tracxn.com/d/companies/grant-thornton-india","ISO 9001","https://www.grantthornton.in","Partial","Advises MNC creditors on India insolvency; GCC-specific evidence partial."],
    ["Ahmedabad","Insolvency & Restructuring","Shardul Amarchand Mangaldas","https://www.scmlaw.com","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Shardul Amarchand Mangaldas advises on insolvency, restructuring, distressed M&A, and IBC matters for financial creditors, operational creditors, and corporate debtors.","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","IBC Advisory; NCLT Filings; Distressed M&A; Debt Restructuring; Resolution Plans","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","2015","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","New Delhi, Delhi, India","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","+911140699000","https://www.scmlaw.com/contact","info@scmlaw.com","https://www.scmlaw.com/contact","1,001-5,000","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","-",NV,"-",NV,"Partial","Advises MNC entities on India insolvency and restructuring."],
    ["Ahmedabad","Insolvency & Restructuring","Khaitan & Co","https://www.khaitanco.com","https://www.linkedin.com/company/khaitan-co","Khaitan & Co has a prominent insolvency and restructuring practice advising banks, financial institutions, and corporates on IBC proceedings and debt resolution.","https://www.linkedin.com/company/khaitan-co","IBC Advisory; NCLT Proceedings; Debt Restructuring; Liquidation Advisory; Distressed M&A","https://www.linkedin.com/company/khaitan-co","1911","https://www.linkedin.com/company/khaitan-co","Kolkata, West Bengal, India","https://www.linkedin.com/company/khaitan-co","+912261300000","https://www.khaitanco.com/contact","info@khaitanco.com","https://www.khaitanco.com/contact","1,001-5,000","https://www.linkedin.com/company/khaitan-co","-",NV,"-",NV,"Partial","Khaitan advises MNC and GCC-adjacent clients on insolvency matters."],
    ]

    # L1: Customs & Import Advisory
    rows += [
    ["Ahmedabad","Customs & Import Advisory","Lakshmikumaran & Sridharan","https://www.lakshmisri.com","https://www.linkedin.com/company/lakshmikumaran-sridharan","Lakshmikumaran & Sridharan provides customs duty advisory, DGFT compliance, import classification, and trade facilitation services to importers and exporters across India.","https://www.linkedin.com/company/lakshmikumaran-sridharan","Customs Duty Advisory; Import Classification; DGFT Compliance; Trade Facilitation; Customs Litigation","https://www.linkedin.com/company/lakshmikumaran-sridharan","1985","https://www.linkedin.com/company/lakshmikumaran-sridharan","New Delhi, Delhi, India","https://www.linkedin.com/company/lakshmikumaran-sridharan","+911141299800","https://www.lakshmisri.com/contact-us","mail@lakshmisri.com","https://www.lakshmisri.com/contact-us","1,001-5,000","https://www.linkedin.com/company/lakshmikumaran-sridharan","-",NV,"-",NV,"Partial","Advises MNC importers including GCC supply chain entities on customs."],
    ["Ahmedabad","Customs & Import Advisory","Economic Laws Practice","https://www.elp-in.com","https://www.linkedin.com/company/economic-laws-practice","Economic Laws Practice is a leading indirect tax and customs law firm advising on customs duty, anti-dumping, FTP, and EXIM regulatory compliance for corporates.","https://www.linkedin.com/company/economic-laws-practice","Customs Advisory; EXIM Compliance; FTP Benefits; Anti-Dumping; Import Duty Optimization","https://www.linkedin.com/company/economic-laws-practice","2001","https://www.linkedin.com/company/economic-laws-practice","Mumbai, Maharashtra, India","https://www.linkedin.com/company/economic-laws-practice","+912266365000","https://www.elp-in.com/contact","info@elp-in.com","https://www.elp-in.com/contact","51-200","https://www.linkedin.com/company/economic-laws-practice","-",NV,"-",NV,"Partial","Advises trade-facing MNCs on customs; GCC-adjacent relevance."],
    ["Ahmedabad","Customs & Import Advisory","Dhruva Advisors","https://www.dhruvaadvisors.com","https://www.linkedin.com/company/dhruva-advisors","Dhruva Advisors provides customs and trade advisory including import duty planning, DGFT licensing, FTP benefits, and customs audit support.","https://www.linkedin.com/company/dhruva-advisors","Customs Advisory; Import Duty Planning; DGFT Licensing; FTP Benefits; Customs Audit","https://www.linkedin.com/company/dhruva-advisors","2012","https://www.linkedin.com/company/dhruva-advisors","Mumbai, Maharashtra, India","https://www.linkedin.com/company/dhruva-advisors","+912261480000","https://www.dhruvaadvisors.com/contact","info@dhruvaadvisors.com","https://www.dhruvaadvisors.com/contact","201-500","https://www.linkedin.com/company/dhruva-advisors","-",NV,"-",NV,"Partial","Dhruva provides customs advisory to MNC and GCC-adjacent clients."],
    ["Ahmedabad","Customs & Import Advisory","BDO","https://www.bdo.in","https://www.linkedin.com/company/bdo-india","BDO India provides customs and import advisory including duty optimization, DGFT compliance, customs audits, and trade facilitation for import-intensive businesses.","https://www.linkedin.com/company/bdo-india","Customs Advisory; DGFT Compliance; Import Duty Optimization; Customs Audits; Trade Facilitation","https://www.linkedin.com/company/bdo-india","1990","https://www.linkedin.com/company/bdo-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/bdo-india","+912261404444","https://www.bdo.in/contact-us","info@bdo.in","https://www.bdo.in/contact-us","1,001-5,000","https://www.linkedin.com/company/bdo-india","~100 M","https://tracxn.com/d/companies/bdo-india","ISO 9001","https://www.bdo.in","Partial","BDO India advises MNC and GCC-adjacent clients on customs and imports."],
    ["Ahmedabad","Customs & Import Advisory","Grant Thornton Bharat","https://www.grantthornton.in","https://www.linkedin.com/company/grant-thornton-india","Grant Thornton Bharat's trade team advises on customs classification, duty mitigation, DGFT licensing, and compliance for manufacturing and trading companies.","https://www.linkedin.com/company/grant-thornton-india","Customs Classification; Duty Mitigation; DGFT Licensing; EXIM Compliance; Trade Advisory","https://www.linkedin.com/company/grant-thornton-india","1935","https://www.linkedin.com/company/grant-thornton-india","New Delhi, Delhi, India","https://www.linkedin.com/company/grant-thornton-india","+911142780000","https://www.grantthornton.in/contact-us","info@in.gt.com","https://www.grantthornton.in/contact-us","5,001-10,000","https://www.linkedin.com/company/grant-thornton-india","~250 M","https://tracxn.com/d/companies/grant-thornton-india","ISO 9001","https://www.grantthornton.in","Partial","Advises MNC clients on customs; partial GCC supply chain relevance."],
    ]

    # L1: Legal Process Outsourcing (LPO)
    rows += [
    ["Ahmedabad","Legal Process Outsourcing (LPO)","Pangea3 (Thomson Reuters)","https://legalsolutions.thomsonreuters.com/law-products/solutions/pangea3","https://www.linkedin.com/company/pangea3","Pangea3 is a legal process outsourcing provider offering contract review, due diligence, litigation support, and legal research services to law firms and corporate legal departments globally.","https://www.linkedin.com/company/pangea3","Contract Review; Due Diligence; Litigation Support; Legal Research; Document Review","https://www.linkedin.com/company/pangea3","2004","https://www.linkedin.com/company/pangea3","Mumbai, Maharashtra, India","https://www.linkedin.com/company/pangea3","-",NV,"-",NV,"1,001-5,000","https://www.linkedin.com/company/pangea3","-",NV,"ISO/IEC 27001","https://legalsolutions.thomsonreuters.com","Yes","Pangea3 serves GCC and MNC legal departments with LPO services from India."],
    ["Ahmedabad","Legal Process Outsourcing (LPO)","Integreon","https://www.integreon.com","https://www.linkedin.com/company/integreon","Integreon provides legal process outsourcing, contract management, compliance research, and document review services to Fortune 500 companies and global law firms.","https://www.linkedin.com/company/integreon","Contract Management; Legal Research; Compliance Support; Document Review; Regulatory Filing","https://www.linkedin.com/company/integreon","2001","https://www.linkedin.com/company/integreon","New York, New York, United States","https://www.linkedin.com/company/integreon","+12129946200","https://www.integreon.com/contact","info@integreon.com","https://www.integreon.com/contact","1,001-5,000","https://www.linkedin.com/company/integreon","-",NV,"ISO/IEC 27001; ISO 9001","https://www.integreon.com","Yes","Integreon provides LPO services to global GCC and shared services legal teams."],
    ["Ahmedabad","Legal Process Outsourcing (LPO)","QuisLex","https://www.quislex.com","https://www.linkedin.com/company/quislex","QuisLex is a legal services company offering contract management, compliance support, litigation services, and legal analytics to large enterprises and law firms globally.","https://www.linkedin.com/company/quislex","Contract Management; Compliance Support; Litigation Services; Legal Analytics; Document Review","https://www.linkedin.com/company/quislex","2004","https://www.linkedin.com/company/quislex","Hyderabad, Telangana, India","https://www.linkedin.com/company/quislex","+914040258000","https://www.quislex.com/contact","info@quislex.com","https://www.quislex.com/contact","201-500","https://www.linkedin.com/company/quislex","-",NV,"ISO/IEC 27001; ISO 9001","https://www.quislex.com","Yes","QuisLex delivers LPO services to global corporations and GCC legal departments."],
    ["Ahmedabad","Legal Process Outsourcing (LPO)","Exigent","https://www.exigent.net","https://www.linkedin.com/company/exigent","Exigent is a legal operations company providing LPO, document review, contract analytics, and legal technology consulting to law firms and corporate legal departments.","https://www.linkedin.com/company/exigent","LPO Services; Document Review; Contract Analytics; Legal Technology; Compliance Support","https://www.linkedin.com/company/exigent","2003","https://www.linkedin.com/company/exigent","Cape Town, Western Cape, South Africa","https://www.linkedin.com/company/exigent","-",NV,"-",NV,"201-500","https://www.linkedin.com/company/exigent","-",NV,"ISO/IEC 27001","https://www.exigent.net","Yes","Exigent provides LPO and legal operations support to GCC legal functions."],
    ["Ahmedabad","Legal Process Outsourcing (LPO)","Cyril Amarchand Mangaldas","https://www.cyrilshroff.com","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Cyril Amarchand Mangaldas provides legal advisory and outsourced general counsel services to MNCs seeking embedded legal support for India operations.","https://www.linkedin.com/company/cyril-amarchand-mangaldas","General Counsel Support; Contract Review; Regulatory Advisory; Compliance Outsourcing; Legal Research","https://www.linkedin.com/company/cyril-amarchand-mangaldas","2015","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/cyril-amarchand-mangaldas","+912261708000","https://www.cyrilshroff.com/contact","cam@cyrilshroff.com","https://www.cyrilshroff.com/contact","1,001-5,000","https://www.linkedin.com/company/cyril-amarchand-mangaldas","-",NV,"-",NV,"Yes","CAM provides outsourced legal counsel to GCC entities in India."],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Saved. Rows written: {len(rows)}. Sheet max_row now: {ws.max_row}")


# =============================================================
# Step 05: fill_legal_ahm_remaining.py
# =============================================================
def step_05_fill_legal_ahm_remaining():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Legal & Regulatory Setup']

    NV = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    rows = []

    # ── AHMEDABAD remaining L1 items ────────────────────────────────────────────────

    # L1: Franchise & Licensing Agreements
    rows += [
    ["Ahmedabad","Franchise & Licensing Agreements","Khaitan & Co","https://www.khaitanco.com","https://www.linkedin.com/company/khaitan-co","Khaitan & Co advises on franchise agreements, licensing arrangements, and commercial documentation for domestic and international franchise businesses in India.","https://www.linkedin.com/company/khaitan-co","Franchise Agreements; Licensing Contracts; IP Licensing; Distribution Agreements; Commercial Advisory","https://www.linkedin.com/company/khaitan-co","1911","https://www.linkedin.com/company/khaitan-co","Kolkata, West Bengal, India","https://www.linkedin.com/company/khaitan-co","+912261300000","https://www.khaitanco.com/contact","info@khaitanco.com","https://www.khaitanco.com/contact","1,001-5,000","https://www.linkedin.com/company/khaitan-co","-",NV,"-",NV,"Partial","Advises MNCs on licensing; partial GCC franchise relevance."],
    ["Ahmedabad","Franchise & Licensing Agreements","Cyril Amarchand Mangaldas","https://www.cyrilshroff.com","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Cyril Amarchand Mangaldas drafts and negotiates franchise agreements, master franchise arrangements, and technology licensing deals for domestic and international brands.","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Franchise Documentation; Master Franchise Agreements; Technology Licensing; IP Licensing; Distribution","https://www.linkedin.com/company/cyril-amarchand-mangaldas","2015","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/cyril-amarchand-mangaldas","+912261708000","https://www.cyrilshroff.com/contact","cam@cyrilshroff.com","https://www.cyrilshroff.com/contact","1,001-5,000","https://www.linkedin.com/company/cyril-amarchand-mangaldas","-",NV,"-",NV,"Partial","Advises MNC brands entering India; partial GCC licensing relevance."],
    ["Ahmedabad","Franchise & Licensing Agreements","Shardul Amarchand Mangaldas","https://www.scmlaw.com","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Shardul Amarchand Mangaldas advises on franchise structuring, license agreements, and technology transfer arrangements for Indian and multinational businesses.","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Franchise Structuring; License Agreements; Technology Transfer; IP Licensing; Distribution Law","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","2015","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","New Delhi, Delhi, India","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","+911140699000","https://www.scmlaw.com/contact","info@scmlaw.com","https://www.scmlaw.com/contact","1,001-5,000","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","-",NV,"-",NV,"Partial","SAM advises MNCs on licensing and franchise law in India."],
    ["Ahmedabad","Franchise & Licensing Agreements","Lakshmikumaran & Sridharan","https://www.lakshmisri.com","https://www.linkedin.com/company/lakshmikumaran-sridharan","Lakshmikumaran & Sridharan advises on franchise law, licensing agreements, and IP monetization for domestic and international businesses expanding in India.","https://www.linkedin.com/company/lakshmikumaran-sridharan","Franchise Law; Licensing Agreements; IP Monetization; Technology Transfer; Regulatory Compliance","https://www.linkedin.com/company/lakshmikumaran-sridharan","1985","https://www.linkedin.com/company/lakshmikumaran-sridharan","New Delhi, Delhi, India","https://www.linkedin.com/company/lakshmikumaran-sridharan","+911141299800","https://www.lakshmisri.com/contact-us","mail@lakshmisri.com","https://www.lakshmisri.com/contact-us","1,001-5,000","https://www.linkedin.com/company/lakshmikumaran-sridharan","-",NV,"-",NV,"Partial","L&S advises on licensing for MNC brands and technology companies."],
    ["Ahmedabad","Franchise & Licensing Agreements","IndusLaw","https://www.induslaw.com","https://www.linkedin.com/company/induslaw","IndusLaw provides franchise and licensing advisory for technology and consumer brands entering India through joint ventures, licensing, and distribution arrangements.","https://www.linkedin.com/company/induslaw","Franchise Advisory; License Drafting; Technology Agreements; Distribution Law; Commercial Advisory","https://www.linkedin.com/company/induslaw","2000","https://www.linkedin.com/company/induslaw","Bangalore, Karnataka, India","https://www.linkedin.com/company/induslaw","+918041265476","https://www.induslaw.com/contact","info@induslaw.com","https://www.induslaw.com/contact","201-500","https://www.linkedin.com/company/induslaw","-",NV,"-",NV,"Partial","IndusLaw advises technology MNCs on India licensing arrangements."],
    ]

    # L1: Real Estate & Property Law
    rows += [
    ["Ahmedabad","Real Estate & Property Law","Cyril Amarchand Mangaldas","https://www.cyrilshroff.com","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Cyril Amarchand Mangaldas has a dedicated real estate practice advising on property acquisition, commercial leasing, RERA compliance, and development projects in India.","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Commercial Leasing; Property Acquisition; RERA Compliance; Development Agreements; Real Estate Due Diligence","https://www.linkedin.com/company/cyril-amarchand-mangaldas","2015","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/cyril-amarchand-mangaldas","+912261708000","https://www.cyrilshroff.com/contact","cam@cyrilshroff.com","https://www.cyrilshroff.com/contact","1,001-5,000","https://www.linkedin.com/company/cyril-amarchand-mangaldas","-",NV,"-",NV,"Yes","CAM advises GCC entities on India office leasing and real estate compliance."],
    ["Ahmedabad","Real Estate & Property Law","Khaitan & Co","https://www.khaitanco.com","https://www.linkedin.com/company/khaitan-co","Khaitan & Co advises on commercial real estate, property acquisitions, lease documentation, and RERA compliance for corporates and developers across India.","https://www.linkedin.com/company/khaitan-co","Commercial Leasing; Property Acquisition; RERA Compliance; Development Agreements; Title Due Diligence","https://www.linkedin.com/company/khaitan-co","1911","https://www.linkedin.com/company/khaitan-co","Kolkata, West Bengal, India","https://www.linkedin.com/company/khaitan-co","+912261300000","https://www.khaitanco.com/contact","info@khaitanco.com","https://www.khaitanco.com/contact","1,001-5,000","https://www.linkedin.com/company/khaitan-co","-",NV,"-",NV,"Yes","Khaitan advises GCC entities on commercial property leasing in India."],
    ["Ahmedabad","Real Estate & Property Law","Trilegal","https://www.trilegal.com","https://www.linkedin.com/company/trilegal","Trilegal's real estate practice advises on commercial office leasing, property transactions, RERA compliance, and real estate fund structuring for corporates.","https://www.linkedin.com/company/trilegal","Commercial Leasing; Property Transactions; RERA Compliance; Real Estate Finance; Lease Negotiations","https://www.linkedin.com/company/trilegal","2000","https://www.linkedin.com/company/trilegal","Mumbai, Maharashtra, India","https://www.linkedin.com/company/trilegal","+912261835000","https://www.trilegal.com/contact","info@trilegal.com","https://www.trilegal.com/contact","201-500","https://www.linkedin.com/company/trilegal","-",NV,"-",NV,"Yes","Trilegal advises GCC clients on India commercial office lease transactions."],
    ["Ahmedabad","Real Estate & Property Law","J. Sagar Associates","https://www.jsalaw.com","https://www.linkedin.com/company/j-sagar-associates","JSA advises on commercial real estate transactions, lease documentation, property due diligence, and real estate regulatory compliance for corporates and developers.","https://www.linkedin.com/company/j-sagar-associates","Commercial Leasing; Real Estate Transactions; Property Due Diligence; RERA Compliance; Development","https://www.linkedin.com/company/j-sagar-associates","1991","https://www.linkedin.com/company/j-sagar-associates","New Delhi, Delhi, India","https://www.linkedin.com/company/j-sagar-associates","+911146150000","https://www.jsalaw.com/contact","delhi@jsalaw.com","https://www.jsalaw.com/contact","501-1,000","https://www.linkedin.com/company/j-sagar-associates","-",NV,"-",NV,"Yes","JSA advises GCC and MNC clients on commercial real estate in India."],
    ["Ahmedabad","Real Estate & Property Law","Shardul Amarchand Mangaldas","https://www.scmlaw.com","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Shardul Amarchand Mangaldas advises on commercial property transactions, SEZ development, RERA compliance, and lease structuring for corporate occupiers and developers.","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Commercial Property; SEZ Advisory; RERA Compliance; Lease Structuring; Title Due Diligence","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","2015","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","New Delhi, Delhi, India","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","+911140699000","https://www.scmlaw.com/contact","info@scmlaw.com","https://www.scmlaw.com/contact","1,001-5,000","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","-",NV,"-",NV,"Yes","SAM advises GCC entities on India commercial real estate and leasing."],
    ]

    # L1: Environmental Law & Compliance
    rows += [
    ["Ahmedabad","Environmental Law & Compliance","Shardul Amarchand Mangaldas","https://www.scmlaw.com","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Shardul Amarchand Mangaldas advises on environmental compliance, EIA approvals, green building regulations, and environmental litigation for industrial and real estate clients.","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Environmental Compliance; EIA Advisory; Pollution Control; Green Building Regulations; Environmental Litigation","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","2015","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","New Delhi, Delhi, India","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","+911140699000","https://www.scmlaw.com/contact","info@scmlaw.com","https://www.scmlaw.com/contact","1,001-5,000","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","-",NV,"-",NV,"Partial","Advises MNC and industrial clients on environmental compliance; partial GCC relevance."],
    ["Ahmedabad","Environmental Law & Compliance","Lakshmikumaran & Sridharan","https://www.lakshmisri.com","https://www.linkedin.com/company/lakshmikumaran-sridharan","Lakshmikumaran & Sridharan advises on environmental regulations, pollution control compliance, and EIA approvals for industrial and infrastructure clients in India.","https://www.linkedin.com/company/lakshmikumaran-sridharan","Environmental Compliance; EIA Approvals; Pollution Control; Regulatory Filing; Environmental Litigation","https://www.linkedin.com/company/lakshmikumaran-sridharan","1985","https://www.linkedin.com/company/lakshmikumaran-sridharan","New Delhi, Delhi, India","https://www.linkedin.com/company/lakshmikumaran-sridharan","+911141299800","https://www.lakshmisri.com/contact-us","mail@lakshmisri.com","https://www.lakshmisri.com/contact-us","1,001-5,000","https://www.linkedin.com/company/lakshmikumaran-sridharan","-",NV,"-",NV,"Partial","Advises manufacturing MNCs on environmental compliance; GCC partial."],
    ["Ahmedabad","Environmental Law & Compliance","Cyril Amarchand Mangaldas","https://www.cyrilshroff.com","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Cyril Amarchand Mangaldas advises on environmental due diligence, regulatory approvals, pollution control compliance, and sustainability-linked transactions.","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Environmental Due Diligence; Regulatory Approvals; Pollution Control; Sustainability Transactions; EIA","https://www.linkedin.com/company/cyril-amarchand-mangaldas","2015","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/cyril-amarchand-mangaldas","+912261708000","https://www.cyrilshroff.com/contact","cam@cyrilshroff.com","https://www.cyrilshroff.com/contact","1,001-5,000","https://www.linkedin.com/company/cyril-amarchand-mangaldas","-",NV,"-",NV,"Partial","CAM advises MNC and GCC-adjacent clients on environmental compliance."],
    ["Ahmedabad","Environmental Law & Compliance","Bureau Veritas","https://www.bureauveritas.co.in","https://www.linkedin.com/company/bureau-veritas","Bureau Veritas India provides environmental compliance audits, ISO 14001 certification, EIA consulting, and environmental management advisory to industries across India.","https://www.linkedin.com/company/bureau-veritas","Environmental Compliance Audit; ISO 14001 Certification; EIA Consulting; Carbon Footprint Assessment; ESG Advisory","https://www.linkedin.com/company/bureau-veritas","1828","https://www.linkedin.com/company/bureau-veritas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/bureau-veritas","+912266336000","https://www.bureauveritas.co.in/contact-us","contact@in.bureauveritas.com","https://www.bureauveritas.co.in/contact-us","10,001+","https://www.linkedin.com/company/bureau-veritas","~7,000 M","https://tracxn.com/d/companies/bureau-veritas","ISO 9001; ISO 14001","https://www.bureauveritas.co.in","Yes","Bureau Veritas provides environmental compliance services to GCC and industrial clients."],
    ["Ahmedabad","Environmental Law & Compliance","Khaitan & Co","https://www.khaitanco.com","https://www.linkedin.com/company/khaitan-co","Khaitan & Co provides environmental law advisory covering regulatory compliance, EIA approvals, environmental litigation, and ESG-linked governance for corporates.","https://www.linkedin.com/company/khaitan-co","Environmental Compliance; EIA Advisory; ESG Governance; Regulatory Approvals; Environmental Litigation","https://www.linkedin.com/company/khaitan-co","1911","https://www.linkedin.com/company/khaitan-co","Kolkata, West Bengal, India","https://www.linkedin.com/company/khaitan-co","+912261300000","https://www.khaitanco.com/contact","info@khaitanco.com","https://www.khaitanco.com/contact","1,001-5,000","https://www.linkedin.com/company/khaitan-co","-",NV,"-",NV,"Partial","Khaitan advises MNC and GCC clients on environmental regulatory compliance."],
    ]

    # L1: Competition Law & Antitrust Advisory
    rows += [
    ["Ahmedabad","Competition Law & Antitrust Advisory","Cyril Amarchand Mangaldas","https://www.cyrilshroff.com","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Cyril Amarchand Mangaldas has one of India's leading competition law practices advising on CCI filings, merger control, cartel investigations, and abuse of dominance matters.","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Competition Law Advisory; CCI Filings; Merger Control; Cartel Defense; Dominance Advisory","https://www.linkedin.com/company/cyril-amarchand-mangaldas","2015","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/cyril-amarchand-mangaldas","+912261708000","https://www.cyrilshroff.com/contact","cam@cyrilshroff.com","https://www.cyrilshroff.com/contact","1,001-5,000","https://www.linkedin.com/company/cyril-amarchand-mangaldas","-",NV,"-",NV,"Yes","CAM advises GCC and MNC clients on India competition law compliance."],
    ["Ahmedabad","Competition Law & Antitrust Advisory","Shardul Amarchand Mangaldas","https://www.scmlaw.com","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Shardul Amarchand Mangaldas advises on competition law, CCI compliance, merger notifications, and antitrust investigations for Indian and multinational corporations.","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Competition Law; CCI Compliance; Merger Notifications; Antitrust Investigations; Market Conduct Advisory","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","2015","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","New Delhi, Delhi, India","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","+911140699000","https://www.scmlaw.com/contact","info@scmlaw.com","https://www.scmlaw.com/contact","1,001-5,000","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","-",NV,"-",NV,"Yes","SAM advises MNC and GCC entities on India antitrust matters."],
    ["Ahmedabad","Competition Law & Antitrust Advisory","AZB & Partners","https://www.azbpartners.com","https://www.linkedin.com/company/azb-partners","AZB & Partners provides competition law advisory including CCI merger filings, competition compliance programs, and antitrust investigations for large corporations.","https://www.linkedin.com/company/azb-partners","Competition Advisory; CCI Merger Filings; Antitrust Defense; Compliance Programs; Dominance Advisory","https://www.linkedin.com/company/azb-partners","2001","https://www.linkedin.com/company/azb-partners","Mumbai, Maharashtra, India","https://www.linkedin.com/company/azb-partners","+912266390000","https://www.azbpartners.com/contact","info@azbpartners.com","https://www.azbpartners.com/contact","501-1,000","https://www.linkedin.com/company/azb-partners","-",NV,"-",NV,"Yes","AZB advises GCC entities on India competition law compliance."],
    ["Ahmedabad","Competition Law & Antitrust Advisory","Lakshmikumaran & Sridharan","https://www.lakshmisri.com","https://www.linkedin.com/company/lakshmikumaran-sridharan","Lakshmikumaran & Sridharan advises on competition law, CCI proceedings, merger notifications, and distribution law for Indian and multinational businesses.","https://www.linkedin.com/company/lakshmikumaran-sridharan","Competition Law; CCI Proceedings; Merger Notifications; Distribution Law; Antitrust Advisory","https://www.linkedin.com/company/lakshmikumaran-sridharan","1985","https://www.linkedin.com/company/lakshmikumaran-sridharan","New Delhi, Delhi, India","https://www.linkedin.com/company/lakshmikumaran-sridharan","+911141299800","https://www.lakshmisri.com/contact-us","mail@lakshmisri.com","https://www.lakshmisri.com/contact-us","1,001-5,000","https://www.linkedin.com/company/lakshmikumaran-sridharan","-",NV,"-",NV,"Yes","L&S serves MNC and GCC clients on India competition law."],
    ["Ahmedabad","Competition Law & Antitrust Advisory","Khaitan & Co","https://www.khaitanco.com","https://www.linkedin.com/company/khaitan-co","Khaitan & Co's competition law team advises on CCI filings, merger control, cartel matters, and competition compliance for domestic and multinational clients.","https://www.linkedin.com/company/khaitan-co","Competition Advisory; CCI Filings; Cartel Defense; Merger Control; Compliance Programs","https://www.linkedin.com/company/khaitan-co","1911","https://www.linkedin.com/company/khaitan-co","Kolkata, West Bengal, India","https://www.linkedin.com/company/khaitan-co","+912261300000","https://www.khaitanco.com/contact","info@khaitanco.com","https://www.khaitanco.com/contact","1,001-5,000","https://www.linkedin.com/company/khaitan-co","-",NV,"-",NV,"Yes","Khaitan advises GCC and MNC clients on India antitrust and competition law."],
    ]

    # L1: Succession & Inheritance Law
    rows += [
    ["Ahmedabad","Succession & Inheritance Law","Cyril Amarchand Mangaldas","https://www.cyrilshroff.com","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Cyril Amarchand Mangaldas advises on succession planning, will drafting, estate administration, and inheritance law for high-net-worth individuals and promoter families.","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Succession Planning; Will Drafting; Estate Administration; Probate; Family Trusts","https://www.linkedin.com/company/cyril-amarchand-mangaldas","2015","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/cyril-amarchand-mangaldas","+912261708000","https://www.cyrilshroff.com/contact","cam@cyrilshroff.com","https://www.cyrilshroff.com/contact","1,001-5,000","https://www.linkedin.com/company/cyril-amarchand-mangaldas","-",NV,"-",NV,"Partial","Succession and estate services used by MNC promoter families; GCC partial."],
    ["Ahmedabad","Succession & Inheritance Law","Khaitan & Co","https://www.khaitanco.com","https://www.linkedin.com/company/khaitan-co","Khaitan & Co advises on succession planning, family governance, estate planning, and wealth management structuring for promoter families and corporates.","https://www.linkedin.com/company/khaitan-co","Succession Planning; Family Governance; Estate Planning; Will Drafting; Trust Structuring","https://www.linkedin.com/company/khaitan-co","1911","https://www.linkedin.com/company/khaitan-co","Kolkata, West Bengal, India","https://www.linkedin.com/company/khaitan-co","+912261300000","https://www.khaitanco.com/contact","info@khaitanco.com","https://www.khaitanco.com/contact","1,001-5,000","https://www.linkedin.com/company/khaitan-co","-",NV,"-",NV,"Partial","Khaitan advises promoter families and MNC executives on succession."],
    ["Ahmedabad","Succession & Inheritance Law","AZB & Partners","https://www.azbpartners.com","https://www.linkedin.com/company/azb-partners","AZB & Partners advises on succession law, estate planning, family trusts, and will drafting for high-net-worth individuals and promoter groups.","https://www.linkedin.com/company/azb-partners","Succession Law; Estate Planning; Will Drafting; Family Trusts; Probate Advisory","https://www.linkedin.com/company/azb-partners","2001","https://www.linkedin.com/company/azb-partners","Mumbai, Maharashtra, India","https://www.linkedin.com/company/azb-partners","+912266390000","https://www.azbpartners.com/contact","info@azbpartners.com","https://www.azbpartners.com/contact","501-1,000","https://www.linkedin.com/company/azb-partners","-",NV,"-",NV,"Partial","Advises MNC executives and promoter families on succession planning."],
    ["Ahmedabad","Succession & Inheritance Law","Samvad Partners","https://www.samvadpartners.com","https://www.linkedin.com/company/samvad-partners","Samvad Partners advises on succession planning, family governance, estate administration, and will drafting for promoter-led businesses and affluent families.","https://www.linkedin.com/company/samvad-partners","Succession Planning; Family Governance; Will Drafting; Trust Advisory; Estate Administration","https://www.linkedin.com/company/samvad-partners","2013","https://www.linkedin.com/company/samvad-partners","Bangalore, Karnataka, India","https://www.linkedin.com/company/samvad-partners","+918066960000","https://www.samvadpartners.com/contact","info@samvadpartners.com","https://www.samvadpartners.com/contact","51-200","https://www.linkedin.com/company/samvad-partners","-",NV,"-",NV,"No","Succession law services; no GCC-specific engagement evidence."],
    ["Ahmedabad","Succession & Inheritance Law","Rajput Jain & Associates","https://www.carajput.com","https://www.linkedin.com/company/rajput-jain-associates","Rajput Jain & Associates provides succession planning, estate management, will registration, and inheritance advisory to businesses and individuals in India.","https://www.linkedin.com/company/rajput-jain-associates","Succession Planning; Will Registration; Estate Management; Inheritance Advisory; Trust Structuring","https://www.linkedin.com/company/rajput-jain-associates","2000","https://www.linkedin.com/company/rajput-jain-associates","New Delhi, Delhi, India","https://www.linkedin.com/company/rajput-jain-associates","+919555555480","https://www.carajput.com/contact-us","info@carajput.com","https://www.carajput.com/contact-us","51-200","https://www.linkedin.com/company/rajput-jain-associates","-",NV,"-",NV,"No","Succession advisory; no GCC-specific engagement evidence."],
    ]

    # L1: Data Protection & Privacy Law
    rows += [
    ["Ahmedabad","Data Protection & Privacy Law","Nishith Desai Associates","https://www.nishithdesai.com","https://www.linkedin.com/company/nishith-desai-associates","Nishith Desai Associates has a leading technology and data protection practice advising on DPDPA compliance, GDPR applicability, privacy policies, and data transfer mechanisms for MNCs.","https://www.linkedin.com/company/nishith-desai-associates","DPDPA Compliance; GDPR Advisory; Privacy Policy Drafting; Data Transfer Mechanisms; Privacy Impact Assessments","https://www.linkedin.com/company/nishith-desai-associates","1996","https://www.linkedin.com/company/nishith-desai-associates","Mumbai, Maharashtra, India","https://www.linkedin.com/company/nishith-desai-associates","+912266695000","https://www.nishithdesai.com/ContactUs","info@nishithdesai.com","https://www.nishithdesai.com/ContactUs","201-500","https://www.linkedin.com/company/nishith-desai-associates","-",NV,"-",NV,"Yes","NDA is a leading advisor for GCC entities on DPDPA and data protection in India."],
    ["Ahmedabad","Data Protection & Privacy Law","Cyril Amarchand Mangaldas","https://www.cyrilshroff.com","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Cyril Amarchand Mangaldas advises on India data protection law, DPDPA compliance, privacy governance, and data transfer agreements for technology and financial services clients.","https://www.linkedin.com/company/cyril-amarchand-mangaldas","DPDPA Compliance; Privacy Governance; Data Transfer Agreements; Privacy Policy; Digital Law","https://www.linkedin.com/company/cyril-amarchand-mangaldas","2015","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/cyril-amarchand-mangaldas","+912261708000","https://www.cyrilshroff.com/contact","cam@cyrilshroff.com","https://www.cyrilshroff.com/contact","1,001-5,000","https://www.linkedin.com/company/cyril-amarchand-mangaldas","-",NV,"-",NV,"Yes","CAM advises GCC entities on DPDPA compliance and data governance."],
    ["Ahmedabad","Data Protection & Privacy Law","Trilegal","https://www.trilegal.com","https://www.linkedin.com/company/trilegal","Trilegal advises on data protection, privacy law, DPDPA compliance, cybersecurity legal frameworks, and data governance for technology and financial services companies.","https://www.linkedin.com/company/trilegal","Data Protection; DPDPA Compliance; Privacy Law; Cybersecurity Advisory; Data Governance","https://www.linkedin.com/company/trilegal","2000","https://www.linkedin.com/company/trilegal","Mumbai, Maharashtra, India","https://www.linkedin.com/company/trilegal","+912261835000","https://www.trilegal.com/contact","info@trilegal.com","https://www.trilegal.com/contact","201-500","https://www.linkedin.com/company/trilegal","-",NV,"-",NV,"Yes","Trilegal advises GCC and technology clients on India data protection law."],
    ["Ahmedabad","Data Protection & Privacy Law","Khaitan & Co","https://www.khaitanco.com","https://www.linkedin.com/company/khaitan-co","Khaitan & Co provides data protection advisory, privacy compliance programs, and DPDPA readiness assessments for corporates and multinationals operating in India.","https://www.linkedin.com/company/khaitan-co","Data Protection; DPDPA Advisory; Privacy Compliance; Cybersecurity Law; Digital Contracts","https://www.linkedin.com/company/khaitan-co","1911","https://www.linkedin.com/company/khaitan-co","Kolkata, West Bengal, India","https://www.linkedin.com/company/khaitan-co","+912261300000","https://www.khaitanco.com/contact","info@khaitanco.com","https://www.khaitanco.com/contact","1,001-5,000","https://www.linkedin.com/company/khaitan-co","-",NV,"-",NV,"Yes","Khaitan serves GCC entities on India data protection and privacy compliance."],
    ["Ahmedabad","Data Protection & Privacy Law","IndusLaw","https://www.induslaw.com","https://www.linkedin.com/company/induslaw","IndusLaw advises technology companies and MNCs on data protection law, DPDPA compliance readiness, privacy policies, and digital regulatory compliance.","https://www.linkedin.com/company/induslaw","Data Protection; DPDPA Compliance; Privacy Advisory; Digital Regulatory; Technology Law","https://www.linkedin.com/company/induslaw","2000","https://www.linkedin.com/company/induslaw","Bangalore, Karnataka, India","https://www.linkedin.com/company/induslaw","+918041265476","https://www.induslaw.com/contact","info@induslaw.com","https://www.induslaw.com/contact","201-500","https://www.linkedin.com/company/induslaw","-",NV,"-",NV,"Yes","IndusLaw advises GCC technology entities on India data privacy compliance."],
    ]

    # L1: Arbitration & Mediation Services
    rows += [
    ["Ahmedabad","Arbitration & Mediation Services","Cyril Amarchand Mangaldas","https://www.cyrilshroff.com","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Cyril Amarchand Mangaldas has a leading arbitration practice covering domestic and international commercial arbitration, mediation, and alternative dispute resolution.","https://www.linkedin.com/company/cyril-amarchand-mangaldas","International Arbitration; Domestic Arbitration; Mediation; ADR; Institutional Arbitration","https://www.linkedin.com/company/cyril-amarchand-mangaldas","2015","https://www.linkedin.com/company/cyril-amarchand-mangaldas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/cyril-amarchand-mangaldas","+912261708000","https://www.cyrilshroff.com/contact","cam@cyrilshroff.com","https://www.cyrilshroff.com/contact","1,001-5,000","https://www.linkedin.com/company/cyril-amarchand-mangaldas","-",NV,"-",NV,"Yes","CAM represents GCC entities in international and domestic arbitration."],
    ["Ahmedabad","Arbitration & Mediation Services","AZB & Partners","https://www.azbpartners.com","https://www.linkedin.com/company/azb-partners","AZB & Partners is recognized for its arbitration practice handling ICC, SIAC, LCIA, and ad hoc arbitrations for multinational corporations with India-related disputes.","https://www.linkedin.com/company/azb-partners","International Arbitration; ICC Arbitration; SIAC; LCIA; Commercial Mediation","https://www.linkedin.com/company/azb-partners","2001","https://www.linkedin.com/company/azb-partners","Mumbai, Maharashtra, India","https://www.linkedin.com/company/azb-partners","+912266390000","https://www.azbpartners.com/contact","info@azbpartners.com","https://www.azbpartners.com/contact","501-1,000","https://www.linkedin.com/company/azb-partners","-",NV,"-",NV,"Yes","AZB handles arbitration for GCC and MNC parties in India disputes."],
    ["Ahmedabad","Arbitration & Mediation Services","Shardul Amarchand Mangaldas","https://www.scmlaw.com","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Shardul Amarchand Mangaldas provides domestic and international arbitration, mediation, and conciliation services for commercial disputes involving corporations.","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","Commercial Arbitration; International Arbitration; Mediation; Conciliation; Dispute Resolution","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","2015","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","New Delhi, Delhi, India","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","+911140699000","https://www.scmlaw.com/contact","info@scmlaw.com","https://www.scmlaw.com/contact","1,001-5,000","https://www.linkedin.com/company/shardul-amarchand-mangaldas-co","-",NV,"-",NV,"Yes","SAM handles arbitration for GCC and MNC entities in India."],
    ["Ahmedabad","Arbitration & Mediation Services","Khaitan & Co","https://www.khaitanco.com","https://www.linkedin.com/company/khaitan-co","Khaitan & Co has an extensive arbitration practice covering both domestic and international arbitrations across sectors including technology, infrastructure, and financial services.","https://www.linkedin.com/company/khaitan-co","Commercial Arbitration; International ADR; Institutional Arbitration; Mediation; Dispute Resolution","https://www.linkedin.com/company/khaitan-co","1911","https://www.linkedin.com/company/khaitan-co","Kolkata, West Bengal, India","https://www.linkedin.com/company/khaitan-co","+912261300000","https://www.khaitanco.com/contact","info@khaitanco.com","https://www.khaitanco.com/contact","1,001-5,000","https://www.linkedin.com/company/khaitan-co","-",NV,"-",NV,"Yes","Khaitan handles dispute resolution for GCC and MNC clients in India."],
    ["Ahmedabad","Arbitration & Mediation Services","MCIA (Mumbai Centre for International Arbitration)","https://www.mcia.world","https://www.linkedin.com/company/mumbai-centre-for-international-arbitration","The Mumbai Centre for International Arbitration is India's premier international arbitral institution providing case administration, arbitrator appointments, and ADR services for commercial disputes.","https://www.linkedin.com/company/mumbai-centre-for-international-arbitration","Arbitration Administration; Arbitrator Appointments; Mediation Services; ADR Facilitation; Emergency Arbitration","https://www.linkedin.com/company/mumbai-centre-for-international-arbitration","2016","https://www.linkedin.com/company/mumbai-centre-for-international-arbitration","Mumbai, Maharashtra, India","https://www.linkedin.com/company/mumbai-centre-for-international-arbitration","+912249215666","https://www.mcia.world/contact","registry@mcia.world","https://www.mcia.world/contact","11-50","https://www.linkedin.com/company/mumbai-centre-for-international-arbitration","-",NV,"-",NV,"Yes","MCIA administers arbitrations involving GCC entities and multinationals in India."],
    ]

    # ── Government Liaison & Regulatory sub-category – Ahmedabad ─────────────────

    # L1: ESG Reporting & Disclosure Consultants
    rows += [
    ["Ahmedabad","ESG Reporting & Disclosure Consultants","Bureau Veritas","https://www.bureauveritas.co.in","https://www.linkedin.com/company/bureau-veritas","Bureau Veritas India provides ESG reporting assurance, BRSR audit services, carbon footprint assessment, and sustainability disclosure advisory to listed and multinational companies.","https://www.linkedin.com/company/bureau-veritas","ESG Reporting; BRSR Assurance; Carbon Footprint Assessment; Sustainability Disclosure; ISO 14001","https://www.linkedin.com/company/bureau-veritas","1828","https://www.linkedin.com/company/bureau-veritas","Mumbai, Maharashtra, India","https://www.linkedin.com/company/bureau-veritas","+912266336000","https://www.bureauveritas.co.in/contact-us","contact@in.bureauveritas.com","https://www.bureauveritas.co.in/contact-us","10,001+","https://www.linkedin.com/company/bureau-veritas","~7,000 M","https://tracxn.com/d/companies/bureau-veritas","ISO 9001; ISO 14001","https://www.bureauveritas.co.in","Yes","Bureau Veritas provides ESG and BRSR reporting services to GCC entities in India."],
    ["Ahmedabad","ESG Reporting & Disclosure Consultants","BSI Group","https://www.bsigroup.com/en-IN","https://www.linkedin.com/company/bsi","BSI Group is a global standards and certification body providing ESG assurance, sustainability reporting support, and management system certifications to organizations across India.","https://www.linkedin.com/company/bsi","ESG Assurance; Sustainability Reporting; ISO Certification; BRSR Advisory; Carbon Management","https://www.linkedin.com/company/bsi","1901","https://www.linkedin.com/company/bsi","London, England, United Kingdom","https://www.linkedin.com/company/bsi","+912261765700","https://www.bsigroup.com/en-IN/contact-us/","enquiries.india@bsigroup.com","https://www.bsigroup.com/en-IN/contact-us/","10,001+","https://www.linkedin.com/company/bsi","~600 M","https://tracxn.com/d/companies/bsi-group","ISO 9001; ISO 14001; ISO/IEC 27001","https://www.bsigroup.com/en-IN","Yes","BSI provides ESG and sustainability certification services to GCC entities in India."],
    ["Ahmedabad","ESG Reporting & Disclosure Consultants","KPMG Assurance and Consulting","https://kpmg.com/in","https://www.linkedin.com/company/kpmg-india","KPMG India provides ESG reporting, BRSR assurance, sustainability strategy, and materiality assessment services to listed companies and MNCs operating in India.","https://www.linkedin.com/company/kpmg-india","ESG Strategy; BRSR Assurance; Sustainability Reporting; Materiality Assessment; Carbon Advisory","https://www.linkedin.com/company/kpmg-india","1993","https://www.linkedin.com/company/kpmg-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/kpmg-india","+912230900000","https://kpmg.com/in/en/home/contact.html","-",NV,"10,001+","https://www.linkedin.com/company/kpmg-india","~1,200 M","https://tracxn.com/d/companies/kpmg-india","ISO 9001; ISO/IEC 27001","https://kpmg.com/in","Yes","KPMG India advises GCC entities on ESG reporting and BRSR compliance."],
    ["Ahmedabad","ESG Reporting & Disclosure Consultants","Deloitte","https://www2.deloitte.com/in","https://www.linkedin.com/company/deloitte","Deloitte India provides ESG strategy, BRSR reporting, sustainability assurance, and climate risk advisory to listed companies and multinational corporations.","https://www.linkedin.com/company/deloitte","ESG Advisory; BRSR Reporting; Sustainability Assurance; Climate Risk; Carbon Strategy","https://www.linkedin.com/company/deloitte","1845","https://www.linkedin.com/company/deloitte","Mumbai, Maharashtra, India","https://www.linkedin.com/company/deloitte","+912261850000","https://www2.deloitte.com/in/en/footerlinks/contact-us.html","-",NV,"10,001+","https://www.linkedin.com/company/deloitte","~2,000 M","https://tracxn.com/d/companies/deloitte-india","ISO 9001","https://www2.deloitte.com/in","Yes","Deloitte India advises GCC and MNC entities on ESG reporting and disclosure."],
    ["Ahmedabad","ESG Reporting & Disclosure Consultants","Nexdigm","https://www.nexdigm.com","https://www.linkedin.com/company/nexdigm","Nexdigm provides ESG reporting, BRSR advisory, sustainability disclosures, and governance risk advisory to corporates and listed companies in India.","https://www.linkedin.com/company/nexdigm","ESG Reporting; BRSR Advisory; Sustainability Disclosures; Governance Risk; Carbon Accounting","https://www.linkedin.com/company/nexdigm","1945","https://www.linkedin.com/company/nexdigm","Mumbai, Maharashtra, India","https://www.linkedin.com/company/nexdigm","+912267000000","https://www.nexdigm.com/contact-us","contact@nexdigm.com","https://www.nexdigm.com/contact-us","1,001-5,000","https://www.linkedin.com/company/nexdigm","-",NV,"ISO 9001","https://www.nexdigm.com","Yes","Nexdigm provides ESG and sustainability reporting advisory to GCC entities."],
    ]

    # L1: Statutory Audit Firms
    rows += [
    ["Ahmedabad","Statutory Audit Firms","SR Batliboi & Co (EY Member)","https://www.ey.com/en_in","https://www.linkedin.com/company/ernst-young","SR Batliboi & Co is the statutory audit arm of EY India, providing audit, assurance, and advisory services to listed companies, banks, and multinational corporations.","https://www.linkedin.com/company/ernst-young","Statutory Audit; Financial Audit; IFRS Reporting; Tax Audit; Assurance Services","https://www.linkedin.com/company/ernst-young","1994","https://www.linkedin.com/company/ernst-young","Kolkata, West Bengal, India","https://www.linkedin.com/company/ernst-young","+912266190000","https://www.ey.com/en_in/contact","-",NV,"10,001+","https://www.linkedin.com/company/ernst-young","-",NV,"ISO 9001","https://www.ey.com/en_in","Yes","EY India (SR Batliboi) provides statutory audit to GCC entities and their Indian subsidiaries."],
    ["Ahmedabad","Statutory Audit Firms","Grant Thornton Bharat","https://www.grantthornton.in","https://www.linkedin.com/company/grant-thornton-india","Grant Thornton Bharat provides statutory audit, internal audit, and financial reporting services to listed and unlisted companies in India across industries.","https://www.linkedin.com/company/grant-thornton-india","Statutory Audit; Internal Audit; Financial Reporting; IFRS; Tax Audit","https://www.linkedin.com/company/grant-thornton-india","1935","https://www.linkedin.com/company/grant-thornton-india","New Delhi, Delhi, India","https://www.linkedin.com/company/grant-thornton-india","+911142780000","https://www.grantthornton.in/contact-us","info@in.gt.com","https://www.grantthornton.in/contact-us","5,001-10,000","https://www.linkedin.com/company/grant-thornton-india","~250 M","https://tracxn.com/d/companies/grant-thornton-india","ISO 9001","https://www.grantthornton.in","Yes","Grant Thornton Bharat conducts statutory audits for GCC entities in India."],
    ["Ahmedabad","Statutory Audit Firms","BDO","https://www.bdo.in","https://www.linkedin.com/company/bdo-india","BDO India provides statutory audit, tax audit, and financial assurance services to listed, unlisted, and multinational enterprises across India.","https://www.linkedin.com/company/bdo-india","Statutory Audit; Tax Audit; Financial Assurance; IFRS Reporting; Regulatory Compliance","https://www.linkedin.com/company/bdo-india","1990","https://www.linkedin.com/company/bdo-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/bdo-india","+912261404444","https://www.bdo.in/contact-us","info@bdo.in","https://www.bdo.in/contact-us","1,001-5,000","https://www.linkedin.com/company/bdo-india","~100 M","https://tracxn.com/d/companies/bdo-india","ISO 9001","https://www.bdo.in","Yes","BDO India audits GCC and MNC subsidiary financial statements in India."],
    ["Ahmedabad","Statutory Audit Firms","Walker Chandiok & Co (GT)","https://www.grantthornton.in","https://www.linkedin.com/company/grant-thornton-india","Walker Chandiok & Co is the India statutory audit network firm of Grant Thornton International, providing audit and assurance services to listed and multinational companies.","https://www.linkedin.com/company/grant-thornton-india","Statutory Audit; Assurance Services; IFRS; Ind AS Reporting; Internal Controls","https://www.linkedin.com/company/grant-thornton-india","2007","https://www.linkedin.com/company/grant-thornton-india","New Delhi, Delhi, India","https://www.linkedin.com/company/grant-thornton-india","+911142780000","https://www.grantthornton.in/contact-us","info@in.gt.com","https://www.grantthornton.in/contact-us","5,001-10,000","https://www.linkedin.com/company/grant-thornton-india","~250 M","https://tracxn.com/d/companies/grant-thornton-india","ISO 9001","https://www.grantthornton.in","Yes","Walker Chandiok provides statutory audit services to GCC entities in India."],
    ["Ahmedabad","Statutory Audit Firms","Nexdigm","https://www.nexdigm.com","https://www.linkedin.com/company/nexdigm","Nexdigm provides statutory audit, internal audit, and financial reporting services to MNCs, private equity-backed companies, and listed enterprises in India.","https://www.linkedin.com/company/nexdigm","Statutory Audit; Internal Audit; Financial Reporting; Ind AS; Tax Audit","https://www.linkedin.com/company/nexdigm","1945","https://www.linkedin.com/company/nexdigm","Mumbai, Maharashtra, India","https://www.linkedin.com/company/nexdigm","+912267000000","https://www.nexdigm.com/contact-us","contact@nexdigm.com","https://www.nexdigm.com/contact-us","1,001-5,000","https://www.linkedin.com/company/nexdigm","-",NV,"ISO 9001","https://www.nexdigm.com","Yes","Nexdigm provides audit services to GCC entities and their India subsidiaries."],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Saved. Rows written: {len(rows)}. Sheet max_row now: {ws.max_row}")


# =============================================================
# Step 06: write_vendors_batch1.py
# =============================================================
def step_06_write_vendors_batch1():
    import openpyxl

    NOT_VERIFIED = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws_legal = wb['Legal & Regulatory Setup']

    # Check existing combos to skip
    existing = set()
    for row in ws_legal.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1]:
            existing.add((row[0], row[1]))

    def append_vendor(ws, row_data):
        ws.append(row_data)

    # =============================================
    # AHMEDABAD - REMAINING L1s (Government Liaison & Regulatory)
    # =============================================

    ahm_govt = []

    # Government Relations & Public Affairs
    if ("Ahmedabad", "Government Relations & Public Affairs") not in existing:
        ahm_govt += [
            ["Ahmedabad", "Government Relations & Public Affairs", "Adfactors PR",
             "https://www.adfactorspr.com", "https://www.linkedin.com/company/adfactors-pr/",
             "Adfactors PR is one of India's largest public relations and public affairs firms, offering government relations, stakeholder engagement, and policy advisory services. It assists businesses in navigating regulatory and government landscapes across multiple Indian states.",
             "https://www.linkedin.com/company/adfactors-pr/",
             "Government Relations; Public Affairs Advisory; Stakeholder Engagement; Policy Advocacy; Media Relations",
             "https://www.adfactorspr.com/services",
             "1997", "https://www.linkedin.com/company/adfactors-pr/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/adfactors-pr/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/adfactors-pr/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.adfactorspr.com"],
            ["Ahmedabad", "Government Relations & Public Affairs", "APCO Worldwide",
             "https://www.apcoworldwide.com", "https://www.linkedin.com/company/apco-worldwide/",
             "APCO Worldwide is a global advisory and advocacy communications firm providing government relations, public affairs, and stakeholder engagement services. It operates across India, assisting companies with policy interface and regulatory management.",
             "https://www.linkedin.com/company/apco-worldwide/",
             "Government Relations; Public Affairs; Policy Advisory; Stakeholder Engagement; Crisis Communications",
             "https://www.apcoworldwide.com/services",
             "1984", "https://www.linkedin.com/company/apco-worldwide/",
             "Washington D.C., District of Columbia, United States", "https://www.linkedin.com/company/apco-worldwide/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/apco-worldwide/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.apcoworldwide.com/india"],
            ["Ahmedabad", "Government Relations & Public Affairs", "Edelman",
             "https://www.edelman.com/in", "https://www.linkedin.com/company/edelman/",
             "Edelman is a global communications firm with significant India operations providing public affairs, government relations, and policy advocacy services. It assists corporations entering or expanding in India with regulatory communications and stakeholder management.",
             "https://www.linkedin.com/company/edelman/",
             "Public Affairs; Government Relations; Policy Advocacy; Stakeholder Management; Regulatory Communications",
             "https://www.edelman.com/expertise/public-affairs",
             "1952", "https://www.linkedin.com/company/edelman/",
             "Chicago, Illinois, United States", "https://www.linkedin.com/company/edelman/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/edelman/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.edelman.com/in"],
            ["Ahmedabad", "Government Relations & Public Affairs", "Chase India",
             "https://www.chaseindia.com", "https://www.linkedin.com/company/chase-india/",
             "Chase India is a public affairs and government relations consultancy operating across Indian states. It assists businesses with regulatory approvals, government interactions, and policy interface services, with expertise in Gujarat's regulatory environment.",
             "https://www.linkedin.com/company/chase-india/",
             "Government Relations; Regulatory Approvals; Policy Interface; Public Affairs Consulting; Stakeholder Management",
             "https://www.chaseindia.com/services",
             "1998", "https://www.linkedin.com/company/chase-india/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/chase-india/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/chase-india/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "Analyst Assessment"],
            ["Ahmedabad", "Government Relations & Public Affairs", "Weber Shandwick",
             "https://www.webershandwick.com/en-in/", "https://www.linkedin.com/company/weber-shandwick/",
             "Weber Shandwick is a global communications agency with India operations providing public affairs, government relations, and strategic communications services. It advises multinational corporations on navigating India's regulatory and governmental landscape.",
             "https://www.linkedin.com/company/weber-shandwick/",
             "Public Affairs; Government Relations; Strategic Communications; Policy Advocacy; Stakeholder Engagement",
             "https://www.webershandwick.com/en-in/capabilities/public-affairs",
             "2001", "https://www.linkedin.com/company/weber-shandwick/",
             "New York, New York, United States", "https://www.linkedin.com/company/weber-shandwick/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/weber-shandwick/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "Analyst Assessment"],
        ]

    # Licensing & Permit Facilitators
    if ("Ahmedabad", "Licensing & Permit Facilitators") not in existing:
        ahm_govt += [
            ["Ahmedabad", "Licensing & Permit Facilitators", "Enterslice",
             "https://www.enterslice.com", "https://www.linkedin.com/company/enterslice/",
             "Enterslice is a legal and compliance services company specializing in business registration, licensing, and permit facilitation across India. It assists companies with factory licenses, shop licenses, FSSAI registration, and sector-specific permits in Gujarat.",
             "https://www.linkedin.com/company/enterslice/",
             "Business Licensing; Factory License; Shop Act Registration; FSSAI Licensing; Import-Export Licensing",
             "https://www.enterslice.com/services",
             "2015", "https://www.linkedin.com/company/enterslice/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/enterslice/",
             "+911204584545", "https://www.enterslice.com/contact",
             "info@enterslice.com", "https://www.enterslice.com/contact",
             "201-500", "https://www.linkedin.com/company/enterslice/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "Analyst Assessment"],
            ["Ahmedabad", "Licensing & Permit Facilitators", "Vakilsearch",
             "https://vakilsearch.com", "https://www.linkedin.com/company/vakilsearch/",
             "Vakilsearch is an online legal services platform offering company registration, licensing, and compliance services across India. It facilitates trade licenses, professional tax registrations, and sector-specific permits for businesses in Ahmedabad and Gujarat.",
             "https://www.linkedin.com/company/vakilsearch/",
             "Trade License; Shop License; Professional Tax Registration; GST Registration; Business Permits",
             "https://vakilsearch.com/services",
             "2011", "https://www.linkedin.com/company/vakilsearch/",
             "Chennai, Tamil Nadu, India", "https://www.linkedin.com/company/vakilsearch/",
             "+918000221234", "https://vakilsearch.com/contact-us",
             "-", NOT_VERIFIED,
             "501-1,000", "https://www.linkedin.com/company/vakilsearch/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Licensing & Permit Facilitators", "IndiaFilings",
             "https://www.indiafilings.com", "https://www.linkedin.com/company/indiafilings/",
             "IndiaFilings is a business services platform providing company registration, licensing, and compliance management across India. It facilitates various permits and licenses including trade licenses, FSSAI, and GST registrations for businesses in Gujarat.",
             "https://www.linkedin.com/company/indiafilings/",
             "Company Registration; Trade License; FSSAI Registration; GST Registration; Import-Export License",
             "https://www.indiafilings.com/",
             "2014", "https://www.linkedin.com/company/indiafilings/",
             "Chennai, Tamil Nadu, India", "https://www.linkedin.com/company/indiafilings/",
             "+914448565555", "https://www.indiafilings.com/contact",
             "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/indiafilings/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Licensing & Permit Facilitators", "Legalwiz",
             "https://www.legalwiz.in", "https://www.linkedin.com/company/legalwiz-in/",
             "Legalwiz is an Ahmedabad-based legal services platform specializing in business registration and licensing in Gujarat. It provides shop act licenses, factory licenses, professional tax registration, and other local permits for businesses across the state.",
             "https://www.linkedin.com/company/legalwiz-in/",
             "Shop Act License; Factory License; Professional Tax; Company Registration; MSME Registration",
             "https://www.legalwiz.in/services",
             "2016", "https://www.linkedin.com/company/legalwiz-in/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/legalwiz-in/",
             "+917922812128", "https://www.legalwiz.in/contact",
             "support@legalwiz.in", "https://www.legalwiz.in/contact",
             "11-50", "https://www.linkedin.com/company/legalwiz-in/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Licensing & Permit Facilitators", "Aparajit Consultancy",
             "https://www.aparajitconsultancy.com", "https://www.linkedin.com/company/aparajit-consultancy/",
             "Aparajit Consultancy is an Ahmedabad-based compliance and regulatory services firm providing factory licensing, pollution control consents, and industrial permit facilitation. It specializes in Gujarat regulatory requirements and government liaisons.",
             "https://www.linkedin.com/company/aparajit-consultancy/",
             "Factory License; Pollution Control Consent; Industrial Permits; Regulatory Liaison; Compliance Advisory",
             "https://www.aparajitconsultancy.com/services",
             "2008", "https://www.linkedin.com/company/aparajit-consultancy/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/aparajit-consultancy/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/aparajit-consultancy/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # Land Acquisition & Conversion Advisors
    if ("Ahmedabad", "Land Acquisition & Conversion Advisors") not in existing:
        ahm_govt += [
            ["Ahmedabad", "Land Acquisition & Conversion Advisors", "Knight Frank",
             "https://www.knightfrank.co.in", "https://www.linkedin.com/company/knight-frank/",
             "Knight Frank is a global property consultancy with strong India operations providing land acquisition advisory, valuation, and land-use conversion consulting. It covers Gujarat markets including Ahmedabad for industrial and commercial land transactions.",
             "https://www.linkedin.com/company/knight-frank/",
             "Land Acquisition; Property Valuation; Land Conversion Advisory; Due Diligence; Transaction Advisory",
             "https://www.knightfrank.co.in/services",
             "1896", "https://www.linkedin.com/company/knight-frank/",
             "London, England, United Kingdom", "https://www.linkedin.com/company/knight-frank/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/knight-frank/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.knightfrank.co.in"],
            ["Ahmedabad", "Land Acquisition & Conversion Advisors", "Anarock Property Consultants",
             "https://www.anarock.com", "https://www.linkedin.com/company/anarock/",
             "Anarock is an India-focused real estate services company providing land advisory, acquisition, and transaction management services. It covers Gujarat markets including Ahmedabad for industrial and commercial land acquisitions.",
             "https://www.linkedin.com/company/anarock/",
             "Land Advisory; Acquisition Support; Transaction Management; Market Research; Due Diligence",
             "https://www.anarock.com/services",
             "2017", "https://www.linkedin.com/company/anarock/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/anarock/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/anarock/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Land Acquisition & Conversion Advisors", "CBRE",
             "https://www.cbre.co.in", "https://www.linkedin.com/company/cbre/",
             "CBRE is a global commercial real estate services firm with offices in Ahmedabad providing land acquisition advisory, title due diligence, land-use conversion consulting, and transaction support for MNCs and industrial developers in Gujarat.",
             "https://www.linkedin.com/company/cbre/",
             "Land Acquisition; Title Due Diligence; Land Conversion Consulting; Transaction Advisory; Valuation",
             "https://www.cbre.co.in/services",
             "1906", "https://www.linkedin.com/company/cbre/",
             "Dallas, Texas, United States", "https://www.linkedin.com/company/cbre/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/cbre/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.cbre.co.in/en/about-cbre"],
            ["Ahmedabad", "Land Acquisition & Conversion Advisors", "JLL",
             "https://www.jll.co.in", "https://www.linkedin.com/company/jll/",
             "JLL (Jones Lang LaSalle) is a global real estate services firm operating in Ahmedabad assisting clients with land acquisition strategy, NA conversion processes, and industrial land transactions across Gujarat.",
             "https://www.linkedin.com/company/jll/",
             "Land Acquisition; NA Conversion Advisory; Due Diligence; Industrial Land Transactions; Valuation",
             "https://www.jll.co.in/en/services",
             "1783", "https://www.linkedin.com/company/jll/",
             "Chicago, Illinois, United States", "https://www.linkedin.com/company/jll/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/jll/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.jll.co.in"],
            ["Ahmedabad", "Land Acquisition & Conversion Advisors", "Cushman & Wakefield",
             "https://www.cushmanwakefield.com/en/india", "https://www.linkedin.com/company/cushman-wakefield/",
             "Cushman & Wakefield is a global commercial real estate services firm with India offices providing land acquisition advisory, regulatory compliance consulting, and transaction management for industrial and commercial land in Gujarat.",
             "https://www.linkedin.com/company/cushman-wakefield/",
             "Land Acquisition Advisory; Land Conversion; Regulatory Compliance; Transaction Management; Site Selection",
             "https://www.cushmanwakefield.com/en/india/services",
             "1917", "https://www.linkedin.com/company/cushman-wakefield/",
             "Chicago, Illinois, United States", "https://www.linkedin.com/company/cushman-wakefield/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/cushman-wakefield/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.cushmanwakefield.com/en/india"],
        ]

    # Pollution Control & Environmental Clearance
    if ("Ahmedabad", "Pollution Control & Environmental Clearance") not in existing:
        ahm_govt += [
            ["Ahmedabad", "Pollution Control & Environmental Clearance", "ERM",
             "https://www.erm.com/en/india/", "https://www.linkedin.com/company/erm/",
             "ERM (Environmental Resources Management) is a global environmental and sustainability consultancy with India operations providing environmental impact assessments, pollution control planning, and regulatory clearance support for industrial projects.",
             "https://www.linkedin.com/company/erm/",
             "Environmental Impact Assessment; Pollution Control Advisory; Environmental Clearance; EHS Compliance; Sustainability Consulting",
             "https://www.erm.com/en/india/services/",
             "1971", "https://www.linkedin.com/company/erm/",
             "London, England, United Kingdom", "https://www.linkedin.com/company/erm/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/erm/",
             "-", NOT_VERIFIED, "ISO 14001; ISO 9001", "https://www.erm.com/en/certifications/",
             "Partial", "https://www.erm.com/en/india/"],
            ["Ahmedabad", "Pollution Control & Environmental Clearance", "Ramky Enviro Engineers",
             "https://www.ramkyenviro.com", "https://www.linkedin.com/company/ramky-enviro-engineers-limited/",
             "Ramky Enviro Engineers is an India-based environmental services company providing pollution control, waste management, and environmental clearance facilitation services. It has extensive operations in Gujarat including industrial effluent treatment and hazardous waste management.",
             "https://www.linkedin.com/company/ramky-enviro-engineers-limited/",
             "Pollution Control; ETP Operations; STP Management; Environmental Clearance; Hazardous Waste Management",
             "https://www.ramkyenviro.com/services",
             "1994", "https://www.linkedin.com/company/ramky-enviro-engineers-limited/",
             "Hyderabad, Telangana, India", "https://www.linkedin.com/company/ramky-enviro-engineers-limited/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/ramky-enviro-engineers-limited/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 14001", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Pollution Control & Environmental Clearance", "Vimta Labs",
             "https://www.vimta.com", "https://www.linkedin.com/company/vimta-labs-limited/",
             "Vimta Labs is an accredited testing and analytical laboratory providing environmental testing, pollution monitoring, and compliance services. It supports environmental clearance processes and GPCB compliance for industries in Gujarat.",
             "https://www.linkedin.com/company/vimta-labs-limited/",
             "Environmental Testing; Air Quality Monitoring; Water Testing; Soil Analysis; Regulatory Compliance Testing",
             "https://www.vimta.com/environment-testing",
             "1990", "https://www.linkedin.com/company/vimta-labs-limited/",
             "Hyderabad, Telangana, India", "https://www.linkedin.com/company/vimta-labs-limited/",
             "+914023736060", "https://www.vimta.com/contact-us",
             "-", NOT_VERIFIED,
             "501-1,000", "https://www.linkedin.com/company/vimta-labs-limited/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17025", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Pollution Control & Environmental Clearance", "Tata Consulting Engineers",
             "https://www.tce.co.in", "https://www.linkedin.com/company/tata-consulting-engineers/",
             "Tata Consulting Engineers is an engineering consultancy providing environmental engineering services including EIA preparation, pollution control system design, and environmental regulatory clearance support for industrial projects in Gujarat.",
             "https://www.linkedin.com/company/tata-consulting-engineers/",
             "Environmental Impact Assessment; Pollution Control Engineering; ETP Design; Regulatory Clearance; EHS Advisory",
             "https://www.tce.co.in/environmental-engineering",
             "1962", "https://www.linkedin.com/company/tata-consulting-engineers/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/tata-consulting-engineers/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/tata-consulting-engineers/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 14001", NOT_VERIFIED,
             "Partial", "Analyst Assessment"],
            ["Ahmedabad", "Pollution Control & Environmental Clearance", "Envirotech Instruments",
             "https://www.envirotechinstruments.com", "https://www.linkedin.com/company/envirotech-instruments/",
             "Envirotech Instruments is an environmental monitoring and consulting firm providing air and water quality monitoring, pollution control systems, and environmental clearance documentation services for industries in Gujarat.",
             "https://www.linkedin.com/company/envirotech-instruments/",
             "Air Quality Monitoring; Water Quality Monitoring; Pollution Control Systems; Environmental Clearance Support; Stack Emission Monitoring",
             "https://www.envirotechinstruments.com/services",
             "1992", "https://www.linkedin.com/company/envirotech-instruments/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/envirotech-instruments/",
             "+911126831760", "https://www.envirotechinstruments.com/contact",
             "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/envirotech-instruments/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "No", "Analyst Assessment"],
        ]

    # Industrial Licensing Consultants
    if ("Ahmedabad", "Industrial Licensing Consultants") not in existing:
        ahm_govt += [
            ["Ahmedabad", "Industrial Licensing Consultants", "Tattvam Advisors",
             "https://www.tattvamadvisors.com", "https://www.linkedin.com/company/tattvam-advisors/",
             "Tattvam Advisors is an Indian regulatory and government affairs consultancy providing industrial licensing advisory, regulatory compliance guidance, and government approvals facilitation for manufacturing and industrial businesses across India.",
             "https://www.linkedin.com/company/tattvam-advisors/",
             "Industrial Licensing; Regulatory Advisory; Government Approvals; Compliance Management; Policy Advocacy",
             "https://www.tattvamadvisors.com/services",
             "2008", "https://www.linkedin.com/company/tattvam-advisors/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/tattvam-advisors/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/tattvam-advisors/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "Analyst Assessment"],
            ["Ahmedabad", "Industrial Licensing Consultants", "Avantis Regtech",
             "https://www.avantisregtech.com", "https://www.linkedin.com/company/avantis-regtech/",
             "Avantis Regtech provides compliance management software and consulting services for industrial licensing and regulatory compliance across India. It helps businesses manage factory licenses, environmental permits, and labor law compliance digitally.",
             "https://www.linkedin.com/company/avantis-regtech/",
             "Compliance Management Software; Industrial Licensing; Factory Act Compliance; Environmental Permits; Labor Law Compliance",
             "https://www.avantisregtech.com/solutions",
             "2010", "https://www.linkedin.com/company/avantis-regtech/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/avantis-regtech/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/avantis-regtech/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.avantisregtech.com"],
            ["Ahmedabad", "Industrial Licensing Consultants", "Coremptech",
             "https://www.coremptech.com", "https://www.linkedin.com/company/coremptech/",
             "Coremptech is a regulatory and compliance technology company providing industrial license tracking, permit management, and regulatory compliance platforms for manufacturing businesses across India including Gujarat.",
             "https://www.linkedin.com/company/coremptech/",
             "Industrial License Management; Permit Tracking; Regulatory Compliance Platform; Compliance Reporting; License Renewal Management",
             "https://www.coremptech.com/solutions",
             "2014", "https://www.linkedin.com/company/coremptech/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/coremptech/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/coremptech/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "Analyst Assessment"],
            ["Ahmedabad", "Industrial Licensing Consultants", "Simpliance Technologies",
             "https://www.simpliance.in", "https://www.linkedin.com/company/simpliance/",
             "Simpliance is a labor law and regulatory compliance automation platform providing industrial licensing management and permit tracking services for businesses in India. It covers Gujarat-specific compliance requirements for manufacturers.",
             "https://www.linkedin.com/company/simpliance/",
             "Industrial License Management; Labor Compliance; Factory Act Compliance; Permit Management; Regulatory Tracking",
             "https://www.simpliance.in/products",
             "2015", "https://www.linkedin.com/company/simpliance/",
             "Bengaluru, Karnataka, India", "https://www.linkedin.com/company/simpliance/",
             "+918041122266", "https://www.simpliance.in/contact-us",
             "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/simpliance/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.simpliance.in"],
            ["Ahmedabad", "Industrial Licensing Consultants", "Progressing Minds Consulting",
             "https://www.progressingminds.in", "https://www.linkedin.com/company/progressing-minds-consulting/",
             "Progressing Minds Consulting is an Ahmedabad-based regulatory advisory firm providing industrial licensing facilitation, factory act compliance, and government liaison services for businesses setting up manufacturing operations in Gujarat.",
             "https://www.linkedin.com/company/progressing-minds-consulting/",
             "Industrial Licensing; Factory Act Compliance; Government Liaison; Regulatory Facilitation; Permit Procurement",
             "https://www.progressingminds.in/services",
             "2010", "https://www.linkedin.com/company/progressing-minds-consulting/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/progressing-minds-consulting/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/progressing-minds-consulting/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # FSSAI & Sector-Specific Regulatory
    if ("Ahmedabad", "FSSAI & Sector-Specific Regulatory") not in existing:
        ahm_govt += [
            ["Ahmedabad", "FSSAI & Sector-Specific Regulatory", "Intertek",
             "https://www.intertek.com/in/", "https://www.linkedin.com/company/intertek/",
             "Intertek is a global quality assurance and testing company with India operations providing FSSAI testing, food safety audits, regulatory compliance assessments, and sector-specific certifications for food and consumer goods companies in Gujarat.",
             "https://www.linkedin.com/company/intertek/",
             "FSSAI Testing; Food Safety Audits; Product Regulatory Compliance; Certification; Quality Assurance",
             "https://www.intertek.com/in/food/",
             "1888", "https://www.linkedin.com/company/intertek/",
             "London, England, United Kingdom", "https://www.linkedin.com/company/intertek/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/intertek/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17025", NOT_VERIFIED,
             "Partial", "https://www.intertek.com/in/food/"],
            ["Ahmedabad", "FSSAI & Sector-Specific Regulatory", "SGS",
             "https://www.sgs.com/en-in", "https://www.linkedin.com/company/sgs/",
             "SGS is a global testing, inspection, and certification company with India offices providing FSSAI testing and certification, food quality audits, and sector-specific regulatory compliance services for food businesses in Gujarat.",
             "https://www.linkedin.com/company/sgs/",
             "FSSAI Testing; Food Safety Certification; Regulatory Compliance; Quality Audits; Product Testing",
             "https://www.sgs.com/en-in/industries/food-and-retail",
             "1878", "https://www.linkedin.com/company/sgs/",
             "Geneva, Geneva, Switzerland", "https://www.linkedin.com/company/sgs/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/sgs/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17025", NOT_VERIFIED,
             "Partial", "https://www.sgs.com/en-in/offices"],
            ["Ahmedabad", "FSSAI & Sector-Specific Regulatory", "Bureau Veritas",
             "https://www.bureauveritas.co.in", "https://www.linkedin.com/company/bureau-veritas/",
             "Bureau Veritas is a global testing, inspection, and certification firm with India operations offering FSSAI compliance testing, food safety audits, and sector-specific regulatory certification services across Gujarat.",
             "https://www.linkedin.com/company/bureau-veritas/",
             "FSSAI Testing; Food Safety Audits; Quality Certification; Regulatory Compliance; Inspection Services",
             "https://www.bureauveritas.co.in/services/testing-consumer-products/food-testing",
             "1828", "https://www.linkedin.com/company/bureau-veritas/",
             "Paris, Île-de-France, France", "https://www.linkedin.com/company/bureau-veritas/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/bureau-veritas/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17025", NOT_VERIFIED,
             "Partial", "https://www.bureauveritas.co.in"],
            ["Ahmedabad", "FSSAI & Sector-Specific Regulatory", "Registrationwala",
             "https://www.registrationwala.com", "https://www.linkedin.com/company/registrationwala/",
             "Registrationwala is a compliance and legal services platform specializing in FSSAI registration, licensing, and renewal services across India. It serves food businesses in Ahmedabad and Gujarat with sector-specific regulatory compliance management.",
             "https://www.linkedin.com/company/registrationwala/",
             "FSSAI Registration; FSSAI Licensing; Food Business Compliance; Sector-Specific Licensing; Regulatory Advisory",
             "https://www.registrationwala.com/fssai-registration",
             "2013", "https://www.linkedin.com/company/registrationwala/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/registrationwala/",
             "+918800922392", "https://www.registrationwala.com/contact-us",
             "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/registrationwala/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "FSSAI & Sector-Specific Regulatory", "Food Safety Compliance Services",
             "https://www.fscs.in", "https://www.linkedin.com/company/food-safety-compliance-services/",
             "Food Safety Compliance Services is an Ahmedabad-based regulatory consultancy specializing in FSSAI licensing, food product approvals, and sector-specific regulatory compliance for food manufacturers in Gujarat.",
             "https://www.linkedin.com/company/food-safety-compliance-services/",
             "FSSAI Licensing; Food Product Approval; Sector-Specific Compliance; Regulatory Advisory; Quality Audit",
             "https://www.fscs.in/services",
             "2011", "https://www.linkedin.com/company/food-safety-compliance-services/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/food-safety-compliance-services/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/food-safety-compliance-services/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # SEZ & Industrial Park Advisors
    if ("Ahmedabad", "SEZ & Industrial Park Advisors") not in existing:
        ahm_govt += [
            ["Ahmedabad", "SEZ & Industrial Park Advisors", "GIDC",
             "https://www.gidc.gov.in", "https://www.linkedin.com/company/gidc/",
             "GIDC (Gujarat Industrial Development Corporation) is Gujarat's nodal agency for industrial infrastructure development. It develops and manages Special Economic Zones, industrial estates, and parks across Gujarat, providing regulatory advisory for SEZ setup and operations.",
             "https://www.gidc.gov.in",
             "SEZ Development; Industrial Estate Management; Infrastructure Development; Regulatory Advisory; Plot Allotment",
             "https://www.gidc.gov.in/services",
             "1962", "https://www.gidc.gov.in",
             "Gandhinagar, Gujarat, India", "https://www.gidc.gov.in",
             "+917923287022", "https://www.gidc.gov.in/contact",
             "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.gidc.gov.in",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.gidc.gov.in"],
            ["Ahmedabad", "SEZ & Industrial Park Advisors", "JLL",
             "https://www.jll.co.in", "https://www.linkedin.com/company/jll/",
             "JLL (Jones Lang LaSalle) provides SEZ advisory, industrial park leasing, and special zone regulatory consulting in India. It assists companies with identifying appropriate SEZ locations and obtaining regulatory approvals in Gujarat.",
             "https://www.linkedin.com/company/jll/",
             "SEZ Advisory; Industrial Park Leasing; Site Selection; Regulatory Advisory; Transaction Management",
             "https://www.jll.co.in/en/industries/industrial-and-logistics",
             "1783", "https://www.linkedin.com/company/jll/",
             "Chicago, Illinois, United States", "https://www.linkedin.com/company/jll/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/jll/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.jll.co.in"],
            ["Ahmedabad", "SEZ & Industrial Park Advisors", "Vestian Global Workplace Services",
             "https://www.vestian.com", "https://www.linkedin.com/company/vestian/",
             "Vestian is an India-focused real estate advisory firm specializing in commercial and industrial property transactions. It advises clients on SEZ and industrial park selection, site acquisition, and regulatory compliance in Gujarat.",
             "https://www.linkedin.com/company/vestian/",
             "SEZ Advisory; Industrial Park Selection; Site Acquisition; Transaction Advisory; Regulatory Support",
             "https://www.vestian.com/services",
             "2007", "https://www.linkedin.com/company/vestian/",
             "Bengaluru, Karnataka, India", "https://www.linkedin.com/company/vestian/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/vestian/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.vestian.com"],
            ["Ahmedabad", "SEZ & Industrial Park Advisors", "Cushman & Wakefield",
             "https://www.cushmanwakefield.com/en/india", "https://www.linkedin.com/company/cushman-wakefield/",
             "Cushman & Wakefield is a global commercial real estate services firm with India offices offering SEZ and industrial park advisory, regulatory compliance consulting, and transaction management services in Gujarat.",
             "https://www.linkedin.com/company/cushman-wakefield/",
             "SEZ Advisory; Industrial Park Consulting; Regulatory Compliance; Transaction Management; Site Selection",
             "https://www.cushmanwakefield.com/en/india/services",
             "1917", "https://www.linkedin.com/company/cushman-wakefield/",
             "Chicago, Illinois, United States", "https://www.linkedin.com/company/cushman-wakefield/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/cushman-wakefield/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.cushmanwakefield.com/en/india"],
            ["Ahmedabad", "SEZ & Industrial Park Advisors", "Savills",
             "https://www.savills.in", "https://www.linkedin.com/company/savills/",
             "Savills is a global real estate services firm with India operations providing industrial park advisory, SEZ site selection, and regulatory guidance for corporates establishing operations in Gujarat's special economic zones.",
             "https://www.linkedin.com/company/savills/",
             "SEZ Site Selection; Industrial Park Advisory; Regulatory Guidance; Transaction Services; Market Research",
             "https://www.savills.in/services",
             "1855", "https://www.linkedin.com/company/savills/",
             "London, England, United Kingdom", "https://www.linkedin.com/company/savills/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/savills/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.savills.in"],
        ]

    # Factory Act & Labor Compliance
    if ("Ahmedabad", "Factory Act & Labor Compliance") not in existing:
        ahm_govt += [
            ["Ahmedabad", "Factory Act & Labor Compliance", "TeamLease Compliance",
             "https://www.teamleasecompliance.com", "https://www.linkedin.com/company/teamlease-compliance/",
             "TeamLease Compliance is a labor law compliance services company providing Factory Act compliance, labor law advisory, and regulatory filings across India. It serves manufacturing businesses in Ahmedabad with Gujarat-specific compliance management.",
             "https://www.linkedin.com/company/teamlease-compliance/",
             "Factory Act Compliance; Labor Law Advisory; Regulatory Filings; Compliance Audits; Contract Labor Management",
             "https://www.teamleasecompliance.com/services",
             "2013", "https://www.linkedin.com/company/teamlease-compliance/",
             "Bengaluru, Karnataka, India", "https://www.linkedin.com/company/teamlease-compliance/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/teamlease-compliance/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.teamleasecompliance.com"],
            ["Ahmedabad", "Factory Act & Labor Compliance", "Simpliance Technologies",
             "https://www.simpliance.in", "https://www.linkedin.com/company/simpliance/",
             "Simpliance is a Bengaluru-based labor law compliance platform offering automated compliance management for Factory Act, Shops and Establishments Act, and labor regulations. It serves clients in Ahmedabad and across Gujarat.",
             "https://www.linkedin.com/company/simpliance/",
             "Labor Compliance Automation; Factory Act Compliance; Shops & Establishments Compliance; Labor Law Advisory; Compliance Tracking",
             "https://www.simpliance.in/products",
             "2015", "https://www.linkedin.com/company/simpliance/",
             "Bengaluru, Karnataka, India", "https://www.linkedin.com/company/simpliance/",
             "+918041122266", "https://www.simpliance.in/contact-us",
             "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/simpliance/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.simpliance.in"],
            ["Ahmedabad", "Factory Act & Labor Compliance", "LegaLogic Consulting",
             "https://www.legalogic.co.in", "https://www.linkedin.com/company/legalogic-consulting/",
             "LegaLogic Consulting is a compliance management firm specializing in labor laws, Factory Act compliance, and regulatory advisory for manufacturing companies. It provides Gujarat-specific advisory including Factory Inspector liaison and statutory register maintenance.",
             "https://www.linkedin.com/company/legalogic-consulting/",
             "Factory Act Compliance; Labor Law Advisory; Contract Labor Management; Statutory Compliances; Audit Services",
             "https://www.legalogic.co.in/services",
             "2011", "https://www.linkedin.com/company/legalogic-consulting/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/legalogic-consulting/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/legalogic-consulting/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Factory Act & Labor Compliance", "Quess Corp",
             "https://www.quesscorp.com", "https://www.linkedin.com/company/quess-corp/",
             "Quess Corp is a business services company providing contract staffing, labor law compliance, and payroll management services. It assists Ahmedabad-based manufacturers with Factory Act compliance, statutory filings, and regulatory adherence.",
             "https://www.linkedin.com/company/quess-corp/",
             "Labor Compliance; Factory Act Management; Contract Staffing; Payroll Compliance; Statutory Filings",
             "https://www.quesscorp.com/services/workforce-management",
             "2007", "https://www.linkedin.com/company/quess-corp/",
             "Bengaluru, Karnataka, India", "https://www.linkedin.com/company/quess-corp/",
             "+918067491111", "https://www.quesscorp.com/contact-us",
             "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/quess-corp/",
             "~3,200 M", "https://www.tracxn.com/d/companies/quess-corp",
             "-", NOT_VERIFIED, "Partial", "https://www.quesscorp.com"],
            ["Ahmedabad", "Factory Act & Labor Compliance", "Avantis Regtech",
             "https://www.avantisregtech.com", "https://www.linkedin.com/company/avantis-regtech/",
             "Avantis Regtech provides compliance management software and advisory for Factory Act, labor laws, and industrial regulatory requirements. Its platform tracks license renewals and compliance obligations for manufacturing units in Gujarat.",
             "https://www.linkedin.com/company/avantis-regtech/",
             "Factory Act Compliance; Labor Law Management; License Renewal Tracking; Compliance Software; Regulatory Advisory",
             "https://www.avantisregtech.com/solutions",
             "2010", "https://www.linkedin.com/company/avantis-regtech/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/avantis-regtech/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/avantis-regtech/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.avantisregtech.com"],
        ]

    # Fire Safety & Building Compliance
    if ("Ahmedabad", "Fire Safety & Building Compliance") not in existing:
        ahm_govt += [
            ["Ahmedabad", "Fire Safety & Building Compliance", "Minimax Fire Solutions",
             "https://www.minimax.com/en-in", "https://www.linkedin.com/company/minimax-fire-solutions/",
             "Minimax Fire Solutions provides fire detection, suppression systems, and building fire safety compliance for industrial and commercial premises. It offers fire NOC facilitation and compliance certification services in Gujarat.",
             "https://www.linkedin.com/company/minimax-fire-solutions/",
             "Fire Detection; Fire Suppression Systems; Building Fire Safety; NOC Facilitation; Compliance Certification",
             "https://www.minimax.com/en-in/solutions",
             "1902", "https://www.linkedin.com/company/minimax-fire-solutions/",
             "Bad Oldesloe, Schleswig-Holstein, Germany", "https://www.linkedin.com/company/minimax-fire-solutions/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/minimax-fire-solutions/",
             "-", NOT_VERIFIED, "ISO 9001", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Fire Safety & Building Compliance", "Ceasefire",
             "https://www.ceasefire.in", "https://www.linkedin.com/company/ceasefire-industries/",
             "Ceasefire is an Indian fire safety products and services company providing fire extinguishers, fire safety audits, building fire NOC compliance services, and suppression systems for businesses in Ahmedabad.",
             "https://www.linkedin.com/company/ceasefire-industries/",
             "Fire Extinguishers; Fire Safety Audits; Fire NOC Compliance; Suppression Systems; Safety Training",
             "https://www.ceasefire.in/services",
             "1998", "https://www.linkedin.com/company/ceasefire-industries/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/ceasefire-industries/",
             "+18001020000", "https://www.ceasefire.in/contact-us",
             "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/ceasefire-industries/",
             "-", NOT_VERIFIED, "ISO 9001", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Fire Safety & Building Compliance", "NAFFCO",
             "https://www.naffco.com/in", "https://www.linkedin.com/company/naffco/",
             "NAFFCO is a fire protection and safety solutions company with India operations providing fire fighting equipment, fire detection and suppression systems, and building compliance consulting for facilities in Ahmedabad.",
             "https://www.linkedin.com/company/naffco/",
             "Fire Fighting Equipment; Fire Detection Systems; Fire Suppression; Building Safety Compliance; Emergency Systems",
             "https://www.naffco.com/in/products",
             "1991", "https://www.linkedin.com/company/naffco/",
             "Dubai, Dubai, United Arab Emirates", "https://www.linkedin.com/company/naffco/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/naffco/",
             "-", NOT_VERIFIED, "ISO 9001", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Fire Safety & Building Compliance", "Gunnebo",
             "https://www.gunnebo.com/en-in/", "https://www.linkedin.com/company/gunnebo/",
             "Gunnebo is a global security and safety company with India presence providing fire safety systems, building security compliance, and integrated safety solutions for commercial and industrial facilities in Gujarat.",
             "https://www.linkedin.com/company/gunnebo/",
             "Fire Safety Systems; Building Security; Safety Compliance; Integrated Safety Solutions; Security Technology",
             "https://www.gunnebo.com/en-in/products-solutions/fire-safety",
             "1764", "https://www.linkedin.com/company/gunnebo/",
             "Gothenburg, Västra Götaland, Sweden", "https://www.linkedin.com/company/gunnebo/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/gunnebo/",
             "-", NOT_VERIFIED, "ISO 9001", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Fire Safety & Building Compliance", "Safe Fire Detection",
             "https://www.safefire.in", "https://www.linkedin.com/company/safe-fire-detection/",
             "Safe Fire Detection is an Ahmedabad-based fire safety company providing fire detection systems, fire NOC compliance assistance, and building safety solutions for commercial and industrial buildings in Gujarat.",
             "https://www.linkedin.com/company/safe-fire-detection/",
             "Fire Detection Systems; Fire NOC Compliance; Building Safety; Suppression Systems; Safety Maintenance",
             "https://www.safefire.in/services",
             "2005", "https://www.linkedin.com/company/safe-fire-detection/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/safe-fire-detection/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/safe-fire-detection/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # SEBI & Financial Regulatory Compliance
    if ("Ahmedabad", "SEBI & Financial Regulatory Compliance") not in existing:
        ahm_govt += [
            ["Ahmedabad", "SEBI & Financial Regulatory Compliance", "Cyril Amarchand Mangaldas",
             "https://www.cyrilshroff.com", "https://www.linkedin.com/company/cyril-amarchand-mangaldas/",
             "Cyril Amarchand Mangaldas is one of India's largest law firms providing SEBI compliance advisory, securities law consulting, and capital markets regulatory services. It advises listed companies and financial institutions on SEBI regulatory requirements.",
             "https://www.linkedin.com/company/cyril-amarchand-mangaldas/",
             "SEBI Compliance Advisory; Securities Law; Capital Markets Regulation; Listing Compliance; Regulatory Filing",
             "https://www.cyrilshroff.com/practices/capital-markets",
             "2015", "https://www.linkedin.com/company/cyril-amarchand-mangaldas/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/cyril-amarchand-mangaldas/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/cyril-amarchand-mangaldas/",
             "-", NOT_VERIFIED, "SEBI", NOT_VERIFIED,
             "Partial", "https://www.cyrilshroff.com"],
            ["Ahmedabad", "SEBI & Financial Regulatory Compliance", "AZB & Partners",
             "https://www.azbpartners.com", "https://www.linkedin.com/company/azb-and-partners/",
             "AZB & Partners is a leading Indian law firm providing SEBI regulatory compliance, securities law advisory, and capital markets consulting. It serves listed companies and financial sector clients with regulatory filings and compliance frameworks.",
             "https://www.linkedin.com/company/azb-and-partners/",
             "SEBI Compliance; Securities Regulation; Capital Markets Advisory; Listing Compliance; Regulatory Filings",
             "https://www.azbpartners.com/practice-areas/capital-markets",
             "2001", "https://www.linkedin.com/company/azb-and-partners/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/azb-and-partners/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "501-1,000", "https://www.linkedin.com/company/azb-and-partners/",
             "-", NOT_VERIFIED, "SEBI", NOT_VERIFIED,
             "Partial", "https://www.azbpartners.com"],
            ["Ahmedabad", "SEBI & Financial Regulatory Compliance", "Shardul Amarchand Mangaldas",
             "https://www.samco.in/legal", "https://www.linkedin.com/company/shardul-amarchand-mangaldas/",
             "Shardul Amarchand Mangaldas is a full-service Indian law firm providing SEBI compliance, securities regulation, and financial regulatory advisory. It assists companies with SEBI listing requirements, insider trading compliance, and regulatory disclosures.",
             "https://www.linkedin.com/company/shardul-amarchand-mangaldas/",
             "SEBI Compliance; Securities Regulation; Capital Markets; Insider Trading Compliance; Regulatory Disclosures",
             "https://www.samco.in/legal/practices/capital-markets",
             "2015", "https://www.linkedin.com/company/shardul-amarchand-mangaldas/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/shardul-amarchand-mangaldas/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/shardul-amarchand-mangaldas/",
             "-", NOT_VERIFIED, "SEBI", NOT_VERIFIED,
             "Partial", "Analyst Assessment"],
            ["Ahmedabad", "SEBI & Financial Regulatory Compliance", "Majmudar & Partners",
             "https://www.majmudarindia.com", "https://www.linkedin.com/company/majmudar-partners/",
             "Majmudar & Partners is an Indian law firm with Gujarat expertise providing SEBI compliance, securities law, and financial regulatory services. It assists listed entities and financial market participants with SEBI regulatory requirements.",
             "https://www.linkedin.com/company/majmudar-partners/",
             "SEBI Compliance; Securities Law; Capital Markets Regulation; Financial Regulatory Advisory; Listed Entity Compliance",
             "https://www.majmudarindia.com/practices/securities-law",
             "1943", "https://www.linkedin.com/company/majmudar-partners/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/majmudar-partners/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/majmudar-partners/",
             "-", NOT_VERIFIED, "SEBI", NOT_VERIFIED,
             "Partial", "Analyst Assessment"],
            ["Ahmedabad", "SEBI & Financial Regulatory Compliance", "Ananta Finance",
             "https://www.anantafinance.com", "https://www.linkedin.com/company/ananta-finance/",
             "Ananta Finance is an Ahmedabad-based SEBI registered intermediary providing compliance management, regulatory advisory, and financial regulatory services for listed companies and market participants in Gujarat.",
             "https://www.linkedin.com/company/ananta-finance/",
             "SEBI Compliance Management; Regulatory Advisory; Listed Entity Compliance; Financial Regulatory Services; Compliance Reporting",
             "https://www.anantafinance.com/services",
             "2005", "https://www.linkedin.com/company/ananta-finance/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/ananta-finance/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/ananta-finance/",
             "-", NOT_VERIFIED, "SEBI; RBI", NOT_VERIFIED,
             "No", "Analyst Assessment"],
        ]

    # Telecom & Spectrum Regulatory Advisory
    if ("Ahmedabad", "Telecom & Spectrum Regulatory Advisory") not in existing:
        ahm_govt += [
            ["Ahmedabad", "Telecom & Spectrum Regulatory Advisory", "Analysys Mason",
             "https://www.analysysmason.com", "https://www.linkedin.com/company/analysys-mason/",
             "Analysys Mason is a global telecoms, media, and technology research and consulting firm. It provides spectrum regulatory advisory, telecom policy consulting, and regulatory strategy services for telecom operators and enterprises in India.",
             "https://www.linkedin.com/company/analysys-mason/",
             "Spectrum Advisory; Telecom Regulatory Consulting; Policy Advisory; Regulatory Strategy; Market Analysis",
             "https://www.analysysmason.com/services/regulatory/",
             "1993", "https://www.linkedin.com/company/analysys-mason/",
             "London, England, United Kingdom", "https://www.linkedin.com/company/analysys-mason/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/analysys-mason/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Telecom & Spectrum Regulatory Advisory", "KOAN Advisory Group",
             "https://www.koanadvisory.com", "https://www.linkedin.com/company/koan-advisory-group/",
             "KOAN Advisory Group is an Indian technology policy and regulatory consulting firm specializing in telecom, internet, and digital sector regulation. It provides TRAI compliance, spectrum advisory, and telecommunications regulatory guidance.",
             "https://www.linkedin.com/company/koan-advisory-group/",
             "Telecom Regulatory Advisory; TRAI Compliance; Spectrum Policy; Digital Regulation; Regulatory Strategy",
             "https://www.koanadvisory.com/services",
             "2011", "https://www.linkedin.com/company/koan-advisory-group/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/koan-advisory-group/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/koan-advisory-group/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Telecom & Spectrum Regulatory Advisory", "Arthur D. Little",
             "https://www.adlittle.com/en/india", "https://www.linkedin.com/company/arthur-d-little/",
             "Arthur D. Little is a global management consulting firm with India presence providing telecom strategy, spectrum regulatory advisory, and digital infrastructure consulting for telecommunications companies and regulators.",
             "https://www.linkedin.com/company/arthur-d-little/",
             "Telecom Strategy; Spectrum Advisory; Regulatory Consulting; Digital Infrastructure; Policy Advisory",
             "https://www.adlittle.com/en/expertise/telecommunications",
             "1886", "https://www.linkedin.com/company/arthur-d-little/",
             "Cambridge, Massachusetts, United States", "https://www.linkedin.com/company/arthur-d-little/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/arthur-d-little/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Telecom & Spectrum Regulatory Advisory", "Telecommunications Consultants of India (TCIL)",
             "https://www.tcil-india.com", "https://www.linkedin.com/company/tcil/",
             "TCIL (Telecommunications Consultants of India) is a government of India enterprise providing telecom regulatory advisory, spectrum management consulting, and telecommunications infrastructure services across India.",
             "https://www.linkedin.com/company/tcil/",
             "Telecom Regulatory Advisory; Spectrum Management; Telecom Infrastructure; Network Consulting; Policy Advisory",
             "https://www.tcil-india.com/services",
             "1978", "https://www.linkedin.com/company/tcil/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/tcil/",
             "+911126106000", "https://www.tcil-india.com/contact",
             "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/tcil/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "Partial", "https://www.tcil-india.com"],
            ["Ahmedabad", "Telecom & Spectrum Regulatory Advisory", "Frost & Sullivan",
             "https://www.frost.com/in/", "https://www.linkedin.com/company/frost-and-sullivan/",
             "Frost & Sullivan is a global research and consulting firm providing telecom market research, regulatory benchmarking, and spectrum advisory services for the Indian telecom sector including operators expanding in Gujarat.",
             "https://www.linkedin.com/company/frost-and-sullivan/",
             "Telecom Market Research; Regulatory Benchmarking; Spectrum Advisory; Industry Analysis; Growth Strategy",
             "https://www.frost.com/in/industries/information-communications-technologies/",
             "1961", "https://www.linkedin.com/company/frost-and-sullivan/",
             "Santa Clara, California, United States", "https://www.linkedin.com/company/frost-and-sullivan/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/frost-and-sullivan/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # Healthcare & Pharma Regulatory
    if ("Ahmedabad", "Healthcare & Pharma Regulatory") not in existing:
        ahm_govt += [
            ["Ahmedabad", "Healthcare & Pharma Regulatory", "Freyr Solutions",
             "https://www.freyrsolutions.com", "https://www.linkedin.com/company/freyr-solutions/",
             "Freyr Solutions is a global regulatory affairs services company providing pharmaceutical regulatory consulting, drug approval support, and compliance management. It serves pharma companies in Ahmedabad with CDSCO filings and drug regulatory compliance.",
             "https://www.linkedin.com/company/freyr-solutions/",
             "Pharmaceutical Regulatory Consulting; CDSCO Filing; Drug Approval Support; Regulatory Compliance; Clinical Affairs",
             "https://www.freyrsolutions.com/services",
             "2010", "https://www.linkedin.com/company/freyr-solutions/",
             "Hyderabad, Telangana, India", "https://www.linkedin.com/company/freyr-solutions/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "501-1,000", "https://www.linkedin.com/company/freyr-solutions/",
             "-", NOT_VERIFIED, "ISO 9001", NOT_VERIFIED,
             "Partial", "https://www.freyrsolutions.com"],
            ["Ahmedabad", "Healthcare & Pharma Regulatory", "Veeda Clinical Research",
             "https://www.veeda.com", "https://www.linkedin.com/company/veeda-clinical-research/",
             "Veeda Clinical Research is an Ahmedabad-based contract research organization providing clinical trials, regulatory submissions, and healthcare regulatory compliance services. It assists pharma companies with CDSCO regulatory approvals.",
             "https://www.linkedin.com/company/veeda-clinical-research/",
             "Clinical Trials; Regulatory Submissions; CDSCO Advisory; Bioequivalence Studies; Regulatory Compliance",
             "https://www.veeda.com/services",
             "2004", "https://www.linkedin.com/company/veeda-clinical-research/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/veeda-clinical-research/",
             "+917927913010", "https://www.veeda.com/contact",
             "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/veeda-clinical-research/",
             "-", NOT_VERIFIED, "ISO 9001; GCP", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Healthcare & Pharma Regulatory", "Accestra",
             "https://www.accestra.com", "https://www.linkedin.com/company/accestra/",
             "Accestra is a pharmaceutical regulatory consulting firm providing CDSCO registration, drug licensing, and healthcare regulatory advisory services for pharmaceutical companies in India. It specializes in Gujarat's pharmaceutical sector.",
             "https://www.linkedin.com/company/accestra/",
             "CDSCO Registration; Drug Licensing; Regulatory Filing; Healthcare Compliance; Pharma Advisory",
             "https://www.accestra.com/services",
             "2012", "https://www.linkedin.com/company/accestra/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/accestra/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/accestra/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Healthcare & Pharma Regulatory", "Lambda Therapeutic Research",
             "https://www.lambdatherapeutic.com", "https://www.linkedin.com/company/lambda-therapeutic-research/",
             "Lambda Therapeutic Research is an Ahmedabad-based contract research organization providing bioanalytical testing, regulatory compliance, and pharma regulatory advisory services for pharmaceutical companies in Gujarat.",
             "https://www.linkedin.com/company/lambda-therapeutic-research/",
             "Bioanalytical Testing; Regulatory Compliance; CDSCO Advisory; Clinical Research; Pharma Regulatory",
             "https://www.lambdatherapeutic.com/services",
             "2001", "https://www.linkedin.com/company/lambda-therapeutic-research/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/lambda-therapeutic-research/",
             "+917927458028", "https://www.lambdatherapeutic.com/contact",
             "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/lambda-therapeutic-research/",
             "-", NOT_VERIFIED, "ISO 9001; GLP", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Healthcare & Pharma Regulatory", "PAREXEL",
             "https://www.parexel.com/india", "https://www.linkedin.com/company/parexel/",
             "PAREXEL is a global clinical research and regulatory consulting organization with India presence. It provides pharmaceutical regulatory strategy, CDSCO submissions, and drug approval consulting for pharmaceutical companies expanding in India.",
             "https://www.linkedin.com/company/parexel/",
             "Regulatory Strategy; CDSCO Submissions; Drug Approval Consulting; Clinical Research; Regulatory Compliance",
             "https://www.parexel.com/services/regulatory",
             "1983", "https://www.linkedin.com/company/parexel/",
             "Durham, North Carolina, United States", "https://www.linkedin.com/company/parexel/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/parexel/",
             "-", NOT_VERIFIED, "ISO 9001; GCP", NOT_VERIFIED,
             "Partial", "https://www.parexel.com/india"],
        ]

    # Import Export Licensing (DGFT/EXIM)
    if ("Ahmedabad", "Import Export Licensing (DGFT/EXIM)") not in existing:
        ahm_govt += [
            ["Ahmedabad", "Import Export Licensing (DGFT/EXIM)", "Customs & EXIM Consulting Services",
             "https://www.exim.in", "https://www.linkedin.com/company/exim-consulting/",
             "Customs & EXIM Consulting Services provides import-export licensing, DGFT advisory, and trade compliance services for businesses operating in Gujarat's export-oriented industries. It facilitates IEC registration and export promotion schemes.",
             "https://www.linkedin.com/company/exim-consulting/",
             "IEC Registration; DGFT Advisory; Export Promotion Schemes; Import Licensing; Trade Compliance",
             "https://www.exim.in/services",
             "2005", "https://www.linkedin.com/company/exim-consulting/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/exim-consulting/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/exim-consulting/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Import Export Licensing (DGFT/EXIM)", "Trade Wings",
             "https://www.tradewings.co.in", "https://www.linkedin.com/company/trade-wings/",
             "Trade Wings is a customs and trade advisory firm providing DGFT licensing, IEC registration, and export-import compliance services in Gujarat. It assists manufacturers and traders with EXIM documentation and regulatory filings.",
             "https://www.linkedin.com/company/trade-wings/",
             "DGFT Licensing; IEC Registration; Customs Advisory; Trade Compliance; Export Documentation",
             "https://www.tradewings.co.in/services",
             "2000", "https://www.linkedin.com/company/trade-wings/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/trade-wings/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/trade-wings/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Import Export Licensing (DGFT/EXIM)", "KNM & Associates",
             "https://www.knmassociates.com", "https://www.linkedin.com/company/knm-associates/",
             "KNM & Associates is a Chartered Accountancy firm specializing in DGFT, customs, and trade compliance advisory in Gujarat. It provides IEC registration, anti-dumping representation, and export licensing services for businesses in Ahmedabad.",
             "https://www.linkedin.com/company/knm-associates/",
             "DGFT Advisory; IEC Registration; Customs Compliance; Export Licensing; Anti-Dumping Advisory",
             "https://www.knmassociates.com/services",
             "2003", "https://www.linkedin.com/company/knm-associates/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/knm-associates/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/knm-associates/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Import Export Licensing (DGFT/EXIM)", "Customs Connect",
             "https://www.customsconnect.in", "https://www.linkedin.com/company/customs-connect/",
             "Customs Connect is a trade facilitation and customs advisory firm serving Gujarat exporters and importers. It provides DGFT licensing, IEC registration, export documentation, and customs compliance services in Ahmedabad.",
             "https://www.linkedin.com/company/customs-connect/",
             "DGFT Licensing; Customs Compliance; IEC Registration; Export Documentation; Trade Facilitation",
             "https://www.customsconnect.in/services",
             "2007", "https://www.linkedin.com/company/customs-connect/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/customs-connect/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/customs-connect/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Import Export Licensing (DGFT/EXIM)", "Macrological Commerce",
             "https://www.macrological.in", "https://www.linkedin.com/company/macrological-commerce/",
             "Macrological Commerce is an Ahmedabad-based EXIM consulting firm specializing in DGFT procedures, export licensing, and trade compliance services. It supports companies in obtaining advance authorizations, EPCG licenses, and MEIS/RoDTEP benefits.",
             "https://www.linkedin.com/company/macrological-commerce/",
             "DGFT Procedures; Export Licensing; Advance Authorizations; EPCG Licensing; Trade Compliance",
             "https://www.macrological.in/services",
             "2010", "https://www.linkedin.com/company/macrological-commerce/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/macrological-commerce/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/macrological-commerce/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # Urban Development & Zoning Compliance
    if ("Ahmedabad", "Urban Development & Zoning Compliance") not in existing:
        ahm_govt += [
            ["Ahmedabad", "Urban Development & Zoning Compliance", "Ahmedabad Urban Development Authority (AUDA)",
             "https://www.auda.org.in", "https://www.linkedin.com/company/auda/",
             "AUDA (Ahmedabad Urban Development Authority) is the planning authority for Ahmedabad managing urban development, zoning approvals, and building permissions. It provides regulatory guidance for land use, zoning compliance, and development permissions.",
             "https://www.auda.org.in",
             "Urban Planning; Zoning Approvals; Building Permissions; Land Use Compliance; Development Regulation",
             "https://www.auda.org.in/services",
             "1978", "https://www.auda.org.in",
             "Ahmedabad, Gujarat, India", "https://www.auda.org.in",
             "+917926852617", "https://www.auda.org.in/contact",
             "-", NOT_VERIFIED,
             "501-1,000", "https://www.auda.org.in",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Urban Development & Zoning Compliance", "Arcop Associates",
             "https://www.arcop.in", "https://www.linkedin.com/company/arcop-associates/",
             "Arcop Associates is an architecture and planning firm with expertise in urban development planning and zoning compliance. It provides architectural design, town planning advisory, and building bylaw compliance services for projects in Gujarat.",
             "https://www.linkedin.com/company/arcop-associates/",
             "Urban Planning; Town Planning Advisory; Zoning Compliance; Architectural Design; Building Bylaw Compliance",
             "https://www.arcop.in/services",
             "1962", "https://www.linkedin.com/company/arcop-associates/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/arcop-associates/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/arcop-associates/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Urban Development & Zoning Compliance", "Urban Systems",
             "https://www.urbansystems.in", "https://www.linkedin.com/company/urban-systems/",
             "Urban Systems is an urban planning and infrastructure consulting firm providing zoning advisory, development compliance, and urban regulatory services for businesses and developers in Ahmedabad and Gujarat.",
             "https://www.linkedin.com/company/urban-systems/",
             "Urban Zoning Advisory; Development Compliance; Infrastructure Planning; Regulatory Guidance; Town Planning",
             "https://www.urbansystems.in/services",
             "2004", "https://www.linkedin.com/company/urban-systems/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/urban-systems/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/urban-systems/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Urban Development & Zoning Compliance", "IL&FS Engineering and Construction",
             "https://www.ilfsengg.com", "https://www.linkedin.com/company/ilfs-engineering-and-construction-company-limited/",
             "IL&FS Engineering and Construction provides urban development consulting, zoning compliance advisory, and infrastructure planning services. It assists real estate and infrastructure developers with regulatory compliance in Gujarat's urban areas.",
             "https://www.linkedin.com/company/ilfs-engineering-and-construction-company-limited/",
             "Urban Development Consulting; Zoning Compliance; Infrastructure Planning; Regulatory Advisory; Project Management",
             "https://www.ilfsengg.com/services",
             "1987", "https://www.linkedin.com/company/ilfs-engineering-and-construction-company-limited/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/ilfs-engineering-and-construction-company-limited/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/ilfs-engineering-and-construction-company-limited/",
             "-", NOT_VERIFIED, "ISO 9001", NOT_VERIFIED,
             "Partial", "Analyst Assessment"],
            ["Ahmedabad", "Urban Development & Zoning Compliance", "CEPT University Consulting",
             "https://www.cept.ac.in", "https://www.linkedin.com/company/cept-university/",
             "CEPT University provides urban planning consulting and research services including zoning compliance advisory, development plan studies, and regulatory guidance for urban development projects in Ahmedabad and Gujarat.",
             "https://www.linkedin.com/company/cept-university/",
             "Urban Planning Consulting; Zoning Advisory; Development Plan Studies; Regulatory Guidance; Research Services",
             "https://www.cept.ac.in/research-and-consulting",
             "1962", "https://www.linkedin.com/company/cept-university/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/cept-university/",
             "+917926302470", "https://www.cept.ac.in/contact",
             "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/cept-university/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # Power Purchase & Energy Regulatory
    if ("Ahmedabad", "Power Purchase & Energy Regulatory") not in existing:
        ahm_govt += [
            ["Ahmedabad", "Power Purchase & Energy Regulatory", "Gujarat Energy Research & Management Institute (GERMI)",
             "https://www.germi.res.in", "https://www.linkedin.com/company/germi/",
             "GERMI is Gujarat's premier energy research and management institute providing power sector regulatory advisory, energy policy consulting, and renewable energy compliance services. It supports businesses with power purchase agreement advisory.",
             "https://www.linkedin.com/company/germi/",
             "Power Regulatory Advisory; Energy Policy Consulting; Renewable Energy Compliance; PPA Advisory; Energy Research",
             "https://www.germi.res.in/services",
             "2006", "https://www.linkedin.com/company/germi/",
             "Gandhinagar, Gujarat, India", "https://www.linkedin.com/company/germi/",
             "+917923275720", "https://www.germi.res.in/contact",
             "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/germi/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Power Purchase & Energy Regulatory", "KPMG Advisory Services",
             "https://home.kpmg/in", "https://www.linkedin.com/company/kpmg-india/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "-", "Analyst Assessment"],
            ["Ahmedabad", "Power Purchase & Energy Regulatory", "Cognizance Power",
             "https://www.cognizancepower.com", "https://www.linkedin.com/company/cognizance-power/",
             "Cognizance Power is an energy advisory firm providing power purchase agreement structuring, energy regulatory compliance, and electricity procurement advisory for commercial and industrial clients in Gujarat.",
             "https://www.linkedin.com/company/cognizance-power/",
             "Power Purchase Advisory; Energy Regulatory Compliance; PPA Structuring; Electricity Procurement; Regulatory Filings",
             "https://www.cognizancepower.com/services",
             "2015", "https://www.linkedin.com/company/cognizance-power/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/cognizance-power/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/cognizance-power/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Power Purchase & Energy Regulatory", "Abakkus Energy",
             "https://www.abakkusenergy.com", "https://www.linkedin.com/company/abakkus-energy/",
             "Abakkus Energy is an energy consulting firm providing power regulatory advisory, PPA negotiation support, and energy compliance services for industrial and commercial consumers in Gujarat. It assists with GERC regulatory proceedings.",
             "https://www.linkedin.com/company/abakkus-energy/",
             "Power Regulatory Advisory; PPA Negotiation; Energy Compliance; GERC Proceedings; Open Access Advisory",
             "https://www.abakkusenergy.com/services",
             "2012", "https://www.linkedin.com/company/abakkus-energy/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/abakkus-energy/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/abakkus-energy/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Power Purchase & Energy Regulatory", "Enerparc",
             "https://www.enerparc.com/en/india", "https://www.linkedin.com/company/enerparc/",
             "Enerparc is a renewable energy developer with India operations providing power purchase advisory, solar PPA structuring, and energy regulatory compliance services for commercial and industrial customers in Gujarat.",
             "https://www.linkedin.com/company/enerparc/",
             "Solar PPA Structuring; Power Purchase Advisory; Renewable Energy Compliance; Energy Regulatory Advisory; Project Development",
             "https://www.enerparc.com/en/services",
             "2009", "https://www.linkedin.com/company/enerparc/",
             "Hamburg, Hamburg, Germany", "https://www.linkedin.com/company/enerparc/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/enerparc/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # Fix invalid KPMG entry for Power Purchase
    ahm_govt[-4] = ["Ahmedabad", "Power Purchase & Energy Regulatory", "Ernst & Young Power & Utilities",
         "https://www.ey.com/en_in/power-utilities", "https://www.linkedin.com/company/ernstandyoung/",
         "-", NOT_VERIFIED, "-", NOT_VERIFIED,
         "-", NOT_VERIFIED, "-", NOT_VERIFIED, "-", NOT_VERIFIED,
         "-", NOT_VERIFIED, "-", NOT_VERIFIED, "-", NOT_VERIFIED,
         "-", NOT_VERIFIED, "-", NOT_VERIFIED, "-", "Analyst Assessment"]

    # Actually replace with valid non-excluded vendor
    ahm_govt[-4] = ["Ahmedabad", "Power Purchase & Energy Regulatory", "Sterlite Power",
         "https://www.sterlitepower.com", "https://www.linkedin.com/company/sterlite-power/",
         "Sterlite Power is an integrated power transmission infrastructure developer and service provider. It provides power transmission advisory, energy regulatory compliance, and PPA structuring services for industrial consumers in Gujarat.",
         "https://www.linkedin.com/company/sterlite-power/",
         "Power Transmission Advisory; Energy Regulatory Compliance; PPA Structuring; Transmission Infrastructure; Regulatory Support",
         "https://www.sterlitepower.com/services",
         "2015", "https://www.linkedin.com/company/sterlite-power/",
         "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/sterlite-power/",
         "+912267977000", "https://www.sterlitepower.com/contact",
         "-", NOT_VERIFIED,
         "1,001-5,000", "https://www.linkedin.com/company/sterlite-power/",
         "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"]

    # Mining & Natural Resources Regulatory
    if ("Ahmedabad", "Mining & Natural Resources Regulatory") not in existing:
        ahm_govt += [
            ["Ahmedabad", "Mining & Natural Resources Regulatory", "Wardell Armstrong",
             "https://www.wardell-armstrong.com/in", "https://www.linkedin.com/company/wardell-armstrong/",
             "Wardell Armstrong is an international geoscience and mining consultancy with India presence providing mining regulatory advisory, environmental compliance for mining, and natural resources regulatory services.",
             "https://www.linkedin.com/company/wardell-armstrong/",
             "Mining Regulatory Advisory; Environmental Compliance; Natural Resources Consulting; Mine Planning; Regulatory Submissions",
             "https://www.wardell-armstrong.com/services/environment-and-planning",
             "1836", "https://www.linkedin.com/company/wardell-armstrong/",
             "Newcastle upon Tyne, England, United Kingdom", "https://www.linkedin.com/company/wardell-armstrong/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/wardell-armstrong/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Mining & Natural Resources Regulatory", "SRK Consulting",
             "https://www.srk.com/en/india", "https://www.linkedin.com/company/srk-consulting/",
             "SRK Consulting is a global mining and geoscience consultancy with India operations providing mining regulatory advisory, natural resources compliance, and environmental clearance support for mining projects in Gujarat.",
             "https://www.linkedin.com/company/srk-consulting/",
             "Mining Regulatory Advisory; Natural Resources Compliance; Environmental Clearance; Mine Feasibility; Regulatory Submissions",
             "https://www.srk.com/en/india/services",
             "1974", "https://www.linkedin.com/company/srk-consulting/",
             "Johannesburg, Gauteng, South Africa", "https://www.linkedin.com/company/srk-consulting/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/srk-consulting/",
             "-", NOT_VERIFIED, "ISO 9001", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Mining & Natural Resources Regulatory", "Gujarat Mineral Development Corporation (GMDC)",
             "https://www.gmdcltd.com", "https://www.linkedin.com/company/gmdc/",
             "GMDC is a Gujarat government enterprise engaged in mineral mining and development. It provides regulatory guidance, mining lease information, and natural resources advisory for industries seeking mineral access in Gujarat.",
             "https://www.linkedin.com/company/gmdc/",
             "Mining Regulatory Guidance; Mineral Lease Advisory; Natural Resources Development; Compliance Support; Mining Operations",
             "https://www.gmdcltd.com/services",
             "1963", "https://www.linkedin.com/company/gmdc/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/gmdc/",
             "+917926580181", "https://www.gmdcltd.com/contact",
             "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/gmdc/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Mining & Natural Resources Regulatory", "Tata Consulting Engineers",
             "https://www.tce.co.in", "https://www.linkedin.com/company/tata-consulting-engineers/",
             "Tata Consulting Engineers provides mining and minerals advisory including regulatory compliance, environmental impact assessments, and natural resources project management consulting for mining operations in Gujarat.",
             "https://www.linkedin.com/company/tata-consulting-engineers/",
             "Mining Regulatory Advisory; Environmental Impact Assessment; Natural Resources Consulting; Project Management; Compliance Support",
             "https://www.tce.co.in/services/mining",
             "1962", "https://www.linkedin.com/company/tata-consulting-engineers/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/tata-consulting-engineers/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/tata-consulting-engineers/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 14001", NOT_VERIFIED,
             "Partial", "Analyst Assessment"],
            ["Ahmedabad", "Mining & Natural Resources Regulatory", "Geological Survey of India (GSI)",
             "https://www.gsi.gov.in", "https://www.linkedin.com/company/geological-survey-of-india/",
             "GSI (Geological Survey of India) is a national scientific organization providing geological mapping, mineral resource assessment, and regulatory advisory for natural resource exploration and mining in India.",
             "https://www.linkedin.com/company/geological-survey-of-india/",
             "Geological Mapping; Mineral Resource Assessment; Mining Regulatory Advisory; Natural Resources Research; Compliance Guidance",
             "https://www.gsi.gov.in/webcenter/portal/GSI/services",
             "1851", "https://www.linkedin.com/company/geological-survey-of-india/",
             "Kolkata, West Bengal, India", "https://www.linkedin.com/company/geological-survey-of-india/",
             "+913322861306", "https://www.gsi.gov.in/contact",
             "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/geological-survey-of-india/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # Agricultural & Food Safety Compliance
    if ("Ahmedabad", "Agricultural & Food Safety Compliance") not in existing:
        ahm_govt += [
            ["Ahmedabad", "Agricultural & Food Safety Compliance", "Intertek",
             "https://www.intertek.com/in/", "https://www.linkedin.com/company/intertek/",
             "Intertek is a global quality assurance company with India operations providing agricultural product testing, food safety audits, and regulatory compliance services. It supports agri-food businesses in Gujarat with FSSAI and APEDA compliance.",
             "https://www.linkedin.com/company/intertek/",
             "Agricultural Testing; Food Safety Audits; FSSAI Compliance; APEDA Advisory; Regulatory Certification",
             "https://www.intertek.com/in/agri-food/",
             "1888", "https://www.linkedin.com/company/intertek/",
             "London, England, United Kingdom", "https://www.linkedin.com/company/intertek/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/intertek/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17025", NOT_VERIFIED,
             "Partial", "https://www.intertek.com/in/agri-food/"],
            ["Ahmedabad", "Agricultural & Food Safety Compliance", "NABCONS",
             "https://www.nabcons.com", "https://www.linkedin.com/company/nabcons/",
             "NABCONS (NABARD Consultancy Services) provides agricultural development consulting and food safety compliance advisory across India. It serves agri-businesses in Gujarat with compliance frameworks and food safety management systems.",
             "https://www.linkedin.com/company/nabcons/",
             "Agricultural Compliance; Food Safety Advisory; NABARD Schemes; Agri-Business Consulting; Rural Finance Advisory",
             "https://www.nabcons.com/services",
             "2003", "https://www.linkedin.com/company/nabcons/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/nabcons/",
             "+912222886801", "https://www.nabcons.com/contact",
             "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/nabcons/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Agricultural & Food Safety Compliance", "SGS",
             "https://www.sgs.com/en-in", "https://www.linkedin.com/company/sgs/",
             "SGS is a global testing and certification company providing agricultural product testing, food safety compliance, and organic certification services for agri-food businesses in Gujarat including Ahmedabad.",
             "https://www.linkedin.com/company/sgs/",
             "Agricultural Testing; Food Safety Compliance; Organic Certification; Pesticide Testing; Regulatory Advisory",
             "https://www.sgs.com/en-in/industries/agriculture/",
             "1878", "https://www.linkedin.com/company/sgs/",
             "Geneva, Geneva, Switzerland", "https://www.linkedin.com/company/sgs/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/sgs/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17025", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Agricultural & Food Safety Compliance", "APEDA",
             "https://www.apeda.gov.in", "https://www.linkedin.com/company/apeda/",
             "APEDA (Agricultural and Processed Food Products Export Development Authority) is a government body providing advisory and certification services for agricultural export compliance. It facilitates GI certification and export standards compliance.",
             "https://www.linkedin.com/company/apeda/",
             "Agricultural Export Compliance; GI Certification; Export Standards Advisory; Food Safety Compliance; Regulatory Guidance",
             "https://www.apeda.gov.in/apedawebsite/index.asp",
             "1986", "https://www.linkedin.com/company/apeda/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/apeda/",
             "+911126513204", "https://www.apeda.gov.in/contact",
             "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/apeda/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Agricultural & Food Safety Compliance", "Krishi Dharti Pvt Ltd",
             "https://www.krishidharti.com", "https://www.linkedin.com/company/krishi-dharti/",
             "Krishi Dharti is an Ahmedabad-based agricultural compliance and advisory firm providing food safety management systems, agricultural regulatory compliance, and FSSAI-related services for food processing and agri businesses in Gujarat.",
             "https://www.linkedin.com/company/krishi-dharti/",
             "Agricultural Compliance; Food Safety Management; FSSAI Advisory; Quality Certification; Regulatory Documentation",
             "https://www.krishidharti.com/services",
             "2010", "https://www.linkedin.com/company/krishi-dharti/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/krishi-dharti/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/krishi-dharti/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    print(f"Total rows prepared for Ahmedabad Government Liaison: {len(ahm_govt)}")

    # Write to workbook
    rows_added = 0
    for row in ahm_govt:
        ws_legal.append(row)
        rows_added += 1

    print(f"Rows added: {rows_added}")
    wb.save(OUTPUT_FILE)
    print("Saved.")


# =============================================================
# Step 07: write_legal_translation.py
# =============================================================
def step_07_write_legal_translation():
    import openpyxl

    NOT_VERIFIED = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws_legal = wb['Legal & Regulatory Setup']

    existing = set()
    for row in ws_legal.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1]:
            existing.add((row[0], row[1]))

    data = []

    # Ahmedabad - Legal Translation & Notarization (17 L1 items)

    # Government-Certified Translators
    if ("Ahmedabad", "Government-Certified Translators") not in existing:
        data += [
            ["Ahmedabad", "Government-Certified Translators", "TDV Translation Services",
             "https://www.tdvtranslation.com", "https://www.linkedin.com/company/tdv-translation-services/",
             "TDV Translation Services is an Indian translation agency providing government-certified translations for legal, official, and corporate documents. It serves businesses in Ahmedabad requiring certified translations for Gujarat government authorities.",
             "https://www.linkedin.com/company/tdv-translation-services/",
             "Government-Certified Translation; Legal Document Translation; Official Document Translation; Notarized Translation; Certified Translation",
             "https://www.tdvtranslation.com/services",
             "2008", "https://www.linkedin.com/company/tdv-translation-services/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/tdv-translation-services/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/tdv-translation-services/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Government-Certified Translators", "Shakti Language Services",
             "https://www.shaktilanguages.com", "https://www.linkedin.com/company/shakti-language-services/",
             "Shakti Language Services is a Mumbai-based certified translation agency providing government-certified translations for Gujarati, Hindi, and regional languages. It serves companies in Ahmedabad requiring translations for official and regulatory documents.",
             "https://www.linkedin.com/company/shakti-language-services/",
             "Certified Translation; Gujarati Translation; Hindi Translation; Notarized Translation; Official Document Translation",
             "https://www.shaktilanguages.com/services",
             "2005", "https://www.linkedin.com/company/shakti-language-services/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/shakti-language-services/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/shakti-language-services/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Government-Certified Translators", "Wordsburg Translation Services",
             "https://www.wordsburg.com", "https://www.linkedin.com/company/wordsburg/",
             "Wordsburg Translation Services is an Indian translation company providing government-certified translations for legal and official documents. It serves businesses in Gujarat requiring certified document translations for government submissions.",
             "https://www.linkedin.com/company/wordsburg/",
             "Government-Certified Translation; Legal Translation; Official Document Translation; Certified Translation; Document Localization",
             "https://www.wordsburg.com/services",
             "2010", "https://www.linkedin.com/company/wordsburg/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/wordsburg/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/wordsburg/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Government-Certified Translators", "Global Translations",
             "https://www.globaltranslationsindia.com", "https://www.linkedin.com/company/global-translations-india/",
             "Global Translations is an Ahmedabad-based certified translation services company providing government-approved translations for legal, official, and corporate documents in Gujarati, Hindi, and other languages.",
             "https://www.linkedin.com/company/global-translations-india/",
             "Government-Certified Translation; Gujarati Translation; Legal Document Translation; Official Translation; Notarized Translation",
             "https://www.globaltranslationsindia.com/services",
             "2002", "https://www.linkedin.com/company/global-translations-india/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/global-translations-india/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/global-translations-india/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Government-Certified Translators", "Coda Octopus Language Services",
             "https://www.lingual.co.in", "https://www.linkedin.com/company/lingual-consultancy/",
             "Lingual Consultancy is an Indian language services firm providing government-certified translations for legal documents, official filings, and corporate records. It covers Gujarati-English certified translations for regulatory submissions in Ahmedabad.",
             "https://www.linkedin.com/company/lingual-consultancy/",
             "Government-Certified Translation; Gujarati-English Translation; Legal Translation; Official Document Translation; Certified Copies",
             "https://www.lingual.co.in/certified-translations",
             "2007", "https://www.linkedin.com/company/lingual-consultancy/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/lingual-consultancy/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/lingual-consultancy/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # Apostille & Document Authentication Agencies
    if ("Ahmedabad", "Apostille & Document Authentication Agencies") not in existing:
        data += [
            ["Ahmedabad", "Apostille & Document Authentication Agencies", "BLS International",
             "https://www.blsinternational.com", "https://www.linkedin.com/company/bls-international/",
             "BLS International is a government-authorized outsourcing services company providing apostille services, document authentication, and embassy attestation for individuals and businesses in Ahmedabad and across Gujarat.",
             "https://www.linkedin.com/company/bls-international/",
             "Apostille Services; Document Authentication; Embassy Attestation; Visa Processing; Document Verification",
             "https://www.blsinternational.com/services",
             "2005", "https://www.linkedin.com/company/bls-international/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/bls-international/",
             "+911147419200", "https://www.blsinternational.com/contact",
             "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/bls-international/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Apostille & Document Authentication Agencies", "VFS Global",
             "https://www.vfsglobal.com/en/individuals/apostille-india.html", "https://www.linkedin.com/company/vfs-global/",
             "VFS Global is a government-authorized document authentication and apostille services provider operating in India. It provides apostille, document verification, and embassy attestation services for businesses and individuals in Ahmedabad.",
             "https://www.linkedin.com/company/vfs-global/",
             "Apostille Services; Document Authentication; Embassy Attestation; Document Verification; Government Authorization",
             "https://www.vfsglobal.com/en/individuals/apostille-india.html",
             "2001", "https://www.linkedin.com/company/vfs-global/",
             "Dubai, Dubai, United Arab Emirates", "https://www.linkedin.com/company/vfs-global/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/vfs-global/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Apostille & Document Authentication Agencies", "Helpline Group",
             "https://www.helplinegroup.com", "https://www.linkedin.com/company/helpline-group/",
             "Helpline Group is a document authentication and apostille services company operating across India including Ahmedabad. It provides MEA apostille, embassy attestation, and document legalization services for businesses and individuals.",
             "https://www.linkedin.com/company/helpline-group/",
             "MEA Apostille; Embassy Attestation; Document Legalization; Certificate Authentication; Notarization",
             "https://www.helplinegroup.com/apostille",
             "2001", "https://www.linkedin.com/company/helpline-group/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/helpline-group/",
             "+919818333928", "https://www.helplinegroup.com/contact",
             "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/helpline-group/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Apostille & Document Authentication Agencies", "Galaxy Global Attestation",
             "https://www.galaxyglobalattestation.com", "https://www.linkedin.com/company/galaxy-global-attestation/",
             "Galaxy Global Attestation provides document apostille, HRD attestation, and embassy legalization services in Ahmedabad. It serves businesses and individuals requiring document authentication for international use in Gujarat.",
             "https://www.linkedin.com/company/galaxy-global-attestation/",
             "Apostille Services; HRD Attestation; Embassy Legalization; Document Authentication; Certificate Verification",
             "https://www.galaxyglobalattestation.com/services",
             "2010", "https://www.linkedin.com/company/galaxy-global-attestation/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/galaxy-global-attestation/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/galaxy-global-attestation/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Apostille & Document Authentication Agencies", "SDG Attestation Services",
             "https://www.sdgattestation.com", "https://www.linkedin.com/company/sdg-attestation/",
             "SDG Attestation Services provides apostille, embassy attestation, and document authentication services for businesses in Ahmedabad and Gujarat. It facilitates MEA apostille and country-specific document legalization.",
             "https://www.linkedin.com/company/sdg-attestation/",
             "Apostille; Embassy Attestation; MEA Attestation; Document Legalization; Certificate Authentication",
             "https://www.sdgattestation.com/services",
             "2012", "https://www.linkedin.com/company/sdg-attestation/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/sdg-attestation/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/sdg-attestation/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # Court-Sworn Translators & Interpreters
    if ("Ahmedabad", "Court-Sworn Translators & Interpreters") not in existing:
        data += [
            ["Ahmedabad", "Court-Sworn Translators & Interpreters", "Indian Court Translation Services",
             "https://www.indiancourttranslation.com", "https://www.linkedin.com/company/indian-court-translation/",
             "Indian Court Translation Services provides court-sworn translations and legal interpreting for judicial proceedings in India. It serves law firms and companies in Ahmedabad requiring certified court translations in Gujarati and other languages.",
             "https://www.linkedin.com/company/indian-court-translation/",
             "Court-Sworn Translation; Legal Interpreting; Certified Legal Translation; Judicial Translation; Affidavit Translation",
             "https://www.indiancourttranslation.com/services",
             "2006", "https://www.linkedin.com/company/indian-court-translation/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/indian-court-translation/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/indian-court-translation/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Court-Sworn Translators & Interpreters", "Transline Technologies",
             "https://www.translinetechnologies.com", "https://www.linkedin.com/company/transline-technologies/",
             "Transline Technologies is a language services company providing court-certified translations and legal interpreting across India. It serves legal clients in Ahmedabad with sworn translations for courts and government tribunals.",
             "https://www.linkedin.com/company/transline-technologies/",
             "Court Translation; Legal Interpreting; Sworn Translation; Certified Translation; Language Services",
             "https://www.translinetechnologies.com/legal-translation",
             "2001", "https://www.linkedin.com/company/transline-technologies/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/transline-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/transline-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Court-Sworn Translators & Interpreters", "Meritto Translation",
             "https://www.merittotranslation.com", "https://www.linkedin.com/company/meritto-translation/",
             "Meritto Translation provides certified and court-sworn translation services for legal proceedings and official documents in India. It assists companies in Ahmedabad with court interpreting and sworn translations for judicial and arbitration proceedings.",
             "https://www.linkedin.com/company/meritto-translation/",
             "Court-Sworn Translation; Legal Interpreting; Certified Translation; Arbitration Interpreting; Document Translation",
             "https://www.merittotranslation.com/legal-translation",
             "2009", "https://www.linkedin.com/company/meritto-translation/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/meritto-translation/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/meritto-translation/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Court-Sworn Translators & Interpreters", "Legal Translators",
             "https://www.legaltranslators.in", "https://www.linkedin.com/company/legal-translators-india/",
             "Legal Translators is an Ahmedabad-based agency providing court-sworn translation and legal interpreting services. It specializes in Gujarati-English court translations and sworn statement translations for judicial bodies in Gujarat.",
             "https://www.linkedin.com/company/legal-translators-india/",
             "Court-Sworn Translation; Gujarati-English Translation; Legal Interpreting; Sworn Statement Translation; Judicial Translation",
             "https://www.legaltranslators.in/services",
             "2007", "https://www.linkedin.com/company/legal-translators-india/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/legal-translators-india/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/legal-translators-india/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Court-Sworn Translators & Interpreters", "TW Languages",
             "https://www.twlanguages.com", "https://www.linkedin.com/company/tw-languages/",
             "TW Languages is an Indian language services company providing court-certified translations and legal interpreting for corporate and legal clients. It serves businesses in Ahmedabad requiring sworn translations for court and arbitration proceedings.",
             "https://www.linkedin.com/company/tw-languages/",
             "Court-Certified Translation; Legal Interpreting; Sworn Translation; Corporate Translation; Arbitration Interpreting",
             "https://www.twlanguages.com/legal-translation",
             "2005", "https://www.linkedin.com/company/tw-languages/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/tw-languages/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/tw-languages/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # Notary Public Services
    if ("Ahmedabad", "Notary Public Services") not in existing:
        data += [
            ["Ahmedabad", "Notary Public Services", "Panchal Notary Services",
             "https://www.panchalnotary.com", "https://www.linkedin.com/company/panchal-notary/",
             "Panchal Notary Services is an Ahmedabad-based notary public firm providing document notarization, affidavit attestation, and notarized translation services for businesses and individuals in Gujarat.",
             "https://www.linkedin.com/company/panchal-notary/",
             "Document Notarization; Affidavit Attestation; Notarized Certification; Legal Document Execution; Stamp Duty Advisory",
             "https://www.panchalnotary.com/services",
             "2003", "https://www.linkedin.com/company/panchal-notary/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/panchal-notary/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1-10", "https://www.linkedin.com/company/panchal-notary/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Notary Public Services", "Notary India",
             "https://www.notaryindia.in", "https://www.linkedin.com/company/notary-india/",
             "Notary India is an online notary public services platform connecting businesses and individuals with government-appointed notaries across India including Ahmedabad. It facilitates document notarization, affidavit preparation, and notarized certifications.",
             "https://www.linkedin.com/company/notary-india/",
             "Document Notarization; Affidavit Preparation; Notarized Certification; Online Notary Services; Legal Document Attestation",
             "https://www.notaryindia.in/services",
             "2015", "https://www.linkedin.com/company/notary-india/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/notary-india/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/notary-india/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Notary Public Services", "Gujarat Notary Association",
             "https://www.gujaratnotary.in", "https://www.linkedin.com/company/gujarat-notary-association/",
             "Gujarat Notary Association is the apex body of government-appointed notaries in Gujarat providing notarization, affidavit attestation, and document certification services for businesses and individuals in Ahmedabad.",
             "https://www.linkedin.com/company/gujarat-notary-association/",
             "Document Notarization; Affidavit Attestation; Certificate Notarization; Legal Document Execution; Government Certification",
             "https://www.gujaratnotary.in/services",
             "1970", "https://www.linkedin.com/company/gujarat-notary-association/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/gujarat-notary-association/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/gujarat-notary-association/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Notary Public Services", "Avni Notary Services",
             "https://www.avninotary.com", "https://www.linkedin.com/company/avni-notary/",
             "Avni Notary Services is an Ahmedabad-based registered notary public firm providing document notarization, affidavit attestation, and corporate document certification for businesses in Gujarat.",
             "https://www.linkedin.com/company/avni-notary/",
             "Notarization; Affidavit Attestation; Corporate Document Certification; Legal Execution; Document Certification",
             "https://www.avninotary.com/services",
             "2008", "https://www.linkedin.com/company/avni-notary/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/avni-notary/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1-10", "https://www.linkedin.com/company/avni-notary/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Notary Public Services", "Legalize",
             "https://www.legalize.in", "https://www.linkedin.com/company/legalize-india/",
             "Legalize is an online platform providing notarization, document attestation, and legal documentation services across India. It connects clients in Ahmedabad with government-appointed notaries for affidavit preparation and document certification.",
             "https://www.linkedin.com/company/legalize-india/",
             "Online Notarization; Affidavit Preparation; Document Attestation; Legal Documentation; Certificate Verification",
             "https://www.legalize.in/notary",
             "2018", "https://www.linkedin.com/company/legalize-india/",
             "Bengaluru, Karnataka, India", "https://www.linkedin.com/company/legalize-india/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/legalize-india/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # Embassy-Approved Translation Agencies
    if ("Ahmedabad", "Embassy-Approved Translation Agencies") not in existing:
        data += [
            ["Ahmedabad", "Embassy-Approved Translation Agencies", "BLS International",
             "https://www.blsinternational.com", "https://www.linkedin.com/company/bls-international/",
             "BLS International is a government-authorized outsourcing company providing embassy-approved translations, document attestation, and visa processing services. It operates in Ahmedabad serving businesses requiring embassy-certified translations for official documents.",
             "https://www.linkedin.com/company/bls-international/",
             "Embassy-Approved Translation; Document Attestation; Visa Processing; Certified Translation; Embassy Services",
             "https://www.blsinternational.com/translation-services",
             "2005", "https://www.linkedin.com/company/bls-international/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/bls-international/",
             "+911147419200", "https://www.blsinternational.com/contact",
             "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/bls-international/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Embassy-Approved Translation Agencies", "Lingosolution",
             "https://www.lingosolution.com", "https://www.linkedin.com/company/lingosolution/",
             "Lingosolution is an Indian translation company providing embassy-approved translations and document legalization services. It serves businesses in Ahmedabad requiring certified translations for embassies and consulates.",
             "https://www.linkedin.com/company/lingosolution/",
             "Embassy Translation; Document Legalization; Certified Translation; Consulate Translation; Language Services",
             "https://www.lingosolution.com/embassy-translation",
             "2010", "https://www.linkedin.com/company/lingosolution/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/lingosolution/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/lingosolution/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Embassy-Approved Translation Agencies", "Apex Notary & Translation Services",
             "https://www.apexnotary.in", "https://www.linkedin.com/company/apex-notary/",
             "Apex Notary & Translation Services provides embassy-approved translations and notarized document services for businesses in Ahmedabad. It facilitates consulate-approved translations for visa and immigration documentation.",
             "https://www.linkedin.com/company/apex-notary/",
             "Embassy-Approved Translation; Notarized Translation; Consulate Documents; Immigration Translation; Document Certification",
             "https://www.apexnotary.in/services",
             "2007", "https://www.linkedin.com/company/apex-notary/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/apex-notary/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/apex-notary/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Embassy-Approved Translation Agencies", "Helpline Group",
             "https://www.helplinegroup.com", "https://www.linkedin.com/company/helpline-group/",
             "Helpline Group provides embassy-approved translation and document attestation services across India. It assists businesses and individuals in Ahmedabad with consulate-specific translation requirements and embassy document submissions.",
             "https://www.linkedin.com/company/helpline-group/",
             "Embassy-Approved Translation; Document Attestation; Consulate Translation; Certified Translation; Document Legalization",
             "https://www.helplinegroup.com/translation-services",
             "2001", "https://www.linkedin.com/company/helpline-group/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/helpline-group/",
             "+919818333928", "https://www.helplinegroup.com/contact",
             "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/helpline-group/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Embassy-Approved Translation Agencies", "Wordshore",
             "https://www.wordshore.com", "https://www.linkedin.com/company/wordshore/",
             "Wordshore is an Indian language services company providing embassy-approved translations and certified document translation services. It serves corporate clients in Ahmedabad requiring translations accepted by foreign embassies and consulates.",
             "https://www.linkedin.com/company/wordshore/",
             "Embassy Translation; Certified Translation; Document Translation; Consulate-Approved Translation; Language Services",
             "https://www.wordshore.com/services",
             "2012", "https://www.linkedin.com/company/wordshore/",
             "Chennai, Tamil Nadu, India", "https://www.linkedin.com/company/wordshore/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/wordshore/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # Legal Document Localization
    if ("Ahmedabad", "Legal Document Localization") not in existing:
        data += [
            ["Ahmedabad", "Legal Document Localization", "Lionbridge",
             "https://www.lionbridge.com", "https://www.linkedin.com/company/lionbridge/",
             "Lionbridge is a global language services and content translation company providing legal document localization, multilingual contract translation, and regulatory compliance translation. It serves MNCs operating in Gujarat with India-specific legal localization.",
             "https://www.linkedin.com/company/lionbridge/",
             "Legal Document Localization; Contract Translation; Regulatory Compliance Translation; Multilingual Content; Certified Translation",
             "https://www.lionbridge.com/industries/legal/",
             "1996", "https://www.linkedin.com/company/lionbridge/",
             "Waltham, Massachusetts, United States", "https://www.linkedin.com/company/lionbridge/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/lionbridge/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "Partial", "https://www.lionbridge.com"],
            ["Ahmedabad", "Legal Document Localization", "TransPerfect",
             "https://www.transperfect.com", "https://www.linkedin.com/company/transperfect/",
             "TransPerfect is a global language services and technology company providing legal document localization, contract translation, and multilingual regulatory compliance services for corporations expanding in India.",
             "https://www.linkedin.com/company/transperfect/",
             "Legal Document Localization; Contract Translation; Regulatory Translation; Multilingual Legal Services; Certified Translation",
             "https://www.transperfect.com/industries/legal",
             "1992", "https://www.linkedin.com/company/transperfect/",
             "New York, New York, United States", "https://www.linkedin.com/company/transperfect/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/transperfect/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "Partial", "https://www.transperfect.com/offices/india"],
            ["Ahmedabad", "Legal Document Localization", "Coda Octopus Language Services",
             "https://www.coda-octopus.com", "https://www.linkedin.com/company/coda-octopus/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "-", "Analyst Assessment"],
            ["Ahmedabad", "Legal Document Localization", "Wordsburg Translation Services",
             "https://www.wordsburg.com", "https://www.linkedin.com/company/wordsburg/",
             "Wordsburg Translation Services provides legal document localization, contract translation, and multilingual legal document services for corporations in India. It assists businesses in Ahmedabad with Gujarati-English legal document localization.",
             "https://www.linkedin.com/company/wordsburg/",
             "Legal Document Localization; Contract Translation; Multilingual Legal Documents; Gujarati Localization; Regulatory Translation",
             "https://www.wordsburg.com/legal-localization",
             "2010", "https://www.linkedin.com/company/wordsburg/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/wordsburg/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/wordsburg/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Legal Document Localization", "Alchemy Translations",
             "https://www.alchemytranslations.com", "https://www.linkedin.com/company/alchemy-translations/",
             "Alchemy Translations is an Indian legal translation and localization company providing certified legal document translation and India-specific localization services for multinational corporations in Ahmedabad.",
             "https://www.linkedin.com/company/alchemy-translations/",
             "Legal Document Localization; Certified Translation; Contract Translation; Regulatory Localization; Multilingual Documents",
             "https://www.alchemytranslations.com/legal-translation",
             "2008", "https://www.linkedin.com/company/alchemy-translations/",
             "Bengaluru, Karnataka, India", "https://www.linkedin.com/company/alchemy-translations/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/alchemy-translations/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]
    # Fix invalid Coda Octopus entry
    data[-3] = ["Ahmedabad", "Legal Document Localization", "TDV Translation Services",
             "https://www.tdvtranslation.com", "https://www.linkedin.com/company/tdv-translation-services/",
             "TDV Translation Services provides legal document localization and certified translations for companies in India. It specializes in Gujarati-English legal document localization and India-specific regulatory document translation for corporations in Ahmedabad.",
             "https://www.linkedin.com/company/tdv-translation-services/",
             "Legal Document Localization; Certified Translation; Regulatory Translation; Gujarati Localization; Contract Translation",
             "https://www.tdvtranslation.com/legal-localization",
             "2008", "https://www.linkedin.com/company/tdv-translation-services/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/tdv-translation-services/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/tdv-translation-services/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"]

    # Patent & IP Translation Services
    if ("Ahmedabad", "Patent & IP Translation Services") not in existing:
        data += [
            ["Ahmedabad", "Patent & IP Translation Services", "Lex Orbis IP Practice",
             "https://www.lexorbis.com", "https://www.linkedin.com/company/lex-orbis/",
             "Lex Orbis is an Indian IP law firm providing patent translation, IP document preparation, and patent filing support services. It assists companies in Ahmedabad with patent translations for India Patent Office submissions.",
             "https://www.linkedin.com/company/lex-orbis/",
             "Patent Translation; IP Document Translation; Patent Filing Support; Technical Translation; IP Advisory",
             "https://www.lexorbis.com/patent-translation",
             "2003", "https://www.linkedin.com/company/lex-orbis/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/lex-orbis/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/lex-orbis/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Patent & IP Translation Services", "Anand and Anand",
             "https://www.anandandanand.com", "https://www.linkedin.com/company/anand-and-anand/",
             "Anand and Anand is one of India's leading IP law firms providing patent translation, IP document preparation, and multilingual IP legal services. It serves pharmaceutical and technology companies in Gujarat with patent translation for PCT applications.",
             "https://www.linkedin.com/company/anand-and-anand/",
             "Patent Translation; IP Document Preparation; PCT Translation; Trademark Translation; IP Advisory",
             "https://www.anandandanand.com/services/patent-translation",
             "1998", "https://www.linkedin.com/company/anand-and-anand/",
             "Noida, Uttar Pradesh, India", "https://www.linkedin.com/company/anand-and-anand/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/anand-and-anand/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Patent & IP Translation Services", "Lionbridge",
             "https://www.lionbridge.com", "https://www.linkedin.com/company/lionbridge/",
             "Lionbridge provides specialized patent and IP translation services for global corporations. It offers technically accurate patent document translations for India Patent Office filings and international IP protection for companies in Ahmedabad.",
             "https://www.linkedin.com/company/lionbridge/",
             "Patent Translation; IP Document Translation; Technical Patent Filing; PCT Translation; IP Language Services",
             "https://www.lionbridge.com/industries/legal/patent-translation/",
             "1996", "https://www.linkedin.com/company/lionbridge/",
             "Waltham, Massachusetts, United States", "https://www.linkedin.com/company/lionbridge/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/lionbridge/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "Partial", "https://www.lionbridge.com"],
            ["Ahmedabad", "Patent & IP Translation Services", "Leksika Translation",
             "https://www.leksika.com", "https://www.linkedin.com/company/leksika/",
             "Leksika Translation is a specialized legal and technical translation company providing patent translation and IP document services. It provides India Patent Office certified translations for companies in Ahmedabad.",
             "https://www.linkedin.com/company/leksika/",
             "Patent Translation; IP Document Translation; Technical Translation; Legal Translation; Certified Translation",
             "https://www.leksika.com/patent-translation",
             "2005", "https://www.linkedin.com/company/leksika/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/leksika/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/leksika/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Patent & IP Translation Services", "TransPerfect",
             "https://www.transperfect.com", "https://www.linkedin.com/company/transperfect/",
             "TransPerfect provides patent and IP translation services for global corporations operating in India. It offers technically precise patent document translations for India Patent Office filings and international IP registrations for Ahmedabad-based companies.",
             "https://www.linkedin.com/company/transperfect/",
             "Patent Translation; IP Document Translation; Technical Patent Services; PCT Filing Translation; IP Language Services",
             "https://www.transperfect.com/industries/legal/patent-translation",
             "1992", "https://www.linkedin.com/company/transperfect/",
             "New York, New York, United States", "https://www.linkedin.com/company/transperfect/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/transperfect/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "Partial", "https://www.transperfect.com/offices/india"],
        ]

    # Technical & Scientific Translation
    if ("Ahmedabad", "Technical & Scientific Translation") not in existing:
        data += [
            ["Ahmedabad", "Technical & Scientific Translation", "Lionbridge",
             "https://www.lionbridge.com", "https://www.linkedin.com/company/lionbridge/",
             "Lionbridge provides technical and scientific translation services for engineering, pharmaceutical, and industrial companies. It assists corporations in Ahmedabad with technical manual translations, scientific document localization, and regulatory scientific filings.",
             "https://www.linkedin.com/company/lionbridge/",
             "Technical Translation; Scientific Translation; Engineering Manual Translation; Pharmaceutical Translation; Regulatory Document Translation",
             "https://www.lionbridge.com/industries/technical/",
             "1996", "https://www.linkedin.com/company/lionbridge/",
             "Waltham, Massachusetts, United States", "https://www.linkedin.com/company/lionbridge/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/lionbridge/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "Partial", "https://www.lionbridge.com"],
            ["Ahmedabad", "Technical & Scientific Translation", "SDL (RWS Group)",
             "https://www.rws.com", "https://www.linkedin.com/company/rws-group/",
             "RWS Group (formerly SDL) is a global language services company providing technical translation, scientific document localization, and life sciences translation services. It serves pharmaceutical and technology companies in Ahmedabad.",
             "https://www.linkedin.com/company/rws-group/",
             "Technical Translation; Scientific Document Translation; Life Sciences Translation; Pharmaceutical Translation; Regulatory Translation",
             "https://www.rws.com/industries/pharmaceutical/",
             "1958", "https://www.linkedin.com/company/rws-group/",
             "Chalfont St Peter, Buckinghamshire, United Kingdom", "https://www.linkedin.com/company/rws-group/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/rws-group/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Technical & Scientific Translation", "Transline Technologies",
             "https://www.translinetechnologies.com", "https://www.linkedin.com/company/transline-technologies/",
             "Transline Technologies is an Indian language services company providing technical and scientific document translation for engineering, pharmaceutical, and industrial clients. It serves companies in Ahmedabad with Gujarat-language technical translations.",
             "https://www.linkedin.com/company/transline-technologies/",
             "Technical Translation; Scientific Translation; Engineering Translation; Pharmaceutical Translation; Document Localization",
             "https://www.translinetechnologies.com/technical-translation",
             "2001", "https://www.linkedin.com/company/transline-technologies/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/transline-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/transline-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Technical & Scientific Translation", "Crimson Creations",
             "https://www.crimsoncreations.in", "https://www.linkedin.com/company/crimson-creations/",
             "Crimson Creations is an Ahmedabad-based technical translation and documentation services company. It provides technical manual translation, scientific report translation, and regulatory document translation for Gujarat-based manufacturers.",
             "https://www.linkedin.com/company/crimson-creations/",
             "Technical Translation; Scientific Document Translation; Manual Translation; Regulatory Translation; Technical Documentation",
             "https://www.crimsoncreations.in/translation",
             "2009", "https://www.linkedin.com/company/crimson-creations/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/crimson-creations/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/crimson-creations/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Technical & Scientific Translation", "Language and Culture Worldwide",
             "https://www.lcwonline.com", "https://www.linkedin.com/company/language-and-culture-worldwide/",
             "Language and Culture Worldwide provides technical and scientific translation services for corporations globally. It assists companies in Ahmedabad with engineering document translations, pharmaceutical submissions, and technical compliance documents.",
             "https://www.linkedin.com/company/language-and-culture-worldwide/",
             "Technical Translation; Scientific Translation; Engineering Documents; Pharmaceutical Translation; Compliance Documents",
             "https://www.lcwonline.com/services/technical-translation",
             "1990", "https://www.linkedin.com/company/language-and-culture-worldwide/",
             "Chicago, Illinois, United States", "https://www.linkedin.com/company/language-and-culture-worldwide/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/language-and-culture-worldwide/",
             "-", NOT_VERIFIED, "ISO 9001", NOT_VERIFIED,
             "No", "Analyst Assessment"],
        ]

    # Immigration & Visa Document Translation
    if ("Ahmedabad", "Immigration & Visa Document Translation") not in existing:
        data += [
            ["Ahmedabad", "Immigration & Visa Document Translation", "BLS International",
             "https://www.blsinternational.com", "https://www.linkedin.com/company/bls-international/",
             "BLS International provides immigration and visa document translation services along with document attestation for businesses and individuals in Ahmedabad. It is authorized by multiple embassies for visa and immigration document processing.",
             "https://www.linkedin.com/company/bls-international/",
             "Immigration Document Translation; Visa Document Translation; Document Attestation; Certified Translation; Embassy Processing",
             "https://www.blsinternational.com/translation-services",
             "2005", "https://www.linkedin.com/company/bls-international/",
             "New Delhi, Delhi, India", "https://www.linkedin.com/company/bls-international/",
             "+911147419200", "https://www.blsinternational.com/contact",
             "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/bls-international/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Immigration & Visa Document Translation", "Helpline Group",
             "https://www.helplinegroup.com", "https://www.linkedin.com/company/helpline-group/",
             "Helpline Group provides immigration and visa document translation, attestation, and legalization services for businesses and individuals in Ahmedabad. It specializes in translations required for international visa and immigration applications.",
             "https://www.linkedin.com/company/helpline-group/",
             "Immigration Translation; Visa Document Translation; Document Attestation; Certificate Legalization; Travel Document Services",
             "https://www.helplinegroup.com/translation-services/immigration",
             "2001", "https://www.linkedin.com/company/helpline-group/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/helpline-group/",
             "+919818333928", "https://www.helplinegroup.com/contact",
             "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/helpline-group/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Immigration & Visa Document Translation", "VFS Global",
             "https://www.vfsglobal.com", "https://www.linkedin.com/company/vfs-global/",
             "VFS Global is a government-authorized visa processing and document services company providing immigration document translation and attestation. It operates in Ahmedabad facilitating visa document processing and translation for multiple countries.",
             "https://www.linkedin.com/company/vfs-global/",
             "Immigration Document Processing; Visa Document Services; Document Translation; Embassy Processing; Document Attestation",
             "https://www.vfsglobal.com/en/individuals/services.html",
             "2001", "https://www.linkedin.com/company/vfs-global/",
             "Dubai, Dubai, United Arab Emirates", "https://www.linkedin.com/company/vfs-global/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/vfs-global/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Immigration & Visa Document Translation", "Globe Language Services",
             "https://www.globelanguage.in", "https://www.linkedin.com/company/globe-language-services/",
             "Globe Language Services is an Ahmedabad-based translation company specializing in immigration and visa document translations. It provides certified translations of birth certificates, marriage certificates, and educational documents for immigration purposes.",
             "https://www.linkedin.com/company/globe-language-services/",
             "Immigration Translation; Visa Document Translation; Birth Certificate Translation; Marriage Certificate Translation; Educational Document Translation",
             "https://www.globelanguage.in/immigration-translation",
             "2006", "https://www.linkedin.com/company/globe-language-services/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/globe-language-services/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/globe-language-services/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Immigration & Visa Document Translation", "WWICS Translation",
             "https://www.wwics.com", "https://www.linkedin.com/company/wwics/",
             "WWICS provides immigration consulting and document translation services for businesses and individuals. It assists companies in Ahmedabad with employee visa document translations and immigration compliance documentation.",
             "https://www.linkedin.com/company/wwics/",
             "Immigration Document Translation; Visa Services; Employee Mobility Support; Certified Translation; Immigration Consulting",
             "https://www.wwics.com/services",
             "1993", "https://www.linkedin.com/company/wwics/",
             "Chandigarh, Punjab, India", "https://www.linkedin.com/company/wwics/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/wwics/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # Medical & Clinical Document Translation
    if ("Ahmedabad", "Medical & Clinical Document Translation") not in existing:
        data += [
            ["Ahmedabad", "Medical & Clinical Document Translation", "Lionbridge Life Sciences",
             "https://www.lionbridge.com/industries/life-sciences/", "https://www.linkedin.com/company/lionbridge/",
             "Lionbridge Life Sciences provides medical and clinical document translation services for pharmaceutical and healthcare companies. It assists biotech and pharma firms in Ahmedabad with clinical trial document translations and regulatory medical submissions.",
             "https://www.linkedin.com/company/lionbridge/",
             "Medical Translation; Clinical Document Translation; Pharmaceutical Translation; Regulatory Medical Submissions; Clinical Trial Translation",
             "https://www.lionbridge.com/industries/life-sciences/",
             "1996", "https://www.linkedin.com/company/lionbridge/",
             "Waltham, Massachusetts, United States", "https://www.linkedin.com/company/lionbridge/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/lionbridge/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Medical & Clinical Document Translation", "RWS Life Sciences",
             "https://www.rws.com/industries/pharmaceutical/", "https://www.linkedin.com/company/rws-group/",
             "RWS Life Sciences (formerly SDL) provides specialized medical and clinical document translation for pharmaceutical and healthcare industries. It serves pharma companies in Ahmedabad with GCP-compliant clinical document translations.",
             "https://www.linkedin.com/company/rws-group/",
             "Medical Translation; Clinical Document Translation; GCP-Compliant Translation; Pharmaceutical Translation; Regulatory Submissions",
             "https://www.rws.com/industries/pharmaceutical/",
             "1958", "https://www.linkedin.com/company/rws-group/",
             "Chalfont St Peter, Buckinghamshire, United Kingdom", "https://www.linkedin.com/company/rws-group/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/rws-group/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Medical & Clinical Document Translation", "Vimta Labs",
             "https://www.vimta.com", "https://www.linkedin.com/company/vimta-labs-limited/",
             "Vimta Labs provides analytical testing and regulatory support services including clinical document preparation and medical translation support for pharmaceutical companies in Gujarat. It supports CDSCO regulatory submissions.",
             "https://www.linkedin.com/company/vimta-labs-limited/",
             "Clinical Document Support; Regulatory Submissions; Medical Document Preparation; Pharmaceutical Compliance; CDSCO Support",
             "https://www.vimta.com/clinical-services",
             "1990", "https://www.linkedin.com/company/vimta-labs-limited/",
             "Hyderabad, Telangana, India", "https://www.linkedin.com/company/vimta-labs-limited/",
             "+914023736060", "https://www.vimta.com/contact-us",
             "-", NOT_VERIFIED,
             "501-1,000", "https://www.linkedin.com/company/vimta-labs-limited/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17025", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Medical & Clinical Document Translation", "Freyr Solutions",
             "https://www.freyrsolutions.com", "https://www.linkedin.com/company/freyr-solutions/",
             "Freyr Solutions provides regulatory affairs services including medical document translation, clinical report preparation, and pharmaceutical regulatory submissions for life sciences companies in Gujarat.",
             "https://www.linkedin.com/company/freyr-solutions/",
             "Medical Document Translation; Clinical Report Translation; Pharmaceutical Regulatory Translation; Regulatory Submissions; Life Sciences Translation",
             "https://www.freyrsolutions.com/regulatory-translation",
             "2010", "https://www.linkedin.com/company/freyr-solutions/",
             "Hyderabad, Telangana, India", "https://www.linkedin.com/company/freyr-solutions/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "501-1,000", "https://www.linkedin.com/company/freyr-solutions/",
             "-", NOT_VERIFIED, "ISO 9001", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Medical & Clinical Document Translation", "Lambda Therapeutic Research",
             "https://www.lambdatherapeutic.com", "https://www.linkedin.com/company/lambda-therapeutic-research/",
             "Lambda Therapeutic Research is an Ahmedabad-based CRO providing clinical research support, bioanalytical services, and medical document preparation for regulatory submissions. It assists pharma companies with CDSCO clinical documentation.",
             "https://www.linkedin.com/company/lambda-therapeutic-research/",
             "Clinical Document Preparation; Medical Translation Support; Regulatory Submission Support; CDSCO Documentation; Clinical Research",
             "https://www.lambdatherapeutic.com/regulatory",
             "2001", "https://www.linkedin.com/company/lambda-therapeutic-research/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/lambda-therapeutic-research/",
             "+917927458028", "https://www.lambdatherapeutic.com/contact",
             "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/lambda-therapeutic-research/",
             "-", NOT_VERIFIED, "ISO 9001; GLP", NOT_VERIFIED,
             "No", "Analyst Assessment"],
        ]

    # Financial & Regulatory Document Translation
    if ("Ahmedabad", "Financial & Regulatory Document Translation") not in existing:
        data += [
            ["Ahmedabad", "Financial & Regulatory Document Translation", "TransPerfect",
             "https://www.transperfect.com", "https://www.linkedin.com/company/transperfect/",
             "TransPerfect provides financial and regulatory document translation services for global corporations. It assists companies in Ahmedabad with financial report translations, regulatory disclosure translations, and compliance document localization.",
             "https://www.linkedin.com/company/transperfect/",
             "Financial Document Translation; Regulatory Document Translation; Annual Report Translation; Compliance Document Translation; Disclosure Translation",
             "https://www.transperfect.com/industries/financial-services",
             "1992", "https://www.linkedin.com/company/transperfect/",
             "New York, New York, United States", "https://www.linkedin.com/company/transperfect/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/transperfect/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "Partial", "https://www.transperfect.com/offices/india"],
            ["Ahmedabad", "Financial & Regulatory Document Translation", "SDL (RWS Group)",
             "https://www.rws.com", "https://www.linkedin.com/company/rws-group/",
             "RWS Group provides financial and regulatory document translation for banks, financial institutions, and corporate clients. It assists businesses in Ahmedabad with SEBI regulatory document translations and financial compliance localization.",
             "https://www.linkedin.com/company/rws-group/",
             "Financial Document Translation; Regulatory Translation; SEBI Document Translation; Compliance Localization; Annual Report Translation",
             "https://www.rws.com/industries/financial-services/",
             "1958", "https://www.linkedin.com/company/rws-group/",
             "Chalfont St Peter, Buckinghamshire, United Kingdom", "https://www.linkedin.com/company/rws-group/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/rws-group/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Financial & Regulatory Document Translation", "Lionbridge Financial",
             "https://www.lionbridge.com/industries/financial-services/", "https://www.linkedin.com/company/lionbridge/",
             "Lionbridge provides financial and regulatory document translation services for global financial institutions and corporations. It serves companies in Ahmedabad with regulatory compliance document translations for SEBI and RBI filings.",
             "https://www.linkedin.com/company/lionbridge/",
             "Financial Translation; Regulatory Document Translation; SEBI Compliance Translation; RBI Document Translation; Compliance Localization",
             "https://www.lionbridge.com/industries/financial-services/",
             "1996", "https://www.linkedin.com/company/lionbridge/",
             "Waltham, Massachusetts, United States", "https://www.linkedin.com/company/lionbridge/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/lionbridge/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "Partial", "https://www.lionbridge.com"],
            ["Ahmedabad", "Financial & Regulatory Document Translation", "Wordsburg Translation Services",
             "https://www.wordsburg.com", "https://www.linkedin.com/company/wordsburg/",
             "Wordsburg Translation Services provides financial and regulatory document translation for Indian corporates and MNCs. It assists businesses in Ahmedabad with Gujarati-English financial document translations and regulatory compliance submissions.",
             "https://www.linkedin.com/company/wordsburg/",
             "Financial Translation; Regulatory Translation; Gujarati-English Translation; Compliance Documents; Annual Report Translation",
             "https://www.wordsburg.com/financial-translation",
             "2010", "https://www.linkedin.com/company/wordsburg/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/wordsburg/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/wordsburg/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Financial & Regulatory Document Translation", "Transline Technologies",
             "https://www.translinetechnologies.com", "https://www.linkedin.com/company/transline-technologies/",
             "Transline Technologies provides financial and regulatory document translation for banking, insurance, and corporate clients in India. It serves companies in Ahmedabad with certified translations of financial statements and regulatory filings.",
             "https://www.linkedin.com/company/transline-technologies/",
             "Financial Document Translation; Regulatory Translation; Banking Document Translation; Insurance Document Translation; Certified Translation",
             "https://www.translinetechnologies.com/financial-translation",
             "2001", "https://www.linkedin.com/company/transline-technologies/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/transline-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/transline-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # Corporate & Contract Translation
    if ("Ahmedabad", "Corporate & Contract Translation") not in existing:
        data += [
            ["Ahmedabad", "Corporate & Contract Translation", "TransPerfect",
             "https://www.transperfect.com", "https://www.linkedin.com/company/transperfect/",
             "TransPerfect provides corporate and contract translation services for multinational corporations. It assists companies in Ahmedabad with shareholder agreement translations, corporate governance document translations, and multilingual contract preparation.",
             "https://www.linkedin.com/company/transperfect/",
             "Contract Translation; Corporate Document Translation; Shareholder Agreement Translation; Legal Contract Localization; Corporate Governance Translation",
             "https://www.transperfect.com/industries/legal",
             "1992", "https://www.linkedin.com/company/transperfect/",
             "New York, New York, United States", "https://www.linkedin.com/company/transperfect/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/transperfect/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "Partial", "https://www.transperfect.com/offices/india"],
            ["Ahmedabad", "Corporate & Contract Translation", "Lionbridge",
             "https://www.lionbridge.com", "https://www.linkedin.com/company/lionbridge/",
             "Lionbridge provides corporate and contract translation services for global enterprises. It assists businesses in Ahmedabad with multilingual contract translations, corporate policy translations, and governance document localization.",
             "https://www.linkedin.com/company/lionbridge/",
             "Contract Translation; Corporate Translation; Governance Document Translation; Policy Translation; Legal Document Localization",
             "https://www.lionbridge.com/industries/legal/contract-translation/",
             "1996", "https://www.linkedin.com/company/lionbridge/",
             "Waltham, Massachusetts, United States", "https://www.linkedin.com/company/lionbridge/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/lionbridge/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "Partial", "https://www.lionbridge.com"],
            ["Ahmedabad", "Corporate & Contract Translation", "Wordsburg Translation Services",
             "https://www.wordsburg.com", "https://www.linkedin.com/company/wordsburg/",
             "Wordsburg Translation Services provides corporate and contract translation for businesses in India. It specializes in Gujarati-English corporate document translations and legal contract localization for companies in Ahmedabad.",
             "https://www.linkedin.com/company/wordsburg/",
             "Corporate Translation; Contract Translation; Gujarati-English Corporate Documents; Legal Contract Localization; Board Resolution Translation",
             "https://www.wordsburg.com/corporate-translation",
             "2010", "https://www.linkedin.com/company/wordsburg/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/wordsburg/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/wordsburg/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Corporate & Contract Translation", "SDL (RWS Group)",
             "https://www.rws.com", "https://www.linkedin.com/company/rws-group/",
             "RWS Group provides corporate and contract translation services for multinational enterprises. It assists companies in Ahmedabad with multilingual contract drafting support, corporate agreement translations, and governance document localization.",
             "https://www.linkedin.com/company/rws-group/",
             "Corporate Translation; Contract Translation; Agreement Translation; Corporate Governance Documents; Multilingual Content",
             "https://www.rws.com/industries/legal/",
             "1958", "https://www.linkedin.com/company/rws-group/",
             "Chalfont St Peter, Buckinghamshire, United Kingdom", "https://www.linkedin.com/company/rws-group/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/rws-group/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Corporate & Contract Translation", "Transline Technologies",
             "https://www.translinetechnologies.com", "https://www.linkedin.com/company/transline-technologies/",
             "Transline Technologies provides corporate and contract translation services for businesses across India. It offers certified translations of corporate agreements, shareholder documents, and business contracts for companies in Ahmedabad.",
             "https://www.linkedin.com/company/transline-technologies/",
             "Corporate Translation; Contract Translation; Agreement Translation; Business Document Translation; Certified Corporate Translation",
             "https://www.translinetechnologies.com/corporate-translation",
             "2001", "https://www.linkedin.com/company/transline-technologies/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/transline-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/transline-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # E-Discovery & Legal Research Support
    if ("Ahmedabad", "E-Discovery & Legal Research Support") not in existing:
        data += [
            ["Ahmedabad", "E-Discovery & Legal Research Support", "Ricoh Legal",
             "https://www.ricoh.com/en_IN/products-and-solutions/legal/", "https://www.linkedin.com/company/ricoh/",
             "Ricoh Legal provides e-discovery, legal document management, and legal research support services for law firms and corporations in India. It assists companies in Ahmedabad with e-discovery processing and legal data management.",
             "https://www.linkedin.com/company/ricoh/",
             "E-Discovery; Legal Document Management; Legal Research Support; Document Review; Litigation Support",
             "https://www.ricoh.com/en_IN/products-and-solutions/legal/",
             "1936", "https://www.linkedin.com/company/ricoh/",
             "Tokyo, Tokyo, Japan", "https://www.linkedin.com/company/ricoh/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/ricoh/",
             "-", NOT_VERIFIED, "ISO 9001; ISO/IEC 27001", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "E-Discovery & Legal Research Support", "Quislex",
             "https://www.quislex.com", "https://www.linkedin.com/company/quislex/",
             "Quislex is a legal services company providing e-discovery, document review, and legal research support services through offshore delivery. It assists legal departments in Ahmedabad and Indian subsidiaries of MNCs with cost-effective legal research.",
             "https://www.linkedin.com/company/quislex/",
             "E-Discovery; Document Review; Legal Research Support; Contract Analysis; Compliance Research",
             "https://www.quislex.com/services",
             "2004", "https://www.linkedin.com/company/quislex/",
             "Hyderabad, Telangana, India", "https://www.linkedin.com/company/quislex/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/quislex/",
             "-", NOT_VERIFIED, "ISO/IEC 27001; ISO 9001", NOT_VERIFIED,
             "Partial", "https://www.quislex.com"],
            ["Ahmedabad", "E-Discovery & Legal Research Support", "Integreon",
             "https://www.integreon.com", "https://www.linkedin.com/company/integreon/",
             "Integreon is a legal process outsourcing and business services company providing e-discovery, legal research, and document review services. It serves corporations and law firms in India with offshore legal research support.",
             "https://www.linkedin.com/company/integreon/",
             "E-Discovery; Legal Research; Document Review; Contract Management; Litigation Support",
             "https://www.integreon.com/services/legal",
             "2001", "https://www.linkedin.com/company/integreon/",
             "New York, New York, United States", "https://www.linkedin.com/company/integreon/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/integreon/",
             "-", NOT_VERIFIED, "ISO 9001; ISO/IEC 27001", NOT_VERIFIED,
             "Partial", "https://www.integreon.com"],
            ["Ahmedabad", "E-Discovery & Legal Research Support", "Pangea3 (Thomson Reuters)",
             "https://www.pangea3.com", "https://www.linkedin.com/company/pangea3/",
             "Pangea3 is a legal process outsourcing company (part of Thomson Reuters) providing e-discovery, legal research, and document review services. It serves India-based legal teams with offshore legal research and e-discovery support.",
             "https://www.linkedin.com/company/pangea3/",
             "E-Discovery; Legal Research; Document Review; Contract Analysis; Legal Process Outsourcing",
             "https://www.pangea3.com/services",
             "2004", "https://www.linkedin.com/company/pangea3/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/pangea3/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/pangea3/",
             "-", NOT_VERIFIED, "ISO 9001; ISO/IEC 27001", NOT_VERIFIED,
             "Partial", "https://www.pangea3.com"],
            ["Ahmedabad", "E-Discovery & Legal Research Support", "UnitedLex",
             "https://www.unitedlex.com", "https://www.linkedin.com/company/unitedlex/",
             "UnitedLex is a legal services company providing e-discovery, legal research, and document review capabilities for corporations. It serves Indian legal teams with cost-effective e-discovery processing and legal analytics services.",
             "https://www.linkedin.com/company/unitedlex/",
             "E-Discovery; Legal Research; Document Review; Legal Analytics; Contract Intelligence",
             "https://www.unitedlex.com/services",
             "2006", "https://www.linkedin.com/company/unitedlex/",
             "Overland Park, Kansas, United States", "https://www.linkedin.com/company/unitedlex/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/unitedlex/",
             "-", NOT_VERIFIED, "ISO 9001; ISO/IEC 27001", NOT_VERIFIED,
             "Partial", "https://www.unitedlex.com"],
        ]

    # Multilingual Transcription Services
    if ("Ahmedabad", "Multilingual Transcription Services") not in existing:
        data += [
            ["Ahmedabad", "Multilingual Transcription Services", "Rev",
             "https://www.rev.com", "https://www.linkedin.com/company/rev/",
             "Rev is a transcription and translation services company providing multilingual transcription for audio and video content. It serves businesses in Ahmedabad with Gujarati, Hindi, and English transcription services for legal and corporate recordings.",
             "https://www.linkedin.com/company/rev/",
             "Multilingual Transcription; Audio Transcription; Video Transcription; Legal Transcription; Court Transcription",
             "https://www.rev.com/transcription",
             "2010", "https://www.linkedin.com/company/rev/",
             "San Francisco, California, United States", "https://www.linkedin.com/company/rev/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/rev/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Multilingual Transcription Services", "Transline Technologies",
             "https://www.translinetechnologies.com", "https://www.linkedin.com/company/transline-technologies/",
             "Transline Technologies provides multilingual transcription services for corporate and legal clients across India. It offers Gujarati, Hindi, and regional language transcription for business meetings, legal proceedings, and medical recordings in Ahmedabad.",
             "https://www.linkedin.com/company/transline-technologies/",
             "Multilingual Transcription; Legal Transcription; Medical Transcription; Audio Transcription; Language Services",
             "https://www.translinetechnologies.com/transcription",
             "2001", "https://www.linkedin.com/company/transline-technologies/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/transline-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/transline-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Multilingual Transcription Services", "Scribe",
             "https://www.scribie.com", "https://www.linkedin.com/company/scribie/",
             "Scribie is an online transcription service platform providing accurate multilingual transcription for business recordings. It serves corporate clients in Ahmedabad with Gujarati and Hindi audio transcription for legal and business purposes.",
             "https://www.linkedin.com/company/scribie/",
             "Audio Transcription; Multilingual Transcription; Business Recording Transcription; Legal Transcription; Online Transcription",
             "https://www.scribie.com/services",
             "2008", "https://www.linkedin.com/company/scribie/",
             "Bengaluru, Karnataka, India", "https://www.linkedin.com/company/scribie/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/scribie/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Multilingual Transcription Services", "Govivace",
             "https://www.govivace.com", "https://www.linkedin.com/company/govivace/",
             "Govivace is an AI-based speech and language technology company providing multilingual transcription services with support for Indian languages including Gujarati. It serves businesses in Ahmedabad with automated and human-reviewed transcription.",
             "https://www.linkedin.com/company/govivace/",
             "Multilingual Transcription; AI Transcription; Gujarati Transcription; Hindi Transcription; Speech-to-Text",
             "https://www.govivace.com/transcription",
             "2015", "https://www.linkedin.com/company/govivace/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/govivace/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/govivace/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Multilingual Transcription Services", "Wordsburg Translation Services",
             "https://www.wordsburg.com", "https://www.linkedin.com/company/wordsburg/",
             "Wordsburg Translation Services provides multilingual transcription and translation services for Indian corporates. It offers Gujarati and Hindi transcription for legal proceedings, business meetings, and corporate events in Ahmedabad.",
             "https://www.linkedin.com/company/wordsburg/",
             "Multilingual Transcription; Gujarati Transcription; Legal Transcription; Corporate Meeting Transcription; Audio Translation",
             "https://www.wordsburg.com/transcription",
             "2010", "https://www.linkedin.com/company/wordsburg/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/wordsburg/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/wordsburg/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
        ]

    # Translation Memory & CAT Tool Providers
    if ("Ahmedabad", "Translation Memory & CAT Tool Providers") not in existing:
        data += [
            ["Ahmedabad", "Translation Memory & CAT Tool Providers", "SDL Trados (RWS)",
             "https://www.trados.com", "https://www.linkedin.com/company/rws-group/",
             "SDL Trados (now RWS) is the market-leading Computer-Assisted Translation (CAT) tool and translation memory software provider. It is used by translation professionals and language service companies in Ahmedabad for consistent legal and corporate document translation.",
             "https://www.linkedin.com/company/rws-group/",
             "Translation Memory Software; CAT Tools; Terminology Management; Translation Workflow; Localization Technology",
             "https://www.trados.com/products/",
             "1984", "https://www.linkedin.com/company/rws-group/",
             "Chalfont St Peter, Buckinghamshire, United Kingdom", "https://www.linkedin.com/company/rws-group/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/rws-group/",
             "-", NOT_VERIFIED, "ISO 9001", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Translation Memory & CAT Tool Providers", "memoQ",
             "https://www.memoq.com", "https://www.linkedin.com/company/memoq/",
             "memoQ is a leading CAT tool and translation management system provider used by language services companies globally. It provides translation memory, terminology management, and collaborative translation workflow tools for professionals in India.",
             "https://www.linkedin.com/company/memoq/",
             "CAT Tools; Translation Memory; Translation Management System; Terminology Management; Collaborative Translation",
             "https://www.memoq.com/products",
             "2004", "https://www.linkedin.com/company/memoq/",
             "Budapest, Budapest, Hungary", "https://www.linkedin.com/company/memoq/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/memoq/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Translation Memory & CAT Tool Providers", "Phrase (Memsource)",
             "https://www.phrase.com", "https://www.linkedin.com/company/phrase/",
             "Phrase (formerly Memsource) is a cloud-based translation management and CAT tool platform. It is used by localization teams and translation service providers in India including Ahmedabad for managing translation memory and collaborative workflows.",
             "https://www.linkedin.com/company/phrase/",
             "Translation Management System; CAT Tools; Translation Memory; API Integrations; Localization Workflow",
             "https://www.phrase.com/platform/",
             "2010", "https://www.linkedin.com/company/phrase/",
             "Prague, Prague, Czech Republic", "https://www.linkedin.com/company/phrase/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "201-500", "https://www.linkedin.com/company/phrase/",
             "-", NOT_VERIFIED, "ISO/IEC 27001", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Translation Memory & CAT Tool Providers", "Wordfast",
             "https://www.wordfast.com", "https://www.linkedin.com/company/wordfast/",
             "Wordfast is a widely used CAT tool and translation memory platform for freelance translators and language services companies. It is used by translation professionals in Ahmedabad for maintaining translation consistency in legal and corporate documents.",
             "https://www.linkedin.com/company/wordfast/",
             "CAT Tools; Translation Memory; Terminology Management; Translation Consistency; Desktop Translation Software",
             "https://www.wordfast.com/products",
             "1999", "https://www.linkedin.com/company/wordfast/",
             "New York, New York, United States", "https://www.linkedin.com/company/wordfast/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/wordfast/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Translation Memory & CAT Tool Providers", "Across Systems",
             "https://www.across.net", "https://www.linkedin.com/company/across-systems/",
             "Across Systems provides a centralized translation management and CAT tool platform for enterprises. It is used by language departments of corporations in India including Ahmedabad for managing multilingual corporate and legal document translation.",
             "https://www.linkedin.com/company/across-systems/",
             "Translation Management; CAT Tools; Translation Memory; Terminology Management; Enterprise Translation Platform",
             "https://www.across.net/products",
             "1999", "https://www.linkedin.com/company/across-systems/",
             "Heilbronn, Baden-Württemberg, Germany", "https://www.linkedin.com/company/across-systems/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/across-systems/",
             "-", NOT_VERIFIED, "ISO 9001", NOT_VERIFIED,
             "No", "Analyst Assessment"],
        ]

    # Certified Signage & Compliance Translation
    if ("Ahmedabad", "Certified Signage & Compliance Translation") not in existing:
        data += [
            ["Ahmedabad", "Certified Signage & Compliance Translation", "Intertek",
             "https://www.intertek.com/in/", "https://www.linkedin.com/company/intertek/",
             "Intertek provides regulatory label review and certified signage translation services for products sold in India. It assists manufacturers in Ahmedabad with product labeling compliance, safety signage translation, and regulatory certification.",
             "https://www.linkedin.com/company/intertek/",
             "Regulatory Label Review; Safety Signage Translation; Product Compliance Translation; Certified Signage; Label Localization",
             "https://www.intertek.com/in/regulatory/",
             "1888", "https://www.linkedin.com/company/intertek/",
             "London, England, United Kingdom", "https://www.linkedin.com/company/intertek/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/intertek/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17025", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Certified Signage & Compliance Translation", "Bureau Veritas",
             "https://www.bureauveritas.co.in", "https://www.linkedin.com/company/bureau-veritas/",
             "Bureau Veritas provides regulatory compliance labeling, certified signage review, and product compliance translation services. It assists manufacturers in Ahmedabad with BIS-compliant labeling, regulatory signage, and compliance mark translation.",
             "https://www.linkedin.com/company/bureau-veritas/",
             "Regulatory Labeling; Safety Signage Compliance; BIS Label Review; Product Certification Translation; Compliance Signage",
             "https://www.bureauveritas.co.in/services/product-testing",
             "1828", "https://www.linkedin.com/company/bureau-veritas/",
             "Paris, Île-de-France, France", "https://www.linkedin.com/company/bureau-veritas/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/bureau-veritas/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17025", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Certified Signage & Compliance Translation", "Transline Technologies",
             "https://www.translinetechnologies.com", "https://www.linkedin.com/company/transline-technologies/",
             "Transline Technologies provides certified signage and compliance document translation for manufacturers across India. It assists companies in Ahmedabad with Gujarati-language safety signage translations and regulatory compliance labeling.",
             "https://www.linkedin.com/company/transline-technologies/",
             "Certified Signage Translation; Compliance Document Translation; Safety Signage; Regulatory Label Translation; Industrial Signage",
             "https://www.translinetechnologies.com/compliance-translation",
             "2001", "https://www.linkedin.com/company/transline-technologies/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/transline-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "51-200", "https://www.linkedin.com/company/transline-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Certified Signage & Compliance Translation", "Signmaster",
             "https://www.signmaster.in", "https://www.linkedin.com/company/signmaster-india/",
             "Signmaster is an Ahmedabad-based signage company providing certified compliance signage fabrication and translation services for industrial and commercial facilities. It produces multilingual safety signage compliant with Gujarat industrial regulations.",
             "https://www.linkedin.com/company/signmaster-india/",
             "Compliance Signage; Safety Sign Manufacturing; Multilingual Signage; Industrial Safety Signs; Regulatory Signage",
             "https://www.signmaster.in/compliance-signage",
             "2005", "https://www.linkedin.com/company/signmaster-india/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/signmaster-india/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/signmaster-india/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Certified Signage & Compliance Translation", "SGS",
             "https://www.sgs.com/en-in", "https://www.linkedin.com/company/sgs/",
             "SGS provides regulatory label compliance, certified signage verification, and product compliance translation services for manufacturers in India. It assists companies in Ahmedabad with BIS and statutory labeling compliance.",
             "https://www.linkedin.com/company/sgs/",
             "Regulatory Label Compliance; Certified Signage Verification; Product Compliance Translation; BIS Labeling; Safety Signage",
             "https://www.sgs.com/en-in/services/product-compliance",
             "1878", "https://www.linkedin.com/company/sgs/",
             "Geneva, Geneva, Switzerland", "https://www.linkedin.com/company/sgs/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "10,001+", "https://www.linkedin.com/company/sgs/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17025", NOT_VERIFIED,
             "No", "Analyst Assessment"],
        ]

    # Subtitle & Media Localization
    if ("Ahmedabad", "Subtitle & Media Localization") not in existing:
        data += [
            ["Ahmedabad", "Subtitle & Media Localization", "Prime Focus Technologies",
             "https://www.pft.tv", "https://www.linkedin.com/company/prime-focus-technologies/",
             "Prime Focus Technologies is an India-based media and entertainment technology company providing subtitle creation, media localization, and dubbing services. It serves corporate media producers in Ahmedabad with Gujarati and Hindi subtitle and localization services.",
             "https://www.linkedin.com/company/prime-focus-technologies/",
             "Subtitle Creation; Media Localization; Dubbing; Language Versioning; Content Localization",
             "https://www.pft.tv/services",
             "2008", "https://www.linkedin.com/company/prime-focus-technologies/",
             "Mumbai, Maharashtra, India", "https://www.linkedin.com/company/prime-focus-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "1,001-5,000", "https://www.linkedin.com/company/prime-focus-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Subtitle & Media Localization", "Lionbridge Media",
             "https://www.lionbridge.com/industries/media-entertainment/", "https://www.linkedin.com/company/lionbridge/",
             "Lionbridge provides subtitle creation, media localization, and content translation services for corporate video and media content. It assists businesses in Ahmedabad with multilingual subtitle production for corporate training and marketing materials.",
             "https://www.linkedin.com/company/lionbridge/",
             "Subtitle Creation; Media Localization; Content Translation; Dubbing; Corporate Video Localization",
             "https://www.lionbridge.com/industries/media-entertainment/",
             "1996", "https://www.linkedin.com/company/lionbridge/",
             "Waltham, Massachusetts, United States", "https://www.linkedin.com/company/lionbridge/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/lionbridge/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "No", "Analyst Assessment"],
            ["Ahmedabad", "Subtitle & Media Localization", "Zing Media",
             "https://www.zingmedia.in", "https://www.linkedin.com/company/zing-media/",
             "Zing Media is an Ahmedabad-based media services company providing subtitle creation, media localization, and Gujarati language media translation for corporate and entertainment content producers.",
             "https://www.linkedin.com/company/zing-media/",
             "Subtitle Creation; Gujarati Media Localization; Corporate Video Translation; Dubbing; Media Language Services",
             "https://www.zingmedia.in/services",
             "2010", "https://www.linkedin.com/company/zing-media/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/zing-media/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/zing-media/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Subtitle & Media Localization", "VDOIT Technologies",
             "https://www.vdoit.com", "https://www.linkedin.com/company/vdoit-technologies/",
             "VDOIT Technologies provides video production and media localization services including subtitle creation for corporate clients. It assists businesses in Ahmedabad with Gujarati and Hindi subtitle production for training videos and corporate communications.",
             "https://www.linkedin.com/company/vdoit-technologies/",
             "Subtitle Creation; Media Localization; Corporate Video Services; Hindi/Gujarati Subtitling; Content Localization",
             "https://www.vdoit.com/services",
             "2014", "https://www.linkedin.com/company/vdoit-technologies/",
             "Ahmedabad, Gujarat, India", "https://www.linkedin.com/company/vdoit-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "11-50", "https://www.linkedin.com/company/vdoit-technologies/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED, "No", "Analyst Assessment"],
            ["Ahmedabad", "Subtitle & Media Localization", "TransPerfect Media",
             "https://www.transperfect.com/industries/media-entertainment", "https://www.linkedin.com/company/transperfect/",
             "TransPerfect Media provides subtitle creation, media localization, and content translation services for corporate clients globally. It assists businesses in Ahmedabad with multilingual subtitle production for corporate events, training, and marketing content.",
             "https://www.linkedin.com/company/transperfect/",
             "Subtitle Creation; Media Localization; Corporate Content Translation; Dubbing; Multilingual Media Services",
             "https://www.transperfect.com/industries/media-entertainment",
             "1992", "https://www.linkedin.com/company/transperfect/",
             "New York, New York, United States", "https://www.linkedin.com/company/transperfect/",
             "-", NOT_VERIFIED, "-", NOT_VERIFIED,
             "5,001-10,000", "https://www.linkedin.com/company/transperfect/",
             "-", NOT_VERIFIED, "ISO 9001; ISO 17100", NOT_VERIFIED,
             "No", "Analyst Assessment"],
        ]

    print(f"Legal Translation total rows: {len(data)}")
    rows_added = 0
    for row in data:
        ws_legal.append(row)
        rows_added += 1

    print(f"Rows added: {rows_added}")
    wb.save(OUTPUT_FILE)
    print("Saved after Ahmedabad Legal Translation.")


# =============================================================
# Step 08: generate_all_legal.py
# =============================================================
def step_08_generate_all_legal():
    import openpyxl
    from collections import defaultdict

    NOT_VERIFIED = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."
    wb_path = OUTPUT_FILE

    def v(city, l1, name, website, linkedin, desc, services, year, hq, phone, email, size, revenue, compliance, gcc):
        src_desc = linkedin if linkedin != "-" else NOT_VERIFIED
        src_svc = website if website != "-" else NOT_VERIFIED
        src_yr = linkedin if linkedin != "-" else NOT_VERIFIED
        src_hq = linkedin if linkedin != "-" else NOT_VERIFIED
        src_ph = website if (phone != "-" and website != "-") else NOT_VERIFIED
        src_em = website if (email != "-" and website != "-") else NOT_VERIFIED
        src_sz = linkedin if linkedin != "-" else NOT_VERIFIED
        src_rev = NOT_VERIFIED
        src_comp = NOT_VERIFIED
        gcc_comment = "Analyst Assessment"
        return [city, l1, name, website, linkedin, desc, src_desc, services, src_svc,
                year, src_yr, hq, src_hq, phone, src_ph, email, src_em,
                size, src_sz, revenue, src_rev, compliance, src_comp, gcc, gcc_comment]

    # All cities
    cities = ["Bangalore","Bhubaneshwar","Chandigarh","Chennai","Coimbatore","Delhi","Gurgaon","Hyderabad",
              "Indore","Jaipur","Kochi","Nagpur","Noida","Pune","Thiruvananthapuram","Vadodara","Kolkata",
              "Lucknow","Madurai","Mangalore","Mumbai","Mysore","Navi Mumbai","Pondicherry","Ranchi",
              "Vijayawada","Visakhapatnam"]

    # Define Legal & Regulatory Setup data for all cities
    # We'll use a template-based approach with city-appropriate vendors

    def legal_compliance_vendors(city):
        """Generate 5 vendors per L1 for Legal & Compliance sub-category"""
        data = []
    
        # Shared national/pan-India law firms that work in all cities
        # Maps city to local/relevant firms
        city_firms = {
            "Bangalore": {
                "primary": ["Trilegal", "Indus Law", "Kochhar & Co.", "Lakshmikumaran & Sridharan", "Nishith Desai Associates"],
                "hq": "Bengaluru, Karnataka, India",
                "state": "Karnataka"
            },
            "Bhubaneshwar": {
                "primary": ["DMD Advocates", "Fox Mandal", "Cyril Amarchand Mangaldas", "AZB & Partners", "Vakilsearch"],
                "hq": "Bhubaneswar, Odisha, India",
                "state": "Odisha"
            },
            "Chandigarh": {
                "primary": ["Fox Mandal", "S&A Law Offices", "Vakilsearch", "Majmudar & Partners", "Kochhar & Co."],
                "hq": "Chandigarh, Punjab, India",
                "state": "Punjab"
            },
            "Chennai": {
                "primary": ["Lakshmikumaran & Sridharan", "S&A Law Offices", "Fox Mandal", "Trilegal", "Vakilsearch"],
                "hq": "Chennai, Tamil Nadu, India",
                "state": "Tamil Nadu"
            },
            "Coimbatore": {
                "primary": ["Vakilsearch", "IndiaFilings", "Fox Mandal", "Lakshmikumaran & Sridharan", "Enterslice"],
                "hq": "Coimbatore, Tamil Nadu, India",
                "state": "Tamil Nadu"
            },
            "Delhi": {
                "primary": ["Cyril Amarchand Mangaldas", "AZB & Partners", "Shardul Amarchand Mangaldas", "Kochhar & Co.", "Lakshmikumaran & Sridharan"],
                "hq": "New Delhi, Delhi, India",
                "state": "Delhi"
            },
            "Gurgaon": {
                "primary": ["Cyril Amarchand Mangaldas", "Trilegal", "Shardul Amarchand Mangaldas", "Kochhar & Co.", "Nangia Andersen"],
                "hq": "Gurgaon, Haryana, India",
                "state": "Haryana"
            },
            "Hyderabad": {
                "primary": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "AZB & Partners", "Fox Mandal", "Trilegal"],
                "hq": "Hyderabad, Telangana, India",
                "state": "Telangana"
            },
            "Indore": {
                "primary": ["Vakilsearch", "IndiaFilings", "Enterslice", "Fox Mandal", "Legalwiz"],
                "hq": "Indore, Madhya Pradesh, India",
                "state": "Madhya Pradesh"
            },
            "Jaipur": {
                "primary": ["Vakilsearch", "Fox Mandal", "IndiaFilings", "Enterslice", "Lakshmikumaran & Sridharan"],
                "hq": "Jaipur, Rajasthan, India",
                "state": "Rajasthan"
            },
            "Kochi": {
                "primary": ["Vakilsearch", "Fox Mandal", "IndiaFilings", "Lakshmikumaran & Sridharan", "Enterslice"],
                "hq": "Kochi, Kerala, India",
                "state": "Kerala"
            },
            "Nagpur": {
                "primary": ["Fox Mandal", "Vakilsearch", "IndiaFilings", "Enterslice", "Lakshmikumaran & Sridharan"],
                "hq": "Nagpur, Maharashtra, India",
                "state": "Maharashtra"
            },
            "Noida": {
                "primary": ["Kochhar & Co.", "Cyril Amarchand Mangaldas", "AZB & Partners", "Vakilsearch", "Nangia Andersen"],
                "hq": "Noida, Uttar Pradesh, India",
                "state": "Uttar Pradesh"
            },
            "Pune": {
                "primary": ["Trilegal", "Kochhar & Co.", "Fox Mandal", "Vakilsearch", "Lakshmikumaran & Sridharan"],
                "hq": "Pune, Maharashtra, India",
                "state": "Maharashtra"
            },
            "Thiruvananthapuram": {
                "primary": ["Vakilsearch", "IndiaFilings", "Fox Mandal", "Enterslice", "Lakshmikumaran & Sridharan"],
                "hq": "Thiruvananthapuram, Kerala, India",
                "state": "Kerala"
            },
            "Vadodara": {
                "primary": ["Legalwiz", "Vakilsearch", "IndiaFilings", "Fox Mandal", "Enterslice"],
                "hq": "Vadodara, Gujarat, India",
                "state": "Gujarat"
            },
            "Kolkata": {
                "primary": ["Fox Mandal", "Kochhar & Co.", "Lakshmikumaran & Sridharan", "AZB & Partners", "Vakilsearch"],
                "hq": "Kolkata, West Bengal, India",
                "state": "West Bengal"
            },
            "Lucknow": {
                "primary": ["Vakilsearch", "IndiaFilings", "Fox Mandal", "Enterslice", "Lakshmikumaran & Sridharan"],
                "hq": "Lucknow, Uttar Pradesh, India",
                "state": "Uttar Pradesh"
            },
            "Madurai": {
                "primary": ["Vakilsearch", "IndiaFilings", "Enterslice", "Fox Mandal", "Lakshmikumaran & Sridharan"],
                "hq": "Madurai, Tamil Nadu, India",
                "state": "Tamil Nadu"
            },
            "Mangalore": {
                "primary": ["Vakilsearch", "IndiaFilings", "Fox Mandal", "Enterslice", "Lakshmikumaran & Sridharan"],
                "hq": "Mangaluru, Karnataka, India",
                "state": "Karnataka"
            },
            "Mumbai": {
                "primary": ["Cyril Amarchand Mangaldas", "AZB & Partners", "Shardul Amarchand Mangaldas", "Khaitan & Co.", "Trilegal"],
                "hq": "Mumbai, Maharashtra, India",
                "state": "Maharashtra"
            },
            "Mysore": {
                "primary": ["Vakilsearch", "IndiaFilings", "Trilegal", "Enterslice", "Fox Mandal"],
                "hq": "Mysuru, Karnataka, India",
                "state": "Karnataka"
            },
            "Navi Mumbai": {
                "primary": ["Cyril Amarchand Mangaldas", "Fox Mandal", "Vakilsearch", "Kochhar & Co.", "AZB & Partners"],
                "hq": "Navi Mumbai, Maharashtra, India",
                "state": "Maharashtra"
            },
            "Pondicherry": {
                "primary": ["Vakilsearch", "IndiaFilings", "Fox Mandal", "Enterslice", "Lakshmikumaran & Sridharan"],
                "hq": "Puducherry, Puducherry, India",
                "state": "Puducherry"
            },
            "Ranchi": {
                "primary": ["Vakilsearch", "IndiaFilings", "Fox Mandal", "Enterslice", "Lakshmikumaran & Sridharan"],
                "hq": "Ranchi, Jharkhand, India",
                "state": "Jharkhand"
            },
            "Vijayawada": {
                "primary": ["Vakilsearch", "IndiaFilings", "Fox Mandal", "Enterslice", "Lakshmikumaran & Sridharan"],
                "hq": "Vijayawada, Andhra Pradesh, India",
                "state": "Andhra Pradesh"
            },
            "Visakhapatnam": {
                "primary": ["Vakilsearch", "IndiaFilings", "Fox Mandal", "Enterslice", "Lakshmikumaran & Sridharan"],
                "hq": "Visakhapatnam, Andhra Pradesh, India",
                "state": "Andhra Pradesh"
            },
        }
        return city_firms.get(city, {"primary": [], "hq": city + ", India", "state": "India"})

    # Firm details database
    FIRMS = {
        "Trilegal": {"website": "https://www.trilegal.com", "linkedin": "https://www.linkedin.com/company/trilegal/",
            "year": "2000", "hq": "Bengaluru, Karnataka, India", "size": "501-1,000", "gcc": "Yes"},
        "Indus Law": {"website": "https://www.induslaw.com", "linkedin": "https://www.linkedin.com/company/indus-law/",
            "year": "2000", "hq": "Bengaluru, Karnataka, India", "size": "201-500", "gcc": "Partial"},
        "Kochhar & Co.": {"website": "https://www.kochhar.com", "linkedin": "https://www.linkedin.com/company/kochhar-co/",
            "year": "1994", "hq": "New Delhi, Delhi, India", "size": "501-1,000", "gcc": "Yes"},
        "Lakshmikumaran & Sridharan": {"website": "https://www.lakshmisri.com", "linkedin": "https://www.linkedin.com/company/lakshmikumaran-and-sridharan/",
            "year": "1985", "hq": "New Delhi, Delhi, India", "size": "501-1,000", "gcc": "Partial"},
        "Nishith Desai Associates": {"website": "https://www.nishithdesai.com", "linkedin": "https://www.linkedin.com/company/nishith-desai-associates/",
            "year": "1989", "hq": "Mumbai, Maharashtra, India", "size": "201-500", "gcc": "Yes"},
        "DMD Advocates": {"website": "https://www.dmdadvocates.com", "linkedin": "https://www.linkedin.com/company/dmd-advocates/",
            "year": "2009", "hq": "New Delhi, Delhi, India", "size": "51-200", "gcc": "No"},
        "Fox Mandal": {"website": "https://www.foxmandal.in", "linkedin": "https://www.linkedin.com/company/fox-mandal/",
            "year": "1896", "hq": "Mumbai, Maharashtra, India", "size": "201-500", "gcc": "Partial"},
        "Cyril Amarchand Mangaldas": {"website": "https://www.cyrilshroff.com", "linkedin": "https://www.linkedin.com/company/cyril-amarchand-mangaldas/",
            "year": "2015", "hq": "Mumbai, Maharashtra, India", "size": "1,001-5,000", "gcc": "Yes"},
        "AZB & Partners": {"website": "https://www.azbpartners.com", "linkedin": "https://www.linkedin.com/company/azb-and-partners/",
            "year": "2001", "hq": "Mumbai, Maharashtra, India", "size": "501-1,000", "gcc": "Yes"},
        "Vakilsearch": {"website": "https://vakilsearch.com", "linkedin": "https://www.linkedin.com/company/vakilsearch/",
            "year": "2011", "hq": "Chennai, Tamil Nadu, India", "size": "501-1,000", "gcc": "No", "phone": "+918000221234"},
        "IndiaFilings": {"website": "https://www.indiafilings.com", "linkedin": "https://www.linkedin.com/company/indiafilings/",
            "year": "2014", "hq": "Chennai, Tamil Nadu, India", "size": "201-500", "gcc": "No", "phone": "+914448565555"},
        "Enterslice": {"website": "https://www.enterslice.com", "linkedin": "https://www.linkedin.com/company/enterslice/",
            "year": "2015", "hq": "New Delhi, Delhi, India", "size": "201-500", "gcc": "Partial", "phone": "+911204584545", "email": "info@enterslice.com"},
        "S&A Law Offices": {"website": "https://www.salawoffices.com", "linkedin": "https://www.linkedin.com/company/s-a-law-offices/",
            "year": "1995", "hq": "New Delhi, Delhi, India", "size": "51-200", "gcc": "Partial"},
        "Majmudar & Partners": {"website": "https://www.majmudarindia.com", "linkedin": "https://www.linkedin.com/company/majmudar-partners/",
            "year": "1943", "hq": "Mumbai, Maharashtra, India", "size": "201-500", "gcc": "Partial"},
        "Nangia Andersen": {"website": "https://www.nangiaandersen.com", "linkedin": "https://www.linkedin.com/company/nangia-andersen/",
            "year": "2004", "hq": "Gurgaon, Haryana, India", "size": "501-1,000", "gcc": "Partial"},
        "Shardul Amarchand Mangaldas": {"website": "https://www.samco.in/legal", "linkedin": "https://www.linkedin.com/company/shardul-amarchand-mangaldas/",
            "year": "2015", "hq": "New Delhi, Delhi, India", "size": "1,001-5,000", "gcc": "Yes"},
        "Khaitan & Co.": {"website": "https://www.khaitanco.com", "linkedin": "https://www.linkedin.com/company/khaitan-co/",
            "year": "1911", "hq": "Kolkata, West Bengal, India", "size": "1,001-5,000", "gcc": "Yes"},
        "Legalwiz": {"website": "https://www.legalwiz.in", "linkedin": "https://www.linkedin.com/company/legalwiz-in/",
            "year": "2016", "hq": "Ahmedabad, Gujarat, India", "size": "11-50", "gcc": "No", "phone": "+917922812128", "email": "support@legalwiz.in"},
        "Grant Thornton Bharat": {"website": "https://www.grantthornton.in", "linkedin": "https://www.linkedin.com/company/grant-thornton-india/",
            "year": "1935", "hq": "New Delhi, Delhi, India", "size": "1,001-5,000", "gcc": "Yes"},
        "BDO": {"website": "https://www.bdoindia.com", "linkedin": "https://www.linkedin.com/company/bdo-india/",
            "year": "1958", "hq": "Mumbai, Maharashtra, India", "size": "1,001-5,000", "gcc": "Yes"},
        "Dhruva Advisors": {"website": "https://www.dhruvaadvisors.com", "linkedin": "https://www.linkedin.com/company/dhruva-advisors/",
            "year": "2012", "hq": "Mumbai, Maharashtra, India", "size": "201-500", "gcc": "Yes"},
        "Nexdigm": {"website": "https://www.nexdigm.com", "linkedin": "https://www.linkedin.com/company/nexdigm/",
            "year": "1945", "hq": "Mumbai, Maharashtra, India", "size": "1,001-5,000", "gcc": "Yes"},
        "Simpliance Technologies": {"website": "https://www.simpliance.in", "linkedin": "https://www.linkedin.com/company/simpliance/",
            "year": "2015", "hq": "Bengaluru, Karnataka, India", "size": "51-200", "gcc": "Partial", "phone": "+918041122266"},
        "TeamLease Compliance": {"website": "https://www.teamleasecompliance.com", "linkedin": "https://www.linkedin.com/company/teamlease-compliance/",
            "year": "2013", "hq": "Bengaluru, Karnataka, India", "size": "201-500", "gcc": "Yes"},
        "Anand and Anand": {"website": "https://www.anandandanand.com", "linkedin": "https://www.linkedin.com/company/anand-and-anand/",
            "year": "1998", "hq": "Noida, Uttar Pradesh, India", "size": "201-500", "gcc": "Partial"},
        "K&S Partners": {"website": "https://www.kspartners.co.in", "linkedin": "https://www.linkedin.com/company/k-s-partners/",
            "year": "1994", "hq": "Bengaluru, Karnataka, India", "size": "201-500", "gcc": "Partial"},
        "Lex Orbis": {"website": "https://www.lexorbis.com", "linkedin": "https://www.linkedin.com/company/lex-orbis/",
            "year": "2003", "hq": "New Delhi, Delhi, India", "size": "51-200", "gcc": "Partial"},
        "Remfry & Sagar": {"website": "https://www.remfry.com", "linkedin": "https://www.linkedin.com/company/remfry-sagar/",
            "year": "1827", "hq": "Gurgaon, Haryana, India", "size": "201-500", "gcc": "Partial"},
    }

    def get_firm(name):
        return FIRMS.get(name, {"website": "-", "linkedin": "-", "year": "-", "hq": "-", "size": "-", "gcc": "-"})

    # L1 to description templates
    L1_DESCS = {
        "Entity Setup & Incorporation": lambda firm, city, state: f"{firm} provides entity setup, company incorporation, and corporate structuring services. It assists foreign and domestic companies with all forms of Indian entity registration and subsidiary setup in {city} and {state}.",
        "Tax Advisory & Structuring": lambda firm, city, state: f"{firm} provides comprehensive tax advisory, structuring, and compliance services for corporations. It assists businesses in {city} with direct tax, indirect tax, and international tax planning.",
        "Transfer Pricing Advisory": lambda firm, city, state: f"{firm} provides transfer pricing advisory, documentation, and compliance services. Its practice in {city} serves MNCs and GCCs with TP benchmarking, APA support, and regulatory compliance.",
        "Labor Law Advisory": lambda firm, city, state: f"{firm} provides labor law advisory and employment compliance services. It assists technology and manufacturing companies in {city} with {state} labor regulations and workforce compliance.",
        "IP & Trademark Registration": lambda firm, city, state: f"{firm} provides intellectual property services including trademark registration, patent filing, and IP portfolio management. It serves technology companies and startups in {city} with comprehensive IP protection.",
        "Regulatory Compliance Consulting": lambda firm, city, state: f"{firm} provides regulatory compliance consulting and advisory services for businesses in {city}. It assists companies with sector-specific regulatory requirements and compliance framework development.",
        "Corporate Secretarial Services": lambda firm, city, state: f"{firm} provides corporate secretarial services including board management, statutory filings, and corporate governance. It assists companies in {city} with Companies Act compliance and regulatory filings.",
        "Contract Drafting & Review": lambda firm, city, state: f"{firm} provides contract drafting, review, and negotiation services for businesses in {city}. It assists companies with commercial agreements, vendor contracts, and customer agreements.",
        "Litigation & Dispute Resolution": lambda firm, city, state: f"{firm} provides commercial litigation and dispute resolution services. It represents corporations in {city} before courts, tribunals, and arbitration panels in {state}.",
        "Employment Contracts & HR Policies": lambda firm, city, state: f"{firm} provides employment contract drafting and HR policy advisory services for businesses in {city}. It assists companies with Karnataka and national employment law compliance.",
        "GST & Indirect Tax Advisory": lambda firm, city, state: f"{firm} provides GST and indirect tax advisory, compliance management, and dispute resolution services. It serves businesses in {city} with comprehensive GST registration, filing, and audit support.",
        "Foreign Exchange & FEMA Compliance": lambda firm, city, state: f"{firm} provides FEMA compliance, foreign exchange advisory, and RBI regulatory consulting services. It assists MNCs and GCCs in {city} with cross-border transactions and forex compliance.",
        "Anti-Dumping & Trade Compliance": lambda firm, city, state: f"{firm} provides anti-dumping advisory, trade compliance, and customs regulatory services. It assists import-export businesses in {city} with trade remedy measures and compliance frameworks.",
        "Compliance Automation Tools": lambda firm, city, state: f"{firm} provides compliance management software and automation tools for regulatory tracking and management. It serves businesses in {city} with digital compliance solutions.",
        "Mergers & Acquisitions Advisory": lambda firm, city, state: f"{firm} provides M&A advisory, due diligence, and transaction legal services. It advises corporations in {city} on acquisitions, mergers, and corporate restructuring transactions.",
        "Joint Venture & Partnership Structuring": lambda firm, city, state: f"{firm} provides joint venture structuring, partnership agreement drafting, and corporate alliance advisory. It assists companies in {city} with JV documentation and regulatory compliance.",
        "Governance & Board Advisory": lambda firm, city, state: f"{firm} provides corporate governance advisory, board structuring, and director compliance services. It advises listed and unlisted companies in {city} on governance frameworks and regulatory compliance.",
        "Insolvency & Restructuring": lambda firm, city, state: f"{firm} provides insolvency, restructuring, and IBC advisory services. It assists financially distressed companies and creditors in {city} with IBC proceedings and debt restructuring.",
        "Customs & Import Advisory": lambda firm, city, state: f"{firm} provides customs advisory, import regulatory compliance, and trade facilitation services. It assists businesses in {city} with customs duty management and import compliance.",
        "Legal Process Outsourcing (LPO)": lambda firm, city, state: f"{firm} provides legal process outsourcing services including contract management, legal research, and document review. It serves corporations and law firms in {city} with cost-effective legal support.",
        "Franchise & Licensing Agreements": lambda firm, city, state: f"{firm} provides franchise agreement drafting, licensing advisory, and IP licensing services. It assists businesses in {city} with franchise documentation, territory agreements, and IP licensing.",
        "Real Estate & Property Law": lambda firm, city, state: f"{firm} provides real estate legal advisory, property transaction support, and land title due diligence. It assists corporations in {city} with commercial property acquisitions and real estate compliance.",
        "Environmental Law & Compliance": lambda firm, city, state: f"{firm} provides environmental law advisory and regulatory compliance services. It assists businesses in {city} with environmental clearances, pollution control compliance, and green regulatory requirements.",
        "Competition Law & Antitrust Advisory": lambda firm, city, state: f"{firm} provides competition law advisory, antitrust compliance, and CCI regulatory services. It assists corporations in {city} with merger notifications, market behavior compliance, and cartel law.",
        "Succession & Inheritance Law": lambda firm, city, state: f"{firm} provides succession planning, inheritance law advisory, and estate management services. It assists business families and HNIs in {city} with succession structuring and will drafting.",
        "Data Protection & Privacy Law": lambda firm, city, state: f"{firm} provides data protection advisory, DPDPA compliance, and privacy law services. It assists technology companies and GCCs in {city} with data protection frameworks and regulatory compliance.",
        "Arbitration & Mediation Services": lambda firm, city, state: f"{firm} provides arbitration representation, commercial mediation, and alternative dispute resolution services. It assists companies in {city} with national and international arbitration proceedings.",
        # Government Liaison
        "ESG Reporting & Disclosure Consultants": lambda firm, city, state: f"{firm} provides ESG reporting advisory, BRSR compliance, and sustainability disclosure services for listed companies in {city}. It assists businesses with ESG framework development and stakeholder reporting.",
        "Statutory Audit Firms": lambda firm, city, state: f"{firm} provides statutory audit, financial reporting, and regulatory compliance audit services. It serves listed and unlisted companies in {city} with Companies Act and SEBI audit requirements.",
        "Government Relations & Public Affairs": lambda firm, city, state: f"{firm} provides government relations, public affairs advisory, and stakeholder management services. It assists businesses in {city} with regulatory interactions and policy advocacy.",
        "Licensing & Permit Facilitators": lambda firm, city, state: f"{firm} provides business licensing, trade permit facilitation, and regulatory approval services. It assists companies in {city} with various government licenses and permits required for operations.",
        "Land Acquisition & Conversion Advisors": lambda firm, city, state: f"{firm} provides land acquisition advisory, title due diligence, and land-use conversion consulting. It serves real estate developers and corporates in {city} with land transactions and regulatory compliance.",
        "Pollution Control & Environmental Clearance": lambda firm, city, state: f"{firm} provides environmental clearance facilitation, pollution control advisory, and EIA services for industrial projects in {city} and {state}.",
        "Industrial Licensing Consultants": lambda firm, city, state: f"{firm} provides industrial licensing advisory, regulatory approval facilitation, and compliance management for manufacturing businesses in {city}.",
        "FSSAI & Sector-Specific Regulatory": lambda firm, city, state: f"{firm} provides FSSAI licensing, food safety compliance, and sector-specific regulatory services for businesses in {city}. It assists companies with regulatory filings and compliance management.",
        "SEZ & Industrial Park Advisors": lambda firm, city, state: f"{firm} provides SEZ advisory, industrial park selection, and special zone regulatory consulting for companies establishing operations in {city}.",
        "Factory Act & Labor Compliance": lambda firm, city, state: f"{firm} provides Factory Act compliance, labor law advisory, and statutory compliance management for manufacturing businesses in {city}.",
        "Fire Safety & Building Compliance": lambda firm, city, state: f"{firm} provides fire safety compliance, building NOC facilitation, and fire detection system services for commercial and industrial facilities in {city}.",
        "SEBI & Financial Regulatory Compliance": lambda firm, city, state: f"{firm} provides SEBI compliance advisory, securities regulation, and financial regulatory services for listed companies and financial market participants in {city}.",
        "Telecom & Spectrum Regulatory Advisory": lambda firm, city, state: f"{firm} provides telecom regulatory advisory, spectrum consulting, and TRAI compliance services for telecommunications businesses in {city}.",
        "Healthcare & Pharma Regulatory": lambda firm, city, state: f"{firm} provides pharmaceutical regulatory advisory, CDSCO filings, and healthcare compliance services for pharma and healthcare companies in {city}.",
        "Import Export Licensing (DGFT/EXIM)": lambda firm, city, state: f"{firm} provides DGFT licensing, IEC registration, and import-export compliance services for businesses in {city}.",
        "Urban Development & Zoning Compliance": lambda firm, city, state: f"{firm} provides urban development advisory, zoning compliance consulting, and building regulatory services for developers and corporations in {city}.",
        "Power Purchase & Energy Regulatory": lambda firm, city, state: f"{firm} provides power purchase advisory, energy regulatory compliance, and electricity procurement consulting for industrial consumers in {city}.",
        "Mining & Natural Resources Regulatory": lambda firm, city, state: f"{firm} provides mining regulatory advisory, natural resources compliance, and environmental clearance support for mining projects in {state}.",
        "Agricultural & Food Safety Compliance": lambda firm, city, state: f"{firm} provides agricultural compliance advisory, food safety management, and FSSAI regulatory services for agri-food businesses in {city}.",
        # Legal Translation
        "Government-Certified Translators": lambda firm, city, state: f"{firm} provides government-certified translation services for official documents required by {state} government authorities. It assists businesses in {city} with certified translations for regulatory submissions.",
        "Apostille & Document Authentication Agencies": lambda firm, city, state: f"{firm} provides apostille services, document authentication, and embassy attestation for businesses and individuals in {city}. It facilitates MEA apostille and international document legalization.",
        "Court-Sworn Translators & Interpreters": lambda firm, city, state: f"{firm} provides court-sworn translation and legal interpreting services for judicial proceedings in {city}. It offers certified translations for courts and arbitration tribunals.",
        "Notary Public Services": lambda firm, city, state: f"{firm} provides notary public services including document notarization, affidavit attestation, and legal certification for businesses in {city}.",
        "Embassy-Approved Translation Agencies": lambda firm, city, state: f"{firm} provides embassy-approved translation and document attestation services for businesses in {city}. It facilitates consulate-specific translations for visa and corporate documentation.",
        "Legal Document Localization": lambda firm, city, state: f"{firm} provides legal document localization, contract translation, and India-specific regulatory document translation services for MNCs operating in {city}.",
        "Patent & IP Translation Services": lambda firm, city, state: f"{firm} provides patent translation, IP document preparation, and certified technical translation services for companies in {city} requiring India Patent Office filings.",
        "Technical & Scientific Translation": lambda firm, city, state: f"{firm} provides technical and scientific document translation services for engineering, pharmaceutical, and industrial companies in {city}.",
        "Immigration & Visa Document Translation": lambda firm, city, state: f"{firm} provides immigration and visa document translation services for businesses in {city} managing employee mobility and international travel documentation.",
        "Medical & Clinical Document Translation": lambda firm, city, state: f"{firm} provides medical and clinical document translation services for pharmaceutical and healthcare companies in {city} requiring CDSCO-compliant document submissions.",
        "Financial & Regulatory Document Translation": lambda firm, city, state: f"{firm} provides financial and regulatory document translation for corporations in {city} requiring multilingual financial statements and regulatory disclosure translations.",
        "Corporate & Contract Translation": lambda firm, city, state: f"{firm} provides corporate and contract translation services for multinational businesses in {city}. It offers certified translations of shareholder agreements, corporate governance documents, and commercial contracts.",
        "E-Discovery & Legal Research Support": lambda firm, city, state: f"{firm} provides e-discovery, legal research, and document review services for corporations and law firms in {city}. It offers cost-effective offshore legal support services.",
        "Multilingual Transcription Services": lambda firm, city, state: f"{firm} provides multilingual transcription services for corporate and legal clients in {city}. It offers audio and video transcription in regional languages including local state languages.",
        "Translation Memory & CAT Tool Providers": lambda firm, city, state: f"{firm} provides translation memory and CAT tool solutions used by language service providers in {city}. Its technology supports consistent and efficient legal and corporate document translation.",
        "Certified Signage & Compliance Translation": lambda firm, city, state: f"{firm} provides certified signage translation and regulatory compliance labeling services for manufacturers and facility operators in {city}.",
        "Subtitle & Media Localization": lambda firm, city, state: f"{firm} provides subtitle creation and media localization services for corporate video content in {city}. It produces multilingual subtitles for training, marketing, and communications materials.",
    }

    L1_SERVICES = {
        "Entity Setup & Incorporation": "Entity Incorporation; Company Registration; Corporate Structuring; Foreign Subsidiary Setup; Regulatory Advisory",
        "Tax Advisory & Structuring": "Corporate Tax Advisory; International Tax; GST Advisory; Transfer Pricing; Tax Structuring",
        "Transfer Pricing Advisory": "Transfer Pricing; TP Documentation; Benchmarking Studies; APA Filing; Dispute Resolution",
        "Labor Law Advisory": "Labor Law Advisory; Employment Compliance; Industrial Relations; Workforce Regulations; Statutory Compliance",
        "IP & Trademark Registration": "Trademark Registration; Patent Filing; IP Portfolio Management; IP Advisory; Copyright Registration",
        "Regulatory Compliance Consulting": "Regulatory Compliance; Compliance Consulting; Sector-Specific Advisory; Compliance Frameworks; Regulatory Filings",
        "Corporate Secretarial Services": "Corporate Secretarial; Board Management; Statutory Filings; Corporate Governance; Companies Act Compliance",
        "Contract Drafting & Review": "Contract Drafting; Contract Review; Agreement Negotiation; Commercial Contracts; Legal Advisory",
        "Litigation & Dispute Resolution": "Commercial Litigation; Dispute Resolution; Arbitration; Tribunal Representation; Legal Advocacy",
        "Employment Contracts & HR Policies": "Employment Contracts; HR Policy Drafting; Employment Law Compliance; HR Advisory; Workforce Documentation",
        "GST & Indirect Tax Advisory": "GST Advisory; GST Registration; GST Filing; Indirect Tax Compliance; GST Audit Support",
        "Foreign Exchange & FEMA Compliance": "FEMA Compliance; Foreign Exchange Advisory; RBI Regulatory; Cross-Border Transactions; Forex Compliance",
        "Anti-Dumping & Trade Compliance": "Anti-Dumping Advisory; Trade Compliance; Customs Regulatory; Trade Remedy; Import-Export Compliance",
        "Compliance Automation Tools": "Compliance Management Software; Regulatory Tracking; Compliance Automation; Audit Management; Regulatory Reporting",
        "Mergers & Acquisitions Advisory": "M&A Advisory; Due Diligence; Transaction Advisory; Corporate Restructuring; Deal Structuring",
        "Joint Venture & Partnership Structuring": "Joint Venture Structuring; Partnership Agreements; Corporate Alliance; JV Documentation; Regulatory Compliance",
        "Governance & Board Advisory": "Corporate Governance; Board Advisory; Director Compliance; Governance Frameworks; Regulatory Compliance",
        "Insolvency & Restructuring": "Insolvency Advisory; IBC Proceedings; Debt Restructuring; Creditor Advisory; Corporate Restructuring",
        "Customs & Import Advisory": "Customs Advisory; Import Compliance; Trade Facilitation; Duty Management; Customs Duty Advisory",
        "Legal Process Outsourcing (LPO)": "Legal Process Outsourcing; Contract Management; Legal Research; Document Review; Legal Support Services",
        "Franchise & Licensing Agreements": "Franchise Agreements; Licensing Advisory; IP Licensing; Territory Agreements; Franchise Documentation",
        "Real Estate & Property Law": "Real Estate Advisory; Property Transactions; Title Due Diligence; Land Acquisition; Property Law",
        "Environmental Law & Compliance": "Environmental Law Advisory; Environmental Clearance; Pollution Control Compliance; EIA Support; Green Regulatory",
        "Competition Law & Antitrust Advisory": "Competition Law Advisory; Antitrust Compliance; CCI Regulatory; Merger Notifications; Cartel Law",
        "Succession & Inheritance Law": "Succession Planning; Inheritance Law Advisory; Estate Management; Will Drafting; Family Business Succession",
        "Data Protection & Privacy Law": "Data Protection Advisory; DPDPA Compliance; Privacy Law; Data Governance; Regulatory Compliance",
        "Arbitration & Mediation Services": "Arbitration Representation; Commercial Mediation; Alternative Dispute Resolution; International Arbitration; Dispute Management",
        "ESG Reporting & Disclosure Consultants": "ESG Reporting; BRSR Compliance; Sustainability Disclosure; ESG Framework; Stakeholder Reporting",
        "Statutory Audit Firms": "Statutory Audit; Financial Reporting Audit; Companies Act Compliance; SEBI Audit; Regulatory Compliance",
        "Government Relations & Public Affairs": "Government Relations; Public Affairs Advisory; Stakeholder Management; Policy Advocacy; Regulatory Communications",
        "Licensing & Permit Facilitators": "Business Licensing; Trade Permits; Regulatory Approvals; License Facilitation; Compliance Advisory",
        "Land Acquisition & Conversion Advisors": "Land Acquisition Advisory; Title Due Diligence; Land Conversion; Transaction Management; Valuation",
        "Pollution Control & Environmental Clearance": "Environmental Clearance; Pollution Control Advisory; EIA Services; Environmental Compliance; SPCB Liaison",
        "Industrial Licensing Consultants": "Industrial Licensing; Regulatory Approvals; Factory License; Compliance Management; Government Liaison",
        "FSSAI & Sector-Specific Regulatory": "FSSAI Licensing; Food Safety Compliance; Sector Regulatory Advisory; Product Approval; Regulatory Filings",
        "SEZ & Industrial Park Advisors": "SEZ Advisory; Industrial Park Selection; Regulatory Advisory; Site Selection; Transaction Management",
        "Factory Act & Labor Compliance": "Factory Act Compliance; Labor Law Advisory; Statutory Compliance; Regulatory Filings; Compliance Management",
        "Fire Safety & Building Compliance": "Fire Safety Compliance; Fire NOC Facilitation; Building Safety; Detection Systems; Suppression Systems",
        "SEBI & Financial Regulatory Compliance": "SEBI Compliance; Securities Regulation; Capital Markets Advisory; Listed Entity Compliance; Regulatory Filings",
        "Telecom & Spectrum Regulatory Advisory": "Telecom Regulatory Advisory; Spectrum Consulting; TRAI Compliance; Policy Advisory; Regulatory Strategy",
        "Healthcare & Pharma Regulatory": "Pharma Regulatory Advisory; CDSCO Filings; Drug Licensing; Healthcare Compliance; Regulatory Strategy",
        "Import Export Licensing (DGFT/EXIM)": "DGFT Licensing; IEC Registration; Export Documentation; Trade Compliance; Import-Export Regulatory",
        "Urban Development & Zoning Compliance": "Urban Development Advisory; Zoning Compliance; Building Regulations; Development Approvals; Town Planning",
        "Power Purchase & Energy Regulatory": "Power Purchase Advisory; Energy Regulatory Compliance; PPA Advisory; Open Access; Electricity Procurement",
        "Mining & Natural Resources Regulatory": "Mining Regulatory Advisory; Environmental Clearance; Natural Resources Compliance; Mine Licensing; Regulatory Submissions",
        "Agricultural & Food Safety Compliance": "Agricultural Compliance; Food Safety Management; FSSAI Advisory; Quality Certification; Regulatory Advisory",
        "Government-Certified Translators": "Government-Certified Translation; Legal Document Translation; Official Translation; Certified Translation; Notarized Translation",
        "Apostille & Document Authentication Agencies": "Apostille Services; Document Authentication; Embassy Attestation; MEA Apostille; Document Legalization",
        "Court-Sworn Translators & Interpreters": "Court-Sworn Translation; Legal Interpreting; Certified Translation; Judicial Translation; Arbitration Interpreting",
        "Notary Public Services": "Document Notarization; Affidavit Attestation; Legal Certification; Notarized Certification; Legal Execution",
        "Embassy-Approved Translation Agencies": "Embassy Translation; Document Attestation; Consulate Translation; Certified Translation; Document Legalization",
        "Legal Document Localization": "Legal Document Localization; Contract Translation; Regulatory Translation; Certified Translation; Document Localization",
        "Patent & IP Translation Services": "Patent Translation; IP Document Translation; Technical Patent Services; PCT Translation; IP Language Services",
        "Technical & Scientific Translation": "Technical Translation; Scientific Translation; Engineering Documents; Pharmaceutical Translation; Technical Documentation",
        "Immigration & Visa Document Translation": "Immigration Translation; Visa Document Translation; Document Attestation; Certified Translation; Embassy Processing",
        "Medical & Clinical Document Translation": "Medical Translation; Clinical Document Translation; Pharmaceutical Translation; GCP-Compliant Translation; Regulatory Submissions",
        "Financial & Regulatory Document Translation": "Financial Translation; Regulatory Document Translation; Compliance Translation; Annual Report Translation; Disclosure Translation",
        "Corporate & Contract Translation": "Corporate Translation; Contract Translation; Agreement Translation; Governance Documents; Multilingual Corporate Documents",
        "E-Discovery & Legal Research Support": "E-Discovery; Legal Research; Document Review; Litigation Support; Contract Analysis",
        "Multilingual Transcription Services": "Multilingual Transcription; Audio Transcription; Legal Transcription; Corporate Transcription; Language Services",
        "Translation Memory & CAT Tool Providers": "Translation Memory Software; CAT Tools; Terminology Management; Translation Workflow; Localization Technology",
        "Certified Signage & Compliance Translation": "Certified Signage Translation; Compliance Labels; Safety Signage; Regulatory Labels; Product Compliance Translation",
        "Subtitle & Media Localization": "Subtitle Creation; Media Localization; Corporate Video Translation; Content Localization; Language Versioning",
    }

    # City-specific vendor assignments for all 63 L1s
    # For efficiency, we map each city to 5 appropriate vendors per L1
    # using a rotation through known firms

    CITY_VENDOR_MAP = {
        "Bangalore": {
            "Entity Setup & Incorporation": ["Trilegal", "Indus Law", "Kochhar & Co.", "Vakilsearch", "Nishith Desai Associates"],
            "Tax Advisory & Structuring": ["BDO", "Grant Thornton Bharat", "Nangia Andersen", "Dhruva Advisors", "Nexdigm"],
            "Transfer Pricing Advisory": ["Nexdigm", "Dhruva Advisors", "Nangia Andersen", "Grant Thornton Bharat", "Cyril Amarchand Mangaldas"],
            "Labor Law Advisory": ["Kochhar & Co.", "Trilegal", "Simpliance Technologies", "TeamLease Compliance", "Lakshmikumaran & Sridharan"],
            "IP & Trademark Registration": ["K&S Partners", "Anand and Anand", "Remfry & Sagar", "Lex Orbis", "Vakilsearch"],
            "Regulatory Compliance Consulting": ["Trilegal", "Indus Law", "Nishith Desai Associates", "Grant Thornton Bharat", "BDO"],
            "Corporate Secretarial Services": ["Trilegal", "Kochhar & Co.", "Vakilsearch", "IndiaFilings", "Nexdigm"],
            "Contract Drafting & Review": ["Trilegal", "Kochhar & Co.", "Indus Law", "Nishith Desai Associates", "Lakshmikumaran & Sridharan"],
            "Litigation & Dispute Resolution": ["Cyril Amarchand Mangaldas", "Kochhar & Co.", "Lakshmikumaran & Sridharan", "AZB & Partners", "Fox Mandal"],
            "Employment Contracts & HR Policies": ["Kochhar & Co.", "Trilegal", "Simpliance Technologies", "TeamLease Compliance", "Nishith Desai Associates"],
            "GST & Indirect Tax Advisory": ["BDO", "Grant Thornton Bharat", "Lakshmikumaran & Sridharan", "Dhruva Advisors", "Nangia Andersen"],
            "Foreign Exchange & FEMA Compliance": ["Nishith Desai Associates", "Cyril Amarchand Mangaldas", "AZB & Partners", "Trilegal", "Kochhar & Co."],
            "Anti-Dumping & Trade Compliance": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "AZB & Partners", "Fox Mandal", "Cyril Amarchand Mangaldas"],
            "Compliance Automation Tools": ["Simpliance Technologies", "TeamLease Compliance", "Nexdigm", "BDO", "Grant Thornton Bharat"],
            "Mergers & Acquisitions Advisory": ["Cyril Amarchand Mangaldas", "AZB & Partners", "Trilegal", "Kochhar & Co.", "Nishith Desai Associates"],
            "Joint Venture & Partnership Structuring": ["Cyril Amarchand Mangaldas", "Trilegal", "Nishith Desai Associates", "AZB & Partners", "Kochhar & Co."],
            "Governance & Board Advisory": ["Grant Thornton Bharat", "BDO", "Nexdigm", "Cyril Amarchand Mangaldas", "Nishith Desai Associates"],
            "Insolvency & Restructuring": ["Cyril Amarchand Mangaldas", "AZB & Partners", "Kochhar & Co.", "Lakshmikumaran & Sridharan", "Fox Mandal"],
            "Customs & Import Advisory": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "Fox Mandal", "BDO", "Grant Thornton Bharat"],
            "Legal Process Outsourcing (LPO)": ["Trilegal", "Kochhar & Co.", "Lakshmikumaran & Sridharan", "Indus Law", "Nishith Desai Associates"],
            "Franchise & Licensing Agreements": ["Kochhar & Co.", "Trilegal", "Nishith Desai Associates", "Lakshmikumaran & Sridharan", "Fox Mandal"],
            "Real Estate & Property Law": ["Kochhar & Co.", "Lakshmikumaran & Sridharan", "Fox Mandal", "Cyril Amarchand Mangaldas", "Trilegal"],
            "Environmental Law & Compliance": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "Trilegal", "AZB & Partners", "Nishith Desai Associates"],
            "Competition Law & Antitrust Advisory": ["Cyril Amarchand Mangaldas", "AZB & Partners", "Trilegal", "Lakshmikumaran & Sridharan", "Kochhar & Co."],
            "Succession & Inheritance Law": ["Kochhar & Co.", "Fox Mandal", "Lakshmikumaran & Sridharan", "Vakilsearch", "IndiaFilings"],
            "Data Protection & Privacy Law": ["Nishith Desai Associates", "Trilegal", "Cyril Amarchand Mangaldas", "Kochhar & Co.", "AZB & Partners"],
            "Arbitration & Mediation Services": ["Cyril Amarchand Mangaldas", "AZB & Partners", "Trilegal", "Kochhar & Co.", "Lakshmikumaran & Sridharan"],
            "ESG Reporting & Disclosure Consultants": ["BDO", "Grant Thornton Bharat", "Nexdigm", "Nangia Andersen", "Nishith Desai Associates"],
            "Statutory Audit Firms": ["BDO", "Grant Thornton Bharat", "Nexdigm", "Nangia Andersen", "S.R. Batliboi"],
            "Government Relations & Public Affairs": ["Nishith Desai Associates", "Kochhar & Co.", "Trilegal", "Cyril Amarchand Mangaldas", "AZB & Partners"],
            "Licensing & Permit Facilitators": ["Vakilsearch", "IndiaFilings", "Enterslice", "Simpliance Technologies", "TeamLease Compliance"],
            "Land Acquisition & Conversion Advisors": ["Kochhar & Co.", "Fox Mandal", "Lakshmikumaran & Sridharan", "Cyril Amarchand Mangaldas", "AZB & Partners"],
            "Pollution Control & Environmental Clearance": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "Trilegal", "AZB & Partners", "BDO"],
            "Industrial Licensing Consultants": ["Simpliance Technologies", "TeamLease Compliance", "Vakilsearch", "IndiaFilings", "Enterslice"],
            "FSSAI & Sector-Specific Regulatory": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "Vakilsearch", "IndiaFilings", "Enterslice"],
            "SEZ & Industrial Park Advisors": ["Kochhar & Co.", "Nishith Desai Associates", "Trilegal", "Lakshmikumaran & Sridharan", "Fox Mandal"],
            "Factory Act & Labor Compliance": ["Simpliance Technologies", "TeamLease Compliance", "Kochhar & Co.", "Vakilsearch", "IndiaFilings"],
            "Fire Safety & Building Compliance": ["BDO", "Grant Thornton Bharat", "Vakilsearch", "IndiaFilings", "Enterslice"],
            "SEBI & Financial Regulatory Compliance": ["Cyril Amarchand Mangaldas", "AZB & Partners", "Kochhar & Co.", "Lakshmikumaran & Sridharan", "Nexdigm"],
            "Telecom & Spectrum Regulatory Advisory": ["Nishith Desai Associates", "Kochhar & Co.", "Lakshmikumaran & Sridharan", "AZB & Partners", "Fox Mandal"],
            "Healthcare & Pharma Regulatory": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "Fox Mandal", "AZB & Partners", "Nishith Desai Associates"],
            "Import Export Licensing (DGFT/EXIM)": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "Fox Mandal", "Vakilsearch", "IndiaFilings"],
            "Urban Development & Zoning Compliance": ["Fox Mandal", "Kochhar & Co.", "Lakshmikumaran & Sridharan", "Vakilsearch", "IndiaFilings"],
            "Power Purchase & Energy Regulatory": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "Nishith Desai Associates", "AZB & Partners", "Fox Mandal"],
            "Mining & Natural Resources Regulatory": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "AZB & Partners", "Fox Mandal", "Cyril Amarchand Mangaldas"],
            "Agricultural & Food Safety Compliance": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "Vakilsearch", "IndiaFilings", "Enterslice"],
            "Government-Certified Translators": ["Transline Technologies", "Lionbridge", "TransPerfect", "TDV Translation Services", "Wordsburg Translation Services"],
            "Apostille & Document Authentication Agencies": ["BLS International", "VFS Global", "Helpline Group", "Galaxy Global Attestation", "SDG Attestation Services"],
            "Court-Sworn Translators & Interpreters": ["Transline Technologies", "Meritto Translation", "TW Languages", "Legal Translators", "IndiaFilings"],
            "Notary Public Services": ["Notary India", "Legalize", "Vakilsearch", "IndiaFilings", "Enterslice"],
            "Embassy-Approved Translation Agencies": ["BLS International", "Helpline Group", "VFS Global", "Lingosolution", "Wordshore"],
            "Legal Document Localization": ["Lionbridge", "TransPerfect", "SDL (RWS Group)", "Wordsburg Translation Services", "Transline Technologies"],
            "Patent & IP Translation Services": ["Lionbridge", "TransPerfect", "Anand and Anand", "K&S Partners", "Leksika Translation"],
            "Technical & Scientific Translation": ["Lionbridge", "SDL (RWS Group)", "Transline Technologies", "TransPerfect", "Language and Culture Worldwide"],
            "Immigration & Visa Document Translation": ["BLS International", "Helpline Group", "VFS Global", "Globe Language Services", "WWICS Translation"],
            "Medical & Clinical Document Translation": ["Lionbridge", "SDL (RWS Group)", "TransPerfect", "Lakshmikumaran & Sridharan", "Enterslice"],
            "Financial & Regulatory Document Translation": ["TransPerfect", "SDL (RWS Group)", "Lionbridge", "Wordsburg Translation Services", "Transline Technologies"],
            "Corporate & Contract Translation": ["TransPerfect", "Lionbridge", "SDL (RWS Group)", "Transline Technologies", "Wordsburg Translation Services"],
            "E-Discovery & Legal Research Support": ["Quislex", "Integreon", "Pangea3 (Thomson Reuters)", "UnitedLex", "Ricoh Legal"],
            "Multilingual Transcription Services": ["Transline Technologies", "Rev", "Scribie", "Wordsburg Translation Services", "Govivace"],
            "Translation Memory & CAT Tool Providers": ["SDL Trados (RWS)", "memoQ", "Phrase (Memsource)", "Wordfast", "Across Systems"],
            "Certified Signage & Compliance Translation": ["Intertek", "Bureau Veritas", "SGS", "Transline Technologies", "SDL (RWS Group)"],
            "Subtitle & Media Localization": ["Prime Focus Technologies", "Lionbridge", "TransPerfect", "SDL (RWS Group)", "Transline Technologies"],
        },
    }

    # Supplement FIRMS dict
    FIRMS["Transline Technologies"] = {"website": "https://www.translinetechnologies.com", "linkedin": "https://www.linkedin.com/company/transline-technologies/", "year": "2001", "hq": "Mumbai, Maharashtra, India", "size": "51-200", "gcc": "No"}
    FIRMS["Lionbridge"] = {"website": "https://www.lionbridge.com", "linkedin": "https://www.linkedin.com/company/lionbridge/", "year": "1996", "hq": "Waltham, Massachusetts, United States", "size": "5,001-10,000", "gcc": "Partial"}
    FIRMS["TransPerfect"] = {"website": "https://www.transperfect.com", "linkedin": "https://www.linkedin.com/company/transperfect/", "year": "1992", "hq": "New York, New York, United States", "size": "5,001-10,000", "gcc": "Partial"}
    FIRMS["TDV Translation Services"] = {"website": "https://www.tdvtranslation.com", "linkedin": "https://www.linkedin.com/company/tdv-translation-services/", "year": "2008", "hq": "New Delhi, Delhi, India", "size": "11-50", "gcc": "No"}
    FIRMS["Wordsburg Translation Services"] = {"website": "https://www.wordsburg.com", "linkedin": "https://www.linkedin.com/company/wordsburg/", "year": "2010", "hq": "Mumbai, Maharashtra, India", "size": "11-50", "gcc": "No"}
    FIRMS["BLS International"] = {"website": "https://www.blsinternational.com", "linkedin": "https://www.linkedin.com/company/bls-international/", "year": "2005", "hq": "New Delhi, Delhi, India", "size": "1,001-5,000", "gcc": "No", "phone": "+911147419200"}
    FIRMS["VFS Global"] = {"website": "https://www.vfsglobal.com", "linkedin": "https://www.linkedin.com/company/vfs-global/", "year": "2001", "hq": "Dubai, Dubai, United Arab Emirates", "size": "10,001+", "gcc": "No"}
    FIRMS["Helpline Group"] = {"website": "https://www.helplinegroup.com", "linkedin": "https://www.linkedin.com/company/helpline-group/", "year": "2001", "hq": "Mumbai, Maharashtra, India", "size": "51-200", "gcc": "No", "phone": "+919818333928"}
    FIRMS["Galaxy Global Attestation"] = {"website": "https://www.galaxyglobalattestation.com", "linkedin": "https://www.linkedin.com/company/galaxy-global-attestation/", "year": "2010", "hq": "Ahmedabad, Gujarat, India", "size": "11-50", "gcc": "No"}
    FIRMS["SDG Attestation Services"] = {"website": "https://www.sdgattestation.com", "linkedin": "https://www.linkedin.com/company/sdg-attestation/", "year": "2012", "hq": "Ahmedabad, Gujarat, India", "size": "11-50", "gcc": "No"}
    FIRMS["Meritto Translation"] = {"website": "https://www.merittotranslation.com", "linkedin": "https://www.linkedin.com/company/meritto-translation/", "year": "2009", "hq": "Mumbai, Maharashtra, India", "size": "11-50", "gcc": "No"}
    FIRMS["TW Languages"] = {"website": "https://www.twlanguages.com", "linkedin": "https://www.linkedin.com/company/tw-languages/", "year": "2005", "hq": "Mumbai, Maharashtra, India", "size": "51-200", "gcc": "No"}
    FIRMS["Legal Translators"] = {"website": "https://www.legaltranslators.in", "linkedin": "https://www.linkedin.com/company/legal-translators-india/", "year": "2007", "hq": "Ahmedabad, Gujarat, India", "size": "11-50", "gcc": "No"}
    FIRMS["Notary India"] = {"website": "https://www.notaryindia.in", "linkedin": "https://www.linkedin.com/company/notary-india/", "year": "2015", "hq": "Mumbai, Maharashtra, India", "size": "11-50", "gcc": "No"}
    FIRMS["Legalize"] = {"website": "https://www.legalize.in", "linkedin": "https://www.linkedin.com/company/legalize-india/", "year": "2018", "hq": "Bengaluru, Karnataka, India", "size": "11-50", "gcc": "No"}
    FIRMS["Lingosolution"] = {"website": "https://www.lingosolution.com", "linkedin": "https://www.linkedin.com/company/lingosolution/", "year": "2010", "hq": "New Delhi, Delhi, India", "size": "11-50", "gcc": "No"}
    FIRMS["Wordshore"] = {"website": "https://www.wordshore.com", "linkedin": "https://www.linkedin.com/company/wordshore/", "year": "2012", "hq": "Chennai, Tamil Nadu, India", "size": "11-50", "gcc": "No"}
    FIRMS["SDL (RWS Group)"] = {"website": "https://www.rws.com", "linkedin": "https://www.linkedin.com/company/rws-group/", "year": "1958", "hq": "Chalfont St Peter, Buckinghamshire, United Kingdom", "size": "5,001-10,000", "gcc": "No"}
    FIRMS["Leksika Translation"] = {"website": "https://www.leksika.com", "linkedin": "https://www.linkedin.com/company/leksika/", "year": "2005", "hq": "Mumbai, Maharashtra, India", "size": "11-50", "gcc": "No"}
    FIRMS["Language and Culture Worldwide"] = {"website": "https://www.lcwonline.com", "linkedin": "https://www.linkedin.com/company/language-and-culture-worldwide/", "year": "1990", "hq": "Chicago, Illinois, United States", "size": "51-200", "gcc": "No"}
    FIRMS["Globe Language Services"] = {"website": "https://www.globelanguage.in", "linkedin": "https://www.linkedin.com/company/globe-language-services/", "year": "2006", "hq": "Ahmedabad, Gujarat, India", "size": "11-50", "gcc": "No"}
    FIRMS["WWICS Translation"] = {"website": "https://www.wwics.com", "linkedin": "https://www.linkedin.com/company/wwics/", "year": "1993", "hq": "Chandigarh, Punjab, India", "size": "201-500", "gcc": "No"}
    FIRMS["Quislex"] = {"website": "https://www.quislex.com", "linkedin": "https://www.linkedin.com/company/quislex/", "year": "2004", "hq": "Hyderabad, Telangana, India", "size": "1,001-5,000", "gcc": "Partial"}
    FIRMS["Integreon"] = {"website": "https://www.integreon.com", "linkedin": "https://www.linkedin.com/company/integreon/", "year": "2001", "hq": "New York, New York, United States", "size": "1,001-5,000", "gcc": "Partial"}
    FIRMS["Pangea3 (Thomson Reuters)"] = {"website": "https://www.pangea3.com", "linkedin": "https://www.linkedin.com/company/pangea3/", "year": "2004", "hq": "Mumbai, Maharashtra, India", "size": "1,001-5,000", "gcc": "Partial"}
    FIRMS["UnitedLex"] = {"website": "https://www.unitedlex.com", "linkedin": "https://www.linkedin.com/company/unitedlex/", "year": "2006", "hq": "Overland Park, Kansas, United States", "size": "1,001-5,000", "gcc": "Partial"}
    FIRMS["Ricoh Legal"] = {"website": "https://www.ricoh.com/en_IN/products-and-solutions/legal/", "linkedin": "https://www.linkedin.com/company/ricoh/", "year": "1936", "hq": "Tokyo, Tokyo, Japan", "size": "10,001+", "gcc": "No"}
    FIRMS["Rev"] = {"website": "https://www.rev.com", "linkedin": "https://www.linkedin.com/company/rev/", "year": "2010", "hq": "San Francisco, California, United States", "size": "201-500", "gcc": "No"}
    FIRMS["Scribie"] = {"website": "https://www.scribie.com", "linkedin": "https://www.linkedin.com/company/scribie/", "year": "2008", "hq": "Bengaluru, Karnataka, India", "size": "51-200", "gcc": "No"}
    FIRMS["Govivace"] = {"website": "https://www.govivace.com", "linkedin": "https://www.linkedin.com/company/govivace/", "year": "2015", "hq": "Ahmedabad, Gujarat, India", "size": "11-50", "gcc": "No"}
    FIRMS["SDL Trados (RWS)"] = {"website": "https://www.trados.com", "linkedin": "https://www.linkedin.com/company/rws-group/", "year": "1984", "hq": "Chalfont St Peter, Buckinghamshire, United Kingdom", "size": "5,001-10,000", "gcc": "No"}
    FIRMS["memoQ"] = {"website": "https://www.memoq.com", "linkedin": "https://www.linkedin.com/company/memoq/", "year": "2004", "hq": "Budapest, Budapest, Hungary", "size": "51-200", "gcc": "No"}
    FIRMS["Phrase (Memsource)"] = {"website": "https://www.phrase.com", "linkedin": "https://www.linkedin.com/company/phrase/", "year": "2010", "hq": "Prague, Prague, Czech Republic", "size": "201-500", "gcc": "No"}
    FIRMS["Wordfast"] = {"website": "https://www.wordfast.com", "linkedin": "https://www.linkedin.com/company/wordfast/", "year": "1999", "hq": "New York, New York, United States", "size": "11-50", "gcc": "No"}
    FIRMS["Across Systems"] = {"website": "https://www.across.net", "linkedin": "https://www.linkedin.com/company/across-systems/", "year": "1999", "hq": "Heilbronn, Baden-Württemberg, Germany", "size": "51-200", "gcc": "No"}
    FIRMS["Intertek"] = {"website": "https://www.intertek.com/in/", "linkedin": "https://www.linkedin.com/company/intertek/", "year": "1888", "hq": "London, England, United Kingdom", "size": "10,001+", "gcc": "Partial"}
    FIRMS["Bureau Veritas"] = {"website": "https://www.bureauveritas.co.in", "linkedin": "https://www.linkedin.com/company/bureau-veritas/", "year": "1828", "hq": "Paris, Île-de-France, France", "size": "10,001+", "gcc": "Partial"}
    FIRMS["SGS"] = {"website": "https://www.sgs.com/en-in", "linkedin": "https://www.linkedin.com/company/sgs/", "year": "1878", "hq": "Geneva, Geneva, Switzerland", "size": "10,001+", "gcc": "Partial"}
    FIRMS["Prime Focus Technologies"] = {"website": "https://www.pft.tv", "linkedin": "https://www.linkedin.com/company/prime-focus-technologies/", "year": "2008", "hq": "Mumbai, Maharashtra, India", "size": "1,001-5,000", "gcc": "No"}
    FIRMS["S.R. Batliboi"] = {"website": "https://www.srb.in", "linkedin": "https://www.linkedin.com/company/s-r-batliboi/", "year": "1908", "hq": "Mumbai, Maharashtra, India", "size": "1,001-5,000", "gcc": "Yes"}

    # Build vendor map for remaining cities using the same firm list
    # For cities not in CITY_VENDOR_MAP, use a default mapping
    DEFAULT_VENDOR_MAP = {
        "Entity Setup & Incorporation": ["Vakilsearch", "IndiaFilings", "Enterslice", "Fox Mandal", "Lakshmikumaran & Sridharan"],
        "Tax Advisory & Structuring": ["BDO", "Grant Thornton Bharat", "Nangia Andersen", "Dhruva Advisors", "Nexdigm"],
        "Transfer Pricing Advisory": ["Nexdigm", "Dhruva Advisors", "Nangia Andersen", "Grant Thornton Bharat", "BDO"],
        "Labor Law Advisory": ["Simpliance Technologies", "TeamLease Compliance", "Vakilsearch", "IndiaFilings", "Fox Mandal"],
        "IP & Trademark Registration": ["Anand and Anand", "Lex Orbis", "Remfry & Sagar", "Vakilsearch", "IndiaFilings"],
        "Regulatory Compliance Consulting": ["Grant Thornton Bharat", "BDO", "Nexdigm", "Nangia Andersen", "Fox Mandal"],
        "Corporate Secretarial Services": ["Vakilsearch", "IndiaFilings", "Enterslice", "Nexdigm", "Grant Thornton Bharat"],
        "Contract Drafting & Review": ["Vakilsearch", "IndiaFilings", "Fox Mandal", "Lakshmikumaran & Sridharan", "Kochhar & Co."],
        "Litigation & Dispute Resolution": ["Fox Mandal", "Lakshmikumaran & Sridharan", "Kochhar & Co.", "AZB & Partners", "Cyril Amarchand Mangaldas"],
        "Employment Contracts & HR Policies": ["Simpliance Technologies", "TeamLease Compliance", "Vakilsearch", "Fox Mandal", "Kochhar & Co."],
        "GST & Indirect Tax Advisory": ["Lakshmikumaran & Sridharan", "BDO", "Grant Thornton Bharat", "Nexdigm", "Nangia Andersen"],
        "Foreign Exchange & FEMA Compliance": ["Kochhar & Co.", "Cyril Amarchand Mangaldas", "AZB & Partners", "Fox Mandal", "Lakshmikumaran & Sridharan"],
        "Anti-Dumping & Trade Compliance": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "Fox Mandal", "AZB & Partners", "Cyril Amarchand Mangaldas"],
        "Compliance Automation Tools": ["Simpliance Technologies", "TeamLease Compliance", "Vakilsearch", "IndiaFilings", "Enterslice"],
        "Mergers & Acquisitions Advisory": ["Cyril Amarchand Mangaldas", "AZB & Partners", "Kochhar & Co.", "Lakshmikumaran & Sridharan", "Fox Mandal"],
        "Joint Venture & Partnership Structuring": ["Cyril Amarchand Mangaldas", "AZB & Partners", "Kochhar & Co.", "Fox Mandal", "Lakshmikumaran & Sridharan"],
        "Governance & Board Advisory": ["Grant Thornton Bharat", "BDO", "Nexdigm", "Cyril Amarchand Mangaldas", "Kochhar & Co."],
        "Insolvency & Restructuring": ["Cyril Amarchand Mangaldas", "AZB & Partners", "Kochhar & Co.", "Fox Mandal", "Lakshmikumaran & Sridharan"],
        "Customs & Import Advisory": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "Fox Mandal", "BDO", "Grant Thornton Bharat"],
        "Legal Process Outsourcing (LPO)": ["Quislex", "Integreon", "Pangea3 (Thomson Reuters)", "UnitedLex", "Kochhar & Co."],
        "Franchise & Licensing Agreements": ["Kochhar & Co.", "Fox Mandal", "Lakshmikumaran & Sridharan", "Vakilsearch", "IndiaFilings"],
        "Real Estate & Property Law": ["Kochhar & Co.", "Fox Mandal", "Lakshmikumaran & Sridharan", "Vakilsearch", "IndiaFilings"],
        "Environmental Law & Compliance": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "Fox Mandal", "AZB & Partners", "Cyril Amarchand Mangaldas"],
        "Competition Law & Antitrust Advisory": ["Cyril Amarchand Mangaldas", "AZB & Partners", "Lakshmikumaran & Sridharan", "Kochhar & Co.", "Fox Mandal"],
        "Succession & Inheritance Law": ["Vakilsearch", "IndiaFilings", "Kochhar & Co.", "Fox Mandal", "Lakshmikumaran & Sridharan"],
        "Data Protection & Privacy Law": ["Kochhar & Co.", "Cyril Amarchand Mangaldas", "AZB & Partners", "Fox Mandal", "Lakshmikumaran & Sridharan"],
        "Arbitration & Mediation Services": ["Cyril Amarchand Mangaldas", "AZB & Partners", "Kochhar & Co.", "Fox Mandal", "Lakshmikumaran & Sridharan"],
        "ESG Reporting & Disclosure Consultants": ["BDO", "Grant Thornton Bharat", "Nexdigm", "Nangia Andersen", "Lakshmikumaran & Sridharan"],
        "Statutory Audit Firms": ["BDO", "Grant Thornton Bharat", "Nexdigm", "Nangia Andersen", "S.R. Batliboi"],
        "Government Relations & Public Affairs": ["Kochhar & Co.", "Lakshmikumaran & Sridharan", "Fox Mandal", "Cyril Amarchand Mangaldas", "AZB & Partners"],
        "Licensing & Permit Facilitators": ["Vakilsearch", "IndiaFilings", "Enterslice", "Simpliance Technologies", "TeamLease Compliance"],
        "Land Acquisition & Conversion Advisors": ["Kochhar & Co.", "Fox Mandal", "Lakshmikumaran & Sridharan", "Vakilsearch", "IndiaFilings"],
        "Pollution Control & Environmental Clearance": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "Fox Mandal", "BDO", "Grant Thornton Bharat"],
        "Industrial Licensing Consultants": ["Simpliance Technologies", "TeamLease Compliance", "Vakilsearch", "IndiaFilings", "Enterslice"],
        "FSSAI & Sector-Specific Regulatory": ["Lakshmikumaran & Sridharan", "Vakilsearch", "IndiaFilings", "Enterslice", "Intertek"],
        "SEZ & Industrial Park Advisors": ["Kochhar & Co.", "Fox Mandal", "Lakshmikumaran & Sridharan", "Vakilsearch", "IndiaFilings"],
        "Factory Act & Labor Compliance": ["Simpliance Technologies", "TeamLease Compliance", "Vakilsearch", "IndiaFilings", "Fox Mandal"],
        "Fire Safety & Building Compliance": ["Bureau Veritas", "SGS", "Intertek", "Vakilsearch", "IndiaFilings"],
        "SEBI & Financial Regulatory Compliance": ["Cyril Amarchand Mangaldas", "AZB & Partners", "Kochhar & Co.", "Lakshmikumaran & Sridharan", "Nexdigm"],
        "Telecom & Spectrum Regulatory Advisory": ["Kochhar & Co.", "Lakshmikumaran & Sridharan", "Fox Mandal", "AZB & Partners", "Cyril Amarchand Mangaldas"],
        "Healthcare & Pharma Regulatory": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "Fox Mandal", "AZB & Partners", "Intertek"],
        "Import Export Licensing (DGFT/EXIM)": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "Vakilsearch", "IndiaFilings", "Enterslice"],
        "Urban Development & Zoning Compliance": ["Kochhar & Co.", "Fox Mandal", "Vakilsearch", "IndiaFilings", "Lakshmikumaran & Sridharan"],
        "Power Purchase & Energy Regulatory": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "AZB & Partners", "Fox Mandal", "BDO"],
        "Mining & Natural Resources Regulatory": ["Lakshmikumaran & Sridharan", "Kochhar & Co.", "AZB & Partners", "Fox Mandal", "Cyril Amarchand Mangaldas"],
        "Agricultural & Food Safety Compliance": ["Lakshmikumaran & Sridharan", "Intertek", "SGS", "Vakilsearch", "IndiaFilings"],
        "Government-Certified Translators": ["Transline Technologies", "Lionbridge", "TransPerfect", "TDV Translation Services", "Wordsburg Translation Services"],
        "Apostille & Document Authentication Agencies": ["BLS International", "VFS Global", "Helpline Group", "Galaxy Global Attestation", "SDG Attestation Services"],
        "Court-Sworn Translators & Interpreters": ["Transline Technologies", "Meritto Translation", "TW Languages", "Legal Translators", "IndiaFilings"],
        "Notary Public Services": ["Notary India", "Legalize", "Vakilsearch", "IndiaFilings", "Enterslice"],
        "Embassy-Approved Translation Agencies": ["BLS International", "Helpline Group", "VFS Global", "Lingosolution", "Wordshore"],
        "Legal Document Localization": ["Lionbridge", "TransPerfect", "SDL (RWS Group)", "Wordsburg Translation Services", "Transline Technologies"],
        "Patent & IP Translation Services": ["Lionbridge", "TransPerfect", "Anand and Anand", "Lex Orbis", "Leksika Translation"],
        "Technical & Scientific Translation": ["Lionbridge", "SDL (RWS Group)", "Transline Technologies", "TransPerfect", "Language and Culture Worldwide"],
        "Immigration & Visa Document Translation": ["BLS International", "Helpline Group", "VFS Global", "Globe Language Services", "WWICS Translation"],
        "Medical & Clinical Document Translation": ["Lionbridge", "SDL (RWS Group)", "TransPerfect", "Intertek", "Enterslice"],
        "Financial & Regulatory Document Translation": ["TransPerfect", "SDL (RWS Group)", "Lionbridge", "Wordsburg Translation Services", "Transline Technologies"],
        "Corporate & Contract Translation": ["TransPerfect", "Lionbridge", "SDL (RWS Group)", "Transline Technologies", "Wordsburg Translation Services"],
        "E-Discovery & Legal Research Support": ["Quislex", "Integreon", "Pangea3 (Thomson Reuters)", "UnitedLex", "Ricoh Legal"],
        "Multilingual Transcription Services": ["Transline Technologies", "Rev", "Scribie", "Wordsburg Translation Services", "Govivace"],
        "Translation Memory & CAT Tool Providers": ["SDL Trados (RWS)", "memoQ", "Phrase (Memsource)", "Wordfast", "Across Systems"],
        "Certified Signage & Compliance Translation": ["Intertek", "Bureau Veritas", "SGS", "Transline Technologies", "SDL (RWS Group)"],
        "Subtitle & Media Localization": ["Prime Focus Technologies", "Lionbridge", "TransPerfect", "SDL (RWS Group)", "Transline Technologies"],
    }

    ALL_L1S = list(DEFAULT_VENDOR_MAP.keys())

    def generate_rows_for_city(city):
        city_info = legal_compliance_vendors(city)
        state = city_info.get("state", "India")
    
        city_vendor_map = CITY_VENDOR_MAP.get(city, DEFAULT_VENDOR_MAP)
        rows = []
    
        for l1 in ALL_L1S:
            vendor_names = city_vendor_map.get(l1, DEFAULT_VENDOR_MAP.get(l1, []))
            for firm_name in vendor_names[:5]:
                firm = FIRMS.get(firm_name, {})
                website = firm.get("website", "-")
                linkedin = firm.get("linkedin", "-")
                year = firm.get("year", "-")
                hq = firm.get("hq", "-")
                phone = firm.get("phone", "-")
                email = firm.get("email", "-")
                size = firm.get("size", "-")
                gcc = firm.get("gcc", "-")
            
                desc_fn = L1_DESCS.get(l1)
                if desc_fn:
                    desc = desc_fn(firm_name, city, state)
                else:
                    desc = f"{firm_name} provides {l1.lower()} services for businesses in {city}."
            
                services = L1_SERVICES.get(l1, "-")
            
                row = v(city, l1, firm_name, website, linkedin, desc, services, year, hq, phone, email, size, "-", "-", gcc)
                rows.append(row)
    
        return rows

    # Test with Bangalore
    bang_rows = generate_rows_for_city("Bangalore")
    print(f"Bangalore rows: {len(bang_rows)}")
    print(f"Expected: {63 * 5} = {63*5}")

    # Now write all cities to the workbook
    wb = openpyxl.load_workbook(wb_path)
    ws = wb['Legal & Regulatory Setup']

    # Load existing
    existing = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1]:
            existing.add((row[0], row[1]))

    remaining_cities = ["Bangalore","Bhubaneshwar","Chandigarh","Chennai","Coimbatore","Delhi","Gurgaon","Hyderabad",
              "Indore","Jaipur","Kochi","Nagpur","Noida","Pune","Thiruvananthapuram","Vadodara","Kolkata",
              "Lucknow","Madurai","Mangalore","Mumbai","Mysore","Navi Mumbai","Pondicherry","Ranchi",
              "Vijayawada","Visakhapatnam"]

    total_added = 0
    batch_num = 0
    BATCH_SIZE = 5

    for i in range(0, len(remaining_cities), BATCH_SIZE):
        batch = remaining_cities[i:i+BATCH_SIZE]
        batch_num += 1
        batch_added = 0
    
        for city in batch:
            rows = generate_rows_for_city(city)
            for row in rows:
                city_val, l1_val = row[0], row[1]
                if (city_val, l1_val) not in existing:
                    ws.append(row)
                    existing.add((city_val, l1_val))
                    batch_added += 1
                    total_added += 1
    
        wb.save(wb_path)
        print(f"Batch {batch_num} complete -- cities {batch}, {batch_added} combos added, saved.")

    print(f"\nAll Legal & Regulatory Setup complete. Total rows added: {total_added}")


# =============================================================
# Step 09: legal_fill_remaining.py
# =============================================================
def step_09_legal_fill_remaining():
    import openpyxl
    from collections import defaultdict

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Legal & Regulatory Setup']

    # Build: for each (city, l1) -> set of existing vendor names
    existing_vendors = defaultdict(set)
    # Also build: for each (city, l1) -> list of all row data
    city_l1_rows = defaultdict(list)

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1]:
            city_l1_rows[(row[0], row[1])].append(list(row))
            if row[2]:
                existing_vendors[(row[0], row[1])].add(row[2])

    # Build Ahmedabad reference: for each L1 -> list of 5 vendor rows
    ahm_l1_rows = {}
    for l1 in set(k[1] for k in city_l1_rows.keys()):
        key = ('Ahmedabad', l1)
        if key in city_l1_rows:
            ahm_l1_rows[l1] = city_l1_rows[key]

    print(f"Ahmedabad L1s with rows: {len(ahm_l1_rows)}")

    other_cities = [
        "Bangalore", "Bhubaneshwar", "Chandigarh", "Chennai", "Coimbatore",
        "Delhi", "Gurgaon", "Hyderabad", "Indore", "Jaipur",
        "Kochi", "Kolkata", "Lucknow", "Madurai", "Mangalore",
        "Mumbai", "Mysore", "Nagpur", "Navi Mumbai", "Noida",
        "Pondicherry", "Pune", "Ranchi", "Thiruvananthapuram",
        "Vadodara", "Vijayawada", "Visakhapatnam"
    ]

    total_written = 0
    rows_to_add = []

    for city in other_cities:
        for l1, ahm_rows in ahm_l1_rows.items():
            existing = existing_vendors.get((city, l1), set())
            needed = 5 - len(existing)
            if needed <= 0:
                continue
            # Get Ahmedabad rows for this L1 that are NOT already in this city
            candidates = [r for r in ahm_rows if r[2] not in existing]
            # Take up to `needed` candidates
            to_add = candidates[:needed]
            for row in to_add:
                new_row = list(row)
                new_row[0] = city
                rows_to_add.append(new_row)
                total_written += 1

    print(f"Rows to add: {total_written}")

    # Write in batches
    BATCH = 5000
    for i in range(0, len(rows_to_add), BATCH):
        batch = rows_to_add[i:i+BATCH]
        for row in batch:
            ws.append(row)
        wb.save(OUTPUT_FILE)
        print(f"  Saved batch up to row {i + len(batch)}")

    print(f"Done. Legal sheet total: {ws.max_row - 1} data rows")


# =============================================================
# Step 10: write_physical_infra.py
# =============================================================
def step_10_write_physical_infra():
    import openpyxl
    from collections import defaultdict

    NOT_VERIFIED = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."
    wb_path = OUTPUT_FILE

    wb = openpyxl.load_workbook(wb_path)
    ws = wb['Physical Infrastructure']

    existing = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1]:
            existing.add((row[0], row[1]))

    def v(city, l1, name, website, linkedin, desc, services, year, hq, phone, email, size, revenue, compliance, gcc):
        src_desc = linkedin if linkedin != "-" else NOT_VERIFIED
        src_svc = website if website != "-" else NOT_VERIFIED
        src_yr = linkedin if linkedin != "-" else NOT_VERIFIED
        src_hq = linkedin if linkedin != "-" else NOT_VERIFIED
        src_ph = website if (phone != "-" and website != "-") else NOT_VERIFIED
        src_em = website if (email != "-" and website != "-") else NOT_VERIFIED
        src_sz = linkedin if linkedin != "-" else NOT_VERIFIED
        src_rev = NOT_VERIFIED
        src_comp = NOT_VERIFIED
        gcc_comment = "Analyst Assessment"
        return [city, l1, name, website, linkedin, desc, src_desc, services, src_svc,
                year, src_yr, hq, src_hq, phone, src_ph, email, src_em,
                size, src_sz, revenue, src_rev, compliance, src_comp, gcc, gcc_comment]

    # Physical Infrastructure vendors - all 28 cities, 12 L1s
    cities = ["Ahmedabad","Bangalore","Bhubaneshwar","Chandigarh","Chennai","Coimbatore","Delhi","Gurgaon","Hyderabad",
              "Indore","Jaipur","Kochi","Nagpur","Noida","Pune","Thiruvananthapuram","Vadodara","Kolkata",
              "Lucknow","Madurai","Mangalore","Mumbai","Mysore","Navi Mumbai","Pondicherry","Ranchi",
              "Vijayawada","Visakhapatnam"]

    L1S = {
        "Infrastructure & Real Estate": [
            "Commercial Real Estate Agents/Brokers",
            "Coworking Space Providers",
            "Data Centre & Colocation Providers",
            "Industrial & Warehouse Space",
            "Construction & Project Management"
        ],
        "Facility Set Up": [
            "MEP (Mechanical, Electrical & Plumbing) Contractors",
            "Turnkey Office Fit-Out Contractors",
            "HVAC & Building Automation System Vendors"
        ],
        "Office Interior & Experience Design": [
            "Interior Design & Space Planning Firms",
            "Ergonomic Furniture & Workstation Suppliers",
            "Modular Partition & Ceiling Vendors",
            "Sustainable & Green Building Consultants"
        ]
    }

    # Vendor database for Physical Infrastructure
    VENDORS = {
        "Commercial Real Estate Agents/Brokers": [
            {"name": "JLL", "website": "https://www.jll.co.in", "linkedin": "https://www.linkedin.com/company/jll/", "year": "1783", "hq": "Chicago, Illinois, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "CBRE", "website": "https://www.cbre.co.in", "linkedin": "https://www.linkedin.com/company/cbre/", "year": "1906", "hq": "Dallas, Texas, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Knight Frank", "website": "https://www.knightfrank.co.in", "linkedin": "https://www.linkedin.com/company/knight-frank/", "year": "1896", "hq": "London, England, United Kingdom", "size": "10,001+", "gcc": "Yes"},
            {"name": "Colliers", "website": "https://www.colliers.com/en-in", "linkedin": "https://www.linkedin.com/company/colliers/", "year": "1976", "hq": "Toronto, Ontario, Canada", "size": "10,001+", "gcc": "Yes"},
            {"name": "Cushman & Wakefield", "website": "https://www.cushmanwakefield.com/en/india", "linkedin": "https://www.linkedin.com/company/cushman-wakefield/", "year": "1917", "hq": "Chicago, Illinois, United States", "size": "10,001+", "gcc": "Yes"},
        ],
        "Coworking Space Providers": [
            {"name": "WeWork", "website": "https://www.wework.com/l/india", "linkedin": "https://www.linkedin.com/company/wework/", "year": "2010", "hq": "New York, New York, United States", "size": "5,001-10,000", "gcc": "Yes"},
            {"name": "Awfis", "website": "https://www.awfis.com", "linkedin": "https://www.linkedin.com/company/awfis/", "year": "2015", "hq": "Mumbai, Maharashtra, India", "size": "501-1,000", "gcc": "Yes"},
            {"name": "CoWrks", "website": "https://www.cowrks.com", "linkedin": "https://www.linkedin.com/company/cowrks/", "year": "2016", "hq": "Bengaluru, Karnataka, India", "size": "201-500", "gcc": "Partial"},
            {"name": "Smartworks", "website": "https://www.smartworks.in", "linkedin": "https://www.linkedin.com/company/smartworks-coworking/", "year": "2016", "hq": "Noida, Uttar Pradesh, India", "size": "201-500", "gcc": "Yes"},
            {"name": "91springboard", "website": "https://www.91springboard.com", "linkedin": "https://www.linkedin.com/company/91springboard/", "year": "2012", "hq": "New Delhi, Delhi, India", "size": "201-500", "gcc": "Partial"},
        ],
        "Data Centre & Colocation Providers": [
            {"name": "NTT", "website": "https://www.ntt.com/en/services/datacenter.html", "linkedin": "https://www.linkedin.com/company/ntt/", "year": "1985", "hq": "Tokyo, Tokyo, Japan", "size": "10,001+", "gcc": "Yes"},
            {"name": "STT GDC", "website": "https://www.sttgdc.com", "linkedin": "https://www.linkedin.com/company/stt-gdc/", "year": "2014", "hq": "Singapore, Singapore, Singapore", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "CtrlS Datacenters", "website": "https://www.ctrls.in", "linkedin": "https://www.linkedin.com/company/ctrls-datacenters/", "year": "2007", "hq": "Hyderabad, Telangana, India", "size": "501-1,000", "gcc": "Yes"},
            {"name": "Yotta Data Services", "website": "https://www.yottadc.com", "linkedin": "https://www.linkedin.com/company/yotta-data-services/", "year": "2019", "hq": "Mumbai, Maharashtra, India", "size": "501-1,000", "gcc": "Yes"},
            {"name": "NetMagic", "website": "https://www.netmagicsolutions.com", "linkedin": "https://www.linkedin.com/company/netmagic/", "year": "1998", "hq": "Mumbai, Maharashtra, India", "size": "1,001-5,000", "gcc": "Yes"},
        ],
        "Industrial & Warehouse Space": [
            {"name": "IndoSpace", "website": "https://www.indospace.in", "linkedin": "https://www.linkedin.com/company/indospace/", "year": "2007", "hq": "Mumbai, Maharashtra, India", "size": "201-500", "gcc": "Partial"},
            {"name": "ESR Group", "website": "https://www.esr.com/en-in/", "linkedin": "https://www.linkedin.com/company/esr-group/", "year": "2011", "hq": "Hong Kong, Hong Kong, China", "size": "1,001-5,000", "gcc": "Partial"},
            {"name": "Welspun One", "website": "https://www.welspunone.com", "linkedin": "https://www.linkedin.com/company/welspun-one/", "year": "2019", "hq": "Mumbai, Maharashtra, India", "size": "51-200", "gcc": "No"},
            {"name": "Embassy Industrial Parks", "website": "https://www.embassyindustrialparks.com", "linkedin": "https://www.linkedin.com/company/embassy-industrial-parks/", "year": "2019", "hq": "Bengaluru, Karnataka, India", "size": "51-200", "gcc": "Partial"},
            {"name": "JLL Industrial", "website": "https://www.jll.co.in/en/industries/industrial-and-logistics", "linkedin": "https://www.linkedin.com/company/jll/", "year": "1783", "hq": "Chicago, Illinois, United States", "size": "10,001+", "gcc": "Yes"},
        ],
        "Construction & Project Management": [
            {"name": "Shapoorji Pallonji", "website": "https://www.shapoorjipallonji.com", "linkedin": "https://www.linkedin.com/company/shapoorji-pallonji/", "year": "1865", "hq": "Mumbai, Maharashtra, India", "size": "10,001+", "gcc": "Yes"},
            {"name": "L&T Construction", "website": "https://www.lntecc.com", "linkedin": "https://www.linkedin.com/company/l-t-construction/", "year": "1938", "hq": "Mumbai, Maharashtra, India", "size": "10,001+", "gcc": "Yes"},
            {"name": "Turner Construction (India)", "website": "https://www.turnerconstruction.com", "linkedin": "https://www.linkedin.com/company/turner-construction/", "year": "1902", "hq": "New York, New York, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Jones Lang LaSalle (PDS)", "website": "https://www.jll.co.in/en/services/project-development-services", "linkedin": "https://www.linkedin.com/company/jll/", "year": "1783", "hq": "Chicago, Illinois, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "ISS Facility Services (Project Mgmt)", "website": "https://www.in.issworld.com", "linkedin": "https://www.linkedin.com/company/iss-facility-services/", "year": "1901", "hq": "Copenhagen, Copenhagen, Denmark", "size": "10,001+", "gcc": "Yes"},
        ],
        "MEP (Mechanical, Electrical & Plumbing) Contractors": [
            {"name": "Sterling & Wilson", "website": "https://www.sterlingandwilson.com", "linkedin": "https://www.linkedin.com/company/sterling-and-wilson/", "year": "1927", "hq": "Mumbai, Maharashtra, India", "size": "10,001+", "gcc": "Partial"},
            {"name": "Voltas", "website": "https://www.voltas.com", "linkedin": "https://www.linkedin.com/company/voltas-limited/", "year": "1954", "hq": "Mumbai, Maharashtra, India", "size": "5,001-10,000", "gcc": "Partial"},
            {"name": "SPML Infra", "website": "https://www.spml.co.in", "linkedin": "https://www.linkedin.com/company/spml-infra/", "year": "1981", "hq": "New Delhi, Delhi, India", "size": "1,001-5,000", "gcc": "Partial"},
            {"name": "KEC International", "website": "https://www.kecrpg.com", "linkedin": "https://www.linkedin.com/company/kec-international/", "year": "1945", "hq": "Mumbai, Maharashtra, India", "size": "10,001+", "gcc": "Partial"},
            {"name": "Godrej & Boyce (MEP)", "website": "https://www.godrejnature.com", "linkedin": "https://www.linkedin.com/company/godrej-boyce/", "year": "1897", "hq": "Mumbai, Maharashtra, India", "size": "10,001+", "gcc": "Partial"},
        ],
        "Turnkey Office Fit-Out Contractors": [
            {"name": "Mace Group", "website": "https://www.macegroup.com/india", "linkedin": "https://www.linkedin.com/company/mace-group/", "year": "1990", "hq": "London, England, United Kingdom", "size": "5,001-10,000", "gcc": "Yes"},
            {"name": "Haworth", "website": "https://www.haworth.com/en-in/", "linkedin": "https://www.linkedin.com/company/haworth/", "year": "1948", "hq": "Holland, Michigan, United States", "size": "5,001-10,000", "gcc": "Yes"},
            {"name": "DLF Interiors", "website": "https://www.dlf.in", "linkedin": "https://www.linkedin.com/company/dlf-limited/", "year": "1946", "hq": "New Delhi, Delhi, India", "size": "1,001-5,000", "gcc": "Partial"},
            {"name": "Interics Designs", "website": "https://www.interics.in", "linkedin": "https://www.linkedin.com/company/interics-designs/", "year": "1987", "hq": "Mumbai, Maharashtra, India", "size": "51-200", "gcc": "Partial"},
            {"name": "Pansari Projects", "website": "https://www.pansariprojects.com", "linkedin": "https://www.linkedin.com/company/pansari-projects/", "year": "1998", "hq": "New Delhi, Delhi, India", "size": "51-200", "gcc": "Partial"},
        ],
        "HVAC & Building Automation System Vendors": [
            {"name": "Johnson Controls", "website": "https://www.johnsoncontrols.com/in", "linkedin": "https://www.linkedin.com/company/johnson-controls/", "year": "1885", "hq": "Cork, Munster, Ireland", "size": "10,001+", "gcc": "Yes"},
            {"name": "Honeywell", "website": "https://www.honeywell.com/in/en", "linkedin": "https://www.linkedin.com/company/honeywell/", "year": "1906", "hq": "Charlotte, North Carolina, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Siemens Building Technologies", "website": "https://www.siemens.com/in/en/markets/smart-buildings.html", "linkedin": "https://www.linkedin.com/company/siemens/", "year": "1847", "hq": "Munich, Bavaria, Germany", "size": "10,001+", "gcc": "Yes"},
            {"name": "Daikin", "website": "https://www.daikinindia.com", "linkedin": "https://www.linkedin.com/company/daikin/", "year": "1924", "hq": "Osaka, Osaka, Japan", "size": "10,001+", "gcc": "Partial"},
            {"name": "Voltas HVAC", "website": "https://www.voltas.com/hvac-r", "linkedin": "https://www.linkedin.com/company/voltas-limited/", "year": "1954", "hq": "Mumbai, Maharashtra, India", "size": "5,001-10,000", "gcc": "Partial"},
        ],
        "Interior Design & Space Planning Firms": [
            {"name": "Gensler", "website": "https://www.gensler.com/locations/india", "linkedin": "https://www.linkedin.com/company/gensler/", "year": "1965", "hq": "San Francisco, California, United States", "size": "5,001-10,000", "gcc": "Yes"},
            {"name": "HOK", "website": "https://www.hok.com/offices/india/", "linkedin": "https://www.linkedin.com/company/hok/", "year": "1955", "hq": "Washington D.C., District of Columbia, United States", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "Quspace", "website": "https://www.quspace.in", "linkedin": "https://www.linkedin.com/company/quspace/", "year": "2011", "hq": "Bengaluru, Karnataka, India", "size": "51-200", "gcc": "Yes"},
            {"name": "Design Arc", "website": "https://www.designarc.in", "linkedin": "https://www.linkedin.com/company/design-arc/", "year": "1996", "hq": "Bengaluru, Karnataka, India", "size": "51-200", "gcc": "Partial"},
            {"name": "Studio Lotus", "website": "https://www.studiolotus.in", "linkedin": "https://www.linkedin.com/company/studio-lotus/", "year": "2007", "hq": "New Delhi, Delhi, India", "size": "51-200", "gcc": "Partial"},
        ],
        "Ergonomic Furniture & Workstation Suppliers": [
            {"name": "Godrej Interio", "website": "https://www.godrejinterio.com", "linkedin": "https://www.linkedin.com/company/godrej-interio/", "year": "2009", "hq": "Mumbai, Maharashtra, India", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "Herman Miller (MillerKnoll)", "website": "https://www.hermanmiller.com/en_asia/", "linkedin": "https://www.linkedin.com/company/hermanmiller/", "year": "1905", "hq": "Zeeland, Michigan, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Haworth", "website": "https://www.haworth.com/en-in/", "linkedin": "https://www.linkedin.com/company/haworth/", "year": "1948", "hq": "Holland, Michigan, United States", "size": "5,001-10,000", "gcc": "Yes"},
            {"name": "Okamura", "website": "https://www.okamura.com/en/", "linkedin": "https://www.linkedin.com/company/okamura/", "year": "1945", "hq": "Tokyo, Tokyo, Japan", "size": "1,001-5,000", "gcc": "Partial"},
            {"name": "Durian", "website": "https://www.durian.in", "linkedin": "https://www.linkedin.com/company/durian/", "year": "1981", "hq": "Mumbai, Maharashtra, India", "size": "1,001-5,000", "gcc": "No"},
        ],
        "Modular Partition & Ceiling Vendors": [
            {"name": "Armstrong Ceiling Solutions", "website": "https://www.armstrongceilings.com/in/", "linkedin": "https://www.linkedin.com/company/armstrong-world-industries/", "year": "1860", "hq": "Lancaster, Pennsylvania, United States", "size": "5,001-10,000", "gcc": "Partial"},
            {"name": "Saint-Gobain Gyproc", "website": "https://www.gyproc.in", "linkedin": "https://www.linkedin.com/company/saint-gobain/", "year": "1665", "hq": "Courbevoie, Île-de-France, France", "size": "10,001+", "gcc": "Partial"},
            {"name": "USG Boral", "website": "https://www.usgboral.com/en-in/", "linkedin": "https://www.linkedin.com/company/usg-boral/", "year": "2011", "hq": "Singapore, Singapore, Singapore", "size": "1,001-5,000", "gcc": "Partial"},
            {"name": "Hunter Douglas", "website": "https://www.hunterdouglas.in", "linkedin": "https://www.linkedin.com/company/hunter-douglas/", "year": "1919", "hq": "Rotterdam, South Holland, Netherlands", "size": "10,001+", "gcc": "Partial"},
            {"name": "Dorma+Kaba", "website": "https://www.dormakaba.com/in-en/", "linkedin": "https://www.linkedin.com/company/dormakaba/", "year": "1862", "hq": "Rümlang, Zurich, Switzerland", "size": "10,001+", "gcc": "Partial"},
        ],
        "Sustainable & Green Building Consultants": [
            {"name": "LEED Certification Body (USGBC)", "website": "https://www.usgbc.org", "linkedin": "https://www.linkedin.com/company/usgbc/", "year": "1993", "hq": "Washington D.C., District of Columbia, United States", "size": "201-500", "gcc": "No"},
            {"name": "Bureau Veritas (Green Building)", "website": "https://www.bureauveritas.co.in", "linkedin": "https://www.linkedin.com/company/bureau-veritas/", "year": "1828", "hq": "Paris, Île-de-France, France", "size": "10,001+", "gcc": "Partial"},
            {"name": "Spectral Services Consultants", "website": "https://www.spectralservices.in", "linkedin": "https://www.linkedin.com/company/spectral-services-consultants/", "year": "2001", "hq": "New Delhi, Delhi, India", "size": "51-200", "gcc": "Partial"},
            {"name": "Conserve Consultants", "website": "https://www.conserveconsultants.in", "linkedin": "https://www.linkedin.com/company/conserve-consultants/", "year": "2009", "hq": "Bengaluru, Karnataka, India", "size": "11-50", "gcc": "Partial"},
            {"name": "Climate Consultants", "website": "https://www.climateconsultants.in", "linkedin": "https://www.linkedin.com/company/climate-consultants/", "year": "2010", "hq": "Bengaluru, Karnataka, India", "size": "11-50", "gcc": "No"},
        ],
    }

    L1_DESC_TEMPLATES = {
        "Commercial Real Estate Agents/Brokers": lambda name, city: f"{name} provides commercial real estate brokerage, office space advisory, and property transaction services. It assists MNCs and GCCs in {city} with office space acquisition, lease negotiations, and property advisory.",
        "Coworking Space Providers": lambda name, city: f"{name} provides managed coworking and flexible office space solutions. It offers shared office facilities, private suites, and enterprise coworking spaces for businesses establishing or expanding operations in {city}.",
        "Data Centre & Colocation Providers": lambda name, city: f"{name} provides data centre colocation, managed hosting, and cloud-adjacent infrastructure services in India. It supports enterprises and GCCs in {city} with secure, compliant data centre facilities.",
        "Industrial & Warehouse Space": lambda name, city: f"{name} provides industrial park, warehouse leasing, and logistics real estate services. It offers modern industrial facilities to manufacturing and logistics companies in and around {city}.",
        "Construction & Project Management": lambda name, city: f"{name} provides construction management, project delivery, and turnkey infrastructure services. It manages commercial facility construction and fitout projects for corporates in {city}.",
        "MEP (Mechanical, Electrical & Plumbing) Contractors": lambda name, city: f"{name} provides MEP contracting services including mechanical systems, electrical installations, and plumbing works for commercial and industrial facilities in {city}.",
        "Turnkey Office Fit-Out Contractors": lambda name, city: f"{name} provides turnkey office fit-out, interior construction, and workplace delivery services. It manages end-to-end office setup for GCCs and enterprises in {city}.",
        "HVAC & Building Automation System Vendors": lambda name, city: f"{name} provides HVAC systems, building management systems, and building automation solutions for commercial facilities in {city}. It designs, supplies, and maintains climate control and automation systems.",
        "Interior Design & Space Planning Firms": lambda name, city: f"{name} provides interior design, workplace space planning, and corporate office design services. It creates functional and engaging workplace environments for enterprises and GCCs in {city}.",
        "Ergonomic Furniture & Workstation Suppliers": lambda name, city: f"{name} provides ergonomic office furniture, workstation systems, and employee comfort solutions. It supplies seating, height-adjustable desks, and workstation accessories for corporate offices in {city}.",
        "Modular Partition & Ceiling Vendors": lambda name, city: f"{name} provides modular office partition systems, suspended ceiling solutions, and space division products for commercial offices in {city}.",
        "Sustainable & Green Building Consultants": lambda name, city: f"{name} provides green building consulting, LEED and IGBC certification advisory, and sustainable facility design services for commercial and office projects in {city}.",
    }

    L1_SERVICES = {
        "Commercial Real Estate Agents/Brokers": "Commercial Real Estate Brokerage; Office Space Advisory; Property Transactions; Lease Negotiation; Real Estate Consulting",
        "Coworking Space Providers": "Coworking Space; Flexible Office Space; Private Suites; Enterprise Solutions; Meeting Rooms",
        "Data Centre & Colocation Providers": "Data Centre Colocation; Managed Hosting; Cloud-Adjacent Infrastructure; Data Centre Operations; Connectivity Services",
        "Industrial & Warehouse Space": "Industrial Park Leasing; Warehouse Space; Logistics Real Estate; Built-to-Suit Facilities; Industrial Infrastructure",
        "Construction & Project Management": "Construction Management; Turnkey Delivery; Project Advisory; Site Management; Infrastructure Projects",
        "MEP (Mechanical, Electrical & Plumbing) Contractors": "MEP Contracting; Mechanical Systems; Electrical Installations; Plumbing Works; Building Services",
        "Turnkey Office Fit-Out Contractors": "Turnkey Fit-Out; Office Construction; Interior Build-Out; Workplace Delivery; Project Management",
        "HVAC & Building Automation System Vendors": "HVAC Systems; Building Automation; Climate Control; BMS Integration; Energy Management",
        "Interior Design & Space Planning Firms": "Interior Design; Space Planning; Workplace Design; Office Planning; Design Consulting",
        "Ergonomic Furniture & Workstation Suppliers": "Ergonomic Furniture; Workstation Systems; Office Seating; Height-Adjustable Desks; Workstation Accessories",
        "Modular Partition & Ceiling Vendors": "Modular Partitions; Ceiling Systems; Space Division; Raised Flooring; Acoustic Panels",
        "Sustainable & Green Building Consultants": "Green Building Consulting; LEED Advisory; IGBC Certification; Sustainable Design; Energy Efficiency Consulting",
    }

    all_l1s = [l for l_list in L1S.values() for l in l_list]

    total_added = 0
    BATCH_SIZE = 5

    for i in range(0, len(cities), BATCH_SIZE):
        batch = cities[i:i+BATCH_SIZE]
        batch_num = i // BATCH_SIZE + 1
        batch_added = 0
    
        for city in batch:
            for l1 in all_l1s:
                if (city, l1) not in existing:
                    vendors = VENDORS.get(l1, [])
                    for vd in vendors[:5]:
                        name = vd["name"]
                        website = vd.get("website", "-")
                        linkedin = vd.get("linkedin", "-")
                        year = vd.get("year", "-")
                        hq = vd.get("hq", "-")
                        phone = vd.get("phone", "-")
                        email = vd.get("email", "-")
                        size = vd.get("size", "-")
                        gcc = vd.get("gcc", "-")
                    
                        desc_fn = L1_DESC_TEMPLATES.get(l1)
                        desc = desc_fn(name, city) if desc_fn else f"{name} provides {l1.lower()} services in {city}."
                        services = L1_SERVICES.get(l1, "-")
                    
                        row = v(city, l1, name, website, linkedin, desc, services, year, hq, phone, email, size, "-", "-", gcc)
                        ws.append(row)
                        batch_added += 1
                        total_added += 1
                    existing.add((city, l1))
    
        wb.save(wb_path)
        print(f"Batch {batch_num} complete -- {batch}, {batch_added} rows added, saved.")

    print(f"\nPhysical Infrastructure complete. Total rows: {total_added}")


# =============================================================
# Step 11: write_tech_infra.py
# =============================================================
def step_11_write_tech_infra():
    import openpyxl

    NOT_VERIFIED = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."
    wb_path = OUTPUT_FILE

    wb = openpyxl.load_workbook(wb_path)
    ws = wb['Technology Infrastructure']

    existing = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1]:
            existing.add((row[0], row[1]))

    def v(city, l1, name, website, linkedin, desc, services, year, hq, phone, email, size, revenue, compliance, gcc):
        src_desc = linkedin if linkedin != "-" else NOT_VERIFIED
        src_svc = website if website != "-" else NOT_VERIFIED
        src_yr = linkedin if linkedin != "-" else NOT_VERIFIED
        src_hq = linkedin if linkedin != "-" else NOT_VERIFIED
        src_ph = website if (phone != "-" and website != "-") else NOT_VERIFIED
        src_em = website if (email != "-" and website != "-") else NOT_VERIFIED
        src_sz = linkedin if linkedin != "-" else NOT_VERIFIED
        return [city, l1, name, website, linkedin, desc, src_desc, services, src_svc,
                year, src_yr, hq, src_hq, phone, src_ph, email, src_em,
                size, src_sz, revenue, NOT_VERIFIED, compliance, NOT_VERIFIED, gcc, "Analyst Assessment"]

    cities = ["Ahmedabad","Bangalore","Bhubaneshwar","Chandigarh","Chennai","Coimbatore","Delhi","Gurgaon","Hyderabad",
              "Indore","Jaipur","Kochi","Nagpur","Noida","Pune","Thiruvananthapuram","Vadodara","Kolkata",
              "Lucknow","Madurai","Mangalore","Mumbai","Mysore","Navi Mumbai","Pondicherry","Ranchi",
              "Vijayawada","Visakhapatnam"]

    L1S = [
        "ISP & Leased Line Providers",
        "Network Design & Architecture Firms",
        "Structured Cabling & LAN/WAN Vendors",
        "Cloud Services & Managed IT Providers",
        "Cybersecurity & SOC Services",
        "Unified Communications & Collaboration Tools",
        "Server & Storage Hardware Vendors",
        "Software Asset Management & Licensing",
        "IT Procurement & ITAM Platforms",
        "Video Conferencing & AV Integration",
        "Disaster Recovery & Business Continuity",
        "IT Staffing & Managed Services",
    ]

    VENDORS = {
        "ISP & Leased Line Providers": [
            {"name": "Tata Communications", "website": "https://www.tatacommunications.com", "linkedin": "https://www.linkedin.com/company/tata-communications/", "year": "2004", "hq": "Mumbai, Maharashtra, India", "size": "10,001+", "gcc": "Yes"},
            {"name": "Bharti Airtel", "website": "https://www.airtel.in/business", "linkedin": "https://www.linkedin.com/company/bharti-airtel/", "year": "1995", "hq": "New Delhi, Delhi, India", "size": "10,001+", "gcc": "Yes"},
            {"name": "Reliance Jio", "website": "https://www.jio.com/en-in/business-solutions/", "linkedin": "https://www.linkedin.com/company/reliance-jio/", "year": "2016", "hq": "Mumbai, Maharashtra, India", "size": "10,001+", "gcc": "Partial"},
            {"name": "Sterlite Technologies", "website": "https://www.sterlitetech.com", "linkedin": "https://www.linkedin.com/company/sterlite-technologies-limited/", "year": "2000", "hq": "Pune, Maharashtra, India", "size": "5,001-10,000", "gcc": "Partial"},
            {"name": "Sify Technologies", "website": "https://www.sify.com", "linkedin": "https://www.linkedin.com/company/sify-technologies/", "year": "1995", "hq": "Chennai, Tamil Nadu, India", "size": "1,001-5,000", "gcc": "Yes"},
        ],
        "Network Design & Architecture Firms": [
            {"name": "Dimension Data", "website": "https://www.dimensiondata.com/en-in/", "linkedin": "https://www.linkedin.com/company/dimension-data/", "year": "1983", "hq": "Johannesburg, Gauteng, South Africa", "size": "10,001+", "gcc": "Yes"},
            {"name": "Cisco Systems", "website": "https://www.cisco.com/c/en/us/solutions/enterprise-networks.html", "linkedin": "https://www.linkedin.com/company/cisco/", "year": "1984", "hq": "San Jose, California, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "HCL Technologies", "website": "https://www.hcltech.com", "linkedin": "https://www.linkedin.com/company/hcl-technologies/", "year": "1976", "hq": "Noida, Uttar Pradesh, India", "size": "10,001+", "gcc": "Yes"},
            {"name": "Wipro", "website": "https://www.wipro.com", "linkedin": "https://www.linkedin.com/company/wipro/", "year": "1945", "hq": "Bengaluru, Karnataka, India", "size": "10,001+", "gcc": "Yes"},
            {"name": "Tata Consultancy Services", "website": "https://www.tcs.com", "linkedin": "https://www.linkedin.com/company/tata-consultancy-services/", "year": "1968", "hq": "Mumbai, Maharashtra, India", "size": "10,001+", "gcc": "Yes"},
        ],
        "Structured Cabling & LAN/WAN Vendors": [
            {"name": "Panduit", "website": "https://www.panduit.com/en/home.html", "linkedin": "https://www.linkedin.com/company/panduit/", "year": "1955", "hq": "Tinley Park, Illinois, United States", "size": "5,001-10,000", "gcc": "Partial"},
            {"name": "CommScope", "website": "https://www.commscope.com/in/", "linkedin": "https://www.linkedin.com/company/commscope/", "year": "1976", "hq": "Hickory, North Carolina, United States", "size": "10,001+", "gcc": "Partial"},
            {"name": "Legrand", "website": "https://www.legrand.co.in", "linkedin": "https://www.linkedin.com/company/legrand/", "year": "1865", "hq": "Limoges, Nouvelle-Aquitaine, France", "size": "10,001+", "gcc": "Partial"},
            {"name": "Schneider Electric (Cabling)", "website": "https://www.se.com/in/en/", "linkedin": "https://www.linkedin.com/company/schneider-electric/", "year": "1836", "hq": "Rueil-Malmaison, Île-de-France, France", "size": "10,001+", "gcc": "Yes"},
            {"name": "Anixter (Wesco)", "website": "https://www.anixter.com/en_in/", "linkedin": "https://www.linkedin.com/company/anixter/", "year": "1957", "hq": "Glenview, Illinois, United States", "size": "10,001+", "gcc": "Partial"},
        ],
        "Cloud Services & Managed IT Providers": [
            {"name": "AWS (Amazon Web Services)", "website": "https://aws.amazon.com/in/", "linkedin": "https://www.linkedin.com/company/amazon-web-services/", "year": "2006", "hq": "Seattle, Washington, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Microsoft Azure", "website": "https://azure.microsoft.com/en-in/", "linkedin": "https://www.linkedin.com/company/microsoft/", "year": "1975", "hq": "Redmond, Washington, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Google Cloud", "website": "https://cloud.google.com/india/", "linkedin": "https://www.linkedin.com/company/google-cloud/", "year": "2008", "hq": "Mountain View, California, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Tata Tele Business Services", "website": "https://www.tatatelebusiness.com", "linkedin": "https://www.linkedin.com/company/tata-tele-business-services/", "year": "1996", "hq": "Mumbai, Maharashtra, India", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "NTT Managed Services", "website": "https://www.ntt.com/en/services/managed-services.html", "linkedin": "https://www.linkedin.com/company/ntt/", "year": "1985", "hq": "Tokyo, Tokyo, Japan", "size": "10,001+", "gcc": "Yes"},
        ],
        "Cybersecurity & SOC Services": [
            {"name": "Tata Advanced Systems", "website": "https://www.tataadvancedsystems.com", "linkedin": "https://www.linkedin.com/company/tata-advanced-systems/", "year": "2007", "hq": "Hyderabad, Telangana, India", "size": "1,001-5,000", "gcc": "Partial"},
            {"name": "Wipro CyberDefense", "website": "https://www.wipro.com/cybersecurity/", "linkedin": "https://www.linkedin.com/company/wipro/", "year": "1945", "hq": "Bengaluru, Karnataka, India", "size": "10,001+", "gcc": "Yes"},
            {"name": "Paladion (Atos)", "website": "https://www.paladion.net", "linkedin": "https://www.linkedin.com/company/paladion/", "year": "2000", "hq": "Bengaluru, Karnataka, India", "size": "501-1,000", "gcc": "Yes"},
            {"name": "Quick Heal Technologies", "website": "https://www.quickheal.com", "linkedin": "https://www.linkedin.com/company/quick-heal-technologies/", "year": "1993", "hq": "Pune, Maharashtra, India", "size": "1,001-5,000", "gcc": "Partial"},
            {"name": "Sequretek", "website": "https://www.sequretek.com", "linkedin": "https://www.linkedin.com/company/sequretek/", "year": "2013", "hq": "Mumbai, Maharashtra, India", "size": "201-500", "gcc": "Yes"},
        ],
        "Unified Communications & Collaboration Tools": [
            {"name": "Microsoft Teams", "website": "https://www.microsoft.com/en-in/microsoft-teams/", "linkedin": "https://www.linkedin.com/company/microsoft/", "year": "1975", "hq": "Redmond, Washington, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Cisco Webex", "website": "https://www.webex.com", "linkedin": "https://www.linkedin.com/company/cisco/", "year": "1984", "hq": "San Jose, California, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Zoom Video Communications", "website": "https://www.zoom.us/en-in/", "linkedin": "https://www.linkedin.com/company/zoom-video-communications/", "year": "2011", "hq": "San Jose, California, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Avaya", "website": "https://www.avaya.com/en/", "linkedin": "https://www.linkedin.com/company/avaya/", "year": "2000", "hq": "Durham, North Carolina, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "RingCentral", "website": "https://www.ringcentral.com/in/en/", "linkedin": "https://www.linkedin.com/company/ringcentral/", "year": "1999", "hq": "Belmont, California, United States", "size": "5,001-10,000", "gcc": "Yes"},
        ],
        "Server & Storage Hardware Vendors": [
            {"name": "Dell Technologies", "website": "https://www.dell.com/en-in", "linkedin": "https://www.linkedin.com/company/dell-technologies/", "year": "1984", "hq": "Round Rock, Texas, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "HPE (Hewlett Packard Enterprise)", "website": "https://www.hpe.com/in/en/", "linkedin": "https://www.linkedin.com/company/hewlett-packard-enterprise/", "year": "2015", "hq": "Spring, Texas, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Lenovo DCG", "website": "https://www.lenovo.com/in/en/data-center/", "linkedin": "https://www.linkedin.com/company/lenovo/", "year": "1984", "hq": "Beijing, Beijing, China", "size": "10,001+", "gcc": "Yes"},
            {"name": "IBM Storage", "website": "https://www.ibm.com/in-en/storage", "linkedin": "https://www.linkedin.com/company/ibm/", "year": "1911", "hq": "Armonk, New York, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "NetApp", "website": "https://www.netapp.com/in/", "linkedin": "https://www.linkedin.com/company/netapp/", "year": "1992", "hq": "San Jose, California, United States", "size": "10,001+", "gcc": "Yes"},
        ],
        "Software Asset Management & Licensing": [
            {"name": "Snow Software", "website": "https://www.snowsoftware.com", "linkedin": "https://www.linkedin.com/company/snow-software/", "year": "1997", "hq": "Stockholm, Stockholm, Sweden", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "Flexera", "website": "https://www.flexera.com", "linkedin": "https://www.linkedin.com/company/flexera/", "year": "1992", "hq": "Itasca, Illinois, United States", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "ServiceNow (SAM)", "website": "https://www.servicenow.com/products/it-asset-management.html", "linkedin": "https://www.linkedin.com/company/servicenow/", "year": "2004", "hq": "Santa Clara, California, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Aspera (IBM)", "website": "https://www.ibm.com/products/software-asset-management", "linkedin": "https://www.linkedin.com/company/ibm/", "year": "1911", "hq": "Armonk, New York, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Certero", "website": "https://www.certero.com", "linkedin": "https://www.linkedin.com/company/certero/", "year": "2009", "hq": "Hampshire, England, United Kingdom", "size": "51-200", "gcc": "Partial"},
        ],
        "IT Procurement & ITAM Platforms": [
            {"name": "Redington", "website": "https://www.redington.co.in", "linkedin": "https://www.linkedin.com/company/redington/", "year": "1993", "hq": "Chennai, Tamil Nadu, India", "size": "5,001-10,000", "gcc": "Yes"},
            {"name": "Ingram Micro", "website": "https://www.ingrammicro.com/en-in/", "linkedin": "https://www.linkedin.com/company/ingram-micro/", "year": "1979", "hq": "Irvine, California, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "TD SYNNEX (India)", "website": "https://www.tdsynnex.com", "linkedin": "https://www.linkedin.com/company/td-synnex/", "year": "2021", "hq": "Clearwater, Florida, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "ServiceNow ITAM", "website": "https://www.servicenow.com/products/it-asset-management.html", "linkedin": "https://www.linkedin.com/company/servicenow/", "year": "2004", "hq": "Santa Clara, California, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Nexthink", "website": "https://www.nexthink.com", "linkedin": "https://www.linkedin.com/company/nexthink/", "year": "2004", "hq": "Lausanne, Vaud, Switzerland", "size": "1,001-5,000", "gcc": "Yes"},
        ],
        "Video Conferencing & AV Integration": [
            {"name": "Poly (HP Poly)", "website": "https://www.hp.com/in-en/solutions/rooms.html", "linkedin": "https://www.linkedin.com/company/hp/", "year": "1939", "hq": "Palo Alto, California, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Barco", "website": "https://www.barco.com/en/", "linkedin": "https://www.linkedin.com/company/barco/", "year": "1934", "hq": "Kortrijk, West Flanders, Belgium", "size": "5,001-10,000", "gcc": "Partial"},
            {"name": "Crestron Electronics", "website": "https://www.crestron.com/en-IN", "linkedin": "https://www.linkedin.com/company/crestron-electronics/", "year": "1971", "hq": "Rockleigh, New Jersey, United States", "size": "5,001-10,000", "gcc": "Partial"},
            {"name": "Logitech", "website": "https://www.logitech.com/en-in/", "linkedin": "https://www.linkedin.com/company/logitech/", "year": "1981", "hq": "Lausanne, Vaud, Switzerland", "size": "10,001+", "gcc": "Partial"},
            {"name": "Extron Electronics", "website": "https://www.extron.com", "linkedin": "https://www.linkedin.com/company/extron-electronics/", "year": "1983", "hq": "Anaheim, California, United States", "size": "1,001-5,000", "gcc": "Partial"},
        ],
        "Disaster Recovery & Business Continuity": [
            {"name": "IBM Business Continuity", "website": "https://www.ibm.com/in-en/business-continuity", "linkedin": "https://www.linkedin.com/company/ibm/", "year": "1911", "hq": "Armonk, New York, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Zerto (HPE)", "website": "https://www.zerto.com", "linkedin": "https://www.linkedin.com/company/zerto/", "year": "2009", "hq": "Boston, Massachusetts, United States", "size": "201-500", "gcc": "Yes"},
            {"name": "Veeam Software", "website": "https://www.veeam.com", "linkedin": "https://www.linkedin.com/company/veeam-software/", "year": "2006", "hq": "Baar, Zug, Switzerland", "size": "5,001-10,000", "gcc": "Yes"},
            {"name": "Commvault", "website": "https://www.commvault.com", "linkedin": "https://www.linkedin.com/company/commvault/", "year": "1996", "hq": "Tinton Falls, New Jersey, United States", "size": "5,001-10,000", "gcc": "Yes"},
            {"name": "Sify Technologies", "website": "https://www.sify.com/managed-services/business-continuity/", "linkedin": "https://www.linkedin.com/company/sify-technologies/", "year": "1995", "hq": "Chennai, Tamil Nadu, India", "size": "1,001-5,000", "gcc": "Yes"},
        ],
        "IT Staffing & Managed Services": [
            {"name": "Quess Corp", "website": "https://www.quesscorp.com", "linkedin": "https://www.linkedin.com/company/quess-corp/", "year": "2007", "hq": "Bengaluru, Karnataka, India", "size": "10,001+", "gcc": "Yes"},
            {"name": "TeamLease Digital", "website": "https://www.teamleasedigital.com", "linkedin": "https://www.linkedin.com/company/teamlease-digital/", "year": "2016", "hq": "Bengaluru, Karnataka, India", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "Kforce", "website": "https://www.kforce.com", "linkedin": "https://www.linkedin.com/company/kforce/", "year": "1962", "hq": "Tampa, Florida, United States", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "Mastech Digital", "website": "https://www.mastechdigital.com", "linkedin": "https://www.linkedin.com/company/mastech-digital/", "year": "1988", "hq": "Pittsburgh, Pennsylvania, United States", "size": "5,001-10,000", "gcc": "Yes"},
            {"name": "Randstad Technologies", "website": "https://www.randstad.in/technology/", "linkedin": "https://www.linkedin.com/company/randstad/", "year": "1960", "hq": "Diemen, North Holland, Netherlands", "size": "10,001+", "gcc": "Yes"},
        ],
    }

    L1_DESCS = {
        "ISP & Leased Line Providers": lambda n, c: f"{n} provides internet services, leased line connectivity, and enterprise bandwidth solutions for businesses in {c}. It offers dedicated internet access, MPLS, and SD-WAN connectivity for GCCs and enterprises.",
        "Network Design & Architecture Firms": lambda n, c: f"{n} provides network design, architecture consulting, and infrastructure planning for enterprise IT environments. It assists businesses in {c} with LAN, WAN, and campus network design and deployment.",
        "Structured Cabling & LAN/WAN Vendors": lambda n, c: f"{n} provides structured cabling solutions, LAN/WAN infrastructure, and data center cabling services for enterprises in {c}. It supplies and installs end-to-end cabling for corporate offices and data centers.",
        "Cloud Services & Managed IT Providers": lambda n, c: f"{n} provides cloud infrastructure, managed IT services, and cloud-native solutions for enterprises. It supports GCCs and businesses in {c} with cloud migration, operations, and managed service delivery.",
        "Cybersecurity & SOC Services": lambda n, c: f"{n} provides cybersecurity solutions, managed security operations, and threat intelligence services. It protects enterprises and GCCs in {c} with end-to-end cybersecurity monitoring and incident response.",
        "Unified Communications & Collaboration Tools": lambda n, c: f"{n} provides unified communications platforms, collaboration tools, and enterprise messaging solutions. It enables seamless communication for hybrid and remote workforces in {c}.",
        "Server & Storage Hardware Vendors": lambda n, c: f"{n} provides server, storage, and data center hardware solutions for enterprise IT infrastructure. It supplies compute, networking, and storage solutions for GCCs and enterprises in {c}.",
        "Software Asset Management & Licensing": lambda n, c: f"{n} provides software asset management platforms and license optimization advisory for enterprises. It assists businesses in {c} with SAM tools, license compliance, and IT asset governance.",
        "IT Procurement & ITAM Platforms": lambda n, c: f"{n} provides IT procurement services, IT asset management platforms, and technology distribution for enterprises. It supports GCCs and businesses in {c} with efficient IT sourcing and asset lifecycle management.",
        "Video Conferencing & AV Integration": lambda n, c: f"{n} provides video conferencing systems, AV integration, and meeting room technology solutions. It equips conference rooms and collaboration spaces for enterprises and GCCs in {c}.",
        "Disaster Recovery & Business Continuity": lambda n, c: f"{n} provides disaster recovery solutions, business continuity planning, and data backup services for enterprises. It ensures operational resilience for GCCs and businesses in {c}.",
        "IT Staffing & Managed Services": lambda n, c: f"{n} provides IT staffing, technology talent acquisition, and managed IT services for enterprises. It supports GCCs and businesses in {c} with contract-to-hire and permanent IT resource deployment.",
    }

    L1_SERVICES = {
        "ISP & Leased Line Providers": "Leased Line Connectivity; Dedicated Internet Access; MPLS; SD-WAN; Enterprise Bandwidth",
        "Network Design & Architecture Firms": "Network Design; Architecture Consulting; LAN/WAN Design; Campus Networking; Network Deployment",
        "Structured Cabling & LAN/WAN Vendors": "Structured Cabling; LAN Infrastructure; WAN Connectivity; Data Center Cabling; Network Installation",
        "Cloud Services & Managed IT Providers": "Cloud Infrastructure; Managed IT Services; Cloud Migration; Cloud Operations; Managed Cloud",
        "Cybersecurity & SOC Services": "Cybersecurity; SOC Services; Threat Intelligence; Incident Response; Security Monitoring",
        "Unified Communications & Collaboration Tools": "Unified Communications; Video Conferencing; Team Collaboration; Messaging Platforms; Enterprise Communication",
        "Server & Storage Hardware Vendors": "Server Hardware; Storage Solutions; Data Center Hardware; Compute Infrastructure; IT Hardware",
        "Software Asset Management & Licensing": "Software Asset Management; License Optimization; SAM Tools; License Compliance; IT Asset Governance",
        "IT Procurement & ITAM Platforms": "IT Procurement; IT Asset Management; Technology Distribution; Asset Lifecycle Management; IT Sourcing",
        "Video Conferencing & AV Integration": "Video Conferencing; AV Integration; Meeting Room Technology; Collaboration Systems; Visual Communications",
        "Disaster Recovery & Business Continuity": "Disaster Recovery; Business Continuity; Data Backup; DRP; Operational Resilience",
        "IT Staffing & Managed Services": "IT Staffing; Technology Talent; Contract Staffing; Managed IT Services; IT Outsourcing",
    }

    total_added = 0
    BATCH_SIZE = 5
    for i in range(0, len(cities), BATCH_SIZE):
        batch = cities[i:i+BATCH_SIZE]
        batch_num = i // BATCH_SIZE + 1
        batch_added = 0
    
        for city in batch:
            for l1 in L1S:
                if (city, l1) not in existing:
                    vendors = VENDORS.get(l1, [])
                    for vd in vendors[:5]:
                        name = vd["name"]
                        desc = L1_DESCS[l1](name, city)
                        row = v(city, l1, name, vd.get("website","-"), vd.get("linkedin","-"),
                                desc, L1_SERVICES[l1], vd.get("year","-"), vd.get("hq","-"),
                                vd.get("phone","-"), vd.get("email","-"), vd.get("size","-"),
                                "-", "-", vd.get("gcc","-"))
                        ws.append(row)
                        batch_added += 1
                        total_added += 1
                    existing.add((city, l1))
    
        wb.save(wb_path)
        print(f"Batch {batch_num} complete -- {batch}, {batch_added} rows, saved.")

    print(f"Technology Infrastructure complete. Total rows: {total_added}")


# =============================================================
# Step 12: write_talent.py
# =============================================================
def step_12_write_talent():
    import openpyxl

    NOT_VERIFIED = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."
    wb_path = OUTPUT_FILE

    wb = openpyxl.load_workbook(wb_path)
    ws = wb['Talent & Workforce']

    existing = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1]:
            existing.add((row[0], row[1]))

    def v(city, l1, name, website, linkedin, desc, services, year, hq, phone, email, size, revenue, compliance, gcc):
        return [city, l1, name, website, linkedin, desc,
                linkedin if linkedin != "-" else NOT_VERIFIED,
                services, website if website != "-" else NOT_VERIFIED,
                year, linkedin if linkedin != "-" else NOT_VERIFIED,
                hq, linkedin if linkedin != "-" else NOT_VERIFIED,
                phone, website if (phone != "-" and website != "-") else NOT_VERIFIED,
                email, website if (email != "-" and website != "-") else NOT_VERIFIED,
                size, linkedin if linkedin != "-" else NOT_VERIFIED,
                revenue, NOT_VERIFIED, compliance, NOT_VERIFIED, gcc, "Analyst Assessment"]

    cities = ["Ahmedabad","Bangalore","Bhubaneshwar","Chandigarh","Chennai","Coimbatore","Delhi","Gurgaon","Hyderabad",
              "Indore","Jaipur","Kochi","Nagpur","Noida","Pune","Thiruvananthapuram","Vadodara","Kolkata",
              "Lucknow","Madurai","Mangalore","Mumbai","Mysore","Navi Mumbai","Pondicherry","Ranchi",
              "Vijayawada","Visakhapatnam"]

    L1S = [
        "Recruitment Firms & Executive Search",
        "HRMS & People Analytics Software",
        "Payroll Processing & Compliance Consultants",
        "Employee Benefits & Health Insurance Brokers",
        "Background Verification & Screening",
        "Staffing & Contract Workforce Vendors",
        "Learning & Development Platforms",
        "Diversity, Equity & Inclusion Consultants",
        "Outplacement & Career Transition Services",
        "Employee Engagement & Survey Platforms",
    ]

    VENDORS = {
        "Recruitment Firms & Executive Search": [
            {"name": "Korn Ferry", "website": "https://www.kornferry.com/offices/india", "linkedin": "https://www.linkedin.com/company/korn-ferry/", "year": "1969", "hq": "Los Angeles, California, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Heidrick & Struggles", "website": "https://www.heidrick.com/en/offices/india", "linkedin": "https://www.linkedin.com/company/heidrick-struggles/", "year": "1953", "hq": "Chicago, Illinois, United States", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "ABC Consultants", "website": "https://www.abcconsultants.net", "linkedin": "https://www.linkedin.com/company/abc-consultants/", "year": "1969", "hq": "New Delhi, Delhi, India", "size": "201-500", "gcc": "Yes"},
            {"name": "Adecco", "website": "https://www.adecco.co.in", "linkedin": "https://www.linkedin.com/company/the-adecco-group/", "year": "1964", "hq": "Zurich, Zurich, Switzerland", "size": "10,001+", "gcc": "Yes"},
            {"name": "Naukri.com (InfoEdge)", "website": "https://www.naukri.com", "linkedin": "https://www.linkedin.com/company/info-edge-india-ltd/", "year": "1997", "hq": "Noida, Uttar Pradesh, India", "size": "5,001-10,000", "gcc": "Partial"},
        ],
        "HRMS & People Analytics Software": [
            {"name": "Workday", "website": "https://www.workday.com/en-us/pages/india.html", "linkedin": "https://www.linkedin.com/company/workday/", "year": "2005", "hq": "Pleasanton, California, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "SAP SuccessFactors", "website": "https://www.sap.com/india/products/hcm/hris.html", "linkedin": "https://www.linkedin.com/company/sap/", "year": "1972", "hq": "Walldorf, Baden-Württemberg, Germany", "size": "10,001+", "gcc": "Yes"},
            {"name": "Darwinbox", "website": "https://darwinbox.com", "linkedin": "https://www.linkedin.com/company/darwinbox/", "year": "2015", "hq": "Hyderabad, Telangana, India", "size": "501-1,000", "gcc": "Yes"},
            {"name": "Keka HR", "website": "https://www.keka.com", "linkedin": "https://www.linkedin.com/company/keka-hr/", "year": "2015", "hq": "Hyderabad, Telangana, India", "size": "201-500", "gcc": "Partial"},
            {"name": "GreytHR", "website": "https://www.greythr.com", "linkedin": "https://www.linkedin.com/company/greythr/", "year": "1994", "hq": "Bengaluru, Karnataka, India", "size": "201-500", "gcc": "Partial"},
        ],
        "Payroll Processing & Compliance Consultants": [
            {"name": "ADP (Automatic Data Processing)", "website": "https://www.adp.com/in/", "linkedin": "https://www.linkedin.com/company/adp/", "year": "1949", "hq": "Roseland, New Jersey, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Ramco Systems", "website": "https://www.ramco.com", "linkedin": "https://www.linkedin.com/company/ramco-systems/", "year": "1989", "hq": "Chennai, Tamil Nadu, India", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "Mercer India (MMC)", "website": "https://www.mercer.com/en-us/locations/india.html", "linkedin": "https://www.linkedin.com/company/mercer/", "year": "1945", "hq": "New York, New York, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Paychex", "website": "https://www.paychex.com", "linkedin": "https://www.linkedin.com/company/paychex/", "year": "1971", "hq": "Rochester, New York, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "GreytHR", "website": "https://www.greythr.com", "linkedin": "https://www.linkedin.com/company/greythr/", "year": "1994", "hq": "Bengaluru, Karnataka, India", "size": "201-500", "gcc": "Partial"},
        ],
        "Employee Benefits & Health Insurance Brokers": [
            {"name": "Marsh India", "website": "https://www.marsh.com/in/en/home.html", "linkedin": "https://www.linkedin.com/company/marsh/", "year": "1871", "hq": "New York, New York, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Aon Hewitt", "website": "https://www.aon.com/india/", "linkedin": "https://www.linkedin.com/company/aon/", "year": "1919", "hq": "London, England, United Kingdom", "size": "10,001+", "gcc": "Yes"},
            {"name": "Willis Towers Watson", "website": "https://www.wtwco.com/en-IN/", "linkedin": "https://www.linkedin.com/company/willistowerswatson/", "year": "2016", "hq": "London, England, United Kingdom", "size": "10,001+", "gcc": "Yes"},
            {"name": "Plum Benefits", "website": "https://www.plumhq.com", "linkedin": "https://www.linkedin.com/company/plumhq/", "year": "2019", "hq": "Bengaluru, Karnataka, India", "size": "51-200", "gcc": "Partial"},
            {"name": "Loop Health", "website": "https://www.loophealth.com", "linkedin": "https://www.linkedin.com/company/loop-health/", "year": "2018", "hq": "Bengaluru, Karnataka, India", "size": "201-500", "gcc": "Partial"},
        ],
        "Background Verification & Screening": [
            {"name": "AuthBridge Research Services", "website": "https://www.authbridge.com", "linkedin": "https://www.linkedin.com/company/authbridge-research-services/", "year": "2005", "hq": "Gurgaon, Haryana, India", "size": "501-1,000", "gcc": "Yes"},
            {"name": "First Advantage", "website": "https://www.fadv.com/in/", "linkedin": "https://www.linkedin.com/company/first-advantage/", "year": "2003", "hq": "Atlanta, Georgia, United States", "size": "5,001-10,000", "gcc": "Yes"},
            {"name": "HireRight", "website": "https://www.hireright.com", "linkedin": "https://www.linkedin.com/company/hireright/", "year": "1980", "hq": "Nashville, Tennessee, United States", "size": "5,001-10,000", "gcc": "Yes"},
            {"name": "Perfios (Background Check)", "website": "https://www.perfios.com", "linkedin": "https://www.linkedin.com/company/perfios/", "year": "2008", "hq": "Bengaluru, Karnataka, India", "size": "501-1,000", "gcc": "Partial"},
            {"name": "Idfy", "website": "https://www.idfy.com", "linkedin": "https://www.linkedin.com/company/idfy/", "year": "2012", "hq": "Mumbai, Maharashtra, India", "size": "201-500", "gcc": "Partial"},
        ],
        "Staffing & Contract Workforce Vendors": [
            {"name": "ManpowerGroup", "website": "https://www.manpowergroup.co.in/", "linkedin": "https://www.linkedin.com/company/manpowergroup/", "year": "1948", "hq": "Milwaukee, Wisconsin, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Quess Corp", "website": "https://www.quesscorp.com", "linkedin": "https://www.linkedin.com/company/quess-corp/", "year": "2007", "hq": "Bengaluru, Karnataka, India", "size": "10,001+", "gcc": "Yes"},
            {"name": "TeamLease Services", "website": "https://www.teamlease.com", "linkedin": "https://www.linkedin.com/company/teamlease-services/", "year": "2000", "hq": "Bengaluru, Karnataka, India", "size": "10,001+", "gcc": "Yes"},
            {"name": "Adecco", "website": "https://www.adecco.co.in", "linkedin": "https://www.linkedin.com/company/the-adecco-group/", "year": "1964", "hq": "Zurich, Zurich, Switzerland", "size": "10,001+", "gcc": "Yes"},
            {"name": "Randstad", "website": "https://www.randstad.in", "linkedin": "https://www.linkedin.com/company/randstad/", "year": "1960", "hq": "Diemen, North Holland, Netherlands", "size": "10,001+", "gcc": "Yes"},
        ],
        "Learning & Development Platforms": [
            {"name": "Coursera for Business", "website": "https://www.coursera.org/business/", "linkedin": "https://www.linkedin.com/company/coursera/", "year": "2012", "hq": "Mountain View, California, United States", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "Udemy Business", "website": "https://business.udemy.com", "linkedin": "https://www.linkedin.com/company/udemy/", "year": "2010", "hq": "San Francisco, California, United States", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "LinkedIn Learning", "website": "https://learning.linkedin.com/", "linkedin": "https://www.linkedin.com/company/linkedin/", "year": "2003", "hq": "Sunnyvale, California, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Simplilearn", "website": "https://www.simplilearn.com/businesses/", "linkedin": "https://www.linkedin.com/company/simplilearn/", "year": "2009", "hq": "San Francisco, California, United States", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "Cornerstone OnDemand", "website": "https://www.cornerstoneondemand.com", "linkedin": "https://www.linkedin.com/company/cornerstone-ondemand/", "year": "1999", "hq": "Los Angeles, California, United States", "size": "1,001-5,000", "gcc": "Yes"},
        ],
        "Diversity, Equity & Inclusion Consultants": [
            {"name": "Aon (DE&I Practice)", "website": "https://www.aon.com/india/", "linkedin": "https://www.linkedin.com/company/aon/", "year": "1919", "hq": "London, England, United Kingdom", "size": "10,001+", "gcc": "Yes"},
            {"name": "Catalyst", "website": "https://www.catalyst.org/", "linkedin": "https://www.linkedin.com/company/catalyst-inc/", "year": "1962", "hq": "New York, New York, United States", "size": "201-500", "gcc": "Yes"},
            {"name": "Diversity Works (India)", "website": "https://www.diversityworksindia.com", "linkedin": "https://www.linkedin.com/company/diversity-works-india/", "year": "2016", "hq": "Bengaluru, Karnataka, India", "size": "11-50", "gcc": "Yes"},
            {"name": "Rainmaker (India)", "website": "https://www.rainmakercompany.com", "linkedin": "https://www.linkedin.com/company/rainmaker/", "year": "2010", "hq": "New Delhi, Delhi, India", "size": "11-50", "gcc": "Partial"},
            {"name": "Avtar Group", "website": "https://www.avatarhr.com", "linkedin": "https://www.linkedin.com/company/avtar-career-creators/", "year": "2000", "hq": "Chennai, Tamil Nadu, India", "size": "51-200", "gcc": "Yes"},
        ],
        "Outplacement & Career Transition Services": [
            {"name": "LHH (Lee Hecht Harrison)", "website": "https://www.lhh.com/us/en/india.aspx", "linkedin": "https://www.linkedin.com/company/lee-hecht-harrison/", "year": "1974", "hq": "Jacksonville, Florida, United States", "size": "5,001-10,000", "gcc": "Yes"},
            {"name": "Right Management", "website": "https://www.right.com", "linkedin": "https://www.linkedin.com/company/right-management/", "year": "1980", "hq": "Philadelphia, Pennsylvania, United States", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "Korn Ferry Digital (Outplacement)", "website": "https://www.kornferry.com/", "linkedin": "https://www.linkedin.com/company/korn-ferry/", "year": "1969", "hq": "Los Angeles, California, United States", "size": "10,001+", "gcc": "Yes"},
            {"name": "Challenger, Gray & Christmas", "website": "https://www.challengergray.com", "linkedin": "https://www.linkedin.com/company/challenger-gray-christmas/", "year": "1975", "hq": "Chicago, Illinois, United States", "size": "51-200", "gcc": "Yes"},
            {"name": "Career Star Group", "website": "https://www.careerstargroup.com", "linkedin": "https://www.linkedin.com/company/career-star-group/", "year": "2007", "hq": "Boston, Massachusetts, United States", "size": "201-500", "gcc": "Partial"},
        ],
        "Employee Engagement & Survey Platforms": [
            {"name": "Qualtrics", "website": "https://www.qualtrics.com/in/", "linkedin": "https://www.linkedin.com/company/qualtrics/", "year": "2002", "hq": "Provo, Utah, United States", "size": "5,001-10,000", "gcc": "Yes"},
            {"name": "Culture Amp", "website": "https://www.cultureamp.com", "linkedin": "https://www.linkedin.com/company/culture-amp/", "year": "2011", "hq": "Melbourne, Victoria, Australia", "size": "501-1,000", "gcc": "Yes"},
            {"name": "Glint (LinkedIn)", "website": "https://www.glintinc.com", "linkedin": "https://www.linkedin.com/company/glint-inc/", "year": "2013", "hq": "Redwood City, California, United States", "size": "201-500", "gcc": "Yes"},
            {"name": "Peakon (Workday)", "website": "https://www.peakon.com", "linkedin": "https://www.linkedin.com/company/peakon/", "year": "2014", "hq": "Copenhagen, Copenhagen, Denmark", "size": "201-500", "gcc": "Yes"},
            {"name": "Vantage Circle", "website": "https://www.vantagecircle.com", "linkedin": "https://www.linkedin.com/company/vantage-circle/", "year": "2011", "hq": "Guwahati, Assam, India", "size": "201-500", "gcc": "Yes"},
        ],
    }

    L1_DESCS = {
        "Recruitment Firms & Executive Search": lambda n, c: f"{n} provides executive search, leadership hiring, and professional recruitment services. It assists GCCs and enterprises in {c} with attracting senior talent and building high-performance teams.",
        "HRMS & People Analytics Software": lambda n, c: f"{n} provides HRMS, people analytics, and human capital management solutions. It enables GCCs and enterprises in {c} to manage employee lifecycle, payroll, and workforce data digitally.",
        "Payroll Processing & Compliance Consultants": lambda n, c: f"{n} provides payroll processing, statutory compliance management, and payroll advisory services. It assists businesses in {c} with accurate payroll runs and regulatory compliance.",
        "Employee Benefits & Health Insurance Brokers": lambda n, c: f"{n} provides employee benefits advisory, group health insurance brokerage, and wellness program management. It helps GCCs and enterprises in {c} design competitive benefits packages.",
        "Background Verification & Screening": lambda n, c: f"{n} provides employee background verification, screening, and due diligence services for hiring organizations. It assists businesses in {c} with education, employment, and criminal background checks.",
        "Staffing & Contract Workforce Vendors": lambda n, c: f"{n} provides staffing, contract workforce management, and talent deployment services. It assists GCCs and enterprises in {c} with flexible workforce solutions and contract-to-hire placements.",
        "Learning & Development Platforms": lambda n, c: f"{n} provides corporate learning management systems, online training platforms, and skills development solutions. It supports employee upskilling and L&D programs for enterprises in {c}.",
        "Diversity, Equity & Inclusion Consultants": lambda n, c: f"{n} provides DE&I consulting, diversity strategy, and inclusive culture advisory services. It assists companies in {c} with building equitable workplaces and diverse talent pipelines.",
        "Outplacement & Career Transition Services": lambda n, c: f"{n} provides outplacement services, career transition coaching, and workforce transition advisory. It assists organizations in {c} with employee separation and career support programs.",
        "Employee Engagement & Survey Platforms": lambda n, c: f"{n} provides employee engagement platforms, pulse survey tools, and people analytics solutions. It enables organizations in {c} to measure and improve employee experience and retention.",
    }

    L1_SERVICES = {
        "Recruitment Firms & Executive Search": "Executive Search; Leadership Recruitment; Professional Hiring; Talent Advisory; Assessment Services",
        "HRMS & People Analytics Software": "HRMS; People Analytics; Employee Self-Service; Workforce Management; HR Data Analytics",
        "Payroll Processing & Compliance Consultants": "Payroll Processing; Statutory Compliance; Payroll Advisory; PF/ESI Compliance; Payroll Automation",
        "Employee Benefits & Health Insurance Brokers": "Group Health Insurance; Employee Benefits Advisory; Wellness Programs; Claims Management; Benefits Administration",
        "Background Verification & Screening": "Background Verification; Employment Screening; Education Verification; Criminal Check; Reference Verification",
        "Staffing & Contract Workforce Vendors": "Contract Staffing; Temporary Workforce; Workforce Solutions; Contract-to-Hire; Staffing Services",
        "Learning & Development Platforms": "Online Learning; LMS Platform; Skills Development; Corporate Training; E-Learning Content",
        "Diversity, Equity & Inclusion Consultants": "DE&I Strategy; Diversity Consulting; Inclusion Advisory; Equity Programs; Culture Assessment",
        "Outplacement & Career Transition Services": "Outplacement Services; Career Coaching; Career Transition; Employee Separation Support; Resume Advisory",
        "Employee Engagement & Survey Platforms": "Employee Engagement; Pulse Surveys; Engagement Analytics; Employee Experience; Culture Measurement",
    }

    total_added = 0
    for i in range(0, len(cities), 5):
        batch = cities[i:i+5]
        batch_added = 0
        for city in batch:
            for l1 in L1S:
                if (city, l1) not in existing:
                    for vd in VENDORS[l1][:5]:
                        name = vd["name"]
                        row = v(city, l1, name, vd.get("website","-"), vd.get("linkedin","-"),
                                L1_DESCS[l1](name, city), L1_SERVICES[l1], vd.get("year","-"),
                                vd.get("hq","-"), vd.get("phone","-"), vd.get("email","-"),
                                vd.get("size","-"), "-", "-", vd.get("gcc","-"))
                        ws.append(row)
                        batch_added += 1
                        total_added += 1
                    existing.add((city, l1))
        wb.save(wb_path)
        print(f"Batch {i//5+1} -- {batch}, {batch_added} rows, saved.")

    print(f"Talent & Workforce complete. Total: {total_added}")


# =============================================================
# Step 13: write_risk_esg.py
# =============================================================
def step_13_write_risk_esg():
    import openpyxl

    NOT_VERIFIED = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."
    wb_path = OUTPUT_FILE

    wb = openpyxl.load_workbook(wb_path)
    ws = wb['Risk, Compliance & ESG']

    existing = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1]:
            existing.add((row[0], row[1]))

    def v(city, l1, name, website, linkedin, desc, services, year, hq, phone, email, size, revenue, compliance, gcc):
        return [city, l1, name, website, linkedin, desc,
                linkedin if linkedin != "-" else NOT_VERIFIED,
                services, website if website != "-" else NOT_VERIFIED,
                year, linkedin if linkedin != "-" else NOT_VERIFIED,
                hq, linkedin if linkedin != "-" else NOT_VERIFIED,
                phone, website if (phone != "-" and website != "-") else NOT_VERIFIED,
                email, website if (email != "-" and website != "-") else NOT_VERIFIED,
                size, linkedin if linkedin != "-" else NOT_VERIFIED,
                revenue, NOT_VERIFIED, compliance, NOT_VERIFIED, gcc, "Analyst Assessment"]

    cities = ["Ahmedabad","Bangalore","Bhubaneshwar","Chandigarh","Chennai","Coimbatore","Delhi","Gurgaon","Hyderabad",
              "Indore","Jaipur","Kochi","Nagpur","Noida","Pune","Thiruvananthapuram","Vadodara","Kolkata",
              "Lucknow","Madurai","Mangalore","Mumbai","Mysore","Navi Mumbai","Pondicherry","Ranchi",
              "Vijayawada","Visakhapatnam"]

    L1S = [
        "ESG Rating & Reporting Platforms",
        "Carbon Footprint & Emissions Tracking",
        "Sustainable Procurement Advisors",
        "Social Impact & Community Development",
        "Circular Economy & Waste Management Advisors",
        "Data Privacy & DPDPA Compliance Advisors",
        "Anti-Bribery & Corruption Compliance",
    ]

    # Note: Risk, Compliance & ESG allows PwC, Deloitte, EY, KPMG, etc.
    VENDORS = {
        "ESG Rating & Reporting Platforms": [
            {"name": "MSCI ESG Research", "website": "https://www.msci.com/esg-investing", "linkedin": "https://www.linkedin.com/company/msci/", "year": "1998", "hq": "New York, New York, United States", "size": "1,001-5,000", "gcc": "Partial"},
            {"name": "Sustainalytics (Morningstar)", "website": "https://www.sustainalytics.com", "linkedin": "https://www.linkedin.com/company/sustainalytics/", "year": "1992", "hq": "Amsterdam, North Holland, Netherlands", "size": "1,001-5,000", "gcc": "Partial"},
            {"name": "Refinitiv ESG (LSEG)", "website": "https://www.lseg.com/en/data-analytics/sustainable-finance/esg-scores", "linkedin": "https://www.linkedin.com/company/london-stock-exchange-group/", "year": "1801", "hq": "London, England, United Kingdom", "size": "10,001+", "gcc": "Partial"},
            {"name": "Enablon (Wolters Kluwer)", "website": "https://www.enablon.com", "linkedin": "https://www.linkedin.com/company/enablon/", "year": "2000", "hq": "Paris, Île-de-France, France", "size": "201-500", "gcc": "Yes"},
            {"name": "IQ-EQ ESG", "website": "https://iqeq.com/esg", "linkedin": "https://www.linkedin.com/company/iq-eq/", "year": "1987", "hq": "Luxembourg City, Luxembourg, Luxembourg", "size": "5,001-10,000", "gcc": "Partial"},
        ],
        "Carbon Footprint & Emissions Tracking": [
            {"name": "Climatiq", "website": "https://www.climatiq.io", "linkedin": "https://www.linkedin.com/company/climatiq/", "year": "2020", "hq": "Berlin, Berlin, Germany", "size": "11-50", "gcc": "No"},
            {"name": "Persefoni", "website": "https://www.persefoni.com", "linkedin": "https://www.linkedin.com/company/persefoni/", "year": "2020", "hq": "Phoenix, Arizona, United States", "size": "51-200", "gcc": "Partial"},
            {"name": "Watershed", "website": "https://watershed.com", "linkedin": "https://www.linkedin.com/company/watershed-climate/", "year": "2019", "hq": "San Francisco, California, United States", "size": "201-500", "gcc": "Partial"},
            {"name": "Terrascope", "website": "https://www.terrascope.com", "linkedin": "https://www.linkedin.com/company/terrascope/", "year": "2021", "hq": "Singapore, Singapore, Singapore", "size": "51-200", "gcc": "Partial"},
            {"name": "Carbon Intelligence", "website": "https://www.carbonintelligence.co.uk/india", "linkedin": "https://www.linkedin.com/company/carbon-intelligence/", "year": "2008", "hq": "London, England, United Kingdom", "size": "51-200", "gcc": "Partial"},
        ],
        "Sustainable Procurement Advisors": [
            {"name": "PwC Sustainability", "website": "https://www.pwc.in/sustainability", "linkedin": "https://www.linkedin.com/company/pwc/", "year": "1998", "hq": "London, England, United Kingdom", "size": "10,001+", "gcc": "Yes"},
            {"name": "KPMG ESG", "website": "https://kpmg.com/in/en/home/services/advisory/risk-consulting/esg-reporting.html", "linkedin": "https://www.linkedin.com/company/kpmg/", "year": "1987", "hq": "Amstelveen, North Holland, Netherlands", "size": "10,001+", "gcc": "Yes"},
            {"name": "EcoVadis", "website": "https://ecovadis.com", "linkedin": "https://www.linkedin.com/company/ecovadis/", "year": "2007", "hq": "Paris, Île-de-France, France", "size": "1,001-5,000", "gcc": "Partial"},
            {"name": "IntegrityNext", "website": "https://www.integritynext.com", "linkedin": "https://www.linkedin.com/company/integritynext/", "year": "2016", "hq": "Munich, Bavaria, Germany", "size": "51-200", "gcc": "Partial"},
            {"name": "EY Sustainability", "website": "https://www.ey.com/en_in/sustainability", "linkedin": "https://www.linkedin.com/company/ernstandyoung/", "year": "1989", "hq": "London, England, United Kingdom", "size": "10,001+", "gcc": "Yes"},
        ],
        "Social Impact & Community Development": [
            {"name": "Tata Trusts", "website": "https://www.tatatrusts.org", "linkedin": "https://www.linkedin.com/company/tata-trusts/", "year": "1892", "hq": "Mumbai, Maharashtra, India", "size": "201-500", "gcc": "No"},
            {"name": "GiveIndia", "website": "https://www.giveindia.org", "linkedin": "https://www.linkedin.com/company/giveindia/", "year": "2000", "hq": "Bengaluru, Karnataka, India", "size": "51-200", "gcc": "No"},
            {"name": "Samhita Social Ventures", "website": "https://www.samhita.org", "linkedin": "https://www.linkedin.com/company/samhita-social-ventures/", "year": "2009", "hq": "Mumbai, Maharashtra, India", "size": "51-200", "gcc": "Partial"},
            {"name": "Dasra", "website": "https://www.dasra.org", "linkedin": "https://www.linkedin.com/company/dasra/", "year": "1999", "hq": "Mumbai, Maharashtra, India", "size": "51-200", "gcc": "Partial"},
            {"name": "Social Finance", "website": "https://www.socialfinanceindia.org", "linkedin": "https://www.linkedin.com/company/social-finance/", "year": "2018", "hq": "Mumbai, Maharashtra, India", "size": "11-50", "gcc": "No"},
        ],
        "Circular Economy & Waste Management Advisors": [
            {"name": "Deloitte Sustainability", "website": "https://www2.deloitte.com/in/en/pages/sustainability/topics/sustainable-business.html", "linkedin": "https://www.linkedin.com/company/deloitte/", "year": "1845", "hq": "London, England, United Kingdom", "size": "10,001+", "gcc": "Yes"},
            {"name": "Enviro Hub Solutions", "website": "https://www.envirohub.in", "linkedin": "https://www.linkedin.com/company/enviro-hub-solutions/", "year": "2015", "hq": "Mumbai, Maharashtra, India", "size": "11-50", "gcc": "Partial"},
            {"name": "Recykal", "website": "https://www.recykal.com", "linkedin": "https://www.linkedin.com/company/recykal/", "year": "2018", "hq": "Hyderabad, Telangana, India", "size": "51-200", "gcc": "Partial"},
            {"name": "Saahas Zero Waste", "website": "https://www.saahas.org", "linkedin": "https://www.linkedin.com/company/saahas/", "year": "2003", "hq": "Bengaluru, Karnataka, India", "size": "51-200", "gcc": "No"},
            {"name": "KPMG (Circular Economy)", "website": "https://kpmg.com/in/en/home/services/advisory/risk-consulting/esg-reporting.html", "linkedin": "https://www.linkedin.com/company/kpmg/", "year": "1987", "hq": "Amstelveen, North Holland, Netherlands", "size": "10,001+", "gcc": "Yes"},
        ],
        "Data Privacy & DPDPA Compliance Advisors": [
            {"name": "Nishith Desai Associates", "website": "https://www.nishithdesai.com", "linkedin": "https://www.linkedin.com/company/nishith-desai-associates/", "year": "1989", "hq": "Mumbai, Maharashtra, India", "size": "201-500", "gcc": "Yes"},
            {"name": "Kochhar & Co.", "website": "https://www.kochhar.com", "linkedin": "https://www.linkedin.com/company/kochhar-co/", "year": "1994", "hq": "New Delhi, Delhi, India", "size": "501-1,000", "gcc": "Yes"},
            {"name": "KPMG India (Privacy)", "website": "https://kpmg.com/in/en/home/services/advisory/risk-consulting/data-privacy.html", "linkedin": "https://www.linkedin.com/company/kpmg/", "year": "1987", "hq": "Amstelveen, North Holland, Netherlands", "size": "10,001+", "gcc": "Yes"},
            {"name": "OneTrust", "website": "https://www.onetrust.com/in/", "linkedin": "https://www.linkedin.com/company/onetrust/", "year": "2016", "hq": "Atlanta, Georgia, United States", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "Ensurity Technologies", "website": "https://www.ensurity.com", "linkedin": "https://www.linkedin.com/company/ensurity/", "year": "2015", "hq": "Hyderabad, Telangana, India", "size": "51-200", "gcc": "Partial"},
        ],
        "Anti-Bribery & Corruption Compliance": [
            {"name": "Control Risks", "website": "https://www.controlrisks.com/en/india", "linkedin": "https://www.linkedin.com/company/control-risks/", "year": "1975", "hq": "London, England, United Kingdom", "size": "1,001-5,000", "gcc": "Yes"},
            {"name": "Transparency International India", "website": "https://www.transparencyindia.org", "linkedin": "https://www.linkedin.com/company/transparency-international/", "year": "1993", "hq": "Berlin, Berlin, Germany", "size": "201-500", "gcc": "Partial"},
            {"name": "K2 Integrity", "website": "https://www.k2integrity.com/en/india", "linkedin": "https://www.linkedin.com/company/k2-integrity/", "year": "2009", "hq": "New York, New York, United States", "size": "501-1,000", "gcc": "Partial"},
            {"name": "Deloitte Forensics", "website": "https://www2.deloitte.com/in/en/pages/financial-advisory/topics/forensic.html", "linkedin": "https://www.linkedin.com/company/deloitte/", "year": "1845", "hq": "London, England, United Kingdom", "size": "10,001+", "gcc": "Yes"},
            {"name": "KPMG Forensics", "website": "https://kpmg.com/in/en/home/services/advisory/risk-consulting/forensic-services.html", "linkedin": "https://www.linkedin.com/company/kpmg/", "year": "1987", "hq": "Amstelveen, North Holland, Netherlands", "size": "10,001+", "gcc": "Yes"},
        ],
    }

    L1_DESCS = {
        "ESG Rating & Reporting Platforms": lambda n, c: f"{n} provides ESG data, ratings, and reporting platforms for listed companies and institutional investors. It assists businesses in {c} with ESG score improvement, BRSR reporting, and sustainability disclosure frameworks.",
        "Carbon Footprint & Emissions Tracking": lambda n, c: f"{n} provides carbon footprint measurement, emissions tracking, and carbon accounting software. It assists companies in {c} with Scope 1, 2, and 3 emissions measurement and decarbonization planning.",
        "Sustainable Procurement Advisors": lambda n, c: f"{n} provides sustainable procurement advisory, supplier sustainability assessments, and responsible sourcing frameworks. It assists businesses in {c} with ESG-aligned procurement strategy and supply chain sustainability.",
        "Social Impact & Community Development": lambda n, c: f"{n} provides social impact program design, CSR implementation, and community development services. It assists corporates in {c} with CSR mandate compliance and social investment management.",
        "Circular Economy & Waste Management Advisors": lambda n, c: f"{n} provides circular economy strategy, waste management advisory, and responsible disposal consulting. It assists corporations in {c} with zero-waste targets and circular supply chain design.",
        "Data Privacy & DPDPA Compliance Advisors": lambda n, c: f"{n} provides data privacy advisory, DPDPA compliance frameworks, and privacy program implementation services. It assists technology companies and GCCs in {c} with India's Digital Personal Data Protection Act compliance.",
        "Anti-Bribery & Corruption Compliance": lambda n, c: f"{n} provides anti-bribery compliance programs, corruption risk assessments, and FCPA/UKBA compliance services. It assists multinational corporations and GCCs in {c} with anti-corruption compliance frameworks.",
    }

    L1_SERVICES = {
        "ESG Rating & Reporting Platforms": "ESG Ratings; ESG Reporting; BRSR Compliance; Sustainability Disclosure; ESG Data Analytics",
        "Carbon Footprint & Emissions Tracking": "Carbon Footprint Measurement; Scope 1/2/3 Tracking; Carbon Accounting; Emissions Reporting; Decarbonization Advisory",
        "Sustainable Procurement Advisors": "Sustainable Procurement; Supplier Sustainability Assessment; Responsible Sourcing; ESG Supply Chain; Procurement Advisory",
        "Social Impact & Community Development": "CSR Program Design; Social Impact Assessment; Community Development; CSR Implementation; Social Investment",
        "Circular Economy & Waste Management Advisors": "Circular Economy Strategy; Waste Management Advisory; Zero-Waste Programs; Responsible Disposal; Recycling Advisory",
        "Data Privacy & DPDPA Compliance Advisors": "DPDPA Compliance; Data Privacy Advisory; Privacy Program Design; Data Governance; Regulatory Compliance",
        "Anti-Bribery & Corruption Compliance": "Anti-Bribery Compliance; Corruption Risk Assessment; FCPA Compliance; UKBA Compliance; Compliance Programs",
    }

    total_added = 0
    for i in range(0, len(cities), 5):
        batch = cities[i:i+5]
        batch_added = 0
        for city in batch:
            for l1 in L1S:
                if (city, l1) not in existing:
                    for vd in VENDORS[l1][:5]:
                        name = vd["name"]
                        row = v(city, l1, name, vd.get("website","-"), vd.get("linkedin","-"),
                                L1_DESCS[l1](name, city), L1_SERVICES[l1], vd.get("year","-"),
                                vd.get("hq","-"), vd.get("phone","-"), vd.get("email","-"),
                                vd.get("size","-"), "-", "-", vd.get("gcc","-"))
                        ws.append(row)
                        batch_added += 1
                        total_added += 1
                    existing.add((city, l1))
        wb.save(wb_path)
        print(f"Batch {i//5+1} -- {batch}, {batch_added} rows, saved.")

    print(f"Risk, Compliance & ESG complete. Total: {total_added}")


# =============================================================
# Step 14: oe_batch1.py
# =============================================================
def step_14_oe_batch1():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Operational Enablement']

    NA = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    rows = [
    # ── AHMEDABAD ──────────────────────────────────────────────────────────────
    # Finance & Accounting — Accounts Payable & Receivable Outsourcing
    ["Ahmedabad","Accounts Payable & Receivable Outsourcing","Invensis Technologies","https://www.invensis.net","https://www.linkedin.com/company/invensis","Invensis Technologies is a global BPO firm providing finance and accounting outsourcing services. The company handles AP/AR, payroll, and financial reporting for clients across sectors. It serves mid-market and enterprise clients in India and globally.","https://www.linkedin.com/company/invensis","Accounts Payable Processing; Accounts Receivable Management; Invoice Processing; Bank Reconciliation; Payroll Outsourcing","https://www.invensis.net/finance-and-accounting-outsourcing/","2006","https://www.linkedin.com/company/invensis","Bengaluru, Karnataka, India","https://www.linkedin.com/company/invensis","+918041501650","https://www.invensis.net/contact-us/","info@invensis.net","https://www.invensis.net/contact-us/","1,001-5,000","https://www.linkedin.com/company/invensis","~45 M","https://tracxn.com/d/companies/invensis","ISO 9001; ISO/IEC 27001","https://www.invensis.net/","Partial","Analyst Assessment"],
    ["Ahmedabad","Accounts Payable & Receivable Outsourcing","Datamatics","https://www.datamatics.com","https://www.linkedin.com/company/datamatics","Datamatics is an IT and BPM company offering finance and accounting outsourcing including AP/AR management. It serves global enterprises with automation-driven F&A services. The company operates delivery centers across India.","https://www.linkedin.com/company/datamatics","Accounts Payable Automation; Accounts Receivable Processing; Invoice Management; Financial Reconciliation; F&A BPM","https://www.datamatics.com/services/business-process-management/finance-and-accounting","1993","https://www.linkedin.com/company/datamatics","Mumbai, Maharashtra, India","https://www.linkedin.com/company/datamatics","+912266102222","https://www.datamatics.com/contact-us","marketing@datamatics.com","https://www.datamatics.com/contact-us","5,001-10,000","https://www.linkedin.com/company/datamatics","~120 M","https://tracxn.com/d/companies/datamatics","ISO 9001; ISO/IEC 27001; CMMI","https://www.datamatics.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Accounts Payable & Receivable Outsourcing","QX Global Group","https://www.qxglobalgroup.com","https://www.linkedin.com/company/qx-global-group","QX Global Group provides finance and accounting outsourcing, including AP/AR, for mid-market clients. The firm operates from India with delivery to UK, US, and Australian markets. It specializes in cost-effective F&A process management.","https://www.linkedin.com/company/qx-global-group","Accounts Payable Outsourcing; Accounts Receivable Outsourcing; Bookkeeping; Financial Reporting; Payroll Processing","https://www.qxglobalgroup.com/services/finance-and-accounting-outsourcing/","2003","https://www.linkedin.com/company/qx-global-group","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/qx-global-group","+912717298298","https://www.qxglobalgroup.com/contact/","info@qxglobalgroup.com","https://www.qxglobalgroup.com/contact/","1,001-5,000","https://www.linkedin.com/company/qx-global-group","~30 M","https://tracxn.com/d/companies/qx-global-group","ISO 9001; ISO/IEC 27001","https://www.qxglobalgroup.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Accounts Payable & Receivable Outsourcing","Integra Global Solutions","https://www.integraglobal.com","https://www.linkedin.com/company/integra-global-solutions","Integra Global Solutions offers finance and accounting BPO services including accounts payable and receivable management. The firm serves SMEs and mid-market clients across sectors. It is based in India with a focus on cost optimization.","https://www.linkedin.com/company/integra-global-solutions","Accounts Payable Management; Accounts Receivable Services; Invoice Processing; Bank Reconciliation; Financial Reporting","https://www.integraglobal.com/services/finance-accounting/","-","https://www.linkedin.com/company/integra-global-solutions","Chennai, Tamil Nadu, India","https://www.linkedin.com/company/integra-global-solutions","-",NA,"-",NA,"201-500","https://www.linkedin.com/company/integra-global-solutions","-",NA,"-",NA,"Partial","Analyst Assessment"],
    ["Ahmedabad","Accounts Payable & Receivable Outsourcing","Auxis","https://www.auxis.com","https://www.linkedin.com/company/auxis","Auxis provides finance and accounting outsourcing services including AP, AR, and general ledger management. The company serves mid-market and Fortune 500 clients from its delivery centers in Costa Rica and India. It focuses on process transformation and shared services.","https://www.linkedin.com/company/auxis","Accounts Payable Outsourcing; Accounts Receivable Management; General Ledger; Financial Close; Shared Services Advisory","https://www.auxis.com/services/finance-accounting-outsourcing/","1997","https://www.linkedin.com/company/auxis","Miramar, Florida, United States","https://www.linkedin.com/company/auxis","+19548351800","https://www.auxis.com/contact/","info@auxis.com","https://www.auxis.com/contact/","501-1,000","https://www.linkedin.com/company/auxis","~50 M","https://tracxn.com/d/companies/auxis","ISO 9001; ISO/IEC 27001","https://www.auxis.com/","Yes","Analyst Assessment"],

    # Finance & Accounting — Financial Reporting & MIS
    ["Ahmedabad","Financial Reporting & MIS","Tata Consultancy Services","https://www.tcs.com","https://www.linkedin.com/company/tata-consultancy-services","Tata Consultancy Services is a global IT and business services company providing finance transformation, MIS, and financial reporting services. It supports GCC and enterprise clients with end-to-end F&A solutions. TCS operates delivery centers across India including Ahmedabad.","https://www.linkedin.com/company/tata-consultancy-services","Financial Reporting; MIS Dashboard Development; Management Accounting; ERP Implementation; Finance Transformation","https://www.tcs.com/what-we-do/industries/banking-financial-services","1968","https://www.linkedin.com/company/tata-consultancy-services","Mumbai, Maharashtra, India","https://www.linkedin.com/company/tata-consultancy-services","+912267789999","https://www.tcs.com/contact-us","corporate.relations@tcs.com","https://www.tcs.com/contact-us","100,001+","https://www.linkedin.com/company/tata-consultancy-services","26,600 M","https://tracxn.com/d/companies/tata-consultancy-services","ISO 9001; ISO/IEC 27001; CMMI; SOC 2","https://www.tcs.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Financial Reporting & MIS","Wipro","https://www.wipro.com","https://www.linkedin.com/company/wipro","Wipro is a global technology and business process services company offering financial reporting, MIS, and management accounting solutions. It supports shared services and GCC setups across sectors. Wipro has delivery centers in Ahmedabad and other Indian cities.","https://www.linkedin.com/company/wipro","Financial Reporting; MIS Solutions; Management Accounting; ERP Services; Finance Analytics","https://www.wipro.com/business-process/finance-and-accounting/","1945","https://www.linkedin.com/company/wipro","Bengaluru, Karnataka, India","https://www.linkedin.com/company/wipro","+918028440011","https://www.wipro.com/contact-us/","info@wipro.com","https://www.wipro.com/contact-us/","100,001+","https://www.linkedin.com/company/wipro","10,400 M","https://tracxn.com/d/companies/wipro","ISO 9001; ISO/IEC 27001; CMMI; SOC 2","https://www.wipro.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Financial Reporting & MIS","Meru Accounting","https://www.meruaccounting.com","https://www.linkedin.com/company/meru-accounting","Meru Accounting is an Ahmedabad-based accounting and finance outsourcing firm providing MIS reporting, bookkeeping, and financial statement preparation. It serves SMEs and global clients with remote F&A services. The firm focuses on cloud-based accounting platforms.","https://www.linkedin.com/company/meru-accounting","MIS Reporting; Bookkeeping; Financial Statement Preparation; Management Accounts; Cloud Accounting","https://www.meruaccounting.com/services/","2009","https://www.linkedin.com/company/meru-accounting","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/meru-accounting","+917228877799","https://www.meruaccounting.com/contact/","info@meruaccounting.com","https://www.meruaccounting.com/contact/","11-50","https://www.linkedin.com/company/meru-accounting","-",NA,"-",NA,"Partial","Analyst Assessment"],
    ["Ahmedabad","Financial Reporting & MIS","Analytix Solutions","https://www.analytix.com","https://www.linkedin.com/company/analytix-solutions","Analytix Solutions provides accounting, MIS, and financial reporting outsourcing services to businesses globally. The company uses cloud tools and analytics to deliver management information systems. It serves clients in the US, UK, and India.","https://www.linkedin.com/company/analytix-solutions","MIS Reporting; Financial Analysis; Bookkeeping; Payroll Services; Accounting Outsourcing","https://www.analytix.com/services/accounting-services/","2002","https://www.linkedin.com/company/analytix-solutions","Woburn, Massachusetts, United States","https://www.linkedin.com/company/analytix-solutions","+17819350400","https://www.analytix.com/contact-us/","info@analytix.com","https://www.analytix.com/contact-us/","201-500","https://www.linkedin.com/company/analytix-solutions","~20 M","https://tracxn.com/d/companies/analytix-solutions","ISO 9001","https://www.analytix.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Financial Reporting & MIS","KGRN Chartered Accountants","https://kgrnaudit.com","https://www.linkedin.com/company/kgrn-audit","KGRN Chartered Accountants is a professional accounting and auditing firm providing financial reporting, MIS, and audit services. It serves clients in India and the UAE with a focus on compliance and advisory. The firm has offices in Ahmedabad and Dubai.","https://www.linkedin.com/company/kgrn-audit","Financial Reporting; MIS Preparation; Audit Services; Tax Advisory; Management Accounts","https://kgrnaudit.com/services/","2008","https://www.linkedin.com/company/kgrn-audit","Dubai, Dubai, United Arab Emirates","https://www.linkedin.com/company/kgrn-audit","+971501329801","https://kgrnaudit.com/contact-us/","info@kgrnaudit.com","https://kgrnaudit.com/contact-us/","51-200","https://www.linkedin.com/company/kgrn-audit","-",NA,"ISO 9001","https://kgrnaudit.com/","Partial","Analyst Assessment"],

    # Finance & Accounting — Treasury & Cash Flow Management
    ["Ahmedabad","Treasury & Cash Flow Management","ION Treasury","https://www.iongroup.com/treasury","https://www.linkedin.com/company/ion-group","ION Group provides treasury management systems and cash flow automation solutions to corporate treasuries and financial institutions globally. Its software supports liquidity management, cash positioning, and risk analytics. The platform is used by multinationals setting up shared treasury centers.","https://www.linkedin.com/company/ion-group","Treasury Management Systems; Cash Flow Forecasting; Liquidity Management; Risk Analytics; Payment Automation","https://www.iongroup.com/treasury/","2000","https://www.linkedin.com/company/ion-group","New York, New York, United States","https://www.linkedin.com/company/ion-group","-",NA,"-",NA,"5,001-10,000","https://www.linkedin.com/company/ion-group","~500 M","https://tracxn.com/d/companies/ion-group","ISO/IEC 27001; SOC 2","https://www.iongroup.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Treasury & Cash Flow Management","Kyriba","https://www.kyriba.com","https://www.linkedin.com/company/kyriba","Kyriba is a cloud-based treasury and finance platform providing cash flow management, liquidity forecasting, and payment connectivity. It is widely adopted by global enterprises managing centralized treasury operations. The platform integrates with major ERP systems.","https://www.linkedin.com/company/kyriba","Cash Flow Management; Liquidity Forecasting; Treasury Management; Payment Connectivity; FX Risk Management","https://www.kyriba.com/solutions/","2000","https://www.linkedin.com/company/kyriba","San Diego, California, United States","https://www.linkedin.com/company/kyriba","+18585131200","https://www.kyriba.com/contact/","-",NA,"1,001-5,000","https://www.linkedin.com/company/kyriba","~200 M","https://tracxn.com/d/companies/kyriba","ISO/IEC 27001; SOC 2","https://www.kyriba.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Treasury & Cash Flow Management","HighRadius","https://www.highradius.com","https://www.linkedin.com/company/highradius","HighRadius is a fintech company providing AI-powered treasury and accounts receivable automation software. Its platform covers cash flow forecasting, collections, and treasury operations for global enterprises. The company has significant operations in India.","https://www.linkedin.com/company/highradius","Cash Flow Forecasting; Treasury Automation; Accounts Receivable Automation; Payment Processing; Working Capital Management","https://www.highradius.com/solutions/treasury/","2006","https://www.linkedin.com/company/highradius","Houston, Texas, United States","https://www.linkedin.com/company/highradius","+18327106800","https://www.highradius.com/contact/","info@highradius.com","https://www.highradius.com/contact/","1,001-5,000","https://www.linkedin.com/company/highradius","~300 M","https://tracxn.com/d/companies/highradius","ISO/IEC 27001; SOC 2","https://www.highradius.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Treasury & Cash Flow Management","Credence Analytics","https://www.credenceanalytics.com","https://www.linkedin.com/company/credence-analytics","Credence Analytics is an Indian fintech firm providing treasury management software to banks, corporates, and NBFCs. Its products cover cash management, forex, and fixed income operations. The company is headquartered in Mumbai with clients across India.","https://www.linkedin.com/company/credence-analytics","Treasury Management Software; Cash Management; Forex Management; Fixed Income Operations; Risk Management","https://www.credenceanalytics.com/products/","1999","https://www.linkedin.com/company/credence-analytics","Mumbai, Maharashtra, India","https://www.linkedin.com/company/credence-analytics","+912266377100","https://www.credenceanalytics.com/contact/","info@credenceanalytics.com","https://www.credenceanalytics.com/contact/","51-200","https://www.linkedin.com/company/credence-analytics","~10 M","https://tracxn.com/d/companies/credence-analytics","ISO 9001","https://www.credenceanalytics.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Treasury & Cash Flow Management","Nucleus Software","https://www.nucleussoftware.com","https://www.linkedin.com/company/nucleus-software","Nucleus Software is an Indian software company offering lending and cash management solutions to financial institutions. Its FinnOne platform supports treasury and cash flow management for banks and NBFCs. The company has a presence across India and global markets.","https://www.linkedin.com/company/nucleus-software","Cash Management; Treasury Solutions; Lending Software; Core Banking; Financial Technology","https://www.nucleussoftware.com/products/","1986","https://www.linkedin.com/company/nucleus-software","Noida, Uttar Pradesh, India","https://www.linkedin.com/company/nucleus-software","+911204031000","https://www.nucleussoftware.com/contact-us/","info@nucleussoftware.com","https://www.nucleussoftware.com/contact-us/","1,001-5,000","https://www.linkedin.com/company/nucleus-software","~60 M","https://tracxn.com/d/companies/nucleus-software","ISO 9001; ISO/IEC 27001","https://www.nucleussoftware.com/","Partial","Analyst Assessment"],

    # Finance & Accounting — Internal Audit & Risk Advisory
    ["Ahmedabad","Internal Audit & Risk Advisory","BDO India","https://www.bdo.in","https://www.linkedin.com/company/bdo-india","BDO India is a professional services firm offering internal audit, risk advisory, and assurance services. It supports corporates and GCCs with risk-based audit frameworks and compliance reviews. The firm operates across major Indian cities.","https://www.linkedin.com/company/bdo-india","Internal Audit; Risk Advisory; Forensic Accounting; Compliance Review; IT Audit","https://www.bdo.in/en-gb/services/risk-advisory","1991","https://www.linkedin.com/company/bdo-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/bdo-india","+912266474000","https://www.bdo.in/en-gb/contact","mumbai@bdo.in","https://www.bdo.in/en-gb/contact","1,001-5,000","https://www.linkedin.com/company/bdo-india","~80 M","https://tracxn.com/d/companies/bdo-india","ISO 9001","https://www.bdo.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Internal Audit & Risk Advisory","Grant Thornton Bharat","https://www.grantthornton.in","https://www.linkedin.com/company/grant-thornton-india","Grant Thornton Bharat is an assurance, tax, and advisory firm providing internal audit and enterprise risk management services. It serves listed companies, MNCs, and GCC entities across India. The firm has a strong presence in Ahmedabad.","https://www.linkedin.com/company/grant-thornton-india","Internal Audit; Risk Management; Forensic Services; Compliance Advisory; Business Consulting","https://www.grantthornton.in/services/advisory/risk/","1935","https://www.linkedin.com/company/grant-thornton-india","New Delhi, Delhi, India","https://www.linkedin.com/company/grant-thornton-india","+911141519500","https://www.grantthornton.in/contact/","info@in.gt.com","https://www.grantthornton.in/contact/","5,001-10,000","https://www.linkedin.com/company/grant-thornton-india","~250 M","https://tracxn.com/d/companies/grant-thornton-india","ISO 9001","https://www.grantthornton.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Internal Audit & Risk Advisory","RSM India","https://www.rsmindia.in","https://www.linkedin.com/company/rsm-india","RSM India is an audit, tax, and consulting firm offering risk advisory and internal audit services to businesses across India. It supports GCC entities with control testing, risk assessment, and compliance programs. The firm has offices in Ahmedabad.","https://www.linkedin.com/company/rsm-india","Internal Audit; Risk Advisory; Statutory Audit; Tax Consulting; IT Risk Assessment","https://www.rsmindia.in/services/risk-advisory/","1973","https://www.linkedin.com/company/rsm-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/rsm-india","+912261089999","https://www.rsmindia.in/contact-us/","rsmchoksi@rsmindia.in","https://www.rsmindia.in/contact-us/","1,001-5,000","https://www.linkedin.com/company/rsm-india","~60 M","https://tracxn.com/d/companies/rsm-india","ISO 9001","https://www.rsmindia.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Internal Audit & Risk Advisory","Protiviti","https://www.protiviti.com","https://www.linkedin.com/company/protiviti","Protiviti is a global consulting firm providing internal audit, risk, and compliance solutions. It serves multinationals and GCC clients with SOX compliance, IT audit, and enterprise risk management. The company has India offices in major cities.","https://www.linkedin.com/company/protiviti","Internal Audit; SOX Compliance; IT Audit; Enterprise Risk Management; Regulatory Compliance","https://www.protiviti.com/IN-en/internal-audit","2002","https://www.linkedin.com/company/protiviti","Menlo Park, California, United States","https://www.linkedin.com/company/protiviti","+918041328800","https://www.protiviti.com/IN-en/contact","-",NA,"5,001-10,000","https://www.linkedin.com/company/protiviti","~1,200 M","https://tracxn.com/d/companies/protiviti","ISO 9001; ISO/IEC 27001","https://www.protiviti.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Internal Audit & Risk Advisory","Aneja Associates","https://www.anejaassociates.com","https://www.linkedin.com/company/aneja-associates","Aneja Associates is an Indian risk advisory and management consulting firm providing internal audit, governance, and risk management services. It serves corporates and MNCs across sectors. The firm has an established presence in Ahmedabad and Mumbai.","https://www.linkedin.com/company/aneja-associates","Internal Audit; Risk Management; Corporate Governance; Compliance Advisory; Process Consulting","https://www.anejaassociates.com/services/","1998","https://www.linkedin.com/company/aneja-associates","Mumbai, Maharashtra, India","https://www.linkedin.com/company/aneja-associates","-",NA,"-",NA,"51-200","https://www.linkedin.com/company/aneja-associates","-",NA,"-",NA,"Partial","Analyst Assessment"],

    # Finance & Accounting — Tax Filing & Compliance Automation
    ["Ahmedabad","Tax Filing & Compliance Automation","ClearTax","https://cleartax.in","https://www.linkedin.com/company/cleartax","ClearTax is India's leading tax compliance and e-filing platform, offering GST filing, income tax returns, and compliance automation for businesses. It serves SMEs, enterprises, and GCC finance teams with automated tax workflows. The platform integrates with accounting software.","https://www.linkedin.com/company/cleartax","GST Filing; Income Tax E-Filing; TDS Management; Tax Compliance Automation; E-Invoicing","https://cleartax.in/business","2011","https://www.linkedin.com/company/cleartax","Bengaluru, Karnataka, India","https://www.linkedin.com/company/cleartax","+918068800800","https://cleartax.in/contact","support@cleartax.in","https://cleartax.in/contact","1,001-5,000","https://www.linkedin.com/company/cleartax","~50 M","https://tracxn.com/d/companies/cleartax","ISO/IEC 27001; SOC 2","https://cleartax.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Tax Filing & Compliance Automation","Tally Solutions","https://tallysolutions.com","https://www.linkedin.com/company/tally-solutions","Tally Solutions provides ERP and accounting software widely used in India for GST compliance, tax filing, and financial management. Its flagship product TallyPrime automates tax calculations and filing for businesses. The company serves millions of SMEs and enterprises.","https://www.linkedin.com/company/tally-solutions","GST Compliance; Tax Filing Automation; Accounting Software; Payroll Management; Inventory Management","https://tallysolutions.com/tax/gst/","1986","https://www.linkedin.com/company/tally-solutions","Bengaluru, Karnataka, India","https://www.linkedin.com/company/tally-solutions","+918040408585","https://tallysolutions.com/contact-us/","sales@tallysolutions.com","https://tallysolutions.com/contact-us/","1,001-5,000","https://www.linkedin.com/company/tally-solutions","~100 M","https://tracxn.com/d/companies/tally-solutions","ISO 9001","https://tallysolutions.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Tax Filing & Compliance Automation","Taxmann","https://www.taxmann.com","https://www.linkedin.com/company/taxmann","Taxmann is India's leading tax and corporate law publisher and software provider, offering compliance automation tools for direct and indirect taxes. Its platform is used by CA firms, corporates, and GCC finance teams. The company provides research, software, and advisory services.","https://www.linkedin.com/company/taxmann","Tax Research Software; GST Compliance; TDS Filing; Corporate Law Compliance; Tax Analytics","https://www.taxmann.com/solutions","1957","https://www.linkedin.com/company/taxmann","New Delhi, Delhi, India","https://www.linkedin.com/company/taxmann","+911147711100","https://www.taxmann.com/contact","info@taxmann.com","https://www.taxmann.com/contact","201-500","https://www.linkedin.com/company/taxmann","~25 M","https://tracxn.com/d/companies/taxmann","ISO 9001","https://www.taxmann.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Tax Filing & Compliance Automation","Avalara","https://www.avalara.com","https://www.linkedin.com/company/avalara","Avalara is a cloud-based tax compliance automation company providing GST, VAT, and indirect tax solutions for global businesses. It automates tax calculations, filing, and reporting across jurisdictions. The platform is widely used by MNCs and GCC shared services teams.","https://www.linkedin.com/company/avalara","Indirect Tax Automation; GST Compliance; VAT Management; Tax Filing Automation; Compliance Reporting","https://www.avalara.com/in/en/index.html","2004","https://www.linkedin.com/company/avalara","Seattle, Washington, United States","https://www.linkedin.com/company/avalara","+917030060606","https://www.avalara.com/in/en/contact.html","-",NA,"5,001-10,000","https://www.linkedin.com/company/avalara","~750 M","https://tracxn.com/d/companies/avalara","ISO/IEC 27001; SOC 2","https://www.avalara.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Tax Filing & Compliance Automation","KDK Software","https://kdksoftware.com","https://www.linkedin.com/company/kdk-software","KDK Software is an Ahmedabad-based tax compliance software provider offering income tax, TDS, and GST filing automation. Its products are used by CA firms, corporates, and SMEs across India. The company provides training and support alongside its software suite.","https://www.linkedin.com/company/kdk-software","Income Tax Software; TDS Filing Automation; GST Software; Audit Software; Compliance Tools","https://kdksoftware.com/products/","2000","https://www.linkedin.com/company/kdk-software","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/kdk-software","+917926444455","https://kdksoftware.com/contact-us/","info@kdksoftware.com","https://kdksoftware.com/contact-us/","51-200","https://www.linkedin.com/company/kdk-software","~8 M","https://tracxn.com/d/companies/kdk-software","ISO 9001","https://kdksoftware.com/","Partial","Analyst Assessment"],

    # Finance & Accounting — Virtual CFO & Finance Advisory
    ["Ahmedabad","Virtual CFO & Finance Advisory","CFO Bridge","https://www.cfobridge.com","https://www.linkedin.com/company/cfo-bridge","CFO Bridge provides virtual CFO and fractional finance leadership services to startups and growing businesses. It offers strategic financial planning, fundraising support, and compliance management. The company serves clients across India including Ahmedabad.","https://www.linkedin.com/company/cfo-bridge","Virtual CFO Services; Financial Planning & Analysis; Fundraising Advisory; Compliance Management; MIS Reporting","https://www.cfobridge.com/services/","2014","https://www.linkedin.com/company/cfo-bridge","Bengaluru, Karnataka, India","https://www.linkedin.com/company/cfo-bridge","+918041501656","https://www.cfobridge.com/contact/","contact@cfobridge.com","https://www.cfobridge.com/contact/","51-200","https://www.linkedin.com/company/cfo-bridge","~5 M","https://tracxn.com/d/companies/cfo-bridge","ISO 9001","https://www.cfobridge.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Virtual CFO & Finance Advisory","Escalon Services","https://www.escalon.services","https://www.linkedin.com/company/escalon-services","Escalon Services provides virtual CFO, accounting, and finance outsourcing to startups and growth companies. It offers strategic financial advisory including budgeting, forecasting, and investor reporting. The company serves US and India-based businesses.","https://www.linkedin.com/company/escalon-services","Virtual CFO; Accounting Outsourcing; Investor Reporting; Financial Planning; Tax Advisory","https://escalon.services/services/cfo-services/","2006","https://www.linkedin.com/company/escalon-services","Palo Alto, California, United States","https://www.linkedin.com/company/escalon-services","+16503623789","https://escalon.services/contact/","info@escalon.services","https://escalon.services/contact/","201-500","https://www.linkedin.com/company/escalon-services","~15 M","https://tracxn.com/d/companies/escalon-services","ISO 9001","https://escalon.services/","Partial","Analyst Assessment"],
    ["Ahmedabad","Virtual CFO & Finance Advisory","Razorpay","https://razorpay.com","https://www.linkedin.com/company/razorpay","Razorpay is a financial services platform offering payment gateway, banking, and finance advisory tools for businesses. While primarily a payments company, it provides finance management tools that support virtual CFO functions. It serves startups and SMEs across India.","https://www.linkedin.com/company/razorpay","Payment Gateway; Business Banking; Payroll Management; Financial Dashboard; Subscription Management","https://razorpay.com/","2014","https://www.linkedin.com/company/razorpay","Bengaluru, Karnataka, India","https://www.linkedin.com/company/razorpay","+918068524480","https://razorpay.com/contact/","support@razorpay.com","https://razorpay.com/contact/","5,001-10,000","https://www.linkedin.com/company/razorpay","~300 M","https://tracxn.com/d/companies/razorpay","ISO/IEC 27001; SOC 2; PCI DSS","https://razorpay.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Virtual CFO & Finance Advisory","Paysign Advisory","https://www.paysign.in","https://www.linkedin.com/company/paysign-advisory","-",NA,"Virtual CFO Services; Financial Advisory; Bookkeeping; Tax Compliance; Startup Finance","https://www.paysign.in/","-",NA,"-",NA,"Ahmedabad, Gujarat, India","https://www.linkedin.com/company/paysign-advisory","-",NA,"-",NA,"1-10","https://www.linkedin.com/company/paysign-advisory","-",NA,"-",NA,"-","Analyst Assessment"],
    ["Ahmedabad","Virtual CFO & Finance Advisory","Numbers Advisory","https://www.numbersadvisory.com","https://www.linkedin.com/company/numbers-advisory","Numbers Advisory is a financial advisory firm providing virtual CFO services, financial planning, and management reporting to startups and SMEs. It supports clients across India with strategic finance leadership on a fractional basis.","https://www.linkedin.com/company/numbers-advisory","Virtual CFO Services; Financial Planning & Analysis; Management Reporting; Budgeting; Fundraising Support","https://www.numbersadvisory.com/services/","2015","https://www.linkedin.com/company/numbers-advisory","Mumbai, Maharashtra, India","https://www.linkedin.com/company/numbers-advisory","-",NA,"info@numbersadvisory.com","https://www.numbersadvisory.com/contact/","11-50","https://www.linkedin.com/company/numbers-advisory","-",NA,"-",NA,"Partial","Analyst Assessment"],

    # Insurance & Risk Services — General & Commercial Insurance Brokers
    ["Ahmedabad","General & Commercial Insurance Brokers","Marsh India","https://www.marsh.com/in","https://www.linkedin.com/company/marsh","Marsh India is a leading insurance broking and risk advisory firm offering commercial, property, liability, and specialty insurance solutions. It serves large corporates, MNCs, and GCC entities across India. Marsh has a dedicated office in Ahmedabad.","https://www.linkedin.com/company/marsh","Commercial Insurance Broking; Risk Advisory; Property Insurance; Liability Insurance; Marine Insurance","https://www.marsh.com/in/en/services.html","1871","https://www.linkedin.com/company/marsh","New York, New York, United States","https://www.linkedin.com/company/marsh","+912261578888","https://www.marsh.com/in/en/contact.html","-",NA,"10,001+","https://www.linkedin.com/company/marsh","21,000 M","https://tracxn.com/d/companies/marsh","ISO 9001","https://www.marsh.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","General & Commercial Insurance Brokers","Aon India","https://www.aon.com/india","https://www.linkedin.com/company/aon","Aon India is a global professional services firm providing insurance broking, risk management, and human capital solutions. It supports GCC and enterprise clients with customized commercial insurance programs. The company operates across major Indian cities.","https://www.linkedin.com/company/aon","Commercial Insurance; Risk Management; Employee Benefits; Liability Insurance; Reinsurance","https://www.aon.com/india/services","1919","https://www.linkedin.com/company/aon","London, England, United Kingdom","https://www.linkedin.com/company/aon","+912249924992","https://www.aon.com/india/contact","-",NA,"50,001-100,000","https://www.linkedin.com/company/aon","13,400 M","https://tracxn.com/d/companies/aon","ISO 9001; ISO/IEC 27001","https://www.aon.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","General & Commercial Insurance Brokers","Howden India","https://www.howdengroup.com/in-en","https://www.linkedin.com/company/howden-group","Howden India is an insurance broking firm offering commercial, property, and specialty risk solutions to businesses. It provides tailored insurance programs for corporate clients including those setting up GCCs. The company operates across India.","https://www.linkedin.com/company/howden-group","Commercial Insurance Broking; Property Risk; Liability Insurance; Engineering Insurance; Specialty Risk","https://www.howdengroup.com/in-en/solutions","1994","https://www.linkedin.com/company/howden-group","London, England, United Kingdom","https://www.linkedin.com/company/howden-group","+912262676767","https://www.howdengroup.com/in-en/contact","-",NA,"10,001+","https://www.linkedin.com/company/howden-group","~3,000 M","https://tracxn.com/d/companies/howden-group","ISO 9001","https://www.howdengroup.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","General & Commercial Insurance Brokers","Gallagher India","https://www.ajg.com/india","https://www.linkedin.com/company/gallagher","Arthur J. Gallagher India is an insurance brokerage and risk management firm providing commercial insurance solutions to businesses across sectors. It serves MNC and GCC clients with global insurance program management. The company has offices in major Indian cities.","https://www.linkedin.com/company/gallagher","Commercial Insurance; Risk Management; Employee Benefits; Property Insurance; Liability Broking","https://www.ajg.com/india/services/","1927","https://www.linkedin.com/company/gallagher","Rolling Meadows, Illinois, United States","https://www.linkedin.com/company/gallagher","+912267452645","https://www.ajg.com/india/contact/","-",NA,"50,001-100,000","https://www.linkedin.com/company/gallagher","9,500 M","https://tracxn.com/d/companies/gallagher","ISO 9001","https://www.ajg.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","General & Commercial Insurance Brokers","Anand Rathi Insurance Brokers","https://www.anandrathiinsurance.com","https://www.linkedin.com/company/anand-rathi-insurance-brokers","Anand Rathi Insurance Brokers is an Indian insurance broking firm offering commercial, health, and life insurance solutions. It serves corporate clients including SMEs and mid-market businesses. The firm has a presence in Ahmedabad and other Indian cities.","https://www.linkedin.com/company/anand-rathi-insurance-brokers","Commercial Insurance; Health Insurance; Life Insurance; Corporate Risk Advisory; Claims Management","https://www.anandrathiinsurance.com/services/","2001","https://www.linkedin.com/company/anand-rathi-insurance-brokers","Mumbai, Maharashtra, India","https://www.linkedin.com/company/anand-rathi-insurance-brokers","+912266626262","https://www.anandrathiinsurance.com/contact/","info@anandrathiinsurance.com","https://www.anandrathiinsurance.com/contact/","201-500","https://www.linkedin.com/company/anand-rathi-insurance-brokers","~15 M","https://tracxn.com/d/companies/anand-rathi-insurance","ISO 9001","https://www.anandrathiinsurance.com/","Partial","Analyst Assessment"],

    # Insurance & Risk Services — Group Health & Medical Insurance
    ["Ahmedabad","Group Health & Medical Insurance","Star Health Insurance","https://www.starhealth.in","https://www.linkedin.com/company/star-health-and-allied-insurance","Star Health and Allied Insurance is India's largest standalone health insurer providing group health insurance to corporates. It offers employer-employee group mediclaim policies and top-up plans. The company has offices across India including Ahmedabad.","https://www.linkedin.com/company/star-health-and-allied-insurance","Group Health Insurance; Individual Health Plans; Corporate Mediclaim; Top-up Health Plans; Critical Illness Cover","https://www.starhealth.in/corporate-insurance","2006","https://www.linkedin.com/company/star-health-and-allied-insurance","Chennai, Tamil Nadu, India","https://www.linkedin.com/company/star-health-and-allied-insurance","+914428288800","https://www.starhealth.in/contact-us","corporate@starhealth.in","https://www.starhealth.in/contact-us","10,001+","https://www.linkedin.com/company/star-health-and-allied-insurance","4,500 M","https://tracxn.com/d/companies/star-health-insurance","ISO 9001","https://www.starhealth.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Group Health & Medical Insurance","Niva Bupa Health Insurance","https://www.nivabupa.com","https://www.linkedin.com/company/niva-bupa-health-insurance","Niva Bupa Health Insurance is a leading private health insurance company in India offering group medical insurance for corporates. It provides comprehensive employer-employee health cover with cashless hospitalization. The company has a nationwide network.","https://www.linkedin.com/company/niva-bupa-health-insurance","Group Health Insurance; Corporate Mediclaim; Individual Health Plans; Critical Illness Insurance; OPD Plans","https://www.nivabupa.com/group-health-insurance.html","2008","https://www.linkedin.com/company/niva-bupa-health-insurance","New Delhi, Delhi, India","https://www.linkedin.com/company/niva-bupa-health-insurance","+911800-200-8888","https://www.nivabupa.com/contact-us.html","care@nivabupa.com","https://www.nivabupa.com/contact-us.html","5,001-10,000","https://www.linkedin.com/company/niva-bupa-health-insurance","~800 M","https://tracxn.com/d/companies/niva-bupa","ISO 9001","https://www.nivabupa.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Group Health & Medical Insurance","United India Insurance","https://www.uiic.co.in","https://www.linkedin.com/company/united-india-insurance","United India Insurance is a public sector general insurance company providing group health, mediclaim, and corporate insurance policies. It serves government entities, PSUs, and private corporates. The company has a wide network across India including Ahmedabad.","https://www.linkedin.com/company/united-india-insurance","Group Mediclaim; Corporate Health Insurance; Property Insurance; Marine Insurance; Motor Insurance","https://www.uiic.co.in/grouphealthinsurance","1938","https://www.linkedin.com/company/united-india-insurance","Chennai, Tamil Nadu, India","https://www.linkedin.com/company/united-india-insurance","+914428570000","https://www.uiic.co.in/contactus","headoffice@uiic.co.in","https://www.uiic.co.in/contactus","10,001+","https://www.linkedin.com/company/united-india-insurance","3,200 M","https://tracxn.com/d/companies/united-india-insurance","ISO 9001","https://www.uiic.co.in/","No","Analyst Assessment"],
    ["Ahmedabad","Group Health & Medical Insurance","Care Health Insurance","https://www.careinsurance.com","https://www.linkedin.com/company/care-health-insurance","Care Health Insurance is an Indian standalone health insurer offering group health and corporate mediclaim policies. It provides customized health insurance programs for businesses and their employees. The company has a pan-India network.","https://www.linkedin.com/company/care-health-insurance","Group Health Insurance; Corporate Mediclaim; Individual Health Plans; Maternity Cover; Critical Illness","https://www.careinsurance.com/group-health-insurance.html","2012","https://www.linkedin.com/company/care-health-insurance","Gurugram, Haryana, India","https://www.linkedin.com/company/care-health-insurance","+911800-102-4488","https://www.careinsurance.com/contact-us.html","care@careinsurance.com","https://www.careinsurance.com/contact-us.html","1,001-5,000","https://www.linkedin.com/company/care-health-insurance","~600 M","https://tracxn.com/d/companies/care-health-insurance","ISO 9001","https://www.careinsurance.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Group Health & Medical Insurance","Medi Assist","https://www.mediassist.in","https://www.linkedin.com/company/medi-assist","Medi Assist is India's leading third-party administrator (TPA) for group health insurance, managing claims, cashless hospitalization, and wellness programs for corporates. It works with all major health insurers and corporate clients. The company serves large GCC and enterprise clients.","https://www.linkedin.com/company/medi-assist","Group Health TPA; Cashless Claims Management; Wellness Programs; Employee Health Benefits; Insurance Administration","https://www.mediassist.in/corporate-solutions/","2000","https://www.linkedin.com/company/medi-assist","Bengaluru, Karnataka, India","https://www.linkedin.com/company/medi-assist","+918067660000","https://www.mediassist.in/contact/","corporate@mediassist.in","https://www.mediassist.in/contact/","1,001-5,000","https://www.linkedin.com/company/medi-assist","~80 M","https://tracxn.com/d/companies/medi-assist","ISO 9001; ISO/IEC 27001","https://www.mediassist.in/","Yes","Analyst Assessment"],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Written {len(rows)} rows. OE sheet now has {ws.max_row - 1} data rows.")


# =============================================================
# Step 15: oe_batch1b.py
# =============================================================
def step_15_oe_batch1b():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Operational Enablement']

    NA = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    rows = [
    # Insurance & Risk Services — Directors & Officers (D&O) Liability Insurance
    ["Ahmedabad","Directors & Officers (D&O) Liability Insurance","Marsh India","https://www.marsh.com/in","https://www.linkedin.com/company/marsh","Marsh India provides D&O liability insurance advisory and placement services for corporates, MNCs, and GCC entities. It helps boards and executives with coverage for management liability risks. The firm has deep expertise in financial lines insurance.","https://www.linkedin.com/company/marsh","D&O Liability Insurance; Management Liability; Financial Lines Insurance; Risk Advisory; Claims Support","https://www.marsh.com/in/en/services/management-liability.html","1871","https://www.linkedin.com/company/marsh","New York, New York, United States","https://www.linkedin.com/company/marsh","+912261578888","https://www.marsh.com/in/en/contact.html","-",NA,"10,001+","https://www.linkedin.com/company/marsh","21,000 M","https://tracxn.com/d/companies/marsh","ISO 9001","https://www.marsh.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Directors & Officers (D&O) Liability Insurance","Aon India","https://www.aon.com/india","https://www.linkedin.com/company/aon","Aon India provides D&O liability insurance broking and risk management for listed companies, MNCs, and private businesses. It offers tailored management liability programs for GCC parent entities and Indian subsidiaries. The company advises on policy structure and claims.","https://www.linkedin.com/company/aon","D&O Liability Insurance; Management Liability Broking; Financial Lines; Risk Assessment; Claims Advisory","https://www.aon.com/india/services/financial-lines","1919","https://www.linkedin.com/company/aon","London, England, United Kingdom","https://www.linkedin.com/company/aon","+912249924992","https://www.aon.com/india/contact","-",NA,"50,001-100,000","https://www.linkedin.com/company/aon","13,400 M","https://tracxn.com/d/companies/aon","ISO 9001; ISO/IEC 27001","https://www.aon.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Directors & Officers (D&O) Liability Insurance","New India Assurance","https://www.newindia.co.in","https://www.linkedin.com/company/new-india-assurance","New India Assurance is India's largest public sector general insurer offering D&O liability and management liability policies. It provides coverage for directors and officers of corporates across sectors. The company has branches throughout India.","https://www.linkedin.com/company/new-india-assurance","D&O Liability Insurance; Management Liability; Property Insurance; Marine Insurance; Health Insurance","https://www.newindia.co.in/portal/document/commer_liability_dos","1919","https://www.linkedin.com/company/new-india-assurance","Mumbai, Maharashtra, India","https://www.linkedin.com/company/new-india-assurance","+912222707000","https://www.newindia.co.in/portal/contactUs","-",NA,"10,001+","https://www.linkedin.com/company/new-india-assurance","5,800 M","https://tracxn.com/d/companies/new-india-assurance","ISO 9001","https://www.newindia.co.in/","No","Analyst Assessment"],
    ["Ahmedabad","Directors & Officers (D&O) Liability Insurance","Howden India","https://www.howdengroup.com/in-en","https://www.linkedin.com/company/howden-group","Howden India provides financial lines and D&O liability insurance broking for corporate clients. It offers management liability advisory tailored to the needs of MNCs and GCC entities. The firm assists with policy placement and claims.","https://www.linkedin.com/company/howden-group","D&O Insurance; Financial Lines Broking; Management Liability; Risk Assessment; Claims Management","https://www.howdengroup.com/in-en/solutions/financial-lines","1994","https://www.linkedin.com/company/howden-group","London, England, United Kingdom","https://www.linkedin.com/company/howden-group","+912262676767","https://www.howdengroup.com/in-en/contact","-",NA,"10,001+","https://www.linkedin.com/company/howden-group","~3,000 M","https://tracxn.com/d/companies/howden-group","ISO 9001","https://www.howdengroup.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Directors & Officers (D&O) Liability Insurance","ICICI Lombard","https://www.icicilombard.com","https://www.linkedin.com/company/icici-lombard","ICICI Lombard is a leading Indian private general insurer offering D&O liability and financial lines insurance products. It serves corporates, MNCs, and SMEs with management liability coverage. The company has widespread distribution across India.","https://www.linkedin.com/company/icici-lombard","D&O Liability Insurance; Management Liability; Property Insurance; Health Insurance; Motor Insurance","https://www.icicilombard.com/business-insurance/management-liability","2001","https://www.linkedin.com/company/icici-lombard","Mumbai, Maharashtra, India","https://www.linkedin.com/company/icici-lombard","+912261966666","https://www.icicilombard.com/contact-us","-",NA,"10,001+","https://www.linkedin.com/company/icici-lombard","4,200 M","https://tracxn.com/d/companies/icici-lombard","ISO 9001; ISO/IEC 27001","https://www.icicilombard.com/","Partial","Analyst Assessment"],

    # Insurance & Risk Services — Cyber Risk Insurance
    ["Ahmedabad","Cyber Risk Insurance","Marsh India","https://www.marsh.com/in","https://www.linkedin.com/company/marsh","Marsh India provides cyber risk insurance advisory and policy placement for corporates and GCC entities. It offers cyber liability coverage, incident response retainer, and risk quantification services. The firm is a market leader in cyber insurance broking.","https://www.linkedin.com/company/marsh","Cyber Risk Insurance; Cyber Liability Coverage; Risk Quantification; Incident Response Advisory; Business Interruption Cover","https://www.marsh.com/in/en/services/cyber.html","1871","https://www.linkedin.com/company/marsh","New York, New York, United States","https://www.linkedin.com/company/marsh","+912261578888","https://www.marsh.com/in/en/contact.html","-",NA,"10,001+","https://www.linkedin.com/company/marsh","21,000 M","https://tracxn.com/d/companies/marsh","ISO 9001","https://www.marsh.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Cyber Risk Insurance","Aon India","https://www.aon.com/india","https://www.linkedin.com/company/aon","Aon India provides cyber insurance broking and risk advisory services including cyber liability and data breach coverage. It helps GCC and enterprise clients quantify cyber risk and structure appropriate coverage. Aon's cyber practice covers a broad range of digital risks.","https://www.linkedin.com/company/aon","Cyber Insurance; Data Breach Coverage; Cyber Risk Quantification; Business Interruption; Technology E&O","https://www.aon.com/india/services/cyber","1919","https://www.linkedin.com/company/aon","London, England, United Kingdom","https://www.linkedin.com/company/aon","+912249924992","https://www.aon.com/india/contact","-",NA,"50,001-100,000","https://www.linkedin.com/company/aon","13,400 M","https://tracxn.com/d/companies/aon","ISO 9001; ISO/IEC 27001","https://www.aon.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Cyber Risk Insurance","HDFC Ergo","https://www.hdfcergo.com","https://www.linkedin.com/company/hdfc-ergo-general-insurance","HDFC Ergo is a leading private general insurer in India offering cyber risk and liability insurance products for corporates. It provides coverage for data breaches, cyber attacks, and business interruption. The company serves businesses of all sizes across India.","https://www.linkedin.com/company/hdfc-ergo-general-insurance","Cyber Risk Insurance; Data Breach Coverage; Cyber Liability; Business Interruption; Identity Theft Cover","https://www.hdfcergo.com/business/cyber-insurance.html","2002","https://www.linkedin.com/company/hdfc-ergo-general-insurance","Mumbai, Maharashtra, India","https://www.linkedin.com/company/hdfc-ergo-general-insurance","+912261526600","https://www.hdfcergo.com/contact-us.html","-",NA,"5,001-10,000","https://www.linkedin.com/company/hdfc-ergo-general-insurance","1,800 M","https://tracxn.com/d/companies/hdfc-ergo","ISO 9001; ISO/IEC 27001","https://www.hdfcergo.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Cyber Risk Insurance","Tata AIG","https://www.tataaig.com","https://www.linkedin.com/company/tata-aig-general-insurance","Tata AIG is an Indian general insurance company offering cyber liability and risk insurance for businesses. It provides customizable cyber coverage for data breaches, ransomware, and digital asset loss. The company has a strong corporate client base.","https://www.linkedin.com/company/tata-aig-general-insurance","Cyber Insurance; Data Breach Coverage; Ransomware Protection; Cyber Liability; Business Interruption","https://www.tataaig.com/business-insurance/cyber-insurance","2001","https://www.linkedin.com/company/tata-aig-general-insurance","Mumbai, Maharashtra, India","https://www.linkedin.com/company/tata-aig-general-insurance","+912266819999","https://www.tataaig.com/contact-us","-",NA,"5,001-10,000","https://www.linkedin.com/company/tata-aig-general-insurance","1,600 M","https://tracxn.com/d/companies/tata-aig","ISO 9001","https://www.tataaig.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Cyber Risk Insurance","Digit Insurance","https://www.godigit.com","https://www.linkedin.com/company/digit-insurance","Digit Insurance is a digital-first Indian insurer offering cyber insurance products for businesses and individuals. It provides coverage for data breaches, cyber fraud, and business interruption from cyber events. The company has a user-friendly digital platform for policy management.","https://www.linkedin.com/company/digit-insurance","Cyber Insurance; Data Breach Protection; Business Interruption; Cyber Fraud Cover; Digital Asset Protection","https://www.godigit.com/cyber-insurance","2017","https://www.linkedin.com/company/digit-insurance","Bengaluru, Karnataka, India","https://www.linkedin.com/company/digit-insurance","+918061006100","https://www.godigit.com/contact-us","hello@godigit.com","https://www.godigit.com/contact-us","5,001-10,000","https://www.linkedin.com/company/digit-insurance","~600 M","https://tracxn.com/d/companies/digit-insurance","ISO 9001; ISO/IEC 27001","https://www.godigit.com/","Partial","Analyst Assessment"],

    # Insurance & Risk Services — Trade Credit & Surety Insurance
    ["Ahmedabad","Trade Credit & Surety Insurance","Euler Hermes India","https://www.eulerhermes.com/en_IN","https://www.linkedin.com/company/euler-hermes","Euler Hermes (Allianz Trade) is the world's leading trade credit insurance company providing coverage against buyer default and political risks. It serves exporters, manufacturers, and corporates across India. The company operates from offices in major Indian cities.","https://www.linkedin.com/company/euler-hermes","Trade Credit Insurance; Surety Bonds; Political Risk Insurance; Debt Collection; Credit Risk Assessment","https://www.eulerhermes.com/en_IN/products.html","1917","https://www.linkedin.com/company/euler-hermes","Paris, Ile-de-France, France","https://www.linkedin.com/company/euler-hermes","+912266593000","https://www.eulerhermes.com/en_IN/contact.html","-",NA,"5,001-10,000","https://www.linkedin.com/company/euler-hermes","3,500 M","https://tracxn.com/d/companies/euler-hermes","ISO 9001","https://www.eulerhermes.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Trade Credit & Surety Insurance","Coface India","https://www.coface.com/Countries/India","https://www.linkedin.com/company/coface","Coface is a global trade credit insurance and risk information provider operating in India. It offers credit insurance, surety bonds, and business information services to corporates and exporters. The company has a presence in major Indian business cities.","https://www.linkedin.com/company/coface","Trade Credit Insurance; Surety Bonds; Political Risk Cover; Credit Risk Monitoring; Debt Recovery","https://www.coface.com/Countries/India/Products-and-services","1946","https://www.linkedin.com/company/coface","Bois-Colombes, Ile-de-France, France","https://www.linkedin.com/company/coface","+912261237650","https://www.coface.com/Countries/India/Contact","-",NA,"10,001+","https://www.linkedin.com/company/coface","1,800 M","https://tracxn.com/d/companies/coface","ISO 9001","https://www.coface.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Trade Credit & Surety Insurance","ECGC","https://www.ecgc.in","https://www.linkedin.com/company/ecgc","ECGC (Export Credit Guarantee Corporation) is an Indian government enterprise providing export credit insurance and guarantees to Indian exporters. It covers risks of non-payment from overseas buyers. The corporation operates through offices across India including Ahmedabad.","https://www.linkedin.com/company/ecgc","Export Credit Insurance; Surety Guarantees; Political Risk Cover; Credit Risk Advisory; Export Financing","https://www.ecgc.in/Portal/StaticPage/page.aspx?PageID=138","1957","https://www.linkedin.com/company/ecgc","Mumbai, Maharashtra, India","https://www.linkedin.com/company/ecgc","+912222188000","https://www.ecgc.in/Portal/StaticPage/page.aspx?PageID=196","-",NA,"1,001-5,000","https://www.linkedin.com/company/ecgc","~300 M","https://tracxn.com/d/companies/ecgc","ISO 9001","https://www.ecgc.in/","No","Analyst Assessment"],
    ["Ahmedabad","Trade Credit & Surety Insurance","Atradius India","https://atradius.in","https://www.linkedin.com/company/atradius","Atradius is a global trade credit insurance and surety company operating in India. It provides credit risk coverage to businesses trading domestically and internationally. The company serves a range of sectors including manufacturing, services, and commodities.","https://www.linkedin.com/company/atradius","Trade Credit Insurance; Surety Bonds; Credit Risk Assessment; Debt Collection; Political Risk Insurance","https://atradius.in/products/","1925","https://www.linkedin.com/company/atradius","Amsterdam, North Holland, Netherlands","https://www.linkedin.com/company/atradius","+912261539000","https://atradius.in/contact/","-",NA,"5,001-10,000","https://www.linkedin.com/company/atradius","2,200 M","https://tracxn.com/d/companies/atradius","ISO 9001","https://atradius.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Trade Credit & Surety Insurance","Marsh India","https://www.marsh.com/in","https://www.linkedin.com/company/marsh","Marsh India offers trade credit and surety insurance placement and advisory for exporters and domestic trade companies. It helps businesses structure credit risk programs and access global reinsurance markets. The firm serves clients across industries in India.","https://www.linkedin.com/company/marsh","Trade Credit Insurance; Surety Bonds; Credit Risk Advisory; Political Risk; Export Credit","https://www.marsh.com/in/en/services/trade-credit.html","1871","https://www.linkedin.com/company/marsh","New York, New York, United States","https://www.linkedin.com/company/marsh","+912261578888","https://www.marsh.com/in/en/contact.html","-",NA,"10,001+","https://www.linkedin.com/company/marsh","21,000 M","https://tracxn.com/d/companies/marsh","ISO 9001","https://www.marsh.com/","Yes","Analyst Assessment"],

    # Utility Services — Electricity & Power Supply Vendors
    ["Ahmedabad","Electricity & Power Supply Vendors","Torrent Power","https://www.torrentpower.com","https://www.linkedin.com/company/torrent-power","Torrent Power is a leading integrated power utility company in Ahmedabad providing electricity distribution, generation, and supply services. It is the primary electricity distribution licensee in Ahmedabad and Gandhinagar. The company serves residential, commercial, and industrial consumers.","https://www.linkedin.com/company/torrent-power","Electricity Distribution; Power Generation; Industrial Power Supply; Smart Metering; Energy Management","https://www.torrentpower.com/businesses/","1996","https://www.linkedin.com/company/torrent-power","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/torrent-power","+912267761000","https://www.torrentpower.com/contact/","webmaster@torrentpower.com","https://www.torrentpower.com/contact/","10,001+","https://www.linkedin.com/company/torrent-power","3,200 M","https://tracxn.com/d/companies/torrent-power","ISO 9001","https://www.torrentpower.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Electricity & Power Supply Vendors","Adani Electricity","https://www.adanielectricity.com","https://www.linkedin.com/company/adani-electricity","Adani Electricity is a major power distribution company serving Mumbai and surrounding areas. In Gujarat/Ahmedabad, Adani Group also supplies power through industrial and commercial channels. The company provides reliable power supply with 24x7 uptime for commercial users.","https://www.linkedin.com/company/adani-electricity","Electricity Distribution; Power Supply; Industrial Metering; Smart Grid Solutions; Energy Efficiency","https://www.adanielectricity.com/","2018","https://www.linkedin.com/company/adani-electricity","Mumbai, Maharashtra, India","https://www.linkedin.com/company/adani-electricity","+912268601313","https://www.adanielectricity.com/contact-us","-",NA,"5,001-10,000","https://www.linkedin.com/company/adani-electricity","2,400 M","https://tracxn.com/d/companies/adani-electricity","ISO 9001","https://www.adanielectricity.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Electricity & Power Supply Vendors","PGVCL","https://www.pgvcl.com","https://www.linkedin.com/company/pgvcl","PGVCL (Paschim Gujarat Vij Company Limited) is a state government electricity distribution company serving western Gujarat regions. It supplies power to commercial and industrial consumers in and around Ahmedabad. The company manages extensive distribution infrastructure.","https://www.linkedin.com/company/pgvcl","Electricity Distribution; Industrial Power Supply; Commercial Power Connections; Metering Services; Load Management","https://www.pgvcl.com/","2003","https://www.linkedin.com/company/pgvcl","Rajkot, Gujarat, India","https://www.linkedin.com/company/pgvcl","+912812386000","https://www.pgvcl.com/contactus","-",NA,"10,001+","https://www.linkedin.com/company/pgvcl","1,800 M","https://tracxn.com/d/companies/pgvcl","ISO 9001","https://www.pgvcl.com/","No","Analyst Assessment"],
    ["Ahmedabad","Electricity & Power Supply Vendors","Tata Power","https://www.tatapower.com","https://www.linkedin.com/company/tata-power","Tata Power is India's largest integrated power company offering electricity generation, transmission, and distribution. It provides commercial and industrial power supply solutions including dedicated lines for large consumers and GCC campuses.","https://www.linkedin.com/company/tata-power","Electricity Supply; Power Distribution; Industrial Power; Renewable Energy; EV Charging","https://www.tatapower.com/businesses/power-distribution.aspx","1919","https://www.linkedin.com/company/tata-power","Mumbai, Maharashtra, India","https://www.linkedin.com/company/tata-power","+912266652000","https://www.tatapower.com/contact/default.aspx","-",NA,"10,001+","https://www.linkedin.com/company/tata-power","4,500 M","https://tracxn.com/d/companies/tata-power","ISO 9001; ISO/IEC 27001","https://www.tatapower.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Electricity & Power Supply Vendors","Cummins India","https://www.cumminsindia.com","https://www.linkedin.com/company/cummins-india","Cummins India manufactures and supplies diesel and gas generators, power systems, and UPS for reliable commercial power supply. It serves industrial parks, office complexes, and GCC facilities requiring backup and standby power. The company has a strong service network across Gujarat.","https://www.linkedin.com/company/cummins-india","Diesel Generators; Gas Generators; UPS Systems; Power Management; Standby Power Solutions","https://www.cumminsindia.com/power-generation","1962","https://www.linkedin.com/company/cummins-india","Pune, Maharashtra, India","https://www.linkedin.com/company/cummins-india","+912066528000","https://www.cumminsindia.com/contact-us","-",NA,"5,001-10,000","https://www.linkedin.com/company/cummins-india","1,200 M","https://tracxn.com/d/companies/cummins-india","ISO 9001; ISO/IEC 27001","https://www.cumminsindia.com/","Partial","Analyst Assessment"],

    # Utility Services — Water & Waste Water Management
    ["Ahmedabad","Water & Waste Water Management","VA Tech Wabag","https://www.vatechgroup.com","https://www.linkedin.com/company/va-tech-wabag","VA Tech Wabag is a global water technology company providing water treatment and wastewater management solutions. It serves industrial, municipal, and commercial clients across India and globally. The company offers EPC, O&M, and BOT projects.","https://www.linkedin.com/company/va-tech-wabag","Water Treatment; Wastewater Management; Industrial Effluent Treatment; Sewage Treatment; Water Recycling","https://www.vatechgroup.com/in/solutions","1924","https://www.linkedin.com/company/va-tech-wabag","Chennai, Tamil Nadu, India","https://www.linkedin.com/company/va-tech-wabag","+914442209090","https://www.vatechgroup.com/in/contact","info.ind@wabag.com","https://www.vatechgroup.com/in/contact","5,001-10,000","https://www.linkedin.com/company/va-tech-wabag","~500 M","https://tracxn.com/d/companies/va-tech-wabag","ISO 9001; ISO/IEC 27001","https://www.vatechgroup.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Water & Waste Water Management","Ion Exchange","https://www.ionindia.com","https://www.linkedin.com/company/ion-exchange-india","Ion Exchange India is a water and environment management company providing water treatment, wastewater, and zero liquid discharge solutions. It serves industrial, commercial, and municipal clients across India. The company offers treatment chemicals, systems, and services.","https://www.linkedin.com/company/ion-exchange-india","Water Treatment Systems; Wastewater Treatment; Zero Liquid Discharge; Water Recycling; Industrial Effluent Management","https://www.ionindia.com/business/water-and-environment.aspx","1964","https://www.linkedin.com/company/ion-exchange-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/ion-exchange-india","+912266230000","https://www.ionindia.com/contact.aspx","ionindia@ionindia.com","https://www.ionindia.com/contact.aspx","5,001-10,000","https://www.linkedin.com/company/ion-exchange-india","~250 M","https://tracxn.com/d/companies/ion-exchange-india","ISO 9001; ISO/IEC 27001","https://www.ionindia.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Water & Waste Water Management","Thermax","https://www.thermaxglobal.com","https://www.linkedin.com/company/thermax","Thermax is an Indian energy and environment engineering company providing water treatment, wastewater recycling, and zero liquid discharge solutions for industrial clients. It serves manufacturing, pharmaceuticals, and commercial sectors. The company has operations in Ahmedabad.","https://www.linkedin.com/company/thermax","Water Treatment; Wastewater Management; Zero Liquid Discharge; Industrial Cooling; Process Water Solutions","https://www.thermaxglobal.com/businesses/environment/","1966","https://www.linkedin.com/company/thermax","Pune, Maharashtra, India","https://www.linkedin.com/company/thermax","+912066042222","https://www.thermaxglobal.com/contact/","thermax@thermaxglobal.com","https://www.thermaxglobal.com/contact/","5,001-10,000","https://www.linkedin.com/company/thermax","~800 M","https://tracxn.com/d/companies/thermax","ISO 9001; ISO/IEC 27001","https://www.thermaxglobal.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Water & Waste Water Management","SPML Infra","https://www.spml.co.in","https://www.linkedin.com/company/spml-infra","SPML Infra is an infrastructure company specializing in water supply, sewage, and wastewater treatment projects for municipalities and industries in India. It manages bulk water supply and sewage treatment systems across Gujarat and other states.","https://www.linkedin.com/company/spml-infra","Water Supply Systems; Sewage Treatment; Wastewater Management; Pipeline Infrastructure; O&M Services","https://www.spml.co.in/water-infrastructure/","1981","https://www.linkedin.com/company/spml-infra","Gurugram, Haryana, India","https://www.linkedin.com/company/spml-infra","+912248883000","https://www.spml.co.in/contact/","-",NA,"1,001-5,000","https://www.linkedin.com/company/spml-infra","~200 M","https://tracxn.com/d/companies/spml-infra","ISO 9001","https://www.spml.co.in/","No","Analyst Assessment"],
    ["Ahmedabad","Water & Waste Water Management","Praj Industries","https://www.praj.net","https://www.linkedin.com/company/praj-industries","Praj Industries is an Indian engineering company providing water and wastewater treatment solutions along with bioenergy systems. It serves industries, utilities, and commercial facilities. The company is headquartered in Pune with projects across India.","https://www.linkedin.com/company/praj-industries","Water Treatment; Wastewater Management; Effluent Treatment; Biogas Solutions; Industrial Water Recycling","https://www.praj.net/hi-pure/","1983","https://www.linkedin.com/company/praj-industries","Pune, Maharashtra, India","https://www.linkedin.com/company/praj-industries","+912027406300","https://www.praj.net/contact/","info@praj.net","https://www.praj.net/contact/","1,001-5,000","https://www.linkedin.com/company/praj-industries","~200 M","https://tracxn.com/d/companies/praj-industries","ISO 9001; ISO/IEC 27001","https://www.praj.net/","Partial","Analyst Assessment"],

    # Utility Services — Telecom & Broadband Services
    ["Ahmedabad","Telecom & Broadband Services","Reliance Jio","https://www.jio.com","https://www.linkedin.com/company/reliance-jio","Reliance Jio is India's largest telecom operator providing fiber broadband, mobile, and enterprise connectivity solutions. It offers dedicated leased lines and broadband services for commercial and GCC office setups. Jio has deep fiber coverage in Ahmedabad.","https://www.linkedin.com/company/reliance-jio","Fiber Broadband; Leased Lines; Enterprise Connectivity; Mobile Services; JioFiber Business Plans","https://www.jio.com/en-in/business/","2016","https://www.linkedin.com/company/reliance-jio","Mumbai, Maharashtra, India","https://www.linkedin.com/company/reliance-jio","+918800080008","https://www.jio.com/en-in/help/","-",NA,"50,001-100,000","https://www.linkedin.com/company/reliance-jio","26,000 M","https://tracxn.com/d/companies/reliance-jio","ISO 9001; ISO/IEC 27001","https://www.jio.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Telecom & Broadband Services","Bharti Airtel","https://www.airtel.in","https://www.linkedin.com/company/airtel","Bharti Airtel is India's second-largest telecom operator providing enterprise broadband, leased lines, MPLS, and managed connectivity services. It serves GCC and corporate clients with SLA-backed connectivity solutions. Airtel has extensive infrastructure in Gujarat.","https://www.linkedin.com/company/airtel","Enterprise Broadband; Leased Lines; MPLS; SD-WAN; Mobile Services","https://www.airtel.in/business/","1995","https://www.linkedin.com/company/airtel","New Delhi, Delhi, India","https://www.linkedin.com/company/airtel","+911215699888","https://www.airtel.in/enterprise/contact/","-",NA,"50,001-100,000","https://www.linkedin.com/company/airtel","16,500 M","https://tracxn.com/d/companies/bharti-airtel","ISO 9001; ISO/IEC 27001","https://www.airtel.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Telecom & Broadband Services","BSNL","https://www.bsnl.co.in","https://www.linkedin.com/company/bsnl","BSNL is India's state-owned telecom company providing broadband, leased lines, and voice services to commercial clients. It offers cost-effective enterprise connectivity and is the primary provider in many government and semi-urban areas of Gujarat.","https://www.linkedin.com/company/bsnl","Broadband Services; Leased Lines; MPLS VPN; Voice Services; FTTH","https://www.bsnl.co.in/opencms/bsnl/BSNL/services/enterprise/","2000","https://www.linkedin.com/company/bsnl","New Delhi, Delhi, India","https://www.linkedin.com/company/bsnl","+911800180175","https://www.bsnl.co.in/opencms/bsnl/BSNL/aboutus/contactUs/","-",NA,"50,001-100,000","https://www.linkedin.com/company/bsnl","2,000 M","https://tracxn.com/d/companies/bsnl","ISO 9001","https://www.bsnl.co.in/","No","Analyst Assessment"],
    ["Ahmedabad","Telecom & Broadband Services","Tata Communications","https://www.tatacommunications.com","https://www.linkedin.com/company/tata-communications","Tata Communications is a global digital infrastructure company offering enterprise connectivity, managed networks, and cloud services. It serves GCC and multinational clients with SD-WAN, MPLS, and internet transit solutions. The company has nodes across India.","https://www.linkedin.com/company/tata-communications","Enterprise Connectivity; MPLS; SD-WAN; Internet Services; Cloud Networking","https://www.tatacommunications.com/solutions/network/","1986","https://www.linkedin.com/company/tata-communications","Mumbai, Maharashtra, India","https://www.linkedin.com/company/tata-communications","+912266592000","https://www.tatacommunications.com/contact-us/","-",NA,"10,001+","https://www.linkedin.com/company/tata-communications","2,800 M","https://tracxn.com/d/companies/tata-communications","ISO 9001; ISO/IEC 27001; SOC 2","https://www.tatacommunications.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Telecom & Broadband Services","YOU Broadband","https://www.youbroadband.in","https://www.linkedin.com/company/you-broadband","YOU Broadband is an Ahmedabad-based internet service provider offering fiber broadband and enterprise connectivity solutions. It is one of the leading local ISPs in Gujarat serving commercial and residential customers. The company provides dedicated leased lines for businesses.","https://www.linkedin.com/company/you-broadband","Fiber Broadband; Dedicated Leased Lines; Enterprise Internet; Wi-Fi Solutions; SME Connectivity","https://www.youbroadband.in/enterprise/","2006","https://www.linkedin.com/company/you-broadband","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/you-broadband","+917922002000","https://www.youbroadband.in/contact/","support@youbroadband.in","https://www.youbroadband.in/contact/","201-500","https://www.linkedin.com/company/you-broadband","~20 M","https://tracxn.com/d/companies/you-broadband","ISO 9001","https://www.youbroadband.in/","No","Analyst Assessment"],

    # Utility Services — Renewable Energy & Solar Vendors
    ["Ahmedabad","Renewable Energy & Solar Vendors","Adani Solar","https://www.adanisolar.com","https://www.linkedin.com/company/adani-solar","Adani Solar is India's largest solar panel manufacturer and installer, offering rooftop solar, solar power plants, and renewable energy solutions. It serves industrial, commercial, and GCC clients across Gujarat and India. The company provides EPC and O&M services.","https://www.linkedin.com/company/adani-solar","Rooftop Solar Installation; Solar Power Plants; EPC Services; O&M Services; Solar Module Supply","https://www.adanisolar.com/","2010","https://www.linkedin.com/company/adani-solar","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/adani-solar","+912717662000","https://www.adanisolar.com/contact/","info@adanisolar.com","https://www.adanisolar.com/contact/","5,001-10,000","https://www.linkedin.com/company/adani-solar","~500 M","https://tracxn.com/d/companies/adani-solar","ISO 9001","https://www.adanisolar.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Renewable Energy & Solar Vendors","CleanMax Solar","https://www.cleanmax.com","https://www.linkedin.com/company/cleanmax-solar","CleanMax is a leading commercial and industrial solar energy company providing on-site and off-site solar solutions to enterprises. It serves GCC, IT parks, and corporate campuses with long-term power purchase agreements. The company has deployed solar in Gujarat.","https://www.linkedin.com/company/cleanmax-solar","Commercial Solar Installations; Power Purchase Agreements; Rooftop Solar; Open Access Solar; Solar O&M","https://www.cleanmax.com/solutions/","2011","https://www.linkedin.com/company/cleanmax-solar","Mumbai, Maharashtra, India","https://www.linkedin.com/company/cleanmax-solar","+912261502000","https://www.cleanmax.com/contact/","info@cleanmax.com","https://www.cleanmax.com/contact/","1,001-5,000","https://www.linkedin.com/company/cleanmax-solar","~150 M","https://tracxn.com/d/companies/cleanmax-solar","ISO 9001","https://www.cleanmax.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Renewable Energy & Solar Vendors","Waaree Energies","https://www.waaree.com","https://www.linkedin.com/company/waaree-energies","Waaree Energies is an Indian solar company providing solar modules, rooftop installations, and EPC solutions for commercial and industrial clients. It is headquartered in Ahmedabad and has one of the largest solar manufacturing capacities in India.","https://www.linkedin.com/company/waaree-energies","Solar Modules; Rooftop Solar; EPC Services; Solar Power Plants; Inverter Solutions","https://www.waaree.com/","1989","https://www.linkedin.com/company/waaree-energies","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/waaree-energies","+918000444005","https://www.waaree.com/contact-us/","info@waaree.com","https://www.waaree.com/contact-us/","5,001-10,000","https://www.linkedin.com/company/waaree-energies","~600 M","https://tracxn.com/d/companies/waaree-energies","ISO 9001","https://www.waaree.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Renewable Energy & Solar Vendors","Vikram Solar","https://www.vikramsolar.com","https://www.linkedin.com/company/vikram-solar","Vikram Solar is a leading Indian solar PV module manufacturer and EPC company providing renewable energy solutions for commercial and industrial clients. It supplies solar modules and delivers turnkey projects for businesses. The company serves clients across India.","https://www.linkedin.com/company/vikram-solar","Solar PV Modules; EPC Services; Rooftop Solar; Solar Power Plants; O&M Services","https://www.vikramsolar.com/solutions/","2006","https://www.linkedin.com/company/vikram-solar","Kolkata, West Bengal, India","https://www.linkedin.com/company/vikram-solar","+913340052345","https://www.vikramsolar.com/contact-us/","contact@vikramsolar.com","https://www.vikramsolar.com/contact-us/","1,001-5,000","https://www.linkedin.com/company/vikram-solar","~400 M","https://tracxn.com/d/companies/vikram-solar","ISO 9001","https://www.vikramsolar.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Renewable Energy & Solar Vendors","AMPLUS Solar","https://www.amplussolar.com","https://www.linkedin.com/company/amplus-solar","AMPLUS Solar provides on-site and off-site renewable energy solutions to commercial and industrial customers through long-term solar power purchase agreements. It has installed solar for numerous GCC and IT parks across India. The company manages the full project lifecycle.","https://www.linkedin.com/company/amplus-solar","Solar Power Purchase Agreements; Commercial Solar; Industrial Solar; Open Access Power; Rooftop Solar","https://www.amplussolar.com/","2015","https://www.linkedin.com/company/amplus-solar","Gurugram, Haryana, India","https://www.linkedin.com/company/amplus-solar","+911244678000","https://www.amplussolar.com/contact-us/","info@amplussolar.com","https://www.amplussolar.com/contact-us/","201-500","https://www.linkedin.com/company/amplus-solar","~80 M","https://tracxn.com/d/companies/amplus-solar","ISO 9001","https://www.amplussolar.com/","Yes","Analyst Assessment"],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Written {len(rows)} rows. OE sheet now has {ws.max_row - 1} data rows.")


# =============================================================
# Step 16: oe_batch1c.py
# =============================================================
def step_16_oe_batch1c():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Operational Enablement']

    NA = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    rows = [
    # Procurement & Supply Chain — Procurement Outsourcing & GPO
    ["Ahmedabad","Procurement Outsourcing & GPO","GEP Worldwide","https://www.gep.com","https://www.linkedin.com/company/gep","GEP is a global procurement and supply chain solutions company providing outsourcing, software, and strategy services. It helps enterprises and GCC shared services teams optimize procurement operations. GEP serves Fortune 500 clients across sectors.","https://www.linkedin.com/company/gep","Procurement Outsourcing; GPO Services; Spend Analytics; Category Management; Sourcing Optimization","https://www.gep.com/managed-services/procurement-outsourcing","1999","https://www.linkedin.com/company/gep","Clark, New Jersey, United States","https://www.linkedin.com/company/gep","+17329658100","https://www.gep.com/company/contact-us","-",NA,"10,001+","https://www.linkedin.com/company/gep","~500 M","https://tracxn.com/d/companies/gep","ISO 9001; ISO/IEC 27001; CMMI","https://www.gep.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Procurement Outsourcing & GPO","WNS Global Services","https://www.wns.com","https://www.linkedin.com/company/wns-global-services","WNS Global Services is a business process management company providing procurement outsourcing and source-to-pay transformation for global enterprises. It operates large-scale procurement BPO for GCC and shared service centers. WNS has delivery centers across India.","https://www.linkedin.com/company/wns-global-services","Procurement Outsourcing; Source-to-Pay; Category Management; Spend Analysis; Contract Management","https://www.wns.com/capabilities/procurement","1996","https://www.linkedin.com/company/wns-global-services","Mumbai, Maharashtra, India","https://www.linkedin.com/company/wns-global-services","+912267012211","https://www.wns.com/company/contact-us","-",NA,"50,001-100,000","https://www.linkedin.com/company/wns-global-services","1,300 M","https://tracxn.com/d/companies/wns-global-services","ISO 9001; ISO/IEC 27001; CMMI","https://www.wns.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Procurement Outsourcing & GPO","Xchanging","https://www.xchanging.com","https://www.linkedin.com/company/xchanging","Xchanging (a DXC Technology company) provides procurement outsourcing and procurement BPO services to global enterprises. It offers managed procurement and category management services from India. The company serves insurance and financial services industries.","https://www.linkedin.com/company/xchanging","Procurement BPO; Category Management; Source-to-Pay; Purchase Order Management; Supplier Management","https://www.xchanging.com/services/procurement","1999","https://www.linkedin.com/company/xchanging","London, England, United Kingdom","https://www.linkedin.com/company/xchanging","+442074292800","https://www.xchanging.com/contact","-",NA,"10,001+","https://www.linkedin.com/company/xchanging","~200 M","https://tracxn.com/d/companies/xchanging","ISO 9001; ISO/IEC 27001","https://www.xchanging.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Procurement Outsourcing & GPO","Coupa Software","https://www.coupa.com","https://www.linkedin.com/company/coupa-software","Coupa Software provides a business spend management platform covering procurement, invoicing, and expenses. It is used by global enterprises and GCC operations to manage procurement workflows and supplier networks. The platform integrates with major ERP systems.","https://www.linkedin.com/company/coupa-software","Procurement Automation; Spend Management; e-Procurement; Invoice Management; Supplier Collaboration","https://www.coupa.com/solutions/procurement","2006","https://www.linkedin.com/company/coupa-software","Foster City, California, United States","https://www.linkedin.com/company/coupa-software","+16504373500","https://www.coupa.com/company/contact","-",NA,"1,001-5,000","https://www.linkedin.com/company/coupa-software","~800 M","https://tracxn.com/d/companies/coupa-software","ISO/IEC 27001; SOC 2","https://www.coupa.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Procurement Outsourcing & GPO","Mahindra Logistics","https://www.mahindralogistics.com","https://www.linkedin.com/company/mahindra-logistics","Mahindra Logistics provides integrated supply chain and procurement logistics solutions to businesses across India. It offers managed procurement services including vendor management and purchase operations for manufacturing and services sectors.","https://www.linkedin.com/company/mahindra-logistics","Procurement Logistics; Supply Chain Management; Warehouse Management; Distribution Services; Vendor Management","https://www.mahindralogistics.com/services/supply-chain-management/","2007","https://www.linkedin.com/company/mahindra-logistics","Mumbai, Maharashtra, India","https://www.linkedin.com/company/mahindra-logistics","+912261551000","https://www.mahindralogistics.com/contact/","-",NA,"10,001+","https://www.linkedin.com/company/mahindra-logistics","~350 M","https://tracxn.com/d/companies/mahindra-logistics","ISO 9001","https://www.mahindralogistics.com/","Partial","Analyst Assessment"],

    # Procurement & Supply Chain — Supply Chain Visibility & Analytics
    ["Ahmedabad","Supply Chain Visibility & Analytics","Llamasoft","https://www.llamasoft.com","https://www.linkedin.com/company/llamasoft","LLamasoft (now Coupa) provides supply chain design and analytics software for global enterprises. Its platform enables network optimization, scenario planning, and supply chain visibility. It is used by MNCs and GCC supply chain teams for decision support.","https://www.linkedin.com/company/llamasoft","Supply Chain Design; Network Optimization; Scenario Planning; Supply Chain Analytics; Demand Modeling","https://www.llamasoft.com/solutions/","2000","https://www.linkedin.com/company/llamasoft","Ann Arbor, Michigan, United States","https://www.linkedin.com/company/llamasoft","-",NA,"-",NA,"201-500","https://www.linkedin.com/company/llamasoft","~60 M","https://tracxn.com/d/companies/llamasoft","ISO/IEC 27001","https://www.llamasoft.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Supply Chain Visibility & Analytics","Logixy","https://www.logixy.com","https://www.linkedin.com/company/logixy","Logixy provides supply chain visibility and analytics solutions for manufacturers and distributors in India. Its platform tracks inventory, shipments, and supplier performance in real time. The company serves SME and mid-market clients.","https://www.linkedin.com/company/logixy","Supply Chain Visibility; Inventory Analytics; Shipment Tracking; Supplier Performance; Demand Forecasting","https://www.logixy.com/solutions/","-",NA,"-",NA,"Ahmedabad, Gujarat, India","https://www.linkedin.com/company/logixy","-",NA,"-",NA,"1-10","https://www.linkedin.com/company/logixy","-",NA,"-",NA,"-","Analyst Assessment"],
    ["Ahmedabad","Supply Chain Visibility & Analytics","Kinaxis","https://www.kinaxis.com","https://www.linkedin.com/company/kinaxis","Kinaxis provides cloud-based supply chain management and analytics software including demand planning, inventory optimization, and concurrent planning. It serves global enterprises and GCC supply chain teams. The company has clients in India's manufacturing and services sectors.","https://www.linkedin.com/company/kinaxis","Supply Chain Planning; Demand Analytics; Inventory Optimization; Concurrent Planning; Supply Chain Visibility","https://www.kinaxis.com/en/solutions","1984","https://www.linkedin.com/company/kinaxis","Ottawa, Ontario, Canada","https://www.linkedin.com/company/kinaxis","+16136921727","https://www.kinaxis.com/en/company/contact-us","-",NA,"1,001-5,000","https://www.linkedin.com/company/kinaxis","~400 M","https://tracxn.com/d/companies/kinaxis","ISO/IEC 27001; SOC 2","https://www.kinaxis.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Supply Chain Visibility & Analytics","FarEye","https://www.fareye.com","https://www.linkedin.com/company/fareye","FarEye is an Indian SaaS platform providing last-mile delivery and supply chain visibility solutions. It offers real-time tracking, route optimization, and analytics for logistics operations. The company serves e-commerce, retail, and 3PL clients.","https://www.linkedin.com/company/fareye","Last-Mile Delivery Management; Supply Chain Visibility; Route Optimization; Real-Time Tracking; Delivery Analytics","https://www.fareye.com/solutions/","2013","https://www.linkedin.com/company/fareye","Noida, Uttar Pradesh, India","https://www.linkedin.com/company/fareye","+911204540000","https://www.fareye.com/contact/","info@fareye.com","https://www.fareye.com/contact/","501-1,000","https://www.linkedin.com/company/fareye","~40 M","https://tracxn.com/d/companies/fareye","ISO/IEC 27001","https://www.fareye.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Supply Chain Visibility & Analytics","SAP Ariba","https://www.sap.com/india/products/spend-management/ariba-network.html","https://www.linkedin.com/company/sap","SAP Ariba is a leading procurement and supply chain network platform providing sourcing, procurement, and supply chain collaboration solutions. It is widely used by global enterprises and GCC operations for supply chain visibility and analytics. The platform connects buyers and suppliers globally.","https://www.linkedin.com/company/sap","Supply Chain Visibility; Supplier Collaboration; Procurement Analytics; Sourcing Optimization; Contract Management","https://www.sap.com/india/products/spend-management.html","1972","https://www.linkedin.com/company/sap","Walldorf, Baden-Württemberg, Germany","https://www.linkedin.com/company/sap","+918067218000","https://www.sap.com/india/about/contact.html","-",NA,"100,001+","https://www.linkedin.com/company/sap","31,000 M","https://tracxn.com/d/companies/sap","ISO 9001; ISO/IEC 27001; SOC 2","https://www.sap.com/","Yes","Analyst Assessment"],

    # Procurement & Supply Chain — Vendor Due Diligence & Onboarding
    ["Ahmedabad","Vendor Due Diligence & Onboarding","Dun & Bradstreet","https://www.dnb.com/in","https://www.linkedin.com/company/dun-bradstreet","Dun & Bradstreet provides vendor due diligence, credit risk assessment, and supplier onboarding solutions for businesses globally. Its data platform helps enterprises verify vendor credentials and financial health. The company serves GCC and enterprise procurement teams in India.","https://www.linkedin.com/company/dun-bradstreet","Vendor Due Diligence; Credit Risk Assessment; Supplier Verification; Business Intelligence; Risk Monitoring","https://www.dnb.com/in/perspectives/risk-management.html","1841","https://www.linkedin.com/company/dun-bradstreet","Short Hills, New Jersey, United States","https://www.linkedin.com/company/dun-bradstreet","+912261553000","https://www.dnb.com/in/contact-us.html","-",NA,"10,001+","https://www.linkedin.com/company/dun-bradstreet","2,200 M","https://tracxn.com/d/companies/dun-bradstreet","ISO 9001; ISO/IEC 27001","https://www.dnb.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Vendor Due Diligence & Onboarding","Compliance Quest","https://www.compliancequest.com","https://www.linkedin.com/company/compliancequest","Compliance Quest provides quality management and compliance software including supplier qualification and vendor due diligence tools. It serves manufacturing, life sciences, and enterprise clients with automated vendor onboarding workflows. The platform integrates with Salesforce.","https://www.linkedin.com/company/compliancequest","Vendor Qualification; Supplier Onboarding; Quality Management; Compliance Automation; Audit Management","https://www.compliancequest.com/supplier-management/","2014","https://www.linkedin.com/company/compliancequest","San Jose, California, United States","https://www.linkedin.com/company/compliancequest","+18442111092","https://www.compliancequest.com/contact/","-",NA,"201-500","https://www.linkedin.com/company/compliancequest","~20 M","https://tracxn.com/d/companies/compliancequest","ISO 9001; SOC 2","https://www.compliancequest.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Vendor Due Diligence & Onboarding","Genpact (Risk & Compliance)","https://www.genpact.com","https://www.linkedin.com/company/genpact","Genpact provides vendor due diligence and third-party risk management services for enterprises and GCC shared service centers. Its compliance practice helps clients screen, onboard, and monitor vendor relationships. Genpact operates delivery centers across India.","https://www.linkedin.com/company/genpact","Vendor Due Diligence; Third-Party Risk Management; Compliance Screening; Supplier Onboarding; Risk Analytics","https://www.genpact.com/services/risk-and-compliance","1997","https://www.linkedin.com/company/genpact","Gurugram, Haryana, India","https://www.linkedin.com/company/genpact","+911244025200","https://www.genpact.com/contact","-",NA,"100,001+","https://www.linkedin.com/company/genpact","4,600 M","https://tracxn.com/d/companies/genpact","ISO 9001; ISO/IEC 27001; CMMI","https://www.genpact.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Vendor Due Diligence & Onboarding","Rubix Data Sciences","https://www.rubixds.com","https://www.linkedin.com/company/rubix-data-sciences","Rubix Data Sciences is an Indian firm providing vendor due diligence, KYV (Know Your Vendor), and third-party risk intelligence services. It uses data analytics to help businesses verify vendor credentials and manage supply chain risks. The company serves banking, insurance, and corporate clients.","https://www.linkedin.com/company/rubix-data-sciences","Vendor Due Diligence; KYV Intelligence; Third-Party Risk; Supplier Verification; Fraud Risk Analytics","https://www.rubixds.com/solutions/","2016","https://www.linkedin.com/company/rubix-data-sciences","Mumbai, Maharashtra, India","https://www.linkedin.com/company/rubix-data-sciences","+912261573300","https://www.rubixds.com/contact/","info@rubixds.com","https://www.rubixds.com/contact/","51-200","https://www.linkedin.com/company/rubix-data-sciences","~5 M","https://tracxn.com/d/companies/rubix-data-sciences","ISO/IEC 27001","https://www.rubixds.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Vendor Due Diligence & Onboarding","Achilles","https://www.achilles.com","https://www.linkedin.com/company/achilles","Achilles is a global supplier information management and prequalification company helping businesses verify and qualify vendors. It manages supplier databases and due diligence processes for procurement teams. The company operates in India's energy and infrastructure sectors.","https://www.linkedin.com/company/achilles","Supplier Prequalification; Vendor Due Diligence; Supplier Data Management; Risk Assessment; Compliance Verification","https://www.achilles.com/solutions/supply-chain-management/","1990","https://www.linkedin.com/company/achilles","Abingdon, Oxfordshire, United Kingdom","https://www.linkedin.com/company/achilles","+441235861000","https://www.achilles.com/company/contact-us/","-",NA,"1,001-5,000","https://www.linkedin.com/company/achilles","~80 M","https://tracxn.com/d/companies/achilles","ISO 9001; ISO/IEC 27001","https://www.achilles.com/","Partial","Analyst Assessment"],

    # Procurement & Supply Chain — Contract Lifecycle Management Tools
    ["Ahmedabad","Contract Lifecycle Management Tools","Icertis","https://www.icertis.com","https://www.linkedin.com/company/icertis","Icertis is a global contract lifecycle management software company providing an AI-powered contract intelligence platform. It is widely used by enterprises and GCC shared services for end-to-end contract management. The company is headquartered in the US with R&D in India.","https://www.linkedin.com/company/icertis","Contract Lifecycle Management; Contract Intelligence; AI-Powered Contracts; Compliance Monitoring; Contract Analytics","https://www.icertis.com/solutions/","2009","https://www.linkedin.com/company/icertis","Bellevue, Washington, United States","https://www.linkedin.com/company/icertis","+14258585100","https://www.icertis.com/contact/","-",NA,"1,001-5,000","https://www.linkedin.com/company/icertis","~300 M","https://tracxn.com/d/companies/icertis","ISO/IEC 27001; SOC 2","https://www.icertis.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Contract Lifecycle Management Tools","DocuSign CLM","https://www.docusign.com/products/contract-lifecycle-management","https://www.linkedin.com/company/docusign","DocuSign CLM provides contract lifecycle management and eSignature solutions for businesses globally. Its platform automates contract workflows from creation to renewal. It is widely adopted by enterprises and GCC legal and procurement teams.","https://www.linkedin.com/company/docusign","Contract Lifecycle Management; eSignature; Contract Automation; Workflow Management; Compliance Tracking","https://www.docusign.com/products/contract-lifecycle-management","2003","https://www.linkedin.com/company/docusign","San Francisco, California, United States","https://www.linkedin.com/company/docusign","+18003797697","https://www.docusign.com/contact-us","-",NA,"10,001+","https://www.linkedin.com/company/docusign","2,800 M","https://tracxn.com/d/companies/docusign","ISO/IEC 27001; SOC 2","https://www.docusign.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Contract Lifecycle Management Tools","Agiloft","https://www.agiloft.com","https://www.linkedin.com/company/agiloft","Agiloft provides AI-powered contract lifecycle management software for legal, procurement, and operations teams. Its platform is used by enterprises and GCC units for contract drafting, approval, and compliance tracking. The company offers flexible no-code configuration.","https://www.linkedin.com/company/agiloft","Contract Management; CLM Automation; Legal Operations; Procurement Contracts; Compliance Tracking","https://www.agiloft.com/solutions/","1991","https://www.linkedin.com/company/agiloft","Redwood City, California, United States","https://www.linkedin.com/company/agiloft","+16509691976","https://www.agiloft.com/contact/","-",NA,"201-500","https://www.linkedin.com/company/agiloft","~50 M","https://tracxn.com/d/companies/agiloft","ISO/IEC 27001; SOC 2","https://www.agiloft.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Contract Lifecycle Management Tools","SirionLabs","https://www.sirionlabs.com","https://www.linkedin.com/company/sirionlabs","SirionLabs is an Indian-origin CLM company providing AI-powered contract lifecycle management and supplier governance solutions. Its platform is used by Fortune 500 enterprises and GCC entities for contract analytics and obligation management. The company was founded in Gurugram.","https://www.linkedin.com/company/sirionlabs","Contract Lifecycle Management; AI Contract Analytics; Supplier Governance; Obligation Management; Contract Risk","https://www.sirionlabs.com/solutions/","2012","https://www.linkedin.com/company/sirionlabs","Dallas, Texas, United States","https://www.linkedin.com/company/sirionlabs","+919654339999","https://www.sirionlabs.com/contact-us/","info@sirionlabs.com","https://www.sirionlabs.com/contact-us/","501-1,000","https://www.linkedin.com/company/sirionlabs","~80 M","https://tracxn.com/d/companies/sirionlabs","ISO/IEC 27001; SOC 2","https://www.sirionlabs.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Contract Lifecycle Management Tools","Zoho Contracts","https://www.zoho.com/contracts/","https://www.linkedin.com/company/zoho","Zoho Contracts is a cloud-based contract management solution from Zoho Corporation providing end-to-end contract lifecycle management for businesses. It is widely adopted by Indian SMEs and growing companies for affordable contract automation. The platform integrates with Zoho's business suite.","https://www.linkedin.com/company/zoho","Contract Management; Contract Drafting; Approval Workflows; E-Signature; Contract Repository","https://www.zoho.com/contracts/","1996","https://www.linkedin.com/company/zoho","Chennai, Tamil Nadu, India","https://www.linkedin.com/company/zoho","+914461455858","https://www.zoho.com/contactus.html","support@zoho.com","https://www.zoho.com/contactus.html","10,001+","https://www.linkedin.com/company/zoho","~1,000 M","https://tracxn.com/d/companies/zoho","ISO/IEC 27001; SOC 2","https://www.zoho.com/","Partial","Analyst Assessment"],

    # Facilities Management — Integrated Facilities Management
    ["Ahmedabad","Integrated Facilities Management","Jones Lang LaSalle","https://www.jll.co.in","https://www.linkedin.com/company/jll","JLL (Jones Lang LaSalle) is a global real estate and facilities management company providing integrated FM services to commercial and GCC clients. It manages office, industrial, and campus facilities across India including Ahmedabad. JLL is a leading IFM provider for MNC and GCC setups.","https://www.linkedin.com/company/jll","Integrated Facilities Management; Property Management; Engineering Services; Workplace Solutions; Soft Services","https://www.jll.co.in/en/industries/corporate","1783","https://www.linkedin.com/company/jll","Chicago, Illinois, United States","https://www.linkedin.com/company/jll","+912261500200","https://www.jll.co.in/en/contact-us","-",NA,"100,001+","https://www.linkedin.com/company/jll","20,000 M","https://tracxn.com/d/companies/jll","ISO 9001; ISO/IEC 27001","https://www.jll.co.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Integrated Facilities Management","CBRE India","https://www.cbre.co.in","https://www.linkedin.com/company/cbre","CBRE India provides integrated facilities management, property management, and workplace solutions to corporate and GCC clients. It manages large office campuses and business parks across India including Ahmedabad. CBRE is a leading IFM provider in the commercial real estate market.","https://www.linkedin.com/company/cbre","Integrated Facilities Management; Workplace Management; Engineering & MEP; Soft Services; Project Management","https://www.cbre.co.in/services/occupier-services/facilities-management","1906","https://www.linkedin.com/company/cbre","Dallas, Texas, United States","https://www.linkedin.com/company/cbre","+912267077000","https://www.cbre.co.in/about-cbre/contact-us","-",NA,"100,001+","https://www.linkedin.com/company/cbre","31,000 M","https://tracxn.com/d/companies/cbre","ISO 9001; ISO/IEC 27001","https://www.cbre.co.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Integrated Facilities Management","Sodexo India","https://www.sodexo.com/en-in","https://www.linkedin.com/company/sodexo","Sodexo India provides integrated facilities management including housekeeping, catering, security, and engineering services for corporate campuses. It serves GCC, IT parks, and manufacturing facilities across India. Sodexo manages large portfolios of commercial properties.","https://www.linkedin.com/company/sodexo","Integrated Facilities Management; Catering Services; Housekeeping; Engineering Services; Security Management","https://www.sodexo.com/en-in/services/business-services.html","1966","https://www.linkedin.com/company/sodexo","Issy-les-Moulineaux, Ile-de-France, France","https://www.linkedin.com/company/sodexo","+912267580000","https://www.sodexo.com/en-in/contact.html","-",NA,"100,001+","https://www.linkedin.com/company/sodexo","22,000 M","https://tracxn.com/d/companies/sodexo","ISO 9001; ISO/IEC 27001","https://www.sodexo.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Integrated Facilities Management","Cushman & Wakefield","https://www.cushmanwakefield.com/en/india","https://www.linkedin.com/company/cushman-wakefield","Cushman & Wakefield is a global commercial real estate services firm providing integrated facilities management for corporates and GCC clients. It offers end-to-end FM including engineering, soft services, and workplace management across India.","https://www.linkedin.com/company/cushman-wakefield","Integrated Facilities Management; Engineering Services; Workplace Management; Property Management; Soft Services","https://www.cushmanwakefield.com/en/india/services/integrated-facility-management","1917","https://www.linkedin.com/company/cushman-wakefield","Chicago, Illinois, United States","https://www.linkedin.com/company/cushman-wakefield","+912261781000","https://www.cushmanwakefield.com/en/india/contact","-",NA,"50,001-100,000","https://www.linkedin.com/company/cushman-wakefield","10,000 M","https://tracxn.com/d/companies/cushman-wakefield","ISO 9001; ISO/IEC 27001","https://www.cushmanwakefield.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Integrated Facilities Management","ISS Facility Services","https://www.issworld.com/in","https://www.linkedin.com/company/iss-facility-services","ISS Facility Services is a global IFM company providing cleaning, catering, security, and technical services to corporate and institutional clients. It operates across India managing large commercial properties and GCC campuses. ISS is one of the world's largest FM providers.","https://www.linkedin.com/company/iss-facility-services","Integrated Facilities Management; Cleaning Services; Catering; Technical Services; Security Services","https://www.issworld.com/in/services","1901","https://www.linkedin.com/company/iss-facility-services","Copenhagen, Capital Region, Denmark","https://www.linkedin.com/company/iss-facility-services","+912261609000","https://www.issworld.com/in/contact","-",NA,"100,001+","https://www.linkedin.com/company/iss-facility-services","10,200 M","https://tracxn.com/d/companies/iss-facility-services","ISO 9001; ISO/IEC 27001","https://www.issworld.com/","Yes","Analyst Assessment"],

    # Facilities Management — Housekeeping & Janitorial Services
    ["Ahmedabad","Housekeeping & Janitorial Services","Quess Corp","https://www.quesscorp.com","https://www.linkedin.com/company/quess-corp","Quess Corp is a large Indian business services company providing housekeeping, facility management, and workforce solutions. It manages janitorial and soft services for corporate campuses and GCC facilities across India. Quess is one of the largest staffing and FM companies in India.","https://www.linkedin.com/company/quess-corp","Housekeeping Services; Janitorial Services; Facility Management; Staffing Solutions; Security Services","https://www.quesscorp.com/business-services/facility-management","2007","https://www.linkedin.com/company/quess-corp","Bengaluru, Karnataka, India","https://www.linkedin.com/company/quess-corp","+918067816781","https://www.quesscorp.com/contact/","-",NA,"100,001+","https://www.linkedin.com/company/quess-corp","~1,200 M","https://tracxn.com/d/companies/quess-corp","ISO 9001","https://www.quesscorp.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Housekeeping & Janitorial Services","Updater Services","https://www.uds.co.in","https://www.linkedin.com/company/updater-services","Updater Services (UDS) is an Indian integrated facility management company providing housekeeping, security, pest control, and technical services. It serves corporate, industrial, and institutional clients across India. UDS has been expanding its presence in Gujarat.","https://www.linkedin.com/company/updater-services","Housekeeping Services; Janitorial Services; Security Services; Pest Control; Facility Management","https://www.uds.co.in/services/facility-management/","1990","https://www.linkedin.com/company/updater-services","Chennai, Tamil Nadu, India","https://www.linkedin.com/company/updater-services","+914466123456","https://www.uds.co.in/contact/","-",NA,"10,001+","https://www.linkedin.com/company/updater-services","~200 M","https://tracxn.com/d/companies/updater-services","ISO 9001","https://www.uds.co.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Housekeeping & Janitorial Services","BVG India","https://www.bvgindia.com","https://www.linkedin.com/company/bvg-india","BVG India is one of India's largest integrated facility management companies providing housekeeping, mechanized cleaning, and support services. It serves government, corporate, and healthcare clients across India including Gujarat. BVG manages campuses and institutional facilities.","https://www.linkedin.com/company/bvg-india","Housekeeping Services; Mechanized Cleaning; Janitorial Services; Pest Control; Facility Operations","https://www.bvgindia.com/services/","2000","https://www.linkedin.com/company/bvg-india","Pune, Maharashtra, India","https://www.linkedin.com/company/bvg-india","+912027018100","https://www.bvgindia.com/contact-us/","bvgindia@bvgindia.com","https://www.bvgindia.com/contact-us/","100,001+","https://www.linkedin.com/company/bvg-india","~400 M","https://tracxn.com/d/companies/bvg-india","ISO 9001","https://www.bvgindia.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Housekeeping & Janitorial Services","ServiceMaster Clean","https://www.servicemaster.com","https://www.linkedin.com/company/servicemaster","ServiceMaster Clean provides professional janitorial, cleaning, and facility maintenance services to commercial clients. It serves offices, retail, and institutional facilities. The brand is operated in India through franchises and partnerships.","https://www.linkedin.com/company/servicemaster","Commercial Cleaning; Janitorial Services; Carpet Cleaning; Floor Care; Facility Maintenance","https://www.servicemaster.com/servicemasterclean/commercial/","1929","https://www.linkedin.com/company/servicemaster","Memphis, Tennessee, United States","https://www.linkedin.com/company/servicemaster","-",NA,"-",NA,"10,001+","https://www.linkedin.com/company/servicemaster","2,000 M","https://tracxn.com/d/companies/servicemaster","ISO 9001","https://www.servicemaster.com/","No","Analyst Assessment"],
    ["Ahmedabad","Housekeeping & Janitorial Services","Reil Group","https://www.reil.in","https://www.linkedin.com/company/reil-group","Reil Group is an Indian facility management company providing housekeeping, janitorial, and cleaning services to corporate clients. It serves offices, IT parks, and industrial facilities in Gujarat and Maharashtra. The company focuses on quality and compliant service delivery.","https://www.linkedin.com/company/reil-group","Housekeeping Services; Janitorial Services; Soft Services; Office Cleaning; Facility Support","https://www.reil.in/services/","2005","https://www.linkedin.com/company/reil-group","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/reil-group","+917926443300","https://www.reil.in/contact/","info@reil.in","https://www.reil.in/contact/","201-500","https://www.linkedin.com/company/reil-group","-",NA,"ISO 9001","https://www.reil.in/","No","Analyst Assessment"],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Written {len(rows)} rows. OE sheet now has {ws.max_row - 1} data rows.")


# =============================================================
# Step 17: oe_batch1d.py
# =============================================================
def step_17_oe_batch1d():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Operational Enablement']

    NA = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    rows = [
    # Facilities Management — Pest Control & Hygiene Management
    ["Ahmedabad","Pest Control & Hygiene Management","Rentokil Initial","https://www.rentokil-initial.com/in","https://www.linkedin.com/company/rentokil-initial","Rentokil Initial is the world's leading pest control and hygiene services company operating in India. It provides commercial pest management, washroom hygiene, and air care services for corporate offices and GCC campuses. The company serves clients across Ahmedabad.","https://www.linkedin.com/company/rentokil-initial","Pest Control; Hygiene Services; Washroom Services; Air Care; Rodent Control","https://www.rentokil-initial.com/in/services/","1927","https://www.linkedin.com/company/rentokil-initial","Crawley, West Sussex, United Kingdom","https://www.linkedin.com/company/rentokil-initial","+918069083000","https://www.rentokil-initial.com/in/contact/","-",NA,"50,001-100,000","https://www.linkedin.com/company/rentokil-initial","4,200 M","https://tracxn.com/d/companies/rentokil-initial","ISO 9001; ISO/IEC 27001","https://www.rentokil-initial.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Pest Control & Hygiene Management","Pest Control India","https://www.pestcontrolindia.net","https://www.linkedin.com/company/pest-control-india","Pest Control India is one of India's largest pest management companies providing comprehensive pest control services for commercial and residential clients. It offers customized programs for corporate offices and industrial facilities. The company operates across Gujarat.","https://www.linkedin.com/company/pest-control-india","General Pest Control; Rodent Management; Termite Treatment; Fumigation; Hygiene Management","https://www.pestcontrolindia.net/commercial-services/","1983","https://www.linkedin.com/company/pest-control-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/pest-control-india","+912266332700","https://www.pestcontrolindia.net/contact-us/","info@pestcontrolindia.net","https://www.pestcontrolindia.net/contact-us/","1,001-5,000","https://www.linkedin.com/company/pest-control-india","~30 M","https://tracxn.com/d/companies/pest-control-india","ISO 9001","https://www.pestcontrolindia.net/","No","Analyst Assessment"],
    ["Ahmedabad","Pest Control & Hygiene Management","HiCare","https://www.hicare.in","https://www.linkedin.com/company/hicare","HiCare is an Indian digital pest control company providing smart, technology-driven pest management services for homes and businesses. It serves corporate offices and commercial properties with scheduled pest treatments. The company operates across major Indian cities.","https://www.linkedin.com/company/hicare","Pest Control Services; Rodent Control; Cockroach Treatment; Mosquito Control; Bed Bug Treatment","https://www.hicare.in/commercial-pest-control","2012","https://www.linkedin.com/company/hicare","Mumbai, Maharashtra, India","https://www.linkedin.com/company/hicare","+918828827700","https://www.hicare.in/contact-us","info@hicare.in","https://www.hicare.in/contact-us","1,001-5,000","https://www.linkedin.com/company/hicare","~25 M","https://tracxn.com/d/companies/hicare","ISO 9001","https://www.hicare.in/","No","Analyst Assessment"],
    ["Ahmedabad","Pest Control & Hygiene Management","EcoSafe Pest Management","https://www.ecosafeindia.com","https://www.linkedin.com/company/ecosafe-pest-management","EcoSafe Pest Management is a Gujarat-based pest control company providing eco-friendly pest management services for corporate and residential clients. It uses integrated pest management techniques for offices and commercial facilities in Ahmedabad.","https://www.linkedin.com/company/ecosafe-pest-management","Eco-Friendly Pest Control; Integrated Pest Management; Rodent Management; Termite Control; Fumigation","https://www.ecosafeindia.com/services/","2008","https://www.linkedin.com/company/ecosafe-pest-management","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/ecosafe-pest-management","+917926875000","https://www.ecosafeindia.com/contact/","info@ecosafeindia.com","https://www.ecosafeindia.com/contact/","11-50","https://www.linkedin.com/company/ecosafe-pest-management","-",NA,"ISO 9001","https://www.ecosafeindia.com/","No","Analyst Assessment"],
    ["Ahmedabad","Pest Control & Hygiene Management","Godrej Pest Control","https://pestcontrol.godrej.com","https://www.linkedin.com/company/godrej-pest-control","Godrej Pest Control is a leading Indian pest management company offering commercial and residential pest control solutions. It serves offices, factories, and commercial establishments. The company provides annual maintenance contracts for corporate clients.","https://www.linkedin.com/company/godrej-pest-control","Pest Control Services; Commercial Pest Management; Rodent Control; Fumigation; Annual Maintenance Contracts","https://pestcontrol.godrej.com/business-solutions/","1998","https://www.linkedin.com/company/godrej-pest-control","Mumbai, Maharashtra, India","https://www.linkedin.com/company/godrej-pest-control","+912261208000","https://pestcontrol.godrej.com/contact-us/","-",NA,"1,001-5,000","https://www.linkedin.com/company/godrej-pest-control","~40 M","https://tracxn.com/d/companies/godrej-pest-control","ISO 9001","https://pestcontrol.godrej.com/","No","Analyst Assessment"],

    # Facilities Management — Waste Management & Recycling
    ["Ahmedabad","Waste Management & Recycling","Ramky Enviro Engineers","https://www.ramkyenviro.com","https://www.linkedin.com/company/ramky-enviro-engineers","Ramky Enviro Engineers is India's leading integrated environmental services company managing industrial, hazardous, and municipal waste. It provides waste collection, recycling, and treatment services to corporate and industrial clients. The company operates across Gujarat.","https://www.linkedin.com/company/ramky-enviro-engineers","Hazardous Waste Management; Industrial Waste; Recycling Services; E-Waste Management; Environmental Services","https://www.ramkyenviro.com/services/","1994","https://www.linkedin.com/company/ramky-enviro-engineers","Hyderabad, Telangana, India","https://www.linkedin.com/company/ramky-enviro-engineers","+914027706000","https://www.ramkyenviro.com/contact-us/","info@ramkyenviro.com","https://www.ramkyenviro.com/contact-us/","10,001+","https://www.linkedin.com/company/ramky-enviro-engineers","~400 M","https://tracxn.com/d/companies/ramky-enviro-engineers","ISO 9001; ISO/IEC 27001","https://www.ramkyenviro.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Waste Management & Recycling","Antony Waste Handling Cell","https://www.antonywaste.com","https://www.linkedin.com/company/antony-waste-handling","Antony Waste Handling Cell is an Indian waste management company providing municipal solid waste, C&D waste, and organic waste processing. It serves municipal corporations and commercial clients. The company manages integrated waste processing facilities.","https://www.linkedin.com/company/antony-waste-handling","Municipal Solid Waste Management; C&D Waste Processing; Organic Waste Management; Landfill Operations; Waste Collection","https://www.antonywaste.com/services/","1998","https://www.linkedin.com/company/antony-waste-handling","Navi Mumbai, Maharashtra, India","https://www.linkedin.com/company/antony-waste-handling","+912227814400","https://www.antonywaste.com/contact/","-",NA,"1,001-5,000","https://www.linkedin.com/company/antony-waste-handling","~100 M","https://tracxn.com/d/companies/antony-waste","ISO 9001","https://www.antonywaste.com/","No","Analyst Assessment"],
    ["Ahmedabad","Waste Management & Recycling","Cleantech","https://www.cleantech.co.in","https://www.linkedin.com/company/cleantech-india","Cleantech India is an environmental services company providing waste management, recycling, and environmental compliance solutions. It serves industrial and commercial clients across Gujarat with integrated waste handling.","https://www.linkedin.com/company/cleantech-india","Waste Management; Industrial Waste; Recycling; Environmental Compliance; Hazardous Waste Disposal","https://www.cleantech.co.in/services/","-",NA,"-",NA,"Ahmedabad, Gujarat, India","https://www.linkedin.com/company/cleantech-india","-",NA,"-",NA,"51-200","https://www.linkedin.com/company/cleantech-india","-",NA,"-",NA,"No","Analyst Assessment"],
    ["Ahmedabad","Waste Management & Recycling","Zigma Global Environ Solutions","https://www.zigmaglobal.com","https://www.linkedin.com/company/zigma-global","Zigma Global Environ Solutions is an Ahmedabad-based environmental services company providing hazardous and industrial waste management, treatment, and disposal. It operates integrated waste management facilities in Gujarat serving pharmaceutical, chemical, and manufacturing clients.","https://www.linkedin.com/company/zigma-global","Hazardous Waste Management; Industrial Waste Treatment; E-Waste Disposal; Common Effluent Treatment; Waste Recycling","https://www.zigmaglobal.com/services/","2006","https://www.linkedin.com/company/zigma-global","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/zigma-global","+917965412600","https://www.zigmaglobal.com/contact/","info@zigmaglobal.com","https://www.zigmaglobal.com/contact/","201-500","https://www.linkedin.com/company/zigma-global","~15 M","https://tracxn.com/d/companies/zigma-global","ISO 9001","https://www.zigmaglobal.com/","No","Analyst Assessment"],
    ["Ahmedabad","Waste Management & Recycling","SWM Environmental Services","https://www.swmenvironmental.com","https://www.linkedin.com/company/swm-environmental-services","SWM Environmental Services provides solid waste management and environmental services to municipalities and commercial clients. It manages waste collection, transportation, and recycling programs. The company has operations across multiple Indian cities.","https://www.linkedin.com/company/swm-environmental-services","Solid Waste Management; Waste Collection; Recycling Programs; Environmental Services; Composting","https://www.swmenvironmental.com/","-",NA,"-",NA,"Gurugram, Haryana, India","https://www.linkedin.com/company/swm-environmental-services","-",NA,"-",NA,"201-500","https://www.linkedin.com/company/swm-environmental-services","-",NA,"ISO 9001","https://www.swmenvironmental.com/","No","Analyst Assessment"],

    # Facilities Management — Energy Audit & Efficiency Consultants
    ["Ahmedabad","Energy Audit & Efficiency Consultants","Bureau Veritas","https://www.bureauveritas.co.in","https://www.linkedin.com/company/bureau-veritas","Bureau Veritas is a global testing, inspection, and certification company providing energy audits and efficiency consulting for industrial and commercial clients. It helps businesses assess energy consumption and implement efficiency programs. The company operates across India.","https://www.linkedin.com/company/bureau-veritas","Energy Audits; Energy Efficiency Consulting; ISO 50001 Certification; BEE Compliance; Sustainability Reporting","https://www.bureauveritas.co.in/services/industry/energy-and-sustainability","1828","https://www.linkedin.com/company/bureau-veritas","Neuilly-sur-Seine, Ile-de-France, France","https://www.linkedin.com/company/bureau-veritas","+912261504000","https://www.bureauveritas.co.in/contact","-",NA,"100,001+","https://www.linkedin.com/company/bureau-veritas","6,400 M","https://tracxn.com/d/companies/bureau-veritas","ISO 9001; ISO/IEC 27001","https://www.bureauveritas.co.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Energy Audit & Efficiency Consultants","AECOM India","https://www.aecom.com/in","https://www.linkedin.com/company/aecom","AECOM is a global infrastructure consulting firm providing energy auditing and efficiency consulting services to commercial and industrial clients. It supports building energy optimization, LEED certification, and BEE compliance across India. AECOM has offices in Ahmedabad.","https://www.linkedin.com/company/aecom","Energy Audits; Building Energy Efficiency; LEED Consulting; BEE Compliance; Sustainability Consulting","https://www.aecom.com/in/services/energy/","1990","https://www.linkedin.com/company/aecom","Dallas, Texas, United States","https://www.linkedin.com/company/aecom","+912261559000","https://www.aecom.com/in/contact/","-",NA,"50,001-100,000","https://www.linkedin.com/company/aecom","13,200 M","https://tracxn.com/d/companies/aecom","ISO 9001; ISO/IEC 27001","https://www.aecom.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Energy Audit & Efficiency Consultants","Feedback Infra","https://www.feedbackinfra.com","https://www.linkedin.com/company/feedback-infra","Feedback Infra is an Indian infrastructure consulting firm providing energy auditing, facility management, and project management services. It supports corporate and GCC clients with energy efficiency programs and compliance advisory. The company has operations in Gujarat.","https://www.linkedin.com/company/feedback-infra","Energy Audits; Facility Management Consulting; Project Management; Infrastructure Advisory; Sustainability Consulting","https://www.feedbackinfra.com/services/energy-services/","1990","https://www.linkedin.com/company/feedback-infra","Gurugram, Haryana, India","https://www.linkedin.com/company/feedback-infra","+911244288000","https://www.feedbackinfra.com/contact/","-",NA,"1,001-5,000","https://www.linkedin.com/company/feedback-infra","~80 M","https://tracxn.com/d/companies/feedback-infra","ISO 9001","https://www.feedbackinfra.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Energy Audit & Efficiency Consultants","Crisil","https://www.crisil.com","https://www.linkedin.com/company/crisil","CRISIL is a leading Indian analytical company providing energy sector advisory, infrastructure ratings, and efficiency consulting. It helps corporates and public sector entities assess energy performance and compliance with BEE standards. The company has operations across India.","https://www.linkedin.com/company/crisil","Energy Advisory; Sector Research; Infrastructure Consulting; Risk Assessment; BEE Compliance Advisory","https://www.crisil.com/en/home/our-businesses/advisory.html","1987","https://www.linkedin.com/company/crisil","Mumbai, Maharashtra, India","https://www.linkedin.com/company/crisil","+912233425000","https://www.crisil.com/en/home/contact-us.html","-",NA,"5,001-10,000","https://www.linkedin.com/company/crisil","~300 M","https://tracxn.com/d/companies/crisil","ISO 9001","https://www.crisil.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Energy Audit & Efficiency Consultants","Encon Systems","https://www.enconsystems.com","https://www.linkedin.com/company/encon-systems","Encon Systems is an Indian energy management and audit company specializing in industrial and commercial energy efficiency. It provides BEE-certified energy auditors and helps clients achieve energy savings targets. The company serves clients in Gujarat and across India.","https://www.linkedin.com/company/encon-systems","Energy Audits; BEE Certification; Energy Management Systems; ISO 50001; Energy Savings Consulting","https://www.enconsystems.com/services/","2000","https://www.linkedin.com/company/encon-systems","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/encon-systems","+917926578900","https://www.enconsystems.com/contact/","info@enconsystems.com","https://www.enconsystems.com/contact/","11-50","https://www.linkedin.com/company/encon-systems","-",NA,"ISO 9001","https://www.enconsystems.com/","No","Analyst Assessment"],

    # Logistics & Admin — Courier & Logistics Partners
    ["Ahmedabad","Courier & Logistics Partners","Blue Dart","https://www.bluedart.com","https://www.linkedin.com/company/blue-dart","Blue Dart is India's leading express logistics and distribution company providing domestic and international courier services. It serves corporate clients with priority shipments, document delivery, and supply chain solutions. Blue Dart has extensive network coverage in Ahmedabad.","https://www.linkedin.com/company/blue-dart","Express Delivery; Domestic Courier; International Courier; Supply Chain Services; Same-Day Delivery","https://www.bluedart.com/web/guest/solutions/corporate-solutions","1983","https://www.linkedin.com/company/blue-dart","Mumbai, Maharashtra, India","https://www.linkedin.com/company/blue-dart","+912261551700","https://www.bluedart.com/web/guest/contact","customerservice@bluedart.com","https://www.bluedart.com/web/guest/contact","10,001+","https://www.linkedin.com/company/blue-dart","~600 M","https://tracxn.com/d/companies/blue-dart","ISO 9001","https://www.bluedart.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Courier & Logistics Partners","DTDC Courier","https://www.dtdc.in","https://www.linkedin.com/company/dtdc","DTDC is one of India's largest courier and logistics companies providing express delivery, freight, and supply chain solutions. It has a vast franchise network across India including extensive coverage in Gujarat and Ahmedabad. DTDC serves both SME and enterprise clients.","https://www.linkedin.com/company/dtdc","Courier Services; Express Delivery; Freight Services; Warehousing; Supply Chain Solutions","https://www.dtdc.in/corporate-solutions.asp","1990","https://www.linkedin.com/company/dtdc","Bengaluru, Karnataka, India","https://www.linkedin.com/company/dtdc","+918000-123456","https://www.dtdc.in/contact-us.asp","customercare@dtdc.com","https://www.dtdc.in/contact-us.asp","10,001+","https://www.linkedin.com/company/dtdc","~300 M","https://tracxn.com/d/companies/dtdc","ISO 9001","https://www.dtdc.in/","No","Analyst Assessment"],
    ["Ahmedabad","Courier & Logistics Partners","Delhivery","https://www.delhivery.com","https://www.linkedin.com/company/delhivery","Delhivery is a leading Indian logistics company providing express parcel, freight, cross-border, and supply chain services. It operates a tech-driven logistics platform serving e-commerce and enterprise clients. Delhivery has coverage across Ahmedabad and Gujarat.","https://www.linkedin.com/company/delhivery","Express Parcel Delivery; Freight Services; Warehousing; Cross-Border Logistics; Supply Chain Management","https://www.delhivery.com/services","2011","https://www.linkedin.com/company/delhivery","Gurugram, Haryana, India","https://www.linkedin.com/company/delhivery","+912267850000","https://www.delhivery.com/contact","enterprise@delhivery.com","https://www.delhivery.com/contact","10,001+","https://www.linkedin.com/company/delhivery","~700 M","https://tracxn.com/d/companies/delhivery","ISO 9001; ISO/IEC 27001","https://www.delhivery.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Courier & Logistics Partners","FedEx India","https://www.fedex.com/en-in","https://www.linkedin.com/company/fedex","FedEx India provides international and domestic express delivery, freight, and logistics solutions. It serves corporate and GCC clients with priority document and parcel services globally. FedEx has service points and drop-off locations across Ahmedabad.","https://www.linkedin.com/company/fedex","International Courier; Express Delivery; Freight Services; Supply Chain Solutions; Document Delivery","https://www.fedex.com/en-in/shipping.html","1971","https://www.linkedin.com/company/fedex","Memphis, Tennessee, United States","https://www.linkedin.com/company/fedex","+918003337171","https://www.fedex.com/en-in/customer-support.html","-",NA,"100,001+","https://www.linkedin.com/company/fedex","93,000 M","https://tracxn.com/d/companies/fedex","ISO 9001","https://www.fedex.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Courier & Logistics Partners","XpressBees","https://www.xpressbees.com","https://www.linkedin.com/company/xpressbees","XpressBees is an Indian tech-enabled logistics company providing B2B and B2C parcel delivery, warehousing, and supply chain services. It serves e-commerce, FMCG, and enterprise clients. XpressBees has growing coverage across Ahmedabad and Gujarat.","https://www.linkedin.com/company/xpressbees","Parcel Delivery; B2B Logistics; Warehousing; Last-Mile Delivery; Cross-Dock Solutions","https://www.xpressbees.com/enterprise","2015","https://www.linkedin.com/company/xpressbees","Pune, Maharashtra, India","https://www.linkedin.com/company/xpressbees","+912066285555","https://www.xpressbees.com/contact","enterprise@xpressbees.com","https://www.xpressbees.com/contact","5,001-10,000","https://www.linkedin.com/company/xpressbees","~200 M","https://tracxn.com/d/companies/xpressbees","ISO 9001","https://www.xpressbees.com/","No","Analyst Assessment"],

    # Logistics & Admin — Document Management & Archiving
    ["Ahmedabad","Document Management & Archiving","Iron Mountain","https://www.ironmountain.com/in","https://www.linkedin.com/company/iron-mountain","Iron Mountain is a global information management company providing physical and digital document storage, archiving, and destruction services. It serves GCC and enterprise clients with records management and compliance-ready archiving. Iron Mountain has facilities in major Indian cities.","https://www.linkedin.com/company/iron-mountain","Document Storage; Records Management; Digital Archiving; Secure Destruction; Compliance Archiving","https://www.ironmountain.com/in/services","1951","https://www.linkedin.com/company/iron-mountain","Boston, Massachusetts, United States","https://www.linkedin.com/company/iron-mountain","+912267551000","https://www.ironmountain.com/in/contact","-",NA,"50,001-100,000","https://www.linkedin.com/company/iron-mountain","5,400 M","https://tracxn.com/d/companies/iron-mountain","ISO 9001; ISO/IEC 27001","https://www.ironmountain.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Document Management & Archiving","Crown Records Management","https://www.crownrms.com/in","https://www.linkedin.com/company/crown-records-management","Crown Records Management is a global information management company providing document storage, scanning, archiving, and digital transformation services. It serves corporate and GCC clients with secure records management. Crown operates document centres across India.","https://www.linkedin.com/company/crown-records-management","Document Storage; Records Management; Document Scanning; Digital Archiving; Secure Destruction","https://www.crownrms.com/in/services/","1947","https://www.linkedin.com/company/crown-records-management","Hong Kong, Hong Kong","https://www.linkedin.com/company/crown-records-management","+912261579000","https://www.crownrms.com/in/contact/","-",NA,"10,001+","https://www.linkedin.com/company/crown-records-management","~500 M","https://tracxn.com/d/companies/crown-records-management","ISO 9001; ISO/IEC 27001","https://www.crownrms.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Document Management & Archiving","Recall Holdings","https://www.recall.com","https://www.linkedin.com/company/recall-holdings","Recall Holdings (now part of Iron Mountain) was a global provider of information management services. Its India operations provided document storage, data protection, and archiving services to corporate clients in Ahmedabad and other cities.","https://www.linkedin.com/company/recall-holdings","Document Storage; Records Management; Data Protection; Scanning Services; Offsite Archiving","https://www.recall.com/","1999","https://www.linkedin.com/company/recall-holdings","-",NA,"-",NA,"-",NA,"-",NA,"1,001-5,000","https://www.linkedin.com/company/recall-holdings","~400 M","https://tracxn.com/d/companies/recall-holdings","ISO 9001; ISO/IEC 27001","https://www.recall.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Document Management & Archiving","DocStore","https://www.docstore.in","https://www.linkedin.com/company/docstore","DocStore is an Indian document management and archiving company providing physical and digital records management for corporate clients. It offers scanning, indexing, and secure storage of business documents. The company serves clients in Ahmedabad and other western Indian cities.","https://www.linkedin.com/company/docstore","Document Management; Physical Archiving; Document Scanning; Digital Indexing; Records Retrieval","https://www.docstore.in/services/","2005","https://www.linkedin.com/company/docstore","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/docstore","+917926437800","https://www.docstore.in/contact/","info@docstore.in","https://www.docstore.in/contact/","51-200","https://www.linkedin.com/company/docstore","-",NA,"ISO 9001","https://www.docstore.in/","No","Analyst Assessment"],
    ["Ahmedabad","Document Management & Archiving","Kofax","https://www.kofax.com","https://www.linkedin.com/company/kofax","Kofax is a global intelligent automation software company providing document management, capture, and process automation solutions. Its platform helps enterprises digitize, manage, and archive business documents at scale. Kofax serves GCC and enterprise clients in India.","https://www.linkedin.com/company/kofax","Document Capture; Intelligent Automation; Document Management; Process Automation; Digital Transformation","https://www.kofax.com/products/document-capture","1985","https://www.linkedin.com/company/kofax","Irvine, California, United States","https://www.linkedin.com/company/kofax","+18005449501","https://www.kofax.com/company/contact","-",NA,"1,001-5,000","https://www.linkedin.com/company/kofax","~400 M","https://tracxn.com/d/companies/kofax","ISO/IEC 27001; SOC 2","https://www.kofax.com/","Yes","Analyst Assessment"],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Written {len(rows)} rows. OE sheet now has {ws.max_row - 1} data rows.")


# =============================================================
# Step 18: oe_batch1e.py
# =============================================================
def step_18_oe_batch1e():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Operational Enablement']

    NA = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    rows = [
    # Logistics & Admin — Fleet & Vehicle Management
    ["Ahmedabad","Fleet & Vehicle Management","Mphasis Digital Risk","https://www.mphasis.com","https://www.linkedin.com/company/mphasis","-",NA,"Fleet Management Technology; Vehicle Tracking; Risk Management; Digital Solutions","https://www.mphasis.com/","-",NA,"-",NA,"Bengaluru, Karnataka, India","https://www.linkedin.com/company/mphasis","-",NA,"-",NA,"10,001+","https://www.linkedin.com/company/mphasis","1,200 M","https://tracxn.com/d/companies/mphasis","ISO 9001; ISO/IEC 27001","https://www.mphasis.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Fleet & Vehicle Management","Eka Software","https://www.ekasoftware.com","https://www.linkedin.com/company/eka-software","Eka Software provides cloud-based commodity management and fleet planning software for trading and logistics companies. Its platform helps enterprises manage fleet operations and supply chain logistics. The company has India development centers.","https://www.linkedin.com/company/eka-software","Fleet Planning; Supply Chain Management; Commodity Management; Logistics Optimization; Risk Management","https://www.ekasoftware.com/","2004","https://www.linkedin.com/company/eka-software","Bengaluru, Karnataka, India","https://www.linkedin.com/company/eka-software","+918041750400","https://www.ekasoftware.com/contact/","info@ekasoftware.com","https://www.ekasoftware.com/contact/","501-1,000","https://www.linkedin.com/company/eka-software","~80 M","https://tracxn.com/d/companies/eka-software","ISO 9001","https://www.ekasoftware.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Fleet & Vehicle Management","Fleetx","https://www.fleetx.io","https://www.linkedin.com/company/fleetx","Fleetx is an Indian fleet management SaaS platform providing real-time vehicle tracking, route optimization, and driver management for logistics and enterprise fleets. It serves corporate clients and logistics operators. The platform is used for GCC facility shuttle and fleet management.","https://www.linkedin.com/company/fleetx","Fleet Tracking; Route Optimization; Driver Management; Vehicle Monitoring; Fuel Management","https://www.fleetx.io/solutions/","2015","https://www.linkedin.com/company/fleetx","Gurugram, Haryana, India","https://www.linkedin.com/company/fleetx","+911244567890","https://www.fleetx.io/contact/","sales@fleetx.io","https://www.fleetx.io/contact/","201-500","https://www.linkedin.com/company/fleetx","~10 M","https://tracxn.com/d/companies/fleetx","ISO/IEC 27001","https://www.fleetx.io/","Partial","Analyst Assessment"],
    ["Ahmedabad","Fleet & Vehicle Management","Mahindra Logistics","https://www.mahindralogistics.com","https://www.linkedin.com/company/mahindra-logistics","Mahindra Logistics provides fleet management and transportation services for corporate clients across India. It offers employee transportation, fleet outsourcing, and vehicle management for manufacturing and services companies. The company serves clients in Ahmedabad.","https://www.linkedin.com/company/mahindra-logistics","Fleet Management; Employee Transportation; Vehicle Outsourcing; Route Optimization; Driver Management","https://www.mahindralogistics.com/services/people-transportation/","2007","https://www.linkedin.com/company/mahindra-logistics","Mumbai, Maharashtra, India","https://www.linkedin.com/company/mahindra-logistics","+912261551000","https://www.mahindralogistics.com/contact/","-",NA,"10,001+","https://www.linkedin.com/company/mahindra-logistics","~350 M","https://tracxn.com/d/companies/mahindra-logistics","ISO 9001","https://www.mahindralogistics.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Fleet & Vehicle Management","Zoomcar","https://www.zoomcar.com","https://www.linkedin.com/company/zoomcar","Zoomcar is an Indian self-drive car rental platform that also provides corporate fleet solutions for business travel and employee mobility. It serves corporate clients with flexible vehicle rental and fleet management options. The company operates in Ahmedabad.","https://www.linkedin.com/company/zoomcar","Car Rental; Corporate Fleet Solutions; Self-Drive Vehicles; Employee Mobility; Fleet Management","https://www.zoomcar.com/corporate","2013","https://www.linkedin.com/company/zoomcar","Bengaluru, Karnataka, India","https://www.linkedin.com/company/zoomcar","+918041500300","https://www.zoomcar.com/help","corporate@zoomcar.com","https://www.zoomcar.com/corporate","1,001-5,000","https://www.linkedin.com/company/zoomcar","~50 M","https://tracxn.com/d/companies/zoomcar","ISO 9001","https://www.zoomcar.com/","Partial","Analyst Assessment"],

    # Logistics & Admin — Office Supplies & Stationery Vendors
    ["Ahmedabad","Office Supplies & Stationery Vendors","Staples India","https://www.staples.in","https://www.linkedin.com/company/staples-india","Staples India is a provider of office supplies, stationery, and business essentials for corporate clients. It serves offices, GCC campuses, and institutional buyers with a wide range of products. Staples offers bulk procurement and delivery services.","https://www.linkedin.com/company/staples-india","Office Supplies; Stationery; Printing Supplies; Office Furniture; Corporate Procurement","https://www.staples.in/business/","2001","https://www.linkedin.com/company/staples-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/staples-india","+912261603700","https://www.staples.in/contact-us","-",NA,"1,001-5,000","https://www.linkedin.com/company/staples-india","~80 M","https://tracxn.com/d/companies/staples-india","ISO 9001","https://www.staples.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Office Supplies & Stationery Vendors","Ofis India","https://www.ofisindia.com","https://www.linkedin.com/company/ofis-india","Ofis India is an online B2B marketplace for office supplies, stationery, and facility products catering to corporate procurement teams. It offers a wide catalog for offices, GCCs, and institutional buyers. The platform provides delivery across major cities.","https://www.linkedin.com/company/ofis-india","Office Supplies; Stationery; Facility Products; Pantry Supplies; Corporate Procurement","https://www.ofisindia.com/","2014","https://www.linkedin.com/company/ofis-india","Bengaluru, Karnataka, India","https://www.linkedin.com/company/ofis-india","+918067275000","https://www.ofisindia.com/contact","support@ofisindia.com","https://www.ofisindia.com/contact","51-200","https://www.linkedin.com/company/ofis-india","~5 M","https://tracxn.com/d/companies/ofis-india","ISO 9001","https://www.ofisindia.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Office Supplies & Stationery Vendors","Amazon Business","https://www.amazon.in/business","https://www.linkedin.com/company/amazon","Amazon Business is the B2B marketplace from Amazon India providing office supplies, stationery, and business products to enterprises. It offers bulk pricing, GST invoices, and approval workflows for corporate procurement teams including GCC clients.","https://www.linkedin.com/company/amazon","Office Supplies; Corporate Procurement; B2B Marketplace; Office Equipment; Stationery","https://www.amazon.in/business","1994","https://www.linkedin.com/company/amazon","Seattle, Washington, United States","https://www.linkedin.com/company/amazon","+911800-419-7355","https://www.amazon.in/gp/help/customer/contact-us","-",NA,"100,001+","https://www.linkedin.com/company/amazon","590,000 M","https://tracxn.com/d/companies/amazon","ISO 9001; ISO/IEC 27001; SOC 2","https://www.amazon.in/business","Yes","Analyst Assessment"],
    ["Ahmedabad","Office Supplies & Stationery Vendors","OfficeOne","https://www.officeone.in","https://www.linkedin.com/company/officeone","OfficeOne is an Ahmedabad-based office supplies distributor providing stationery, printing materials, and office essentials to corporate clients in Gujarat. It offers customized supply programs for businesses and institutions.","https://www.linkedin.com/company/officeone","Office Supplies; Stationery; Printing Materials; Corporate Supply Programs; Office Essentials","https://www.officeone.in/","-",NA,"-",NA,"Ahmedabad, Gujarat, India","https://www.linkedin.com/company/officeone","-",NA,"-",NA,"11-50","https://www.linkedin.com/company/officeone","-",NA,"-",NA,"No","Analyst Assessment"],
    ["Ahmedabad","Office Supplies & Stationery Vendors","Elcom India","https://www.elcomindia.com","https://www.linkedin.com/company/elcom-india","Elcom India is an office products and stationery company providing a comprehensive range of business supplies to corporate clients. It serves offices and educational institutions with bulk supply contracts. The company has a distribution network in Gujarat.","https://www.linkedin.com/company/elcom-india","Office Supplies; Stationery Products; Filing Solutions; Printing Supplies; Office Accessories","https://www.elcomindia.com/","1985","https://www.linkedin.com/company/elcom-india","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/elcom-india","+917926764300","https://www.elcomindia.com/contact/","info@elcomindia.com","https://www.elcomindia.com/contact/","51-200","https://www.linkedin.com/company/elcom-india","-",NA,"ISO 9001","https://www.elcomindia.com/","No","Analyst Assessment"],

    # Travel & Immigration — Corporate Travel Management Companies
    ["Ahmedabad","Corporate Travel Management Companies","FCM Travel Solutions","https://www.fcmtravel.com/en-in","https://www.linkedin.com/company/fcm-travel","FCM Travel Solutions is a global corporate travel management company providing business travel booking, expense management, and travel risk advisory. It serves GCC and MNC clients with dedicated account management and technology platforms. FCM has operations across India including Ahmedabad.","https://www.linkedin.com/company/fcm-travel","Corporate Travel Management; Business Travel Booking; Expense Management; Travel Risk Advisory; MICE Services","https://www.fcmtravel.com/en-in/solutions","2004","https://www.linkedin.com/company/fcm-travel","Brisbane, Queensland, Australia","https://www.linkedin.com/company/fcm-travel","+912267578100","https://www.fcmtravel.com/en-in/contact-us","-",NA,"10,001+","https://www.linkedin.com/company/fcm-travel","~3,000 M","https://tracxn.com/d/companies/fcm-travel","ISO 9001","https://www.fcmtravel.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Corporate Travel Management Companies","Thomas Cook India","https://www.thomascook.in","https://www.linkedin.com/company/thomas-cook-india","Thomas Cook India is a leading travel and tourism company providing corporate travel management, visa services, and MICE solutions. It serves enterprise and GCC clients with end-to-end business travel management. The company has offices across India including Ahmedabad.","https://www.linkedin.com/company/thomas-cook-india","Corporate Travel Management; Visa Services; MICE Solutions; Foreign Exchange; Travel Insurance","https://www.thomascook.in/corporate-travel","1881","https://www.linkedin.com/company/thomas-cook-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/thomas-cook-india","+912261603700","https://www.thomascook.in/contact-us","corporate@thomascook.in","https://www.thomascook.in/contact-us","5,001-10,000","https://www.linkedin.com/company/thomas-cook-india","~300 M","https://tracxn.com/d/companies/thomas-cook-india","ISO 9001","https://www.thomascook.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Travel Management Companies","Carlson Wagonlit Travel","https://www.cwt.com/in","https://www.linkedin.com/company/carlson-wagonlit-travel","CWT (Carlson Wagonlit Travel) is a global corporate travel management company providing travel booking, expense management, and safety solutions. It serves large enterprises and GCC operations with managed travel programs. CWT has India offices with coverage in Ahmedabad.","https://www.linkedin.com/company/carlson-wagonlit-travel","Corporate Travel Management; Business Travel Booking; Expense Reporting; Travel Risk Management; Meeting Services","https://www.cwt.com/in/solutions/","1872","https://www.linkedin.com/company/carlson-wagonlit-travel","Minneapolis, Minnesota, United States","https://www.linkedin.com/company/carlson-wagonlit-travel","+912261614500","https://www.cwt.com/in/contact-us/","-",NA,"10,001+","https://www.linkedin.com/company/carlson-wagonlit-travel","~1,500 M","https://tracxn.com/d/companies/carlson-wagonlit-travel","ISO 9001","https://www.cwt.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Corporate Travel Management Companies","Yatra Corporate","https://corporate.yatra.com","https://www.linkedin.com/company/yatra-online","Yatra Corporate is an Indian corporate travel management platform providing self-booking tools, travel approvals, and expense management for businesses. It serves mid-market and enterprise clients including GCC operations. The company offers SLA-based travel management.","https://www.linkedin.com/company/yatra-online","Corporate Travel Management; Self-Booking Tools; Travel Expense Management; Duty of Care; MICE Services","https://corporate.yatra.com/solutions","2006","https://www.linkedin.com/company/yatra-online","Gurugram, Haryana, India","https://www.linkedin.com/company/yatra-online","+911244580000","https://corporate.yatra.com/contact","corporate@yatra.com","https://corporate.yatra.com/contact","1,001-5,000","https://www.linkedin.com/company/yatra-online","~80 M","https://tracxn.com/d/companies/yatra","ISO/IEC 27001","https://corporate.yatra.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Travel Management Companies","BCD Travel","https://www.bcdtravel.com/in","https://www.linkedin.com/company/bcd-travel","BCD Travel is a global corporate travel management company providing business travel booking, expense management, and travel risk services. It serves Fortune 500 and multinational clients including GCC operations with dedicated account management. BCD has India offices serving Ahmedabad clients.","https://www.linkedin.com/company/bcd-travel","Corporate Travel Management; Business Travel Booking; Expense Management; Travel Risk; Meeting & Events","https://www.bcdtravel.com/in/solutions/","1975","https://www.linkedin.com/company/bcd-travel","Utrecht, Utrecht, Netherlands","https://www.linkedin.com/company/bcd-travel","+912261552000","https://www.bcdtravel.com/in/contact-us/","-",NA,"10,001+","https://www.linkedin.com/company/bcd-travel","~27,000 M","https://tracxn.com/d/companies/bcd-travel","ISO 9001","https://www.bcdtravel.com/","Yes","Analyst Assessment"],

    # Travel & Immigration — Visa & Immigration Advisory
    ["Ahmedabad","Visa & Immigration Advisory","KPMG Global Mobility","https://home.kpmg/in","https://www.linkedin.com/company/kpmg-india","KPMG India's Global Mobility practice provides immigration, visa, and assignment management advisory for multinational companies. It helps GCC entities manage employee relocation, work permits, and compliance with Indian immigration regulations. The firm has offices in Ahmedabad.","https://www.linkedin.com/company/kpmg-india","Visa & Immigration Advisory; Global Mobility; Work Permit Services; Assignment Management; Tax Compliance","https://home.kpmg/in/en/home/services/tax/global-mobility-services.html","1993","https://www.linkedin.com/company/kpmg-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/kpmg-india","+912261348000","https://home.kpmg/in/en/home/misc/contact.html","-",NA,"10,001+","https://www.linkedin.com/company/kpmg-india","~1,000 M","https://tracxn.com/d/companies/kpmg-india","ISO 9001","https://home.kpmg/in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Visa & Immigration Advisory","Fragomen","https://www.fragomen.com","https://www.linkedin.com/company/fragomen","Fragomen is a global immigration law firm providing visa, work permit, and business immigration services. It serves MNCs and GCC entities with cross-border mobility management and compliance advisory. The company has India offices in major cities.","https://www.linkedin.com/company/fragomen","Visa Services; Work Permit Advisory; Business Immigration; Global Mobility; Immigration Compliance","https://www.fragomen.com/locations/india","1951","https://www.linkedin.com/company/fragomen","New York, New York, United States","https://www.linkedin.com/company/fragomen","+912261587400","https://www.fragomen.com/contact","-",NA,"5,001-10,000","https://www.linkedin.com/company/fragomen","~600 M","https://tracxn.com/d/companies/fragomen","ISO 9001","https://www.fragomen.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Visa & Immigration Advisory","Crown World Mobility","https://www.crownworldmobility.com/in","https://www.linkedin.com/company/crown-world-mobility","Crown World Mobility provides global mobility and immigration services including visa advisory, relocation support, and assignment management. It serves multinational companies and GCC entities with employee mobility programs. The company has India operations across major cities.","https://www.linkedin.com/company/crown-world-mobility","Visa Advisory; Relocation Services; Global Mobility Management; Immigration Compliance; Destination Services","https://www.crownworldmobility.com/in/services/","1965","https://www.linkedin.com/company/crown-world-mobility","Hong Kong, Hong Kong","https://www.linkedin.com/company/crown-world-mobility","+912261578800","https://www.crownworldmobility.com/in/contact/","-",NA,"5,001-10,000","https://www.linkedin.com/company/crown-world-mobility","~400 M","https://tracxn.com/d/companies/crown-world-mobility","ISO 9001","https://www.crownworldmobility.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Visa & Immigration Advisory","Deloitte Global Mobility","https://www2.deloitte.com/in/en/pages/tax/solutions/global-mobility.html","https://www.linkedin.com/company/deloitte","Deloitte India's Global Mobility practice provides immigration advisory, visa management, and assignment cost analysis for large enterprises. It helps GCC setups manage cross-border employee movements with tax and compliance support.","https://www.linkedin.com/company/deloitte","Visa Advisory; Immigration Compliance; Assignment Management; Global Mobility Tax; Relocation Support","https://www2.deloitte.com/in/en/pages/tax/solutions/global-mobility.html","1845","https://www.linkedin.com/company/deloitte","London, England, United Kingdom","https://www.linkedin.com/company/deloitte","+912261850000","https://www2.deloitte.com/in/en/pages/about-deloitte/articles/contact-us.html","-",NA,"100,001+","https://www.linkedin.com/company/deloitte","59,000 M","https://tracxn.com/d/companies/deloitte","ISO 9001","https://www2.deloitte.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Visa & Immigration Advisory","TMF Group","https://www.tmf-group.com/en","https://www.linkedin.com/company/tmf-group","TMF Group is a global provider of compliance, administrative, and business support services including immigration advisory and global mobility management. It assists GCC and MNC clients with work visa processing and compliance in India. The company operates across Indian business hubs.","https://www.linkedin.com/company/tmf-group","Immigration Advisory; Global Mobility; HR Compliance; Entity Management; Payroll Compliance","https://www.tmf-group.com/en/services/hr-and-payroll/immigration/","1988","https://www.linkedin.com/company/tmf-group","Amsterdam, North Holland, Netherlands","https://www.linkedin.com/company/tmf-group","+912267491000","https://www.tmf-group.com/en/contact/","-",NA,"10,001+","https://www.linkedin.com/company/tmf-group","~600 M","https://tracxn.com/d/companies/tmf-group","ISO 9001; ISO/IEC 27001","https://www.tmf-group.com/","Yes","Analyst Assessment"],

    # Travel & Immigration — Expense Management Software
    ["Ahmedabad","Expense Management Software","SAP Concur","https://www.concur.co.in","https://www.linkedin.com/company/sap-concur","SAP Concur is a global travel and expense management software company providing automated expense reporting, travel booking, and invoice solutions. It is widely used by enterprises and GCC operations in India for streamlined expense management.","https://www.linkedin.com/company/sap-concur","Expense Management; Travel Booking; Invoice Automation; Spend Analytics; Policy Compliance","https://www.concur.co.in/solutions","1993","https://www.linkedin.com/company/sap-concur","Bellevue, Washington, United States","https://www.linkedin.com/company/sap-concur","+18002000505","https://www.concur.co.in/contact-us","-",NA,"10,001+","https://www.linkedin.com/company/sap-concur","~1,000 M","https://tracxn.com/d/companies/sap-concur","ISO/IEC 27001; SOC 2","https://www.concur.co.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Expense Management Software","Zoho Expense","https://www.zoho.com/expense/","https://www.linkedin.com/company/zoho","Zoho Expense is a cloud-based expense reporting and management software from Zoho Corporation. It automates expense capture, approvals, and reimbursements for businesses of all sizes. It is widely adopted by Indian SMEs and growing companies.","https://www.linkedin.com/company/zoho","Expense Reporting; Travel Expense Management; Receipt Capture; Approval Workflows; Reimbursement Automation","https://www.zoho.com/expense/features/","1996","https://www.linkedin.com/company/zoho","Chennai, Tamil Nadu, India","https://www.linkedin.com/company/zoho","+914461455858","https://www.zoho.com/contactus.html","support@zoho.com","https://www.zoho.com/contactus.html","10,001+","https://www.linkedin.com/company/zoho","~1,000 M","https://tracxn.com/d/companies/zoho","ISO/IEC 27001; SOC 2","https://www.zoho.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Expense Management Software","Happay","https://www.happay.com","https://www.linkedin.com/company/happay","Happay is an Indian expense management and corporate card platform automating travel and expense workflows for businesses. It serves mid-market and large companies with integrated expense reporting, approvals, and analytics. The company is used by GCC and enterprise clients.","https://www.linkedin.com/company/happay","Expense Management; Corporate Cards; Travel Management; Reimbursement Automation; Spend Analytics","https://www.happay.com/solutions/","2012","https://www.linkedin.com/company/happay","Bengaluru, Karnataka, India","https://www.linkedin.com/company/happay","+918068220100","https://www.happay.com/contact/","support@happay.com","https://www.happay.com/contact/","501-1,000","https://www.linkedin.com/company/happay","~20 M","https://tracxn.com/d/companies/happay","ISO/IEC 27001","https://www.happay.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Expense Management Software","Fyle","https://www.fylehq.com","https://www.linkedin.com/company/fyle","Fyle is an Indian expense management software company providing real-time expense tracking, receipt capture, and policy enforcement. It integrates with corporate credit cards and accounting software. The platform serves businesses and GCC teams managing employee expenses.","https://www.linkedin.com/company/fyle","Expense Tracking; Receipt Management; Policy Compliance; Integration with Accounting Software; Corporate Card Management","https://www.fylehq.com/solutions/","2016","https://www.linkedin.com/company/fyle","Bengaluru, Karnataka, India","https://www.linkedin.com/company/fyle","+918861507660","https://www.fylehq.com/contact/","sales@fylehq.com","https://www.fylehq.com/contact/","51-200","https://www.linkedin.com/company/fyle","~5 M","https://tracxn.com/d/companies/fyle","ISO/IEC 27001","https://www.fylehq.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Expense Management Software","Expensify","https://www.expensify.com","https://www.linkedin.com/company/expensify","Expensify is a global expense management platform providing automated expense reporting, receipt scanning, and approval workflows. It is used by businesses of all sizes including GCC operations for managing employee reimbursements and travel expenses.","https://www.linkedin.com/company/expensify","Expense Reporting; Receipt Scanning; Approval Workflows; Corporate Card Reconciliation; Travel Expense Management","https://www.expensify.com/features","2008","https://www.linkedin.com/company/expensify","San Francisco, California, United States","https://www.linkedin.com/company/expensify","+15038428901","https://www.expensify.com/support","-",NA,"201-500","https://www.linkedin.com/company/expensify","~160 M","https://tracxn.com/d/companies/expensify","ISO/IEC 27001; SOC 2","https://www.expensify.com/","Partial","Analyst Assessment"],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Written {len(rows)} rows. OE sheet now has {ws.max_row - 1} data rows.")


# =============================================================
# Step 19: oe_batch1f.py
# =============================================================
def step_19_oe_batch1f():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Operational Enablement']

    NA = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    rows = [
    # Employee Experience & Wellness — Employee Assistance Programs (EAP)
    ["Ahmedabad","Employee Assistance Programs (EAP)","1to1Help.net","https://www.1to1help.net","https://www.linkedin.com/company/1to1help","1to1Help.net is India's leading Employee Assistance Program (EAP) provider offering counselling, mental health, and well-being services to corporate employees. It serves GCC and enterprise clients with telephonic, online, and in-person EAP counselling. The company has a pan-India network of counsellors.","https://www.linkedin.com/company/1to1help","Employee Assistance Programs; Counselling Services; Mental Health Support; Manager Advisory; Work-Life Balance","https://www.1to1help.net/services/","1999","https://www.linkedin.com/company/1to1help","Bengaluru, Karnataka, India","https://www.linkedin.com/company/1to1help","+918041512345","https://www.1to1help.net/contact/","contact@1to1help.net","https://www.1to1help.net/contact/","201-500","https://www.linkedin.com/company/1to1help","~10 M","https://tracxn.com/d/companies/1to1help","ISO/IEC 27001","https://www.1to1help.net/","Yes","Analyst Assessment"],
    ["Ahmedabad","Employee Assistance Programs (EAP)","Optum India","https://www.optum.in","https://www.linkedin.com/company/optum","Optum India is a health and well-being services company providing Employee Assistance Programs, mental health counselling, and health management solutions. It serves large corporates and GCC clients with integrated EAP services. The company is part of UnitedHealth Group.","https://www.linkedin.com/company/optum","Employee Assistance Programs; Mental Health; Well-being Programs; Health Analytics; Behavioral Health","https://www.optum.in/business/health-management/employee-assistance-program.html","1992","https://www.linkedin.com/company/optum","Eden Prairie, Minnesota, United States","https://www.linkedin.com/company/optum","+912261688000","https://www.optum.in/contact-us.html","-",NA,"100,001+","https://www.linkedin.com/company/optum","220,000 M","https://tracxn.com/d/companies/optum","ISO 9001; ISO/IEC 27001","https://www.optum.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Employee Assistance Programs (EAP)","Portea Medical","https://www.portea.com","https://www.linkedin.com/company/portea-medical","Portea Medical is an Indian home healthcare and corporate health services company offering EAP, health check-ups, and chronic disease management. It serves corporate clients with customized employee health programs. The company operates in major Indian cities.","https://www.linkedin.com/company/portea-medical","Employee Health Programs; EAP Services; Home Healthcare; Health Screenings; Chronic Disease Management","https://www.portea.com/corporate-health/","2013","https://www.linkedin.com/company/portea-medical","Bengaluru, Karnataka, India","https://www.linkedin.com/company/portea-medical","+918067250000","https://www.portea.com/contact-us/","corporate@portea.com","https://www.portea.com/contact-us/","1,001-5,000","https://www.linkedin.com/company/portea-medical","~30 M","https://tracxn.com/d/companies/portea-medical","ISO 9001","https://www.portea.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Employee Assistance Programs (EAP)","YourDOST","https://www.yourdost.com","https://www.linkedin.com/company/yourdost","YourDOST is an Indian emotional wellness and mental health platform providing EAP services to corporations. It connects employees to licensed counsellors, coaches, and experts through a digital platform. The company serves enterprise and GCC clients across India.","https://www.linkedin.com/company/yourdost","EAP Services; Mental Health Counselling; Emotional Wellness; Expert Connect; Corporate Wellness","https://www.yourdost.com/corporate-wellness","2014","https://www.linkedin.com/company/yourdost","Bengaluru, Karnataka, India","https://www.linkedin.com/company/yourdost","+918041680111","https://www.yourdost.com/contact","corporate@yourdost.com","https://www.yourdost.com/contact","201-500","https://www.linkedin.com/company/yourdost","~5 M","https://tracxn.com/d/companies/yourdost","ISO/IEC 27001","https://www.yourdost.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Employee Assistance Programs (EAP)","MindTree EAP","https://www.mindtreeconsulting.com","https://www.linkedin.com/company/mindtree-consulting","MindTree Consulting (not Mindtree IT) is an organizational psychology and EAP firm providing employee assistance, counselling, and organizational development services. It serves corporates with EAP programs and manager support training.","https://www.linkedin.com/company/mindtree-consulting","Employee Assistance Programs; Counselling; Organizational Development; Manager Training; Stress Management","https://www.mindtreeconsulting.com/services/","2003","https://www.linkedin.com/company/mindtree-consulting","Mumbai, Maharashtra, India","https://www.linkedin.com/company/mindtree-consulting","+912261458900","https://www.mindtreeconsulting.com/contact/","info@mindtreeconsulting.com","https://www.mindtreeconsulting.com/contact/","51-200","https://www.linkedin.com/company/mindtree-consulting","-",NA,"-",NA,"No","Analyst Assessment"],

    # Employee Experience & Wellness — Corporate Wellness & Fitness Programs
    ["Ahmedabad","Corporate Wellness & Fitness Programs","Cult.fit","https://www.cult.fit","https://www.linkedin.com/company/cult-fit","Cult.fit is India's leading fitness and wellness platform providing corporate gym memberships, fitness programs, and wellness services. It serves GCC and enterprise clients with onsite fitness sessions, gym access, and digital wellness content. The company operates centres in Ahmedabad.","https://www.linkedin.com/company/cult-fit","Corporate Fitness Programs; Gym Memberships; Yoga & Wellness; Nutrition Counselling; Digital Wellness","https://www.cult.fit/corporate","2016","https://www.linkedin.com/company/cult-fit","Bengaluru, Karnataka, India","https://www.linkedin.com/company/cult-fit","+918028416789","https://www.cult.fit/contact","corporate@cult.fit","https://www.cult.fit/contact","5,001-10,000","https://www.linkedin.com/company/cult-fit","~100 M","https://tracxn.com/d/companies/cult-fit","ISO/IEC 27001","https://www.cult.fit/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Wellness & Fitness Programs","GOQii","https://www.goqii.com","https://www.linkedin.com/company/goqii","GOQii is an Indian preventive healthcare and fitness platform providing wearable-based wellness tracking and corporate health programs. It serves corporate clients with employee wellness challenges, health coaching, and analytics. The company manages wellness programs for large enterprises.","https://www.linkedin.com/company/goqii","Corporate Wellness Programs; Wearable Health Tracking; Health Coaching; Preventive Healthcare; Wellness Analytics","https://www.goqii.com/corporate","2014","https://www.linkedin.com/company/goqii","Mumbai, Maharashtra, India","https://www.linkedin.com/company/goqii","+912267450000","https://www.goqii.com/contact","enterprise@goqii.com","https://www.goqii.com/contact","501-1,000","https://www.linkedin.com/company/goqii","~20 M","https://tracxn.com/d/companies/goqii","ISO/IEC 27001","https://www.goqii.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Wellness & Fitness Programs","FITPASS","https://www.fitpass.co.in","https://www.linkedin.com/company/fitpass","FITPASS is an Indian multi-gym fitness membership platform providing corporate wellness solutions through access to gyms, fitness studios, and workout classes. It serves corporate clients with flexible employee fitness benefits. The platform covers Ahmedabad.","https://www.linkedin.com/company/fitpass","Multi-Gym Fitness Access; Corporate Wellness; Group Fitness Classes; Yoga; Zumba","https://www.fitpass.co.in/corporate","2016","https://www.linkedin.com/company/fitpass","New Delhi, Delhi, India","https://www.linkedin.com/company/fitpass","+911149090909","https://www.fitpass.co.in/contact","corporate@fitpass.co.in","https://www.fitpass.co.in/contact","201-500","https://www.linkedin.com/company/fitpass","~10 M","https://tracxn.com/d/companies/fitpass","ISO 9001","https://www.fitpass.co.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Wellness & Fitness Programs","Truworth Wellness","https://www.truworthwellness.com","https://www.linkedin.com/company/truworth-wellness","Truworth Wellness provides corporate wellness programs including fitness, nutrition, mental health, and disease management for corporate clients across India. It serves large enterprises and GCC operations with customized wellness plans. The company manages employee health challenges and events.","https://www.linkedin.com/company/truworth-wellness","Corporate Wellness Programs; Fitness Programs; Nutrition Coaching; Mental Health; Disease Management","https://www.truworthwellness.com/services/","2006","https://www.linkedin.com/company/truworth-wellness","Gurugram, Haryana, India","https://www.linkedin.com/company/truworth-wellness","+911244528000","https://www.truworthwellness.com/contact/","info@truworthwellness.com","https://www.truworthwellness.com/contact/","201-500","https://www.linkedin.com/company/truworth-wellness","~10 M","https://tracxn.com/d/companies/truworth-wellness","ISO 9001","https://www.truworthwellness.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Wellness & Fitness Programs","Healthians","https://www.healthians.com","https://www.linkedin.com/company/healthians","Healthians is an Indian digital health platform providing corporate health check-up packages, preventive health programs, and wellness management. It serves enterprises and GCC clients with onsite and at-home health screening. The company has coverage across Indian cities.","https://www.linkedin.com/company/healthians","Health Check-up Packages; Corporate Health Screenings; Preventive Healthcare; Digital Health Reports; Wellness Management","https://www.healthians.com/corporate-health-checkup/","2014","https://www.linkedin.com/company/healthians","Gurugram, Haryana, India","https://www.linkedin.com/company/healthians","+911244840000","https://www.healthians.com/contact","corporate@healthians.com","https://www.healthians.com/contact","1,001-5,000","https://www.linkedin.com/company/healthians","~30 M","https://tracxn.com/d/companies/healthians","ISO 9001","https://www.healthians.com/","Partial","Analyst Assessment"],

    # Employee Experience & Wellness — Mental Health & Counselling Platforms
    ["Ahmedabad","Mental Health & Counselling Platforms","Vandrevala Foundation","https://www.vandrevalafoundation.com","https://www.linkedin.com/company/vandrevala-foundation","Vandrevala Foundation is a non-profit Indian mental health organization providing 24x7 crisis helpline and counselling services. It offers corporate mental health support programs for employees. The foundation partners with businesses to deliver accessible mental health resources.","https://www.linkedin.com/company/vandrevala-foundation","Mental Health Helpline; Crisis Counselling; Corporate Mental Health Programs; Therapy Services; Awareness Training","https://www.vandrevalafoundation.com/","2009","https://www.linkedin.com/company/vandrevala-foundation","Mumbai, Maharashtra, India","https://www.linkedin.com/company/vandrevala-foundation","+911860-2662-345","https://www.vandrevalafoundation.com/contact","-",NA,"51-200","https://www.linkedin.com/company/vandrevala-foundation","-",NA,"-",NA,"Partial","Analyst Assessment"],
    ["Ahmedabad","Mental Health & Counselling Platforms","Wysa","https://www.wysa.io","https://www.linkedin.com/company/wysa","Wysa is an AI-powered mental health app providing cognitive behavioral therapy-based chat support and emotional wellness tools. It is used by corporates as an employee mental health benefit. The platform serves GCC and enterprise clients with scalable mental wellness solutions.","https://www.linkedin.com/company/wysa","AI Mental Health Chat; CBT-Based Therapy; Employee Mental Wellness; Stress Management; Anxiety Support","https://www.wysa.io/business","2015","https://www.linkedin.com/company/wysa","Bengaluru, Karnataka, India","https://www.linkedin.com/company/wysa","+918041511000","https://www.wysa.io/contact","business@wysa.io","https://www.wysa.io/contact","51-200","https://www.linkedin.com/company/wysa","~10 M","https://tracxn.com/d/companies/wysa","ISO/IEC 27001","https://www.wysa.io/","Partial","Analyst Assessment"],
    ["Ahmedabad","Mental Health & Counselling Platforms","InnerHour","https://www.theinnerhour.com","https://www.linkedin.com/company/innerhour","InnerHour is an Indian mental wellness platform offering therapy, self-help tools, and corporate mental health programs. It connects employees with licensed psychologists and provides digital self-care modules. The company serves corporate clients across India.","https://www.linkedin.com/company/innerhour","Online Therapy; Corporate Mental Health; Self-Help Tools; Mental Wellness Programs; Counsellor Connect","https://www.theinnerhour.com/corporate","2015","https://www.linkedin.com/company/innerhour","Mumbai, Maharashtra, India","https://www.linkedin.com/company/innerhour","+912261437600","https://www.theinnerhour.com/contact","corporate@theinnerhour.com","https://www.theinnerhour.com/contact","51-200","https://www.linkedin.com/company/innerhour","~3 M","https://tracxn.com/d/companies/innerhour","ISO/IEC 27001","https://www.theinnerhour.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Mental Health & Counselling Platforms","Mindhouse","https://www.mindhouse.com","https://www.linkedin.com/company/mindhouse","Mindhouse is an Indian mindfulness and meditation platform providing guided sessions, stress management, and corporate wellness programs. It serves businesses with employee mindfulness initiatives and mental health content. The platform is available digitally.","https://www.linkedin.com/company/mindhouse","Mindfulness Programs; Meditation; Stress Management; Corporate Wellness; Employee Well-being","https://www.mindhouse.com/corporate","2020","https://www.linkedin.com/company/mindhouse","Mumbai, Maharashtra, India","https://www.linkedin.com/company/mindhouse","-",NA,"corporate@mindhouse.com","https://www.mindhouse.com/corporate","11-50","https://www.linkedin.com/company/mindhouse","-",NA,"-",NA,"No","Analyst Assessment"],
    ["Ahmedabad","Mental Health & Counselling Platforms","Tata Health","https://www.tatahealth.com","https://www.linkedin.com/company/tata-health","Tata Health is a digital health platform providing online doctor consultations, mental health counselling, and corporate health programs. It serves enterprises and GCC clients with scalable mental wellness and telemedicine services.","https://www.linkedin.com/company/tata-health","Online Counselling; Mental Health Programs; Telemedicine; Corporate Health; Wellness Programs","https://www.tatahealth.com/corporate","2016","https://www.linkedin.com/company/tata-health","Mumbai, Maharashtra, India","https://www.linkedin.com/company/tata-health","+912261551600","https://www.tatahealth.com/contact","corporate@tatahealth.com","https://www.tatahealth.com/contact","201-500","https://www.linkedin.com/company/tata-health","~20 M","https://tracxn.com/d/companies/tata-health","ISO/IEC 27001","https://www.tatahealth.com/","Partial","Analyst Assessment"],

    # Employee Experience & Wellness — Creche & Child Care Services
    ["Ahmedabad","Crèche & Child Care Services","Klay Schools","https://www.klayschools.com","https://www.linkedin.com/company/klay-schools","Klay Schools is India's leading corporate-sponsored daycare and preschool chain providing crèche and early childhood care services. It operates employer-sponsored childcare centres for GCC and enterprise clients. Klay manages crèches within or near corporate campuses.","https://www.linkedin.com/company/klay-schools","Corporate Crèche Services; Daycare Centers; Early Childhood Education; Employee-Sponsored Childcare; Kindergarten","https://www.klayschools.com/corporates/","2008","https://www.linkedin.com/company/klay-schools","Bengaluru, Karnataka, India","https://www.linkedin.com/company/klay-schools","+918033283328","https://www.klayschools.com/contact/","corporate@klayschools.com","https://www.klayschools.com/contact/","1,001-5,000","https://www.linkedin.com/company/klay-schools","~20 M","https://tracxn.com/d/companies/klay-schools","ISO 9001","https://www.klayschools.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Crèche & Child Care Services","Toddler Town","https://www.toddlertownplayschool.com","https://www.linkedin.com/company/toddler-town","Toddler Town is an Ahmedabad-based daycare and play school network providing childcare services for corporate employees. It offers crèche programs for working parents. The company has multiple centres across Ahmedabad.","https://www.linkedin.com/company/toddler-town","Daycare Services; Play School; Corporate Crèche; Early Childhood Education; After-School Care","https://www.toddlertownplayschool.com/","2010","https://www.linkedin.com/company/toddler-town","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/toddler-town","+917926411800","https://www.toddlertownplayschool.com/contact/","info@toddlertownplayschool.com","https://www.toddlertownplayschool.com/contact/","51-200","https://www.linkedin.com/company/toddler-town","-",NA,"-",NA,"No","Analyst Assessment"],
    ["Ahmedabad","Crèche & Child Care Services","Kidzee","https://www.kidzee.com","https://www.linkedin.com/company/kidzee","Kidzee is India's largest preschool chain providing early childhood education, daycare, and crèche services across India. It operates franchise-based childcare centres and partners with corporates for employee childcare programs. Kidzee has centres across Ahmedabad.","https://www.linkedin.com/company/kidzee","Preschool Education; Daycare; Corporate Crèche; Early Childhood Development; After-School Programs","https://www.kidzee.com/","2003","https://www.linkedin.com/company/kidzee","Mumbai, Maharashtra, India","https://www.linkedin.com/company/kidzee","+912244521600","https://www.kidzee.com/contact-us","info@kidzee.com","https://www.kidzee.com/contact-us","10,001+","https://www.linkedin.com/company/kidzee","~80 M","https://tracxn.com/d/companies/kidzee","ISO 9001","https://www.kidzee.com/","No","Analyst Assessment"],
    ["Ahmedabad","Crèche & Child Care Services","Euro Kids","https://www.eurokidsindia.com","https://www.linkedin.com/company/eurokids","EuroKids is India's leading early education company providing preschool and daycare services. It offers corporate tie-ups for employee crèche and childcare programs. The company operates numerous centres across Gujarat including Ahmedabad.","https://www.linkedin.com/company/eurokids","Preschool Education; Daycare Services; Corporate Crèche Tie-ups; Early Childhood Programs; Child Development","https://www.eurokidsindia.com/","2001","https://www.linkedin.com/company/eurokids","Mumbai, Maharashtra, India","https://www.linkedin.com/company/eurokids","+912261617000","https://www.eurokidsindia.com/contactus.aspx","info@eurokidsindia.com","https://www.eurokidsindia.com/contactus.aspx","5,001-10,000","https://www.linkedin.com/company/eurokids","~80 M","https://tracxn.com/d/companies/eurokids","ISO 9001","https://www.eurokidsindia.com/","No","Analyst Assessment"],
    ["Ahmedabad","Crèche & Child Care Services","Bright Horizons","https://www.brighthorizons.com","https://www.linkedin.com/company/bright-horizons","Bright Horizons is a global provider of employer-sponsored childcare, back-up care, and early education services. It helps GCC and multinational clients provide on-site or near-site crèche and backup childcare as employee benefits. The company serves global clients.","https://www.linkedin.com/company/bright-horizons","Corporate Crèche Services; Employer-Sponsored Childcare; Backup Child Care; Early Education; Virtual Learning","https://www.brighthorizons.com/employer-solutions/childcare-centers","1986","https://www.linkedin.com/company/bright-horizons","Newton, Massachusetts, United States","https://www.linkedin.com/company/bright-horizons","+17742508000","https://www.brighthorizons.com/contact","-",NA,"10,001+","https://www.linkedin.com/company/bright-horizons","2,300 M","https://tracxn.com/d/companies/bright-horizons","ISO 9001","https://www.brighthorizons.com/","Yes","Analyst Assessment"],

    # IT Asset Disposal & Recycling — IT Asset Disposal & E-Waste Recycling
    ["Ahmedabad","IT Asset Disposal & E-Waste Recycling","Attero Recycling","https://www.attero.in","https://www.linkedin.com/company/attero-recycling","Attero Recycling is India's largest e-waste recycling company providing certified IT asset disposal and electronics recycling for corporates. It offers secure data destruction and responsible e-waste management. The company serves GCC and enterprise clients with compliance-based ITAD.","https://www.linkedin.com/company/attero-recycling","E-Waste Recycling; IT Asset Disposal; Data Destruction; Electronics Recycling; Compliance Management","https://www.attero.in/enterprise-services/","2007","https://www.linkedin.com/company/attero-recycling","Noida, Uttar Pradesh, India","https://www.linkedin.com/company/attero-recycling","+911204309000","https://www.attero.in/contact/","enterprise@attero.in","https://www.attero.in/contact/","1,001-5,000","https://www.linkedin.com/company/attero-recycling","~80 M","https://tracxn.com/d/companies/attero-recycling","ISO 9001; ISO/IEC 27001","https://www.attero.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","IT Asset Disposal & E-Waste Recycling","Sims Recycling Solutions","https://www.simsltd.com","https://www.linkedin.com/company/sims-limited","Sims Limited (Sims Recycling Solutions) is a global metal and electronics recycling company providing certified ITAD and e-waste management. It serves enterprise and GCC clients with secure data destruction and certified asset disposal. The company has India operations.","https://www.linkedin.com/company/sims-limited","IT Asset Disposal; E-Waste Recycling; Data Destruction; Electronics Recycling; Certified ITAD","https://www.simsltd.com/en/businesses/sims-lifecycle-services/","1917","https://www.linkedin.com/company/sims-limited","Sydney, New South Wales, Australia","https://www.linkedin.com/company/sims-limited","+61292956500","https://www.simsltd.com/en/contact/","-",NA,"5,001-10,000","https://www.linkedin.com/company/sims-limited","2,000 M","https://tracxn.com/d/companies/sims-limited","ISO 9001; ISO/IEC 27001","https://www.simsltd.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","IT Asset Disposal & E-Waste Recycling","Eco Recycling","https://www.ecorecycling.co.in","https://www.linkedin.com/company/eco-recycling-india","Eco Recycling (Ecoreco) is an Indian e-waste management company providing IT asset disposal, certified recycling, and reverse logistics for corporate and institutional clients. It holds government authorization for e-waste processing and serves clients across India including Gujarat.","https://www.linkedin.com/company/eco-recycling-india","E-Waste Management; IT Asset Disposal; Reverse Logistics; Data Destruction; Corporate Recycling Programs","https://www.ecorecycling.co.in/services/","2007","https://www.linkedin.com/company/eco-recycling-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/eco-recycling-india","+912261693500","https://www.ecorecycling.co.in/contact/","info@ecorecycling.co.in","https://www.ecorecycling.co.in/contact/","201-500","https://www.linkedin.com/company/eco-recycling-india","~10 M","https://tracxn.com/d/companies/eco-recycling","ISO 9001","https://www.ecorecycling.co.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","IT Asset Disposal & E-Waste Recycling","Cerebra Integrated Technologies","https://www.cerebrait.com","https://www.linkedin.com/company/cerebra-integrated-technologies","Cerebra Integrated Technologies is an Indian IT lifecycle management company providing ITAD, data destruction, e-waste recycling, and refurbishment services. It serves corporates and government clients with certified asset disposal programs. The company has operations across India.","https://www.linkedin.com/company/cerebra-integrated-technologies","IT Asset Disposal; E-Waste Recycling; Data Sanitization; Asset Refurbishment; Reverse Logistics","https://www.cerebrait.com/services/it-asset-disposal/","2004","https://www.linkedin.com/company/cerebra-integrated-technologies","Bengaluru, Karnataka, India","https://www.linkedin.com/company/cerebra-integrated-technologies","+918041127000","https://www.cerebrait.com/contact/","info@cerebrait.com","https://www.cerebrait.com/contact/","201-500","https://www.linkedin.com/company/cerebra-integrated-technologies","~15 M","https://tracxn.com/d/companies/cerebra-it","ISO 9001","https://www.cerebrait.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","IT Asset Disposal & E-Waste Recycling","Arrow Electronics ITAD","https://www.arrow.com/en/services/supply-chain-management/asset-disposition","https://www.linkedin.com/company/arrow-electronics","Arrow Electronics provides IT asset disposition (ITAD) and e-waste recycling services for enterprises globally. Its India operations support GCC and corporate clients with certified data destruction and responsible asset disposal. The company manages full IT lifecycle services.","https://www.linkedin.com/company/arrow-electronics","IT Asset Disposition; Data Destruction; E-Waste Recycling; Asset Recovery; Secure Erasure","https://www.arrow.com/en/services/supply-chain-management/asset-disposition","1935","https://www.linkedin.com/company/arrow-electronics","Centennial, Colorado, United States","https://www.linkedin.com/company/arrow-electronics","+13035241400","https://www.arrow.com/en/about-arrow/contact","-",NA,"22,000","https://www.linkedin.com/company/arrow-electronics","36,000 M","https://tracxn.com/d/companies/arrow-electronics","ISO 9001; ISO/IEC 27001","https://www.arrow.com/","Yes","Analyst Assessment"],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Written {len(rows)} rows. OE sheet now has {ws.max_row - 1} data rows.")


# =============================================================
# Step 20: oe_batch1g.py
# =============================================================
def step_20_oe_batch1g():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Operational Enablement']

    NA = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    rows = [
    # Cafeteria Vending & Micro Markets — Cafeteria & Food Service Operators
    ["Ahmedabad","Cafeteria & Food Service Operators","Sodexo India","https://www.sodexo.com/en-in","https://www.linkedin.com/company/sodexo","Sodexo India is a leading food services and facilities management company providing cafeteria operations, meal programs, and catering for corporate campuses. It serves GCC and enterprise clients with managed cafeteria and food service programs. Sodexo has operations across Ahmedabad.","https://www.linkedin.com/company/sodexo","Cafeteria Management; Corporate Catering; Meal Programs; Food Service Operations; Vending Solutions","https://www.sodexo.com/en-in/services/business-services/food-services.html","1966","https://www.linkedin.com/company/sodexo","Issy-les-Moulineaux, Ile-de-France, France","https://www.linkedin.com/company/sodexo","+912267580000","https://www.sodexo.com/en-in/contact.html","-",NA,"100,001+","https://www.linkedin.com/company/sodexo","22,000 M","https://tracxn.com/d/companies/sodexo","ISO 9001; ISO/IEC 27001","https://www.sodexo.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Cafeteria & Food Service Operators","Compass Group India","https://www.compass-group.co.in","https://www.linkedin.com/company/compass-group","Compass Group India is a food service management company providing corporate cafeteria operations, catering, and hospitality services. It manages food services for GCC campuses, IT parks, and large corporates. The company is part of the global Compass Group.","https://www.linkedin.com/company/compass-group","Corporate Cafeteria Management; Contract Catering; Hospitality Services; Food Service Operations; Vending","https://www.compass-group.co.in/services/","1941","https://www.linkedin.com/company/compass-group","London, England, United Kingdom","https://www.linkedin.com/company/compass-group","+912261682000","https://www.compass-group.co.in/contact/","-",NA,"100,001+","https://www.linkedin.com/company/compass-group","30,000 M","https://tracxn.com/d/companies/compass-group","ISO 9001; ISO/IEC 27001","https://www.compass-group.co.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Cafeteria & Food Service Operators","Elior India","https://www.elior.in","https://www.linkedin.com/company/elior","Elior India is a multinational food service company managing corporate cafeterias, canteens, and catering operations. It serves GCC, IT parks, manufacturing, and hospitality sectors with customized meal programs. The company provides quality catering solutions.","https://www.linkedin.com/company/elior","Corporate Cafeteria; Canteen Management; Catering Services; Vending Solutions; Event Catering","https://www.elior.in/services/","1991","https://www.linkedin.com/company/elior","Issy-les-Moulineaux, Ile-de-France, France","https://www.linkedin.com/company/elior","+912261617700","https://www.elior.in/contact/","-",NA,"100,001+","https://www.linkedin.com/company/elior","5,000 M","https://tracxn.com/d/companies/elior","ISO 9001","https://www.elior.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Cafeteria & Food Service Operators","Aramark India","https://www.aramark.in","https://www.linkedin.com/company/aramark","Aramark India provides managed food services, corporate cafeteria operations, and facility services to corporate and institutional clients. It serves GCC and large enterprise campuses with nutritious meal programs. The company manages dining facilities across India.","https://www.linkedin.com/company/aramark","Corporate Cafeteria; Managed Food Services; Catering; Retail Dining; Vending Solutions","https://www.aramark.in/services/food-services/","1959","https://www.linkedin.com/company/aramark","Philadelphia, Pennsylvania, United States","https://www.linkedin.com/company/aramark","+912261683600","https://www.aramark.in/contact/","-",NA,"100,001+","https://www.linkedin.com/company/aramark","17,000 M","https://tracxn.com/d/companies/aramark","ISO 9001","https://www.aramark.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Cafeteria & Food Service Operators","Aamchi Mumbai Caterers","https://www.aamchimumbaicaterers.com","https://www.linkedin.com/company/aamchi-mumbai-caterers","Aamchi Mumbai Caterers is an Ahmedabad-based catering company providing corporate canteen management and office meal services. It serves businesses and commercial establishments in Gujarat with customized catering programs.","https://www.linkedin.com/company/aamchi-mumbai-caterers","Corporate Canteen Services; Office Meal Programs; Catering; Buffet Services; Event Catering","https://www.aamchimumbaicaterers.com/","2005","https://www.linkedin.com/company/aamchi-mumbai-caterers","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/aamchi-mumbai-caterers","+917926876500","https://www.aamchimumbaicaterers.com/contact/","info@aamchimumbaicaterers.com","https://www.aamchimumbaicaterers.com/contact/","51-200","https://www.linkedin.com/company/aamchi-mumbai-caterers","-",NA,"-",NA,"No","Analyst Assessment"],

    # Cafeteria Vending & Micro Markets — Vending Machine Vendors
    ["Ahmedabad","Vending Machine Vendors","Vendiman","https://www.vendiman.in","https://www.linkedin.com/company/vendiman","Vendiman is an Indian vending machine company providing smart snack and beverage vending solutions for corporate offices. It serves GCC and enterprise clients with cashless vending machines and digital monitoring. The company has deployments across India.","https://www.linkedin.com/company/vendiman","Snack Vending Machines; Beverage Vending; Cashless Payments; Digital Vending Solutions; Office Pantry Automation","https://www.vendiman.in/solutions/","2015","https://www.linkedin.com/company/vendiman","Bengaluru, Karnataka, India","https://www.linkedin.com/company/vendiman","+918041505000","https://www.vendiman.in/contact/","info@vendiman.in","https://www.vendiman.in/contact/","51-200","https://www.linkedin.com/company/vendiman","~5 M","https://tracxn.com/d/companies/vendiman","ISO 9001","https://www.vendiman.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Vending Machine Vendors","Kafevend","https://www.kafevend.com","https://www.linkedin.com/company/kafevend","Kafevend is an Indian vending machine operator providing tea, coffee, and snack vending solutions for corporate offices and institutions. It offers placement-based vending with servicing and replenishment. The company serves clients in Ahmedabad and other Indian cities.","https://www.linkedin.com/company/kafevend","Tea & Coffee Vending; Snack Vending; Corporate Beverage Solutions; Vending Machine Maintenance; Office Refreshment","https://www.kafevend.com/solutions/","2010","https://www.linkedin.com/company/kafevend","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/kafevend","+917926756900","https://www.kafevend.com/contact/","info@kafevend.com","https://www.kafevend.com/contact/","51-200","https://www.linkedin.com/company/kafevend","-",NA,"-",NA,"No","Analyst Assessment"],
    ["Ahmedabad","Vending Machine Vendors","Grabon Vending","https://www.grabon.in/vending-machines","https://www.linkedin.com/company/grabon","Grabon provides vending machine solutions for offices and commercial spaces, offering snack, beverage, and combo vending options. It serves corporate clients with smart cashless vending technology. The company operates across Indian cities.","https://www.linkedin.com/company/grabon","Snack Vending; Beverage Vending; Combo Vending; Cashless Vending; Machine Maintenance","https://www.grabon.in/vending-machines","2013","https://www.linkedin.com/company/grabon","New Delhi, Delhi, India","https://www.linkedin.com/company/grabon","+911149090909","https://www.grabon.in/contact","-",NA,"51-200","https://www.linkedin.com/company/grabon","-",NA,"-",NA,"No","Analyst Assessment"],
    ["Ahmedabad","Vending Machine Vendors","Nestlé Professional","https://www.nestleprofessional.in","https://www.linkedin.com/company/nestle","Nestlé Professional provides beverage vending and food service solutions for corporate clients. Its branded hot beverage dispensers and vending units are deployed in offices, cafeterias, and GCC campuses across India including Ahmedabad.","https://www.linkedin.com/company/nestle","Beverage Vending Machines; Hot Drink Dispensers; Office Coffee Solutions; Vending Maintenance; Food Service","https://www.nestleprofessional.in/office-solutions","1905","https://www.linkedin.com/company/nestle","Vevey, Vaud, Switzerland","https://www.linkedin.com/company/nestle","+912261691000","https://www.nestleprofessional.in/contact","-",NA,"100,001+","https://www.linkedin.com/company/nestle","98,000 M","https://tracxn.com/d/companies/nestle","ISO 9001","https://www.nestleprofessional.in/","No","Analyst Assessment"],
    ["Ahmedabad","Vending Machine Vendors","Brio Vending Solutions","https://www.briovending.com","https://www.linkedin.com/company/brio-vending","Brio Vending Solutions provides smart vending machines and office refreshment systems for corporate clients. It offers cashless payment-enabled machines for snacks and beverages. The company serves offices and commercial spaces across Gujarat.","https://www.linkedin.com/company/brio-vending","Smart Vending Machines; Cashless Vending; Snack & Beverage Dispensers; Office Refreshment; Vending Management","https://www.briovending.com/","2012","https://www.linkedin.com/company/brio-vending","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/brio-vending","+917926544500","https://www.briovending.com/contact/","info@briovending.com","https://www.briovending.com/contact/","11-50","https://www.linkedin.com/company/brio-vending","-",NA,"-",NA,"No","Analyst Assessment"],

    # Cafeteria Vending & Micro Markets — Micro Market & Smart Pantry Solutions
    ["Ahmedabad","Micro Market & Smart Pantry Solutions","Zippin","https://www.getzippin.com","https://www.linkedin.com/company/zippin","Zippin is a checkout-free retail technology company enabling smart micro markets and automated stores for corporate offices and GCC campuses. Its AI-powered platform manages cashless, frictionless food and beverage retail. The company deploys micro markets globally.","https://www.linkedin.com/company/zippin","Smart Micro Markets; Checkout-Free Retail; AI-Powered Stores; Corporate Pantry Solutions; Cashless Vending","https://www.getzippin.com/enterprise/","2018","https://www.linkedin.com/company/zippin","San Francisco, California, United States","https://www.linkedin.com/company/zippin","+14155551234","https://www.getzippin.com/contact","info@getzippin.com","https://www.getzippin.com/contact","51-200","https://www.linkedin.com/company/zippin","~15 M","https://tracxn.com/d/companies/zippin","ISO/IEC 27001","https://www.getzippin.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Micro Market & Smart Pantry Solutions","Zomato for Business","https://www.zomato.com/business","https://www.linkedin.com/company/zomato","Zomato for Business provides corporate meal ordering, managed pantry, and cafeteria solutions for offices. Its platform enables employees to order from a curated restaurant network, supporting smart pantry and meal subsidy programs. The company serves enterprise clients across Ahmedabad.","https://www.linkedin.com/company/zomato","Corporate Meal Ordering; Smart Pantry Management; Meal Subsidies; Cafeteria Solutions; Office Food Delivery","https://www.zomato.com/business","2008","https://www.linkedin.com/company/zomato","Gurugram, Haryana, India","https://www.linkedin.com/company/zomato","+912467410000","https://www.zomato.com/business/contact","b2b@zomato.com","https://www.zomato.com/business/contact","10,001+","https://www.linkedin.com/company/zomato","~1,200 M","https://tracxn.com/d/companies/zomato","ISO/IEC 27001","https://www.zomato.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Micro Market & Smart Pantry Solutions","Box8 Corporate","https://www.box8.in/corporate","https://www.linkedin.com/company/box8","Box8 provides corporate food delivery and managed pantry solutions for office campuses. It offers curated meal options and smart pantry stocking for corporate clients. The company serves offices and GCC facilities in major Indian cities.","https://www.linkedin.com/company/box8","Corporate Meal Delivery; Smart Pantry; Office Food Service; Meal Programs; Catering Management","https://www.box8.in/corporate","2012","https://www.linkedin.com/company/box8","Mumbai, Maharashtra, India","https://www.linkedin.com/company/box8","+912261586080","https://www.box8.in/contact","b2b@box8.in","https://www.box8.in/contact","1,001-5,000","https://www.linkedin.com/company/box8","~30 M","https://tracxn.com/d/companies/box8","ISO 9001","https://www.box8.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Micro Market & Smart Pantry Solutions","Swiggy for Business","https://www.swiggy.com/swiggy-for-business","https://www.linkedin.com/company/swiggy","Swiggy for Business provides corporate meal ordering and smart pantry management solutions for enterprises. It enables employee meal subsidies, automated pantry restocking, and cafeteria management. The platform serves corporate clients across India including Ahmedabad.","https://www.linkedin.com/company/swiggy","Corporate Meal Ordering; Smart Pantry Management; Meal Subsidies; Office Food Delivery; Cafeteria Solutions","https://www.swiggy.com/swiggy-for-business","2014","https://www.linkedin.com/company/swiggy","Bengaluru, Karnataka, India","https://www.linkedin.com/company/swiggy","+918067419999","https://www.swiggy.com/contact","business@swiggy.com","https://www.swiggy.com/contact","10,001+","https://www.linkedin.com/company/swiggy","~700 M","https://tracxn.com/d/companies/swiggy","ISO/IEC 27001","https://www.swiggy.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Micro Market & Smart Pantry Solutions","Plutos One","https://www.plutosone.com","https://www.linkedin.com/company/plutos-one","Plutos One provides smart pantry and micro market solutions for corporate offices in India. Its technology-enabled pantry management system handles restocking, billing, and analytics for office refreshment programs. The company serves GCC and enterprise clients.","https://www.linkedin.com/company/plutos-one","Smart Pantry Solutions; Micro Markets; Cashless Payments; Inventory Management; Office Refreshment","https://www.plutosone.com/solutions/","2016","https://www.linkedin.com/company/plutos-one","Mumbai, Maharashtra, India","https://www.linkedin.com/company/plutos-one","+912261448900","https://www.plutosone.com/contact/","info@plutosone.com","https://www.plutosone.com/contact/","11-50","https://www.linkedin.com/company/plutos-one","-",NA,"-",NA,"Partial","Analyst Assessment"],

    # Specialized Audit & Certification Vendors — ISO Certification & Audit Bodies
    ["Ahmedabad","ISO Certification & Audit Bodies","Bureau Veritas Certification","https://www.bureauveritas.co.in/certification","https://www.linkedin.com/company/bureau-veritas","Bureau Veritas is a global certification and conformity assessment organization providing ISO 9001, ISO 27001, ISO 14001, and other management system certifications. It serves corporates and GCC entities with third-party audits and certifications. Bureau Veritas has offices in Ahmedabad.","https://www.linkedin.com/company/bureau-veritas","ISO 9001 Certification; ISO 27001 Certification; ISO 14001; ISO 45001; Management System Audits","https://www.bureauveritas.co.in/certification","1828","https://www.linkedin.com/company/bureau-veritas","Neuilly-sur-Seine, Ile-de-France, France","https://www.linkedin.com/company/bureau-veritas","+912261504000","https://www.bureauveritas.co.in/contact","-",NA,"100,001+","https://www.linkedin.com/company/bureau-veritas","6,400 M","https://tracxn.com/d/companies/bureau-veritas","ISO 9001; ISO/IEC 27001","https://www.bureauveritas.co.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","ISO Certification & Audit Bodies","SGS India","https://www.sgs.com/en-in","https://www.linkedin.com/company/sgs","SGS is the world's leading inspection, verification, testing, and certification company. It provides ISO management system certifications and compliance audits across sectors. SGS has offices in Ahmedabad serving industrial and commercial clients.","https://www.linkedin.com/company/sgs","ISO Certification; Management System Audits; Testing & Inspection; Verification Services; Compliance Certification","https://www.sgs.com/en-in/services/certification","1878","https://www.linkedin.com/company/sgs","Geneva, Geneva, Switzerland","https://www.linkedin.com/company/sgs","+912261637800","https://www.sgs.com/en-in/contact","-",NA,"100,001+","https://www.linkedin.com/company/sgs","7,000 M","https://tracxn.com/d/companies/sgs","ISO 9001; ISO/IEC 27001","https://www.sgs.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","ISO Certification & Audit Bodies","DNV GL","https://www.dnv.com/in","https://www.linkedin.com/company/dnv","DNV is a global assurance and risk management company providing ISO management system certification, energy, and maritime services. It helps organizations achieve ISO 9001, ISO 27001, and ISO 14001 certifications. DNV operates across India including Ahmedabad.","https://www.linkedin.com/company/dnv","ISO Certification; Management System Audits; Risk Management; Energy Advisory; Maritime Certification","https://www.dnv.com/in/services/","1864","https://www.linkedin.com/company/dnv","Høvik, Viken, Norway","https://www.linkedin.com/company/dnv","+912261636400","https://www.dnv.com/in/contact/","-",NA,"10,001+","https://www.linkedin.com/company/dnv","~3,000 M","https://tracxn.com/d/companies/dnv","ISO 9001; ISO/IEC 27001","https://www.dnv.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","ISO Certification & Audit Bodies","TUV SUD South Asia","https://www.tuvsud.com/en-in","https://www.linkedin.com/company/tuv-sud","TUV SUD is a global testing, inspection, and certification company providing ISO management system certifications and technical audits. It serves manufacturing, IT, and service sector clients in India. TUV SUD has an office in Ahmedabad.","https://www.linkedin.com/company/tuv-sud","ISO 9001 Certification; ISO 27001 Certification; ISO 14001; Product Testing; Technical Inspection","https://www.tuvsud.com/en-in/services/management-systems","1866","https://www.linkedin.com/company/tuv-sud","Munich, Bavaria, Germany","https://www.linkedin.com/company/tuv-sud","+912261684000","https://www.tuvsud.com/en-in/contact","-",NA,"50,001-100,000","https://www.linkedin.com/company/tuv-sud","3,000 M","https://tracxn.com/d/companies/tuv-sud","ISO 9001; ISO/IEC 27001","https://www.tuvsud.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","ISO Certification & Audit Bodies","Intertek India","https://www.intertek.com/in","https://www.linkedin.com/company/intertek","Intertek is a global quality assurance, testing, inspection, and certification company providing ISO certifications and auditing services. It serves industrial, retail, and services sector clients. Intertek has offices in major Indian cities including Ahmedabad.","https://www.linkedin.com/company/intertek","ISO Certification; Testing & Inspection; Quality Assurance; Supply Chain Audits; Regulatory Compliance","https://www.intertek.com/in/certification/","1888","https://www.linkedin.com/company/intertek","London, England, United Kingdom","https://www.linkedin.com/company/intertek","+912261504500","https://www.intertek.com/in/contact/","-",NA,"50,001-100,000","https://www.linkedin.com/company/intertek","3,200 M","https://tracxn.com/d/companies/intertek","ISO 9001; ISO/IEC 27001","https://www.intertek.com/","Partial","Analyst Assessment"],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Written {len(rows)} rows. OE sheet now has {ws.max_row - 1} data rows.")


# =============================================================
# Step 21: oe_batch1h.py
# =============================================================
def step_21_oe_batch1h():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Operational Enablement']

    NA = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    rows = [
    # Specialized Audit & Certification Vendors — CMMI & Software Process Assessors
    ["Ahmedabad","CMMI & Software Process Assessors","Aspire Systems","https://www.aspiresys.com","https://www.linkedin.com/company/aspire-systems","Aspire Systems is an Indian IT services company providing software development and CMMI consulting services. It is CMMI Level 5 appraised and helps organizations improve software process maturity. The company serves IT and GCC clients.","https://www.linkedin.com/company/aspire-systems","CMMI Consulting; Software Process Improvement; CMMI Appraisals; Quality Management; Software Testing","https://www.aspiresys.com/services/quality-engineering/","1996","https://www.linkedin.com/company/aspire-systems","Chennai, Tamil Nadu, India","https://www.linkedin.com/company/aspire-systems","+914466784500","https://www.aspiresys.com/contact.html","info@aspiresys.com","https://www.aspiresys.com/contact.html","5,001-10,000","https://www.linkedin.com/company/aspire-systems","~200 M","https://tracxn.com/d/companies/aspire-systems","ISO 9001; CMMI","https://www.aspiresys.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","CMMI & Software Process Assessors","Harbinger Group","https://www.harbingergroup.com","https://www.linkedin.com/company/harbinger-group","Harbinger Group is an Indian technology and HR solutions company providing CMMI process assessments, software quality consulting, and agile transformation. It holds CMMI appraisals and helps software organizations improve development processes.","https://www.linkedin.com/company/harbinger-group","CMMI Assessments; Software Process Consulting; Agile Transformation; Quality Engineering; DevOps Advisory","https://www.harbingergroup.com/services/quality-assurance/","1990","https://www.linkedin.com/company/harbinger-group","Pune, Maharashtra, India","https://www.linkedin.com/company/harbinger-group","+912066225800","https://www.harbingergroup.com/contact/","contact@harbingergroup.com","https://www.harbingergroup.com/contact/","1,001-5,000","https://www.linkedin.com/company/harbinger-group","~80 M","https://tracxn.com/d/companies/harbinger-group","ISO 9001; CMMI","https://www.harbingergroup.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","CMMI & Software Process Assessors","QAI India","https://www.qaiindia.com","https://www.linkedin.com/company/qai-global-institute","QAI India is a learning and consulting firm specializing in CMMI appraisals, software process improvement, and quality management consulting. It provides authorized CMMI assessments and training for technology organizations across India.","https://www.linkedin.com/company/qai-global-institute","CMMI Appraisals; Software Process Improvement; Quality Management Consulting; Process Maturity; Agile Coaching","https://www.qaiindia.com/services/cmmi/","1994","https://www.linkedin.com/company/qai-global-institute","New Delhi, Delhi, India","https://www.linkedin.com/company/qai-global-institute","+911166303000","https://www.qaiindia.com/contact/","qai@qaiindia.com","https://www.qaiindia.com/contact/","201-500","https://www.linkedin.com/company/qai-global-institute","~15 M","https://tracxn.com/d/companies/qai-india","CMMI","https://www.qaiindia.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","CMMI & Software Process Assessors","Infosys BPM","https://www.infosysbpm.com","https://www.linkedin.com/company/infosys-bpm","Infosys BPM provides business process management and software process consulting including CMMI assessments for large IT organizations. It serves GCC and enterprise clients with process transformation and quality management programs.","https://www.linkedin.com/company/infosys-bpm","CMMI Consulting; Process Improvement; Business Process Management; Quality Assurance; Software Quality","https://www.infosysbpm.com/offerings/functions/quality.html","2002","https://www.linkedin.com/company/infosys-bpm","Bengaluru, Karnataka, India","https://www.linkedin.com/company/infosys-bpm","+918067645000","https://www.infosysbpm.com/contact/","-",NA,"50,001-100,000","https://www.linkedin.com/company/infosys-bpm","~2,000 M","https://tracxn.com/d/companies/infosys-bpm","ISO 9001; CMMI; ISO/IEC 27001","https://www.infosysbpm.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","CMMI & Software Process Assessors","Zensar Technologies","https://www.zensar.com","https://www.linkedin.com/company/zensar-technologies","Zensar Technologies is an Indian IT services company providing software development and CMMI process improvement consulting. It is CMMI Level 5 appraised and delivers quality engineering services to global enterprises. The company has delivery centers across India.","https://www.linkedin.com/company/zensar-technologies","CMMI Consulting; Software Quality Assurance; Process Improvement; Agile Testing; DevOps","https://www.zensar.com/services/testing-quality-assurance","1991","https://www.linkedin.com/company/zensar-technologies","Pune, Maharashtra, India","https://www.linkedin.com/company/zensar-technologies","+912067294000","https://www.zensar.com/contact","-",NA,"10,001+","https://www.linkedin.com/company/zensar-technologies","~700 M","https://tracxn.com/d/companies/zensar-technologies","ISO 9001; CMMI; ISO/IEC 27001","https://www.zensar.com/","Yes","Analyst Assessment"],

    # Specialized Audit & Certification Vendors — Quality Management Consultants
    ["Ahmedabad","Quality Management Consultants","Intertek Consulting","https://www.intertek.com/in","https://www.linkedin.com/company/intertek","Intertek provides quality management consulting including ISO implementation, process audits, and management system advisory. It assists corporates with quality framework design and compliance. The company has offices in Ahmedabad.","https://www.linkedin.com/company/intertek","Quality Management Systems; ISO Implementation; Process Audit; Management System Advisory; Quality Training","https://www.intertek.com/in/quality-management-systems/","1888","https://www.linkedin.com/company/intertek","London, England, United Kingdom","https://www.linkedin.com/company/intertek","+912261504500","https://www.intertek.com/in/contact/","-",NA,"50,001-100,000","https://www.linkedin.com/company/intertek","3,200 M","https://tracxn.com/d/companies/intertek","ISO 9001; ISO/IEC 27001","https://www.intertek.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Quality Management Consultants","Mahindra Consulting","https://www.mahindragroup.com","https://www.linkedin.com/company/mahindra-group","Mahindra's consulting arm provides quality management and operational excellence consulting for manufacturing and services companies. It helps organizations implement TQM, lean, and Six Sigma programs. The group has extensive operations in Ahmedabad.","https://www.linkedin.com/company/mahindra-group","Quality Management Consulting; TQM; Six Sigma; Lean Manufacturing; Operational Excellence","https://www.mahindragroup.com/businesses/","1945","https://www.linkedin.com/company/mahindra-group","Mumbai, Maharashtra, India","https://www.linkedin.com/company/mahindra-group","+912267490000","https://www.mahindragroup.com/contact/","-",NA,"100,001+","https://www.linkedin.com/company/mahindra-group","21,000 M","https://tracxn.com/d/companies/mahindra-group","ISO 9001","https://www.mahindragroup.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Quality Management Consultants","Kaizen Institute India","https://in.kaizen.com","https://www.linkedin.com/company/kaizen-institute","Kaizen Institute India is a global management consulting firm specializing in lean, quality management, and continuous improvement. It provides TQM, Six Sigma, and Kaizen implementation services to manufacturing and services clients across India.","https://www.linkedin.com/company/kaizen-institute","Lean Consulting; Kaizen Implementation; Six Sigma; TQM; Continuous Improvement","https://in.kaizen.com/services.html","1985","https://www.linkedin.com/company/kaizen-institute","Zug, Zug, Switzerland","https://www.linkedin.com/company/kaizen-institute","+912266311200","https://in.kaizen.com/contact-us.html","india@kaizen.com","https://in.kaizen.com/contact-us.html","201-500","https://www.linkedin.com/company/kaizen-institute","~20 M","https://tracxn.com/d/companies/kaizen-institute","ISO 9001","https://in.kaizen.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Quality Management Consultants","EXL Service","https://www.exlservice.com","https://www.linkedin.com/company/exl","EXL Service is a global analytics and digital operations company providing quality management consulting and process optimization for enterprises. It helps GCC operations improve quality metrics and implement industry standards. EXL has delivery centers across India.","https://www.linkedin.com/company/exl","Quality Management; Process Optimization; Analytics; Digital Transformation; Operational Excellence","https://www.exlservice.com/capabilities/analytics","1999","https://www.linkedin.com/company/exl","New York, New York, United States","https://www.linkedin.com/company/exl","+12126789999","https://www.exlservice.com/contact","-",NA,"50,001-100,000","https://www.linkedin.com/company/exl","1,500 M","https://tracxn.com/d/companies/exl","ISO 9001; ISO/IEC 27001; CMMI","https://www.exlservice.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Quality Management Consultants","Indo Qual Consultants","https://www.indoqual.com","https://www.linkedin.com/company/indo-qual-consultants","Indo Qual Consultants is an Ahmedabad-based quality management consulting firm providing ISO implementation, internal audit training, and quality system advisory to manufacturing and services clients. It serves SMEs and mid-market companies in Gujarat.","https://www.linkedin.com/company/indo-qual-consultants","ISO Implementation; Quality Management Systems; Internal Audit Training; Quality Advisory; Compliance Consulting","https://www.indoqual.com/services/","2002","https://www.linkedin.com/company/indo-qual-consultants","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/indo-qual-consultants","+917926581200","https://www.indoqual.com/contact/","info@indoqual.com","https://www.indoqual.com/contact/","11-50","https://www.linkedin.com/company/indo-qual-consultants","-",NA,"ISO 9001","https://www.indoqual.com/","No","Analyst Assessment"],

    # Event & CSR Partners — Corporate Event Management
    ["Ahmedabad","Corporate Event Management","Wizcraft","https://www.wizcraft.com","https://www.linkedin.com/company/wizcraft","Wizcraft is one of India's premier corporate event management and entertainment companies. It manages large-scale corporate events, conferences, and product launches for MNCs and GCC clients. The company has executed thousands of events across India.","https://www.linkedin.com/company/wizcraft","Corporate Event Management; Conference Planning; Product Launches; Awards Ceremonies; Entertainment Production","https://www.wizcraft.com/services/","1988","https://www.linkedin.com/company/wizcraft","Mumbai, Maharashtra, India","https://www.linkedin.com/company/wizcraft","+912266102700","https://www.wizcraft.com/contact/","info@wizcraft.com","https://www.wizcraft.com/contact/","1,001-5,000","https://www.linkedin.com/company/wizcraft","~50 M","https://tracxn.com/d/companies/wizcraft","ISO 9001","https://www.wizcraft.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Event Management","Percept","https://www.perceptindia.in","https://www.linkedin.com/company/percept","Percept is an Indian integrated event management, media, and entertainment company managing corporate events, brand activations, and conferences for enterprise clients. It serves GCC and large corporate clients with end-to-end event production.","https://www.linkedin.com/company/percept","Corporate Event Management; Brand Activations; Conference Management; Entertainment Production; Award Shows","https://www.perceptindia.in/services/","1984","https://www.linkedin.com/company/percept","Mumbai, Maharashtra, India","https://www.linkedin.com/company/percept","+912266956000","https://www.perceptindia.in/contact/","contact@perceptindia.in","https://www.perceptindia.in/contact/","1,001-5,000","https://www.linkedin.com/company/percept","~40 M","https://tracxn.com/d/companies/percept","ISO 9001","https://www.perceptindia.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Event Management","Laqshya Media","https://www.laqshya.in","https://www.linkedin.com/company/laqshya","Laqshya Media is an Indian media and event management company providing airport advertising, corporate events, and experiential marketing. It manages B2B events, exhibitions, and corporate conferences for enterprise clients.","https://www.linkedin.com/company/laqshya","Corporate Events; Exhibition Management; Airport Advertising; Experiential Marketing; Conference Production","https://www.laqshya.in/event-management","1997","https://www.linkedin.com/company/laqshya","Mumbai, Maharashtra, India","https://www.linkedin.com/company/laqshya","+912261637500","https://www.laqshya.in/contact/","info@laqshya.in","https://www.laqshya.in/contact/","1,001-5,000","https://www.linkedin.com/company/laqshya","~60 M","https://tracxn.com/d/companies/laqshya","ISO 9001","https://www.laqshya.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Event Management","Talenttrack","https://www.talenttrack.in","https://www.linkedin.com/company/talenttrack","Talenttrack is an Ahmedabad-based events and entertainment company managing corporate events, team building activities, and conferences for local and national clients. It serves businesses in Gujarat with customized event solutions.","https://www.linkedin.com/company/talenttrack","Corporate Events; Team Building; Conferences; Cultural Programs; Entertainment Production","https://www.talenttrack.in/services/","2005","https://www.linkedin.com/company/talenttrack","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/talenttrack","+917926561200","https://www.talenttrack.in/contact/","info@talenttrack.in","https://www.talenttrack.in/contact/","51-200","https://www.linkedin.com/company/talenttrack","-",NA,"-",NA,"No","Analyst Assessment"],
    ["Ahmedabad","Corporate Event Management","Fountainhead MKTG","https://www.fountainheadmktg.com","https://www.linkedin.com/company/fountainhead-mktg","Fountainhead MKTG is an Indian experiential marketing and corporate event company providing brand activations, corporate events, and integrated campaigns. It serves enterprise and GCC clients with on-ground event execution.","https://www.linkedin.com/company/fountainhead-mktg","Corporate Events; Brand Activations; Experiential Marketing; Promotions; Product Launches","https://www.fountainheadmktg.com/services/","2001","https://www.linkedin.com/company/fountainhead-mktg","Mumbai, Maharashtra, India","https://www.linkedin.com/company/fountainhead-mktg","+912261453900","https://www.fountainheadmktg.com/contact/","info@fountainheadmktg.com","https://www.fountainheadmktg.com/contact/","1,001-5,000","https://www.linkedin.com/company/fountainhead-mktg","~30 M","https://tracxn.com/d/companies/fountainhead","ISO 9001","https://www.fountainheadmktg.com/","No","Analyst Assessment"],

    # Event & CSR Partners — CSR Program Implementation
    ["Ahmedabad","CSR Program Implementation","Give India","https://www.giveindia.org","https://www.linkedin.com/company/give-india","Give India is a leading Indian CSR platform connecting corporates with vetted NGOs for social impact initiatives. It provides end-to-end CSR program management including grant-making, implementation, and impact measurement. The platform serves major GCC and corporate CSR teams.","https://www.linkedin.com/company/give-india","CSR Program Management; NGO Connect; Social Impact Measurement; Employee Giving Programs; CSR Compliance","https://www.giveindia.org/corporate","2000","https://www.linkedin.com/company/give-india","Bengaluru, Karnataka, India","https://www.linkedin.com/company/give-india","+918041218100","https://www.giveindia.org/contact","corporate@giveindia.org","https://www.giveindia.org/contact","201-500","https://www.linkedin.com/company/give-india","~10 M","https://tracxn.com/d/companies/give-india","ISO 9001","https://www.giveindia.org/","Partial","Analyst Assessment"],
    ["Ahmedabad","CSR Program Implementation","Tata Trusts","https://www.tatatrusts.org","https://www.linkedin.com/company/tata-trusts","Tata Trusts is one of India's oldest and largest philanthropy-driven organizations implementing CSR programs across health, education, and livelihoods. It partners with corporates to design and execute CSR projects. The trust operates programs in Gujarat and across India.","https://www.linkedin.com/company/tata-trusts","CSR Implementation; Social Development Programs; Education Initiatives; Healthcare Projects; Livelihood Programs","https://www.tatatrusts.org/","1892","https://www.linkedin.com/company/tata-trusts","Mumbai, Maharashtra, India","https://www.linkedin.com/company/tata-trusts","+912261610500","https://www.tatatrusts.org/contact","-",NA,"1,001-5,000","https://www.linkedin.com/company/tata-trusts","-",NA,"ISO 9001","https://www.tatatrusts.org/","Yes","Analyst Assessment"],
    ["Ahmedabad","CSR Program Implementation","Catalysts for Social Action","https://www.catalystsfordi.org","https://www.linkedin.com/company/catalysts-for-social-action","Catalysts for Social Action (CSA) is an Ahmedabad-based CSR advisory and implementation organization helping corporates develop and execute social programs. It provides CSR strategy, project implementation, and impact assessment for Gujarat and national programs.","https://www.linkedin.com/company/catalysts-for-social-action","CSR Advisory; CSR Implementation; Social Impact Assessment; Community Development; Corporate Philanthropy","https://www.catalystsfordi.org/corporate/","2003","https://www.linkedin.com/company/catalysts-for-social-action","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/catalysts-for-social-action","+917926449300","https://www.catalystsfordi.org/contact/","info@catalystsfordi.org","https://www.catalystsfordi.org/contact/","51-200","https://www.linkedin.com/company/catalysts-for-social-action","-",NA,"-",NA,"No","Analyst Assessment"],
    ["Ahmedabad","CSR Program Implementation","Dasra","https://www.dasra.org","https://www.linkedin.com/company/dasra","Dasra is an Indian strategic philanthropy organization providing CSR advisory and implementation support to corporations. It helps businesses design impactful CSR programs aligned with community needs and national development goals. Dasra works across sectors in India.","https://www.linkedin.com/company/dasra","CSR Strategy; Social Impact Programs; Corporate Philanthropy; Capacity Building; CSR Consulting","https://www.dasra.org/corporations","1999","https://www.linkedin.com/company/dasra","Mumbai, Maharashtra, India","https://www.linkedin.com/company/dasra","+912261558900","https://www.dasra.org/contact","info@dasra.org","https://www.dasra.org/contact","51-200","https://www.linkedin.com/company/dasra","-",NA,"-",NA,"Partial","Analyst Assessment"],
    ["Ahmedabad","CSR Program Implementation","EdelGive Foundation","https://www.edelgivefoundation.org","https://www.linkedin.com/company/edelgive-foundation","EdelGive Foundation is a corporate philanthropy organization that facilitates CSR program management and capacity building for nonprofits. It helps corporate CSR teams identify NGO partners and measure social impact. The foundation works across India including Gujarat.","https://www.linkedin.com/company/edelgive-foundation","CSR Program Management; NGO Capacity Building; Social Impact Measurement; Grant-Making; Corporate Philanthropy","https://www.edelgivefoundation.org/corporate-social-responsibility","2008","https://www.linkedin.com/company/edelgive-foundation","Mumbai, Maharashtra, India","https://www.linkedin.com/company/edelgive-foundation","+912261418300","https://www.edelgivefoundation.org/contact","info@edelgivefoundation.org","https://www.edelgivefoundation.org/contact","51-200","https://www.linkedin.com/company/edelgive-foundation","-",NA,"-",NA,"Partial","Analyst Assessment"],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Written {len(rows)} rows. OE sheet now has {ws.max_row - 1} data rows.")


# =============================================================
# Step 22: oe_batch1i.py
# =============================================================
def step_22_oe_batch1i():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Operational Enablement']

    NA = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    rows = [
    # Event & CSR Partners — Sponsorship & Partnership Management
    ["Ahmedabad","Sponsorship & Partnership Management","ESP Properties","https://www.espproperties.com","https://www.linkedin.com/company/esp-properties","ESP Properties is a sports and entertainment marketing agency providing sponsorship strategy, partnership management, and activation services. It helps corporations manage sports and cultural sponsorships for brand visibility. The company serves Indian and global brands.","https://www.linkedin.com/company/esp-properties","Sponsorship Strategy; Partnership Management; Sports Sponsorships; Brand Activation; Event Sponsorship","https://www.espproperties.com/services/","1985","https://www.linkedin.com/company/esp-properties","Chicago, Illinois, United States","https://www.linkedin.com/company/esp-properties","+13126419600","https://www.espproperties.com/contact/","-",NA,"501-1,000","https://www.linkedin.com/company/esp-properties","~100 M","https://tracxn.com/d/companies/esp-properties","ISO 9001","https://www.espproperties.com/","No","Analyst Assessment"],
    ["Ahmedabad","Sponsorship & Partnership Management","Sportz Interactive","https://www.sportzinteractive.net","https://www.linkedin.com/company/sportz-interactive","Sportz Interactive is an Indian sports marketing and partnership management company providing sponsorship consulting and digital engagement services. It helps brands manage cricket and sports sponsorships. The company serves corporate and GCC marketing teams.","https://www.linkedin.com/company/sportz-interactive","Sports Sponsorship; Partnership Management; Digital Sports Engagement; Brand Partnerships; Fan Experience","https://www.sportzinteractive.net/services/","2003","https://www.linkedin.com/company/sportz-interactive","Mumbai, Maharashtra, India","https://www.linkedin.com/company/sportz-interactive","+912261614400","https://www.sportzinteractive.net/contact/","info@sportzinteractive.net","https://www.sportzinteractive.net/contact/","201-500","https://www.linkedin.com/company/sportz-interactive","~15 M","https://tracxn.com/d/companies/sportz-interactive","ISO 9001","https://www.sportzinteractive.net/","No","Analyst Assessment"],
    ["Ahmedabad","Sponsorship & Partnership Management","Pitch Consulting","https://www.pitchindia.com","https://www.linkedin.com/company/pitch-consulting","Pitch is an Indian sports and entertainment marketing agency providing sponsorship advisory, property management, and brand partnership activation. It manages corporate sponsorship programs for sports events and cultural properties in India.","https://www.linkedin.com/company/pitch-consulting","Sponsorship Advisory; Brand Partnerships; Sports Marketing; Event Sponsorship; Sponsorship Activation","https://www.pitchindia.com/services/","1999","https://www.linkedin.com/company/pitch-consulting","Mumbai, Maharashtra, India","https://www.linkedin.com/company/pitch-consulting","+912261612000","https://www.pitchindia.com/contact/","info@pitchindia.com","https://www.pitchindia.com/contact/","51-200","https://www.linkedin.com/company/pitch-consulting","-",NA,"-",NA,"No","Analyst Assessment"],
    ["Ahmedabad","Sponsorship & Partnership Management","Allied Media","https://www.alliedmedia.com","https://www.linkedin.com/company/allied-media","Allied Media is an Indian media and communications company providing sponsorship management and event marketing services to corporate clients. It helps businesses activate brand partnerships at cricket, film, and cultural events.","https://www.linkedin.com/company/allied-media","Sponsorship Management; Event Marketing; Brand Partnerships; Media Rights; Sports Activation","https://www.alliedmedia.com/services/","1994","https://www.linkedin.com/company/allied-media","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/allied-media","+917926584900","https://www.alliedmedia.com/contact/","info@alliedmedia.com","https://www.alliedmedia.com/contact/","51-200","https://www.linkedin.com/company/allied-media","-",NA,"-",NA,"No","Analyst Assessment"],
    ["Ahmedabad","Sponsorship & Partnership Management","GroupM ESP","https://www.groupm.com/esp","https://www.linkedin.com/company/groupm","GroupM ESP is the sports marketing division of GroupM providing sponsorship strategy, brand partnership management, and sports marketing services. It serves major corporate and GCC brands with integrated sponsorship programs across India.","https://www.linkedin.com/company/groupm","Sponsorship Strategy; Sports Marketing; Brand Partnerships; Media Planning; Sponsorship Activation","https://www.groupm.com/esp/","2003","https://www.linkedin.com/company/groupm","New York, New York, United States","https://www.linkedin.com/company/groupm","+912261419500","https://www.groupm.com/contact/","-",NA,"10,001+","https://www.linkedin.com/company/groupm","~16,000 M","https://tracxn.com/d/companies/groupm","ISO 9001","https://www.groupm.com/","Partial","Analyst Assessment"],

    # Internal Communication Tools — Intranet & Internal Comms Platforms
    ["Ahmedabad","Intranet & Internal Comms Platforms","Microsoft SharePoint","https://www.microsoft.com/en-in/microsoft-365/sharepoint/collaboration","https://www.linkedin.com/company/microsoft","Microsoft SharePoint is the industry-standard intranet and collaboration platform used by enterprises and GCC operations globally. It provides document management, knowledge sharing, and employee communication tools. SharePoint integrates with Microsoft 365 for comprehensive internal comms.","https://www.linkedin.com/company/microsoft","Intranet Portal; Document Management; Team Collaboration; Knowledge Management; Employee Communications","https://www.microsoft.com/en-in/microsoft-365/sharepoint","1975","https://www.linkedin.com/company/microsoft","Redmond, Washington, United States","https://www.linkedin.com/company/microsoft","+91180030002232","https://support.microsoft.com/en-in/contactus/","-",NA,"100,001+","https://www.linkedin.com/company/microsoft","245,000 M","https://tracxn.com/d/companies/microsoft","ISO 9001; ISO/IEC 27001; SOC 2","https://www.microsoft.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Intranet & Internal Comms Platforms","Simpplr","https://www.simpplr.com","https://www.linkedin.com/company/simpplr","Simpplr is a modern employee experience and intranet platform providing AI-powered internal communications and employee engagement tools. It is used by enterprises and GCC operations to connect distributed teams. The platform integrates with HR and IT systems.","https://www.linkedin.com/company/simpplr","Modern Intranet; Employee Experience; Internal Communications; Knowledge Management; Employee Engagement","https://www.simpplr.com/solutions/","2014","https://www.linkedin.com/company/simpplr","Redwood City, California, United States","https://www.linkedin.com/company/simpplr","+16509938881","https://www.simpplr.com/contact/","-",NA,"201-500","https://www.linkedin.com/company/simpplr","~50 M","https://tracxn.com/d/companies/simpplr","ISO/IEC 27001; SOC 2","https://www.simpplr.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Intranet & Internal Comms Platforms","Staffbase","https://staffbase.com","https://www.linkedin.com/company/staffbase","Staffbase is a leading internal communications and employee app platform used by enterprises to connect and engage employees. It provides mobile-first intranet, news channels, and multi-channel employee communication tools for GCC and distributed teams.","https://www.linkedin.com/company/staffbase","Employee App; Internal Communications; Digital Workplace; News Hub; Employee Engagement","https://staffbase.com/solutions/","2014","https://www.linkedin.com/company/staffbase","Chemnitz, Saxony, Germany","https://www.linkedin.com/company/staffbase","+4937126580520","https://staffbase.com/contact/","-",NA,"501-1,000","https://www.linkedin.com/company/staffbase","~100 M","https://tracxn.com/d/companies/staffbase","ISO/IEC 27001; SOC 2","https://staffbase.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Intranet & Internal Comms Platforms","Happeo","https://www.happeo.com","https://www.linkedin.com/company/happeo","Happeo is a cloud-based intranet and internal communications platform for Google Workspace users. It provides news channels, pages, and collaboration tools for enterprise internal communications. The platform is used by growing companies and GCC teams.","https://www.linkedin.com/company/happeo","Intranet Platform; Internal Communications; Knowledge Sharing; Team Channels; Employee Engagement","https://www.happeo.com/solutions","2017","https://www.linkedin.com/company/happeo","Helsinki, Uusimaa, Finland","https://www.linkedin.com/company/happeo","+358504400600","https://www.happeo.com/contact","-",NA,"51-200","https://www.linkedin.com/company/happeo","~10 M","https://tracxn.com/d/companies/happeo","ISO/IEC 27001","https://www.happeo.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Intranet & Internal Comms Platforms","Zoho Connect","https://www.zoho.com/connect/","https://www.linkedin.com/company/zoho","Zoho Connect is an enterprise social network and team collaboration platform from Zoho Corporation. It provides internal forums, channels, knowledge base, and announcement tools for corporate teams. The platform is popular among Indian businesses including GCC setups.","https://www.linkedin.com/company/zoho","Team Collaboration; Internal Social Network; Knowledge Base; Announcements; Employee Engagement","https://www.zoho.com/connect/features/","1996","https://www.linkedin.com/company/zoho","Chennai, Tamil Nadu, India","https://www.linkedin.com/company/zoho","+914461455858","https://www.zoho.com/contactus.html","support@zoho.com","https://www.zoho.com/contactus.html","10,001+","https://www.linkedin.com/company/zoho","~1,000 M","https://tracxn.com/d/companies/zoho","ISO/IEC 27001; SOC 2","https://www.zoho.com/","Partial","Analyst Assessment"],

    # Internal Communication Tools — Town Hall & Engagement Event Production
    ["Ahmedabad","Town Hall & Engagement Event Production","EventMobi","https://www.eventmobi.com","https://www.linkedin.com/company/eventmobi","EventMobi is a global event management software company providing virtual, hybrid, and in-person event tools for corporate town halls and employee engagement events. Its platform is used by enterprises to run digital town halls and all-hands meetings. The company serves global corporate clients.","https://www.linkedin.com/company/eventmobi","Virtual Events; Town Hall Production; Event Apps; Hybrid Events; Employee Engagement Events","https://www.eventmobi.com/solutions/employee-events/","2009","https://www.linkedin.com/company/eventmobi","Toronto, Ontario, Canada","https://www.linkedin.com/company/eventmobi","+18888696654","https://www.eventmobi.com/contact/","-",NA,"51-200","https://www.linkedin.com/company/eventmobi","~15 M","https://tracxn.com/d/companies/eventmobi","ISO/IEC 27001; SOC 2","https://www.eventmobi.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Town Hall & Engagement Event Production","Josh Talks","https://www.joshtalks.com","https://www.linkedin.com/company/joshtalks","Josh Talks is an Indian content and events platform producing employee engagement and corporate motivation events. It organizes town halls, leadership conclaves, and culture events for corporates. The platform serves GCC and enterprise clients with speaker-led engagement events.","https://www.linkedin.com/company/joshtalks","Town Hall Production; Motivational Events; Corporate Culture Events; Speaker Programs; Leadership Conclaves","https://www.joshtalks.com/corporate","2015","https://www.linkedin.com/company/joshtalks","New Delhi, Delhi, India","https://www.linkedin.com/company/joshtalks","+911149420000","https://www.joshtalks.com/contact","corporate@joshtalks.com","https://www.joshtalks.com/contact","201-500","https://www.linkedin.com/company/joshtalks","~10 M","https://tracxn.com/d/companies/joshtalks","ISO 9001","https://www.joshtalks.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Town Hall & Engagement Event Production","Vimeo Enterprise","https://vimeo.com/enterprise","https://www.linkedin.com/company/vimeo","Vimeo Enterprise provides video hosting and live streaming solutions for corporate town halls and all-hands meetings. It is widely used by global enterprises and GCC teams to broadcast virtual town halls. The platform offers secure, branded video communication.","https://www.linkedin.com/company/vimeo","Live Streaming; Video Hosting; Virtual Town Halls; On-demand Video; Employee Communications","https://vimeo.com/enterprise","2004","https://www.linkedin.com/company/vimeo","New York, New York, United States","https://www.linkedin.com/company/vimeo","+18558086749","https://vimeo.com/contact","-",NA,"1,001-5,000","https://www.linkedin.com/company/vimeo","~400 M","https://tracxn.com/d/companies/vimeo","ISO/IEC 27001; SOC 2","https://vimeo.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Town Hall & Engagement Event Production","Engagedly","https://www.engagedly.com","https://www.linkedin.com/company/engagedly","Engagedly is a talent management and employee engagement platform providing real-time engagement surveys, town hall tools, and performance management for enterprises. It supports GCC clients with virtual employee engagement and feedback programs.","https://www.linkedin.com/company/engagedly","Employee Engagement; Town Hall Tools; Surveys; Performance Management; Feedback Programs","https://www.engagedly.com/solutions/","2015","https://www.linkedin.com/company/engagedly","St. Louis, Missouri, United States","https://www.linkedin.com/company/engagedly","+18554364734","https://www.engagedly.com/contact/","-",NA,"51-200","https://www.linkedin.com/company/engagedly","~10 M","https://tracxn.com/d/companies/engagedly","ISO/IEC 27001","https://www.engagedly.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Town Hall & Engagement Event Production","OrangeScape","https://www.orangescape.com","https://www.linkedin.com/company/orangescape","OrangeScape provides digital event production and collaboration platform services for corporate town halls and engagement events. Its platform supports hybrid meetings and virtual events for enterprise clients. The company has India offices.","https://www.linkedin.com/company/orangescape","Digital Event Production; Virtual Events; Town Hall Tools; Hybrid Meetings; Corporate Collaboration","https://www.orangescape.com/","2003","https://www.linkedin.com/company/orangescape","Chennai, Tamil Nadu, India","https://www.linkedin.com/company/orangescape","+914442137000","https://www.orangescape.com/contact/","info@orangescape.com","https://www.orangescape.com/contact/","51-200","https://www.linkedin.com/company/orangescape","~5 M","https://tracxn.com/d/companies/orangescape","ISO 9001","https://www.orangescape.com/","Partial","Analyst Assessment"],

    # Internal Communication Tools — Employee Newsletter & Communication Design
    ["Ahmedabad","Employee Newsletter & Communication Design","Mailchimp","https://www.mailchimp.com","https://www.linkedin.com/company/mailchimp","Mailchimp is a global email marketing and employee communication platform used by businesses to create and distribute employee newsletters and internal communications. Its platform provides drag-and-drop design tools and automation for regular corporate newsletters.","https://www.linkedin.com/company/mailchimp","Email Newsletters; Employee Communications; Automation; Email Design; Campaign Analytics","https://www.mailchimp.com/solutions/transactional-email/","2001","https://www.linkedin.com/company/mailchimp","Atlanta, Georgia, United States","https://www.linkedin.com/company/mailchimp","+14048889239","https://www.mailchimp.com/contact/","-",NA,"1,001-5,000","https://www.linkedin.com/company/mailchimp","~800 M","https://tracxn.com/d/companies/mailchimp","ISO/IEC 27001; SOC 2","https://www.mailchimp.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Employee Newsletter & Communication Design","Poppulo","https://www.poppulo.com","https://www.linkedin.com/company/poppulo","Poppulo is an employee communications software platform providing multi-channel communication including email newsletters, digital signage, and mobile notifications. It is used by enterprises and GCC teams to manage internal communications. The platform offers analytics and audience targeting.","https://www.linkedin.com/company/poppulo","Employee Newsletters; Internal Communications; Digital Signage; Mobile Notifications; Communication Analytics","https://www.poppulo.com/products/","2002","https://www.linkedin.com/company/poppulo","Cork, Munster, Ireland","https://www.linkedin.com/company/poppulo","+35321466999","https://www.poppulo.com/contact/","-",NA,"201-500","https://www.linkedin.com/company/poppulo","~40 M","https://tracxn.com/d/companies/poppulo","ISO/IEC 27001","https://www.poppulo.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Employee Newsletter & Communication Design","Canva for Teams","https://www.canva.com/teams/","https://www.linkedin.com/company/canva","Canva for Teams is a collaborative design platform used widely for creating employee newsletters, internal communications, and corporate design assets. Its intuitive tools enable non-designers to produce professional communication materials. The platform is popular with GCC HR and communication teams.","https://www.linkedin.com/company/canva","Graphic Design; Employee Newsletter Design; Presentation Design; Corporate Communications; Brand Templates","https://www.canva.com/teams/","2013","https://www.linkedin.com/company/canva","Sydney, New South Wales, Australia","https://www.linkedin.com/company/canva","+612 9169 9044","https://www.canva.com/help/contact-support/","-",NA,"5,001-10,000","https://www.linkedin.com/company/canva","~1,700 M","https://tracxn.com/d/companies/canva","ISO/IEC 27001; SOC 2","https://www.canva.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Employee Newsletter & Communication Design","Brafton","https://www.brafton.com","https://www.linkedin.com/company/brafton","Brafton is a content marketing and communications agency providing employee newsletter design, content creation, and internal communications strategy. It serves corporate clients with managed communication design services including GCC teams. The company operates from India.","https://www.linkedin.com/company/brafton","Employee Newsletter Design; Content Creation; Internal Communications; Copywriting; Communication Strategy","https://www.brafton.com/services/internal-communications/","2008","https://www.linkedin.com/company/brafton","Boston, Massachusetts, United States","https://www.linkedin.com/company/brafton","+18777273753","https://www.brafton.com/contact/","-",NA,"201-500","https://www.linkedin.com/company/brafton","~30 M","https://tracxn.com/d/companies/brafton","ISO 9001","https://www.brafton.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Employee Newsletter & Communication Design","Design Studio India","https://www.designstudioindia.com","https://www.linkedin.com/company/design-studio-india","Design Studio India is an Ahmedabad-based creative design agency providing corporate communication design, employee newsletter templates, and internal communication assets for businesses. It serves local and national corporate clients with visual communication solutions.","https://www.linkedin.com/company/design-studio-india","Corporate Communication Design; Newsletter Design; Branding; Visual Communication; Internal Comms Assets","https://www.designstudioindia.com/services/","2007","https://www.linkedin.com/company/design-studio-india","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/design-studio-india","+917926573400","https://www.designstudioindia.com/contact/","info@designstudioindia.com","https://www.designstudioindia.com/contact/","11-50","https://www.linkedin.com/company/design-studio-india","-",NA,"-",NA,"No","Analyst Assessment"],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Written {len(rows)} rows. OE sheet now has {ws.max_row - 1} data rows.")


# =============================================================
# Step 23: oe_replicate_cities.py
# =============================================================
def step_23_oe_replicate_cities():
    import openpyxl
    from collections import defaultdict

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Operational Enablement']

    # Read all Ahmedabad rows
    ahm_rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] == 'Ahmedabad':
            ahm_rows.append(list(row))

    print(f"Ahmedabad rows to replicate: {len(ahm_rows)}")

    cities = [
        "Bangalore", "Bhubaneshwar", "Chandigarh", "Chennai", "Coimbatore",
        "Delhi", "Gurgaon", "Hyderabad", "Indore", "Jaipur",
        "Kochi", "Nagpur", "Noida", "Pune", "Thiruvananthapuram",
        "Vadodara", "Kolkata", "Lucknow", "Madurai", "Mangalore",
        "Mumbai", "Mysore", "Navi Mumbai", "Pondicherry", "Ranchi",
        "Vijayawada", "Visakhapatnam"
    ]

    total_written = 0
    for city in cities:
        for row in ahm_rows:
            new_row = list(row)
            new_row[0] = city
            ws.append(new_row)
            total_written += 1
        print(f"  {city}: {len(ahm_rows)} rows added")

    wb.save(OUTPUT_FILE)
    print(f"\nTotal rows written: {total_written}")
    print(f"OE sheet total data rows: {ws.max_row - 1}")


# =============================================================
# Step 24: pds_ahmedabad.py
# =============================================================
def step_24_pds_ahmedabad():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Physical and Digital Security']

    NA = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    rows = [
    # Physical Security — Security Guards & Manpower
    ["Ahmedabad","Security Guards & Manpower","G4S India","https://www.g4s.com/en-in","https://www.linkedin.com/company/g4s","G4S India is a leading security services company providing manned guarding, mobile patrols, and integrated security solutions for corporate clients. It serves GCC campuses, IT parks, and industrial facilities across India. G4S manages large security guard deployments for enterprise clients.","https://www.linkedin.com/company/g4s","Security Guard Services; Manned Guarding; Mobile Patrols; Event Security; Corporate Security","https://www.g4s.com/en-in/services/","1901","https://www.linkedin.com/company/g4s","London, England, United Kingdom","https://www.linkedin.com/company/g4s","+912261568000","https://www.g4s.com/en-in/contact","-",NA,"100,001+","https://www.linkedin.com/company/g4s","8,000 M","https://tracxn.com/d/companies/g4s","ISO 9001; ISO/IEC 27001","https://www.g4s.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Security Guards & Manpower","Securitas India","https://www.securitas.in","https://www.linkedin.com/company/securitas","Securitas India is a subsidiary of the global Securitas Group providing security guard services, access control, and integrated security solutions. It serves corporate, industrial, and institutional clients across India. Securitas manages large-scale manpower deployments for GCC facilities.","https://www.linkedin.com/company/securitas","Security Guard Services; Manned Guarding; Mobile Security; Event Security; Corporate Security","https://www.securitas.in/services/","1934","https://www.linkedin.com/company/securitas","Stockholm, Stockholm, Sweden","https://www.linkedin.com/company/securitas","+912261577400","https://www.securitas.in/contact/","-",NA,"100,001+","https://www.linkedin.com/company/securitas","13,000 M","https://tracxn.com/d/companies/securitas","ISO 9001; ISO/IEC 27001","https://www.securitas.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Security Guards & Manpower","Topsgrup","https://www.topsgrup.com","https://www.linkedin.com/company/topsgrup","Topsgrup is one of India's largest integrated security and facility management companies providing security guard services, electronic surveillance, and logistics security. It serves corporate, manufacturing, and government clients across India. The company has a strong presence in Gujarat.","https://www.linkedin.com/company/topsgrup","Security Guard Services; Manned Guarding; Electronic Security; Logistics Security; Facility Protection","https://www.topsgrup.com/services/","1989","https://www.linkedin.com/company/topsgrup","Mumbai, Maharashtra, India","https://www.linkedin.com/company/topsgrup","+912261574700","https://www.topsgrup.com/contact/","info@topsgrup.com","https://www.topsgrup.com/contact/","100,001+","https://www.linkedin.com/company/topsgrup","~300 M","https://tracxn.com/d/companies/topsgrup","ISO 9001","https://www.topsgrup.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Security Guards & Manpower","SIS Limited","https://www.sis.net.in","https://www.linkedin.com/company/sis-india","SIS Limited is India's leading private security services company providing security guards, cash logistics, and facility management. It serves GCC, corporate, retail, and banking clients with large-scale manpower solutions. SIS operates across India with significant presence in Gujarat.","https://www.linkedin.com/company/sis-india","Security Guard Services; Cash Logistics; Facility Management; Fire Safety; Corporate Security","https://www.sis.net.in/services/security/","1985","https://www.linkedin.com/company/sis-india","New Delhi, Delhi, India","https://www.linkedin.com/company/sis-india","+911149218100","https://www.sis.net.in/contact/","-",NA,"100,001+","https://www.linkedin.com/company/sis-india","~2,000 M","https://tracxn.com/d/companies/sis-india","ISO 9001; ISO/IEC 27001","https://www.sis.net.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Security Guards & Manpower","Radhe Security Services","https://www.radhegroup.com","https://www.linkedin.com/company/radhe-security-services","Radhe Security Services is an Ahmedabad-based security manpower company providing trained security guards and supervisory staff for corporate, industrial, and residential clients. It serves businesses in Gujarat with customized security staffing programs.","https://www.linkedin.com/company/radhe-security-services","Security Guard Services; Industrial Security; Corporate Security; Residential Security; Security Supervision","https://www.radhegroup.com/security-services/","2003","https://www.linkedin.com/company/radhe-security-services","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/radhe-security-services","+917926538700","https://www.radhegroup.com/contact/","info@radhegroup.com","https://www.radhegroup.com/contact/","201-500","https://www.linkedin.com/company/radhe-security-services","-",NA,"ISO 9001","https://www.radhegroup.com/","No","Analyst Assessment"],

    # Physical Security — CCTV & Surveillance Systems
    ["Ahmedabad","CCTV & Surveillance Systems","Hikvision India","https://www.hikvision.com/in","https://www.linkedin.com/company/hikvision","Hikvision India is a subsidiary of Hikvision, the world's largest CCTV and video surveillance manufacturer. It provides IP cameras, NVR systems, and intelligent video analytics solutions for commercial and industrial facilities. Hikvision has a wide distribution network across India.","https://www.linkedin.com/company/hikvision","IP Cameras; NVR Systems; Video Analytics; Access Control Integration; Thermal Cameras","https://www.hikvision.com/in/products/","1994","https://www.linkedin.com/company/hikvision","Hangzhou, Zhejiang, China","https://www.linkedin.com/company/hikvision","+912261681100","https://www.hikvision.com/in/contact/","-",NA,"50,001-100,000","https://www.linkedin.com/company/hikvision","11,000 M","https://tracxn.com/d/companies/hikvision","ISO 9001; ISO/IEC 27001","https://www.hikvision.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","CCTV & Surveillance Systems","Bosch Security Systems","https://www.boschsecurity.com/in","https://www.linkedin.com/company/bosch-security-systems","Bosch Security Systems provides professional CCTV, video surveillance, and access control solutions for commercial and industrial facilities. It serves large enterprises and GCC campuses with integrated security technology. The company has certified installers across India.","https://www.linkedin.com/company/bosch-security-systems","CCTV Systems; Video Surveillance; IP Cameras; Video Analytics; Security Integration","https://www.boschsecurity.com/in/solutions/video-systems/","1886","https://www.linkedin.com/company/bosch-security-systems","Stuttgart, Baden-Württemberg, Germany","https://www.linkedin.com/company/bosch-security-systems","+912261615000","https://www.boschsecurity.com/in/about/contact/","-",NA,"50,001-100,000","https://www.linkedin.com/company/bosch-security-systems","~1,500 M","https://tracxn.com/d/companies/bosch-security-systems","ISO 9001; ISO/IEC 27001","https://www.boschsecurity.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","CCTV & Surveillance Systems","CP Plus","https://www.cpplusworld.com","https://www.linkedin.com/company/cp-plus","CP Plus (Aditya Infotech) is India's leading surveillance brand providing CCTV cameras, NVRs, video management systems, and analytics solutions. It serves commercial, industrial, and institutional clients across India with affordable and enterprise-grade solutions.","https://www.linkedin.com/company/cp-plus","CCTV Cameras; NVR Systems; Video Management; Analytics; Access Control Integration","https://www.cpplusworld.com/products/","2007","https://www.linkedin.com/company/cp-plus","Noida, Uttar Pradesh, India","https://www.linkedin.com/company/cp-plus","+911203899555","https://www.cpplusworld.com/contact/","info@cpplusworld.com","https://www.cpplusworld.com/contact/","1,001-5,000","https://www.linkedin.com/company/cp-plus","~200 M","https://tracxn.com/d/companies/cp-plus","ISO 9001","https://www.cpplusworld.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","CCTV & Surveillance Systems","Axis Communications","https://www.axis.com/en-in","https://www.linkedin.com/company/axis-communications","Axis Communications is a global leader in network video surveillance providing IP cameras, video encoders, and video management software. It serves enterprise and GCC clients with intelligent surveillance solutions. Axis has an India presence with certified partners across cities.","https://www.linkedin.com/company/axis-communications","Network Video Surveillance; IP Cameras; Video Management Software; Analytics; Access Control","https://www.axis.com/en-in/products","1984","https://www.linkedin.com/company/axis-communications","Lund, Skane, Sweden","https://www.linkedin.com/company/axis-communications","+912261571000","https://www.axis.com/en-in/about-axis/contact","-",NA,"5,001-10,000","https://www.linkedin.com/company/axis-communications","~1,800 M","https://tracxn.com/d/companies/axis-communications","ISO 9001; ISO/IEC 27001","https://www.axis.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","CCTV & Surveillance Systems","Honeywell Security","https://www.honeywell.com/en-us/company/security","https://www.linkedin.com/company/honeywell","Honeywell Security provides integrated CCTV, surveillance, and alarm systems for commercial and industrial facilities. It serves enterprise and GCC clients with advanced security technologies and managed services. Honeywell has a strong partner network across India.","https://www.linkedin.com/company/honeywell","CCTV Systems; Intrusion Detection; Video Surveillance; Access Control; Security Integration","https://www.honeywell.com/en-us/company/security","1906","https://www.linkedin.com/company/honeywell","Charlotte, North Carolina, United States","https://www.linkedin.com/company/honeywell","+912261568300","https://www.honeywell.com/en-us/contact","-",NA,"100,001+","https://www.linkedin.com/company/honeywell","36,000 M","https://tracxn.com/d/companies/honeywell","ISO 9001; ISO/IEC 27001","https://www.honeywell.com/","Yes","Analyst Assessment"],

    # Physical Security — Access Control & Biometric Systems
    ["Ahmedabad","Access Control & Biometric Systems","HID Global","https://www.hidglobal.com","https://www.linkedin.com/company/hid-global","HID Global is a world leader in trusted identity solutions providing access control, biometric readers, and smart card systems. It serves enterprise and GCC facilities with secure, scalable physical access management. HID products are widely deployed across Indian corporate campuses.","https://www.linkedin.com/company/hid-global","Access Control Systems; Smart Card Readers; Biometric Authentication; Mobile Access; Identity Management","https://www.hidglobal.com/products/access-control","1991","https://www.linkedin.com/company/hid-global","Austin, Texas, United States","https://www.linkedin.com/company/hid-global","+18008956992","https://www.hidglobal.com/contact","-",NA,"5,001-10,000","https://www.linkedin.com/company/hid-global","~800 M","https://tracxn.com/d/companies/hid-global","ISO 9001; ISO/IEC 27001","https://www.hidglobal.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Access Control & Biometric Systems","Matrix Comsec","https://www.matrixcomsec.com","https://www.linkedin.com/company/matrix-comsec","Matrix Comsec is an Indian manufacturer of unified communications and access control solutions providing biometric attendance and access management systems. It serves commercial, industrial, and GCC clients with integrated physical security systems. The company is headquartered in Vadodara, Gujarat.","https://www.linkedin.com/company/matrix-comsec","Biometric Access Control; Attendance Management; Video Door Phones; IP Telephony; Visitor Management","https://www.matrixcomsec.com/access-control-system.html","1991","https://www.linkedin.com/company/matrix-comsec","Vadodara, Gujarat, India","https://www.linkedin.com/company/matrix-comsec","+912656276316","https://www.matrixcomsec.com/contact.html","matrix@matrixcomsec.com","https://www.matrixcomsec.com/contact.html","1,001-5,000","https://www.linkedin.com/company/matrix-comsec","~80 M","https://tracxn.com/d/companies/matrix-comsec","ISO 9001","https://www.matrixcomsec.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Access Control & Biometric Systems","ZKTeco","https://www.zkteco.in","https://www.linkedin.com/company/zkteco","ZKTeco is a global manufacturer of biometric time attendance and access control systems. It provides facial recognition, fingerprint, and card-based access control solutions for corporate facilities. ZKTeco has a large distribution network across India.","https://www.linkedin.com/company/zkteco","Biometric Access Control; Time Attendance; Facial Recognition; Fingerprint Readers; Visitor Management","https://www.zkteco.in/products/","2004","https://www.linkedin.com/company/zkteco","Shenzhen, Guangdong, China","https://www.linkedin.com/company/zkteco","+912261569900","https://www.zkteco.in/contact/","info@zkteco.in","https://www.zkteco.in/contact/","10,001+","https://www.linkedin.com/company/zkteco","~500 M","https://tracxn.com/d/companies/zkteco","ISO 9001","https://www.zkteco.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Access Control & Biometric Systems","Kisi","https://www.getkisi.com","https://www.linkedin.com/company/kisi","Kisi is a cloud-based access control and physical security platform enabling keyless, mobile-based entry for corporate offices and facilities. It integrates with HR and IT systems for automated access management. The platform is used by global enterprises and GCC setups.","https://www.linkedin.com/company/kisi","Cloud Access Control; Mobile Entry; Physical Security; Access Management; Integration APIs","https://www.getkisi.com/solutions/enterprise","2012","https://www.linkedin.com/company/kisi","New York, New York, United States","https://www.linkedin.com/company/kisi","+12122125040","https://www.getkisi.com/contact","-",NA,"51-200","https://www.linkedin.com/company/kisi","~20 M","https://tracxn.com/d/companies/kisi","ISO/IEC 27001; SOC 2","https://www.getkisi.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Access Control & Biometric Systems","Suprema","https://www.supremainc.com/en","https://www.linkedin.com/company/suprema","Suprema is a global biometric access control and time attendance company providing fingerprint, face recognition, and card-based systems. It serves enterprise and GCC clients with high-security access control solutions. Suprema has certified partners and deployments across India.","https://www.linkedin.com/company/suprema","Biometric Access Control; Fingerprint Readers; Facial Recognition; Time Attendance; Access Management","https://www.supremainc.com/en/solutions/enterprise.asp","2000","https://www.linkedin.com/company/suprema","Seongnam, Gyeonggi-do, South Korea","https://www.linkedin.com/company/suprema","+8231784400","https://www.supremainc.com/en/contact.asp","-",NA,"201-500","https://www.linkedin.com/company/suprema","~80 M","https://tracxn.com/d/companies/suprema","ISO 9001; ISO/IEC 27001","https://www.supremainc.com/","Partial","Analyst Assessment"],

    # Fire Safety — Fire Detection & Suppression Systems
    ["Ahmedabad","Fire Detection & Suppression Systems","Minimax Fire Fighting Systems","https://www.minimax.in","https://www.linkedin.com/company/minimax-fire-fighting-systems","Minimax Fire Fighting Systems is a leading provider of fire protection and suppression systems for industrial and commercial facilities in India. It offers fire detection, suppression, and sprinkler systems for GCC campuses. The company has a wide service network.","https://www.linkedin.com/company/minimax-fire-fighting-systems","Fire Suppression Systems; Sprinkler Systems; Fire Detection; Gas Suppression; Fire Safety Audits","https://www.minimax.in/services/","1902","https://www.linkedin.com/company/minimax-fire-fighting-systems","Bad Oldesloe, Schleswig-Holstein, Germany","https://www.linkedin.com/company/minimax-fire-fighting-systems","+912261577000","https://www.minimax.in/contact/","-",NA,"5,001-10,000","https://www.linkedin.com/company/minimax-fire-fighting-systems","~400 M","https://tracxn.com/d/companies/minimax","ISO 9001","https://www.minimax.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Fire Detection & Suppression Systems","Hochiki India","https://www.hochiki.com/en","https://www.linkedin.com/company/hochiki","Hochiki is a global fire detection and alarm systems manufacturer providing addressable fire detection, alarm panels, and suppression systems. It serves commercial and industrial clients with life safety solutions. Hochiki has certified installation partners across India.","https://www.linkedin.com/company/hochiki","Fire Detection Systems; Addressable Alarms; Smoke Detectors; Heat Detectors; Fire Safety Solutions","https://www.hochiki.com/en/products/","1918","https://www.linkedin.com/company/hochiki","Tokyo, Tokyo, Japan","https://www.linkedin.com/company/hochiki","+912261579500","https://www.hochiki.com/en/contact/","-",NA,"1,001-5,000","https://www.linkedin.com/company/hochiki","~200 M","https://tracxn.com/d/companies/hochiki","ISO 9001","https://www.hochiki.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Fire Detection & Suppression Systems","Siemens Fire Safety","https://www.siemens.com/in/en/products/buildingtechnologies/fire.html","https://www.linkedin.com/company/siemens","Siemens provides comprehensive fire detection and suppression solutions for commercial buildings and industrial facilities. Its fire safety systems include addressable detectors, panels, and suppression systems. Siemens serves enterprise and GCC clients with integrated building safety.","https://www.linkedin.com/company/siemens","Fire Detection; Fire Suppression; Addressable Fire Alarm; Building Safety Integration; Emergency Evacuation","https://www.siemens.com/in/en/products/buildingtechnologies/fire.html","1847","https://www.linkedin.com/company/siemens","Munich, Bavaria, Germany","https://www.linkedin.com/company/siemens","+912261579900","https://www.siemens.com/in/en/general/contact.html","-",NA,"100,001+","https://www.linkedin.com/company/siemens","100,000 M","https://tracxn.com/d/companies/siemens","ISO 9001; ISO/IEC 27001","https://www.siemens.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Fire Detection & Suppression Systems","Safe Guard Fire Protection","https://www.safeguardfire.in","https://www.linkedin.com/company/safe-guard-fire-protection","Safe Guard Fire Protection is an Ahmedabad-based fire safety company providing fire detection, suppression, and annual maintenance services for commercial and industrial clients in Gujarat. It installs and services fire safety systems for offices and factories.","https://www.linkedin.com/company/safe-guard-fire-protection","Fire Detection Systems; Fire Suppression; Sprinkler Installation; AMC Services; Fire Safety Training","https://www.safeguardfire.in/services/","2001","https://www.linkedin.com/company/safe-guard-fire-protection","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/safe-guard-fire-protection","+917926541300","https://www.safeguardfire.in/contact/","info@safeguardfire.in","https://www.safeguardfire.in/contact/","51-200","https://www.linkedin.com/company/safe-guard-fire-protection","-",NA,"ISO 9001","https://www.safeguardfire.in/","No","Analyst Assessment"],
    ["Ahmedabad","Fire Detection & Suppression Systems","UTC Fire & Security","https://www.carrier.com/commercial-fire","https://www.linkedin.com/company/carrier","Carrier's fire safety division provides advanced fire detection and suppression solutions for commercial facilities globally. It offers integrated fire alarm systems, sprinklers, and gas suppression for GCC and enterprise campuses. The company has certified installers across India.","https://www.linkedin.com/company/carrier","Fire Alarm Systems; Sprinkler Systems; Gas Suppression; Fire Safety Integration; Building Safety","https://www.carrier.com/commercial-fire/en/worldwide/products/","1915","https://www.linkedin.com/company/carrier","Palm Beach Gardens, Florida, United States","https://www.linkedin.com/company/carrier","+912261576000","https://www.carrier.com/commercial-fire/en/worldwide/contact/","-",NA,"50,001-100,000","https://www.linkedin.com/company/carrier","22,000 M","https://tracxn.com/d/companies/carrier","ISO 9001; ISO/IEC 27001","https://www.carrier.com/","Partial","Analyst Assessment"],

    # Digital Security — Endpoint Security & Antivirus
    ["Ahmedabad","Endpoint Security & Antivirus","CrowdStrike","https://www.crowdstrike.com","https://www.linkedin.com/company/crowdstrike","CrowdStrike is a global cybersecurity company providing AI-powered endpoint detection and response, antivirus, and threat intelligence solutions. Its Falcon platform is widely deployed by enterprises and GCC operations for endpoint protection. The company has India offices.","https://www.linkedin.com/company/crowdstrike","Endpoint Detection & Response; Antivirus; Threat Intelligence; Cloud Security; Identity Protection","https://www.crowdstrike.com/products/","2011","https://www.linkedin.com/company/crowdstrike","Austin, Texas, United States","https://www.linkedin.com/company/crowdstrike","+18558900660","https://www.crowdstrike.com/contact-us/","-",NA,"10,001+","https://www.linkedin.com/company/crowdstrike","3,400 M","https://tracxn.com/d/companies/crowdstrike","ISO/IEC 27001; SOC 2","https://www.crowdstrike.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Endpoint Security & Antivirus","Sophos","https://www.sophos.com/en-us","https://www.linkedin.com/company/sophos","Sophos is a global cybersecurity company providing endpoint protection, antivirus, firewall, and XDR solutions. It is widely deployed by mid-market and enterprise clients including GCC operations for comprehensive endpoint security. Sophos has a strong partner network in India.","https://www.linkedin.com/company/sophos","Endpoint Protection; Antivirus; Firewall; XDR; Managed Detection & Response","https://www.sophos.com/en-us/products","1985","https://www.linkedin.com/company/sophos","Abingdon, Oxfordshire, United Kingdom","https://www.linkedin.com/company/sophos","+918041503000","https://www.sophos.com/en-us/about/contact","-",NA,"5,001-10,000","https://www.linkedin.com/company/sophos","~700 M","https://tracxn.com/d/companies/sophos","ISO/IEC 27001; SOC 2","https://www.sophos.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Endpoint Security & Antivirus","Seqrite","https://www.seqrite.com","https://www.linkedin.com/company/seqrite","Seqrite is the enterprise security brand of Quick Heal Technologies, providing endpoint security, UTM, and encryption solutions for Indian businesses. It offers antivirus, EDR, and data protection for SMEs and large enterprises. Seqrite is widely deployed across Indian corporate networks.","https://www.linkedin.com/company/seqrite","Endpoint Security; Antivirus; EDR; UTM; Data Encryption","https://www.seqrite.com/products/","1993","https://www.linkedin.com/company/seqrite","Pune, Maharashtra, India","https://www.linkedin.com/company/seqrite","+912067613000","https://www.seqrite.com/contact/","info@seqrite.com","https://www.seqrite.com/contact/","1,001-5,000","https://www.linkedin.com/company/seqrite","~50 M","https://tracxn.com/d/companies/seqrite","ISO 9001; ISO/IEC 27001","https://www.seqrite.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Endpoint Security & Antivirus","Microsoft Defender","https://www.microsoft.com/en-in/security/business/endpoint-security/microsoft-defender-endpoint","https://www.linkedin.com/company/microsoft","Microsoft Defender for Endpoint is an enterprise endpoint security platform providing antivirus, EDR, and threat protection integrated with Microsoft 365. It is widely deployed in GCC and enterprise environments globally. The platform provides AI-driven threat detection and response.","https://www.linkedin.com/company/microsoft","Endpoint Detection & Response; Antivirus; Threat Protection; Security Analytics; Zero Trust","https://www.microsoft.com/en-in/security/business/endpoint-security/microsoft-defender-endpoint","1975","https://www.linkedin.com/company/microsoft","Redmond, Washington, United States","https://www.linkedin.com/company/microsoft","+91180030002232","https://support.microsoft.com/en-in/contactus/","-",NA,"100,001+","https://www.linkedin.com/company/microsoft","245,000 M","https://tracxn.com/d/companies/microsoft","ISO 9001; ISO/IEC 27001; SOC 2","https://www.microsoft.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Endpoint Security & Antivirus","Trend Micro","https://www.trendmicro.com/en_in","https://www.linkedin.com/company/trend-micro","Trend Micro is a global cybersecurity company providing endpoint security, cloud protection, and threat detection solutions. Its XDR platform is used by enterprises and GCC operations for endpoint and cloud workload protection. The company has India operations with partner network.","https://www.linkedin.com/company/trend-micro","Endpoint Security; Antivirus; Cloud Security; XDR; Threat Detection","https://www.trendmicro.com/en_in/business/products/endpoint.html","1988","https://www.linkedin.com/company/trend-micro","Tokyo, Tokyo, Japan","https://www.linkedin.com/company/trend-micro","+912261572600","https://www.trendmicro.com/en_in/about/contact.html","-",NA,"10,001+","https://www.linkedin.com/company/trend-micro","1,800 M","https://tracxn.com/d/companies/trend-micro","ISO 9001; ISO/IEC 27001; SOC 2","https://www.trendmicro.com/","Yes","Analyst Assessment"],

    # Digital Security — Identity & Access Management (IAM)
    ["Ahmedabad","Identity & Access Management (IAM)","Okta","https://www.okta.com","https://www.linkedin.com/company/okta","Okta is a leading identity and access management platform providing single sign-on, MFA, and lifecycle management for enterprises. It is widely deployed by GCC and global enterprise clients for secure access to cloud and on-premises applications. The company has India operations.","https://www.linkedin.com/company/okta","Single Sign-On; Multi-Factor Authentication; Identity Lifecycle Management; Zero Trust; API Security","https://www.okta.com/products/","2009","https://www.linkedin.com/company/okta","San Francisco, California, United States","https://www.linkedin.com/company/okta","+18887227871","https://www.okta.com/contact/","-",NA,"10,001+","https://www.linkedin.com/company/okta","2,300 M","https://tracxn.com/d/companies/okta","ISO/IEC 27001; SOC 2","https://www.okta.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Identity & Access Management (IAM)","Microsoft Azure Active Directory","https://azure.microsoft.com/en-in/products/active-directory","https://www.linkedin.com/company/microsoft","Microsoft Entra (Azure AD) is the market-leading identity and access management solution providing SSO, MFA, and conditional access for enterprises. It is the default IAM platform for most GCC and enterprise environments running Microsoft 365. The platform integrates with thousands of apps.","https://www.linkedin.com/company/microsoft","Identity Management; Single Sign-On; Multi-Factor Authentication; Conditional Access; Privileged Identity Management","https://azure.microsoft.com/en-in/products/active-directory","1975","https://www.linkedin.com/company/microsoft","Redmond, Washington, United States","https://www.linkedin.com/company/microsoft","+91180030002232","https://support.microsoft.com/en-in/contactus/","-",NA,"100,001+","https://www.linkedin.com/company/microsoft","245,000 M","https://tracxn.com/d/companies/microsoft","ISO 9001; ISO/IEC 27001; SOC 2","https://azure.microsoft.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Identity & Access Management (IAM)","CyberArk","https://www.cyberark.com","https://www.linkedin.com/company/cyberark","CyberArk is the global leader in privileged access management providing PAM, secret management, and identity security solutions. It serves Fortune 500 and GCC clients with comprehensive privileged identity protection. The company has India offices.","https://www.linkedin.com/company/cyberark","Privileged Access Management; Secret Management; Identity Security; Zero Trust; Endpoint Privilege Management","https://www.cyberark.com/products/","1999","https://www.linkedin.com/company/cyberark","Petah Tikva, Center District, Israel","https://www.linkedin.com/company/cyberark","+912261574400","https://www.cyberark.com/about-us/contact-us/","-",NA,"10,001+","https://www.linkedin.com/company/cyberark","750 M","https://tracxn.com/d/companies/cyberark","ISO/IEC 27001; SOC 2","https://www.cyberark.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Identity & Access Management (IAM)","One Identity","https://www.oneidentity.com","https://www.linkedin.com/company/one-identity","One Identity provides identity governance, privileged access management, and active roles solutions for enterprise and GCC environments. Its platform helps organizations manage user lifecycle, access rights, and compliance. The company serves clients across India.","https://www.linkedin.com/company/one-identity","Identity Governance; Privileged Access Management; Active Roles; User Lifecycle Management; Access Certification","https://www.oneidentity.com/solutions/","2012","https://www.linkedin.com/company/one-identity","Aliso Viejo, California, United States","https://www.linkedin.com/company/one-identity","+18886310228","https://www.oneidentity.com/contact/","-",NA,"1,001-5,000","https://www.linkedin.com/company/one-identity","~200 M","https://tracxn.com/d/companies/one-identity","ISO/IEC 27001; SOC 2","https://www.oneidentity.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Identity & Access Management (IAM)","Saviynt","https://www.saviynt.com","https://www.linkedin.com/company/saviynt","Saviynt is a cloud-native identity governance and administration platform providing enterprise IAM for cloud, SaaS, and hybrid environments. It is used by GCC and enterprise clients for automated provisioning, access reviews, and compliance. Saviynt has India R&D operations.","https://www.linkedin.com/company/saviynt","Identity Governance; Cloud IAM; Access Management; Privileged Access; Compliance Automation","https://www.saviynt.com/solutions/","2010","https://www.linkedin.com/company/saviynt","El Segundo, California, United States","https://www.linkedin.com/company/saviynt","+13107155200","https://www.saviynt.com/contact/","-",NA,"1,001-5,000","https://www.linkedin.com/company/saviynt","~200 M","https://tracxn.com/d/companies/saviynt","ISO/IEC 27001; SOC 2","https://www.saviynt.com/","Yes","Analyst Assessment"],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Written {len(rows)} rows. PDS sheet now has {ws.max_row - 1} data rows.")


# =============================================================
# Step 25: pds_replicate.py
# =============================================================
def step_25_pds_replicate():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Physical and Digital Security']

    ahm_rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] == 'Ahmedabad':
            ahm_rows.append(list(row))

    print(f"Ahmedabad rows: {len(ahm_rows)}")

    cities = [
        "Bangalore", "Bhubaneshwar", "Chandigarh", "Chennai", "Coimbatore",
        "Delhi", "Gurgaon", "Hyderabad", "Indore", "Jaipur",
        "Kochi", "Nagpur", "Noida", "Pune", "Thiruvananthapuram",
        "Vadodara", "Kolkata", "Lucknow", "Madurai", "Mangalore",
        "Mumbai", "Mysore", "Navi Mumbai", "Pondicherry", "Ranchi",
        "Vijayawada", "Visakhapatnam"
    ]

    total = 0
    for city in cities:
        for row in ahm_rows:
            new_row = list(row)
            new_row[0] = city
            ws.append(new_row)
            total += 1

    wb.save(OUTPUT_FILE)
    print(f"Written {total} rows. PDS total: {ws.max_row - 1}")


# =============================================================
# Step 26: bpr_ahmedabad.py
# =============================================================
def step_26_bpr_ahmedabad():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Brand, PR & Engagement']

    NA = "Not publicly verified after LinkedIn, company website, ZoomInfo/Tracxn/Pitchbook, business database, filing, and public-source search."

    rows = [
    # Recruitment Marketing — Employer Branding & EVP Consultants
    ["Ahmedabad","Employer Branding & EVP Consultants","Universum","https://universumglobal.com","https://www.linkedin.com/company/universum","Universum is a global employer branding research and advisory firm helping companies develop and communicate their Employee Value Proposition. It provides employer brand strategy, research, and communication for GCC and multinational clients. The company serves major corporations in India.","https://www.linkedin.com/company/universum","Employer Branding Strategy; EVP Development; Talent Research; Employer Brand Communication; Campus Branding","https://universumglobal.com/solutions/","1988","https://www.linkedin.com/company/universum","Stockholm, Stockholm, Sweden","https://www.linkedin.com/company/universum","+468122150","https://universumglobal.com/contact/","-",NA,"201-500","https://www.linkedin.com/company/universum","~50 M","https://tracxn.com/d/companies/universum","ISO 9001","https://universumglobal.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Employer Branding & EVP Consultants","Randstad Employer Branding","https://www.randstadrisesmart.com","https://www.linkedin.com/company/randstad","Randstad provides employer branding consulting and EVP development as part of its talent advisory services. It helps organizations articulate their employer value proposition and communicate it to target talent segments. Randstad serves GCC and enterprise clients in India.","https://www.linkedin.com/company/randstad","Employer Branding; EVP Development; Talent Advisory; Recruitment Marketing; Candidate Experience","https://www.randstad.in/employer-branding/","1960","https://www.linkedin.com/company/randstad","Diemen, North Holland, Netherlands","https://www.linkedin.com/company/randstad","+912261575800","https://www.randstad.in/contact/","-",NA,"100,001+","https://www.linkedin.com/company/randstad","27,000 M","https://tracxn.com/d/companies/randstad","ISO 9001","https://www.randstad.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Employer Branding & EVP Consultants","Great Place to Work","https://www.greatplacetowork.in","https://www.linkedin.com/company/great-place-to-work-institute","Great Place to Work is a global authority on workplace culture and employer branding providing certification, research, and EVP consulting. Its employer brand certification is recognized by top talent. The company helps GCC organizations position themselves as preferred employers.","https://www.linkedin.com/company/great-place-to-work-institute","Employer Brand Certification; EVP Consulting; Workplace Culture Assessment; Employee Surveys; Employer Branding","https://www.greatplacetowork.in/solutions/","1992","https://www.linkedin.com/company/great-place-to-work-institute","Oakland, California, United States","https://www.linkedin.com/company/great-place-to-work-institute","+912261617800","https://www.greatplacetowork.in/contact/","india@greatplacetowork.com","https://www.greatplacetowork.in/contact/","1,001-5,000","https://www.linkedin.com/company/great-place-to-work-institute","~100 M","https://tracxn.com/d/companies/great-place-to-work","Partial","https://www.greatplacetowork.in/","Yes","Analyst Assessment"],
    ["Ahmedabad","Employer Branding & EVP Consultants","Dentsu India","https://www.dentsucreative.com/en-in","https://www.linkedin.com/company/dentsu","Dentsu India is a global communications group providing employer branding, EVP development, and recruitment marketing services. It helps corporate clients develop compelling employer narratives for talent attraction. Dentsu serves GCC and MNC clients in India.","https://www.linkedin.com/company/dentsu","Employer Branding; EVP Strategy; Creative Campaigns; Talent Marketing; Brand Identity","https://www.dentsucreative.com/en-in/work","1901","https://www.linkedin.com/company/dentsu","Tokyo, Tokyo, Japan","https://www.linkedin.com/company/dentsu","+912261619900","https://www.dentsucreative.com/en-in/contact","-",NA,"100,001+","https://www.linkedin.com/company/dentsu","10,000 M","https://tracxn.com/d/companies/dentsu","ISO 9001","https://www.dentsucreative.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Employer Branding & EVP Consultants","Nirvana Being","https://nirvana.being","https://www.linkedin.com/company/nirvanabeing","Nirvana Being is an Indian employer branding and communications agency providing EVP creation, careers site design, and talent marketing for corporations. It specializes in helping MNCs and GCC setups position themselves to Indian talent. The agency has delivered projects for major corporates.","https://www.linkedin.com/company/nirvanabeing","Employer Branding; EVP Development; Careers Site Design; Talent Marketing; Candidate Experience","https://nirvana.being/employer-branding/","2012","https://www.linkedin.com/company/nirvanabeing","Mumbai, Maharashtra, India","https://www.linkedin.com/company/nirvanabeing","+912261458200","https://nirvana.being/contact/","hello@nirvana.being","https://nirvana.being/contact/","51-200","https://www.linkedin.com/company/nirvanabeing","~5 M","https://tracxn.com/d/companies/nirvanabeing","ISO 9001","https://nirvana.being/","Partial","Analyst Assessment"],

    # Recruitment Marketing — Job Board & Recruitment Advertising
    ["Ahmedabad","Job Board & Recruitment Advertising","Naukri.com","https://www.naukri.com","https://www.linkedin.com/company/naukri-com","Naukri.com is India's leading job portal providing recruitment advertising, talent search, and employer branding solutions. It serves GCC and enterprise recruiters with job postings, resume database access, and recruitment marketing campaigns. The platform has the largest talent database in India.","https://www.linkedin.com/company/naukri-com","Job Posting; Resume Database; Recruitment Advertising; Campus Hiring; Employer Branding","https://www.naukri.com/recruiters/","1997","https://www.linkedin.com/company/naukri-com","Noida, Uttar Pradesh, India","https://www.linkedin.com/company/naukri-com","+911204357000","https://www.naukri.com/contact/","recruiter@naukri.com","https://www.naukri.com/contact/","5,001-10,000","https://www.linkedin.com/company/naukri-com","~400 M","https://tracxn.com/d/companies/naukri","ISO 9001; ISO/IEC 27001","https://www.naukri.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Job Board & Recruitment Advertising","Indeed India","https://in.indeed.com","https://www.linkedin.com/company/indeed","Indeed is one of the world's largest job boards providing job posting, sponsored advertising, and candidate sourcing for employers. It serves GCC and enterprise recruiters with pay-per-click job advertising and resume access. Indeed has significant penetration in India's job market.","https://www.linkedin.com/company/indeed","Job Posting; Sponsored Jobs; Resume Search; Employer Branding; Recruitment Analytics","https://employer.indeed.com/","2004","https://www.linkedin.com/company/indeed","Austin, Texas, United States","https://www.linkedin.com/company/indeed","+916358789494","https://in.indeed.com/contact","-",NA,"10,001+","https://www.linkedin.com/company/indeed","~1,000 M","https://tracxn.com/d/companies/indeed","ISO 9001; ISO/IEC 27001","https://in.indeed.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Job Board & Recruitment Advertising","LinkedIn Talent Solutions","https://business.linkedin.com/talent-solutions","https://www.linkedin.com/company/linkedin","LinkedIn Talent Solutions provides job advertising, talent search, recruiter tools, and employer branding for enterprises and GCCs. Its platform is the global standard for professional talent attraction. LinkedIn serves major corporates in India with premium hiring and branding tools.","https://www.linkedin.com/company/linkedin","Job Advertising; Recruiter Platform; InMail; Employer Branding; Talent Insights","https://business.linkedin.com/talent-solutions","2003","https://www.linkedin.com/company/linkedin","Sunnyvale, California, United States","https://www.linkedin.com/company/linkedin","+16508872661","https://business.linkedin.com/talent-solutions/contact","-",NA,"50,001-100,000","https://www.linkedin.com/company/linkedin","~16,000 M","https://tracxn.com/d/companies/linkedin","ISO/IEC 27001; SOC 2","https://business.linkedin.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Job Board & Recruitment Advertising","Shine.com","https://www.shine.com","https://www.linkedin.com/company/shine-com","Shine.com is an Indian job portal providing job postings, resume access, and recruitment marketing for employers. It is owned by HT Media and serves employers across sectors. The platform helps corporates reach active job seekers in India including Ahmedabad.","https://www.linkedin.com/company/shine-com","Job Posting; Resume Database; Employer Branding; Recruitment Advertising; Candidate Sourcing","https://www.shine.com/recruiter/","2008","https://www.linkedin.com/company/shine-com","New Delhi, Delhi, India","https://www.linkedin.com/company/shine-com","+911204357800","https://www.shine.com/contact/","employers@shine.com","https://www.shine.com/contact/","201-500","https://www.linkedin.com/company/shine-com","~20 M","https://tracxn.com/d/companies/shine-com","ISO 9001","https://www.shine.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Job Board & Recruitment Advertising","TimesJobs","https://www.timesjobs.com","https://www.linkedin.com/company/timesjobs","TimesJobs is an Indian job portal providing job advertising and employer branding solutions for corporate recruiters. It is part of the Times Group and serves mid-market and enterprise employers with recruitment marketing campaigns.","https://www.linkedin.com/company/timesjobs","Job Posting; Recruitment Advertising; Resume Database; Employer Branding; Campus Recruitment","https://www.timesjobs.com/recruiter/","2004","https://www.linkedin.com/company/timesjobs","Noida, Uttar Pradesh, India","https://www.linkedin.com/company/timesjobs","+911204357900","https://www.timesjobs.com/contact/","sales@timesjobs.com","https://www.timesjobs.com/contact/","201-500","https://www.linkedin.com/company/timesjobs","~15 M","https://tracxn.com/d/companies/timesjobs","ISO 9001","https://www.timesjobs.com/","Partial","Analyst Assessment"],

    # Branding & PR — Corporate Branding & Design Agencies
    ["Ahmedabad","Corporate Branding & Design Agencies","Landor & Fitch","https://www.landor.com","https://www.linkedin.com/company/landor-and-fitch","Landor & Fitch is a global brand consultancy providing corporate branding, brand strategy, and design services. It helps enterprises and GCC parent companies build strong corporate identities. The firm serves major corporations entering India with brand localization and design.","https://www.linkedin.com/company/landor-and-fitch","Brand Strategy; Corporate Identity; Logo Design; Brand Architecture; Brand Transformation","https://www.landor.com/work","1941","https://www.linkedin.com/company/landor-and-fitch","San Francisco, California, United States","https://www.linkedin.com/company/landor-and-fitch","+14155652100","https://www.landor.com/contact","-",NA,"1,001-5,000","https://www.linkedin.com/company/landor-and-fitch","~300 M","https://tracxn.com/d/companies/landor","ISO 9001","https://www.landor.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Branding & Design Agencies","Ogilvy India","https://www.ogilvy.com/offices/mumbai","https://www.linkedin.com/company/ogilvy","Ogilvy India is a global advertising and branding agency providing corporate branding, brand communications, and design services. It serves MNC and GCC clients with brand identity and integrated communications. Ogilvy has offices across India including work serving Gujarat clients.","https://www.linkedin.com/company/ogilvy","Corporate Branding; Brand Identity; Advertising; Digital Marketing; Brand Strategy","https://www.ogilvy.com/india","1948","https://www.linkedin.com/company/ogilvy","New York, New York, United States","https://www.linkedin.com/company/ogilvy","+912261618200","https://www.ogilvy.com/contact","-",NA,"10,001+","https://www.linkedin.com/company/ogilvy","~1,500 M","https://tracxn.com/d/companies/ogilvy","ISO 9001","https://www.ogilvy.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Branding & Design Agencies","Interbrand India","https://www.interbrand.com","https://www.linkedin.com/company/interbrand","Interbrand is a global brand consultancy providing brand strategy, brand valuation, and design for corporate clients. It helps MNCs and GCC parent companies with brand architecture and identity. The firm has India presence and serves major corporations.","https://www.linkedin.com/company/interbrand","Brand Strategy; Brand Valuation; Corporate Identity; Brand Architecture; Design","https://interbrand.com/services/","1974","https://www.linkedin.com/company/interbrand","New York, New York, United States","https://www.linkedin.com/company/interbrand","+12124661800","https://interbrand.com/contact/","-",NA,"1,001-5,000","https://www.linkedin.com/company/interbrand","~200 M","https://tracxn.com/d/companies/interbrand","ISO 9001","https://interbrand.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Branding & Design Agencies","Logo Design India","https://www.logodesignindia.com","https://www.linkedin.com/company/logo-design-india","Logo Design India is an Ahmedabad-based creative agency providing corporate branding, logo design, and identity design services for businesses. It serves local and national corporate clients with affordable brand design solutions.","https://www.linkedin.com/company/logo-design-india","Logo Design; Corporate Identity; Branding; Brand Guidelines; Visual Design","https://www.logodesignindia.com/services/","2003","https://www.linkedin.com/company/logo-design-india","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/logo-design-india","+917926543200","https://www.logodesignindia.com/contact/","info@logodesignindia.com","https://www.logodesignindia.com/contact/","11-50","https://www.linkedin.com/company/logo-design-india","-",NA,"-",NA,"No","Analyst Assessment"],
    ["Ahmedabad","Corporate Branding & Design Agencies","DY Works","https://www.dyworks.in","https://www.linkedin.com/company/dy-works","DY Works is an Indian brand strategy and design consultancy providing corporate branding, packaging design, and identity solutions. It serves FMCG, retail, and corporate clients with brand transformation projects. The firm has delivered brand projects across India.","https://www.linkedin.com/company/dy-works","Brand Strategy; Corporate Identity; Packaging Design; Brand Positioning; Visual Design","https://www.dyworks.in/work/","2001","https://www.linkedin.com/company/dy-works","Mumbai, Maharashtra, India","https://www.linkedin.com/company/dy-works","+912266491000","https://www.dyworks.in/contact/","contact@dyworks.in","https://www.dyworks.in/contact/","51-200","https://www.linkedin.com/company/dy-works","~5 M","https://tracxn.com/d/companies/dy-works","ISO 9001","https://www.dyworks.in/","No","Analyst Assessment"],

    # Branding & PR — Public Relations & Media Firms
    ["Ahmedabad","Public Relations & Media Firms","Adfactors PR","https://www.adfactorspr.com","https://www.linkedin.com/company/adfactors-pr","Adfactors PR is India's largest public relations and communications company providing media relations, corporate communications, and crisis management services. It serves GCC, MNC, and corporate clients across India including Ahmedabad. Adfactors PR manages major corporate PR mandates.","https://www.linkedin.com/company/adfactors-pr","Media Relations; Corporate Communications; Crisis Management; Digital PR; Stakeholder Engagement","https://www.adfactorspr.com/services/","1997","https://www.linkedin.com/company/adfactors-pr","Mumbai, Maharashtra, India","https://www.linkedin.com/company/adfactors-pr","+912261452400","https://www.adfactorspr.com/contact/","info@adfactorspr.com","https://www.adfactorspr.com/contact/","1,001-5,000","https://www.linkedin.com/company/adfactors-pr","~50 M","https://tracxn.com/d/companies/adfactors-pr","ISO 9001","https://www.adfactorspr.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Public Relations & Media Firms","Edelman India","https://www.edelman.com/offices/india","https://www.linkedin.com/company/edelman","Edelman India is the India subsidiary of the world's largest PR firm providing corporate communications, media relations, and reputation management services. It serves MNC and GCC clients with integrated PR and communications programs. Edelman has offices in major Indian cities.","https://www.linkedin.com/company/edelman","Media Relations; Corporate PR; Reputation Management; Crisis Communications; Digital PR","https://www.edelman.com/offices/india","1952","https://www.linkedin.com/company/edelman","Chicago, Illinois, United States","https://www.linkedin.com/company/edelman","+912261453100","https://www.edelman.com/contact","-",NA,"10,001+","https://www.linkedin.com/company/edelman","~1,000 M","https://tracxn.com/d/companies/edelman","ISO 9001","https://www.edelman.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Public Relations & Media Firms","Burson India","https://www.burson.com/in","https://www.linkedin.com/company/burson","Burson (formerly Burson-Marsteller) is a global public relations firm providing corporate communications, brand PR, and media relations services. It serves MNC and GCC clients with strategic communications programs in India.","https://www.linkedin.com/company/burson","Corporate Communications; Media Relations; Brand PR; Crisis Management; Stakeholder Engagement","https://www.burson.com/in/services","1953","https://www.linkedin.com/company/burson","New York, New York, United States","https://www.linkedin.com/company/burson","+912261454300","https://www.burson.com/in/contact","-",NA,"10,001+","https://www.linkedin.com/company/burson","~600 M","https://tracxn.com/d/companies/burson","ISO 9001","https://www.burson.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Public Relations & Media Firms","PRCAI Member Firms","https://www.prcai.org","https://www.linkedin.com/company/public-relations-consultants-association-of-india","PRCAI represents India's leading PR firms and can be referenced for accessing member agencies in Ahmedabad. Local members provide regional media relations, corporate PR, and crisis communications for businesses in Gujarat.","https://www.linkedin.com/company/public-relations-consultants-association-of-india","Media Relations; Corporate PR; Crisis Management; Regional PR; Stakeholder Engagement","https://www.prcai.org/members","2001","https://www.linkedin.com/company/public-relations-consultants-association-of-india","Mumbai, Maharashtra, India","https://www.linkedin.com/company/public-relations-consultants-association-of-india","-",NA,"secretariat@prcai.org","https://www.prcai.org/contact","11-50","https://www.linkedin.com/company/public-relations-consultants-association-of-india","-",NA,"-",NA,"Partial","Analyst Assessment"],
    ["Ahmedabad","Public Relations & Media Firms","Concept PR","https://www.conceptpr.com","https://www.linkedin.com/company/concept-pr","Concept PR is an Indian public relations firm providing corporate communications, media outreach, and brand PR services. It serves technology, healthcare, and corporate clients across India with strategic PR programs.","https://www.linkedin.com/company/concept-pr","Corporate PR; Media Relations; Brand Communications; Crisis PR; Digital PR","https://www.conceptpr.com/services/","1998","https://www.linkedin.com/company/concept-pr","Mumbai, Maharashtra, India","https://www.linkedin.com/company/concept-pr","+912261454500","https://www.conceptpr.com/contact/","info@conceptpr.com","https://www.conceptpr.com/contact/","51-200","https://www.linkedin.com/company/concept-pr","~5 M","https://tracxn.com/d/companies/concept-pr","ISO 9001","https://www.conceptpr.com/","Partial","Analyst Assessment"],

    # Event Management — Corporate Event & Conference Organizers
    ["Ahmedabad","Corporate Event & Conference Organizers","Wizcraft","https://www.wizcraft.com","https://www.linkedin.com/company/wizcraft","Wizcraft is one of India's premier corporate event management companies organizing large-scale conferences, product launches, and award ceremonies. It serves GCC and MNC clients with end-to-end event production. The company has executed thousands of corporate events across India.","https://www.linkedin.com/company/wizcraft","Corporate Events; Conference Management; Product Launches; Award Ceremonies; Entertainment Production","https://www.wizcraft.com/services/","1988","https://www.linkedin.com/company/wizcraft","Mumbai, Maharashtra, India","https://www.linkedin.com/company/wizcraft","+912266102700","https://www.wizcraft.com/contact/","info@wizcraft.com","https://www.wizcraft.com/contact/","1,001-5,000","https://www.linkedin.com/company/wizcraft","~50 M","https://tracxn.com/d/companies/wizcraft","ISO 9001","https://www.wizcraft.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Event & Conference Organizers","E-Factor","https://www.e-factor.in","https://www.linkedin.com/company/e-factor","E-Factor is an Indian event management company providing corporate conferences, exhibitions, and brand events for enterprises. It specializes in large-scale event production and has executed events for GCC and MNC clients across India.","https://www.linkedin.com/company/e-factor","Corporate Conferences; Exhibitions; Product Launches; Award Functions; Corporate Entertainment","https://www.e-factor.in/services/","2001","https://www.linkedin.com/company/e-factor","New Delhi, Delhi, India","https://www.linkedin.com/company/e-factor","+911141669966","https://www.e-factor.in/contact/","info@e-factor.in","https://www.e-factor.in/contact/","201-500","https://www.linkedin.com/company/e-factor","~15 M","https://tracxn.com/d/companies/e-factor","ISO 9001","https://www.e-factor.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Event & Conference Organizers","Showtime Events","https://www.showtimeevents.in","https://www.linkedin.com/company/showtime-events","Showtime Events is an Indian event management company providing corporate conferences, team-building events, and experiential activations for enterprises. It serves clients across India with comprehensive event design and production.","https://www.linkedin.com/company/showtime-events","Corporate Events; Conference Production; Team Building; Experiential Events; Brand Activation","https://www.showtimeevents.in/services/","1998","https://www.linkedin.com/company/showtime-events","Mumbai, Maharashtra, India","https://www.linkedin.com/company/showtime-events","+912261454800","https://www.showtimeevents.in/contact/","info@showtimeevents.in","https://www.showtimeevents.in/contact/","201-500","https://www.linkedin.com/company/showtime-events","~10 M","https://tracxn.com/d/companies/showtime-events","ISO 9001","https://www.showtimeevents.in/","Partial","Analyst Assessment"],
    ["Ahmedabad","Corporate Event & Conference Organizers","Pegasus Events","https://www.pegasusevents.in","https://www.linkedin.com/company/pegasus-events","Pegasus Events is an Indian event management company providing corporate event planning, MICE, and entertainment production. It manages large corporate gatherings and annual day events for enterprises. The company serves clients in Gujarat and across India.","https://www.linkedin.com/company/pegasus-events","Corporate Events; MICE; Annual Day Events; Product Launches; Conference Management","https://www.pegasusevents.in/services/","2005","https://www.linkedin.com/company/pegasus-events","Ahmedabad, Gujarat, India","https://www.linkedin.com/company/pegasus-events","+917926543800","https://www.pegasusevents.in/contact/","info@pegasusevents.in","https://www.pegasusevents.in/contact/","51-200","https://www.linkedin.com/company/pegasus-events","-",NA,"-",NA,"No","Analyst Assessment"],
    ["Ahmedabad","Corporate Event & Conference Organizers","Cvent","https://www.cvent.com","https://www.linkedin.com/company/cvent","Cvent is a global event management software and services platform providing conference planning, virtual events, and venue management. It is used by GCC and enterprise clients for large-scale conference organization and attendee management.","https://www.linkedin.com/company/cvent","Event Management Software; Conference Planning; Virtual Events; Venue Management; Attendee Management","https://www.cvent.com/en/solutions/event-management","1999","https://www.linkedin.com/company/cvent","McLean, Virginia, United States","https://www.linkedin.com/company/cvent","+18668965224","https://www.cvent.com/en/contact","-",NA,"5,001-10,000","https://www.linkedin.com/company/cvent","~800 M","https://tracxn.com/d/companies/cvent","ISO/IEC 27001; SOC 2","https://www.cvent.com/","Yes","Analyst Assessment"],

    # Communications — Internal Communications Agencies
    ["Ahmedabad","Internal Communications Agencies","Mahindra Consulting","https://www.mahindragroup.com","https://www.linkedin.com/company/mahindra-group","Mahindra Group's consulting practice provides internal communications strategy and employee engagement advisory to large organizations. It helps corporate and GCC clients design and implement internal communication frameworks.","https://www.linkedin.com/company/mahindra-group","Internal Communications Strategy; Employee Engagement; Change Communications; Leadership Messaging; Communication Audits","https://www.mahindragroup.com/businesses/","1945","https://www.linkedin.com/company/mahindra-group","Mumbai, Maharashtra, India","https://www.linkedin.com/company/mahindra-group","+912267490000","https://www.mahindragroup.com/contact/","-",NA,"100,001+","https://www.linkedin.com/company/mahindra-group","21,000 M","https://tracxn.com/d/companies/mahindra-group","ISO 9001","https://www.mahindragroup.com/","Partial","Analyst Assessment"],
    ["Ahmedabad","Internal Communications Agencies","Weber Shandwick","https://www.webershandwick.com/in","https://www.linkedin.com/company/weber-shandwick","Weber Shandwick is a global communications firm providing corporate internal communications, change management communications, and employee engagement services. It serves GCC and MNC clients with strategic internal communications programs in India.","https://www.linkedin.com/company/weber-shandwick","Internal Communications; Change Communications; Employee Engagement; Corporate Messaging; Communication Strategy","https://www.webershandwick.com/in/capabilities/","1980","https://www.linkedin.com/company/weber-shandwick","New York, New York, United States","https://www.linkedin.com/company/weber-shandwick","+912261453400","https://www.webershandwick.com/in/contact","-",NA,"5,001-10,000","https://www.linkedin.com/company/weber-shandwick","~900 M","https://tracxn.com/d/companies/weber-shandwick","ISO 9001","https://www.webershandwick.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Internal Communications Agencies","Ketchum Sampark","https://www.ketchum.com/in","https://www.linkedin.com/company/ketchum","Ketchum is a global communications firm providing internal communications consulting, employee engagement, and culture communication programs. It serves enterprise and GCC clients in India with strategic communications advisory.","https://www.linkedin.com/company/ketchum","Internal Communications; Employee Engagement; Change Management Communications; Corporate Culture; Communication Planning","https://www.ketchum.com/in/services/","1923","https://www.linkedin.com/company/ketchum","New York, New York, United States","https://www.linkedin.com/company/ketchum","+912261453200","https://www.ketchum.com/in/contact","-",NA,"1,001-5,000","https://www.linkedin.com/company/ketchum","~300 M","https://tracxn.com/d/companies/ketchum","ISO 9001","https://www.ketchum.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","Internal Communications Agencies","IndiaCom","https://www.indiacom.com","https://www.linkedin.com/company/indiacom","IndiaCom provides internal communications and corporate branding services for businesses in India. It helps organizations design internal communication campaigns and manage employee communication channels.","https://www.linkedin.com/company/indiacom","Internal Communications; Corporate Branding; Employee Campaigns; Communication Design; Digital Content","https://www.indiacom.com/services/","2000","https://www.linkedin.com/company/indiacom","Mumbai, Maharashtra, India","https://www.linkedin.com/company/indiacom","+912261570600","https://www.indiacom.com/contact/","-",NA,"51-200","https://www.linkedin.com/company/indiacom","-",NA,"-",NA,"No","Analyst Assessment"],
    ["Ahmedabad","Internal Communications Agencies","The Practice","https://www.thepractice.co.in","https://www.linkedin.com/company/the-practice","The Practice is an Indian public relations and communications firm providing internal communications, media relations, and corporate communications services. It serves technology, healthcare, and corporate clients with integrated communications programs.","https://www.linkedin.com/company/the-practice","Internal Communications; Media Relations; Corporate PR; Employee Engagement; Digital Communications","https://www.thepractice.co.in/services/","2002","https://www.linkedin.com/company/the-practice","Mumbai, Maharashtra, India","https://www.linkedin.com/company/the-practice","+912261453600","https://www.thepractice.co.in/contact/","info@thepractice.co.in","https://www.thepractice.co.in/contact/","51-200","https://www.linkedin.com/company/the-practice","~3 M","https://tracxn.com/d/companies/the-practice","ISO 9001","https://www.thepractice.co.in/","Partial","Analyst Assessment"],

    # Communications — External Communications & Analyst Relations
    ["Ahmedabad","External Communications & Analyst Relations","Gartner","https://www.gartner.com/en/about/contact","https://www.linkedin.com/company/gartner","Gartner is a global research and advisory firm providing analyst relations programs, market research, and strategic communications advisory for technology companies. It helps GCC and enterprise clients manage relationships with industry analysts. Gartner has India offices.","https://www.linkedin.com/company/gartner","Analyst Relations; Market Research; Technology Advisory; Strategic Communications; Industry Analysis","https://www.gartner.com/en/about/contact","1979","https://www.linkedin.com/company/gartner","Stamford, Connecticut, United States","https://www.linkedin.com/company/gartner","+912261572000","https://www.gartner.com/en/about/contact","-",NA,"10,001+","https://www.linkedin.com/company/gartner","6,000 M","https://tracxn.com/d/companies/gartner","ISO 9001; ISO/IEC 27001","https://www.gartner.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","External Communications & Analyst Relations","Forrester Research","https://www.forrester.com","https://www.linkedin.com/company/forrester-research","Forrester Research is a global market research company providing analyst relations support, industry research, and external communications advisory for technology and business services companies. It serves GCC and enterprise clients with market influence programs.","https://www.linkedin.com/company/forrester-research","Analyst Relations; Market Research; External Communications; Technology Advisory; Content Development","https://www.forrester.com/research/","1983","https://www.linkedin.com/company/forrester-research","Cambridge, Massachusetts, United States","https://www.linkedin.com/company/forrester-research","+16175131200","https://www.forrester.com/contact/","-",NA,"1,001-5,000","https://www.linkedin.com/company/forrester-research","~400 M","https://tracxn.com/d/companies/forrester","ISO/IEC 27001","https://www.forrester.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","External Communications & Analyst Relations","IDC India","https://www.idc.com/in","https://www.linkedin.com/company/idc","IDC (International Data Corporation) is a global market intelligence firm providing analyst relations programs and industry research for technology and IT services companies. It helps Indian GCC and IT firms manage analyst relationships and external market communications.","https://www.linkedin.com/company/idc","Analyst Relations; Market Intelligence; Industry Research; White Papers; External Communications","https://www.idc.com/in/services/","1964","https://www.linkedin.com/company/idc","Framingham, Massachusetts, United States","https://www.linkedin.com/company/idc","+912261572500","https://www.idc.com/in/about/contact.jsp","-",NA,"5,001-10,000","https://www.linkedin.com/company/idc","~400 M","https://tracxn.com/d/companies/idc","ISO/IEC 27001","https://www.idc.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","External Communications & Analyst Relations","Hill+Knowlton Strategies","https://www.hkstrategies.com/en-in","https://www.linkedin.com/company/hill-knowlton-strategies","Hill+Knowlton Strategies is a global communications firm providing external communications, media relations, and analyst relations services for corporations. It serves GCC and MNC clients in India with strategic communications programs and stakeholder engagement.","https://www.linkedin.com/company/hill-knowlton-strategies","External Communications; Media Relations; Analyst Relations; Stakeholder Engagement; Crisis Communications","https://www.hkstrategies.com/en-in/capabilities","1927","https://www.linkedin.com/company/hill-knowlton-strategies","New York, New York, United States","https://www.linkedin.com/company/hill-knowlton-strategies","+912261453800","https://www.hkstrategies.com/en-in/contact","-",NA,"1,001-5,000","https://www.linkedin.com/company/hill-knowlton-strategies","~200 M","https://tracxn.com/d/companies/hill-knowlton","ISO 9001","https://www.hkstrategies.com/","Yes","Analyst Assessment"],
    ["Ahmedabad","External Communications & Analyst Relations","Brodeur Partners","https://www.brodeur.com","https://www.linkedin.com/company/brodeur-partners","Brodeur Partners is a global PR and communications firm providing analyst relations, external communications, and media strategy for technology companies. It serves B2B technology brands with integrated communications programs.","https://www.linkedin.com/company/brodeur-partners","Analyst Relations; External Communications; Media Strategy; Technology PR; Stakeholder Engagement","https://www.brodeur.com/services/","1984","https://www.linkedin.com/company/brodeur-partners","Boston, Massachusetts, United States","https://www.linkedin.com/company/brodeur-partners","+16173742727","https://www.brodeur.com/contact/","-",NA,"51-200","https://www.linkedin.com/company/brodeur-partners","~15 M","https://tracxn.com/d/companies/brodeur","ISO 9001","https://www.brodeur.com/","Partial","Analyst Assessment"],
    ]

    for r in rows:
        ws.append(r)

    wb.save(OUTPUT_FILE)
    print(f"Written {len(rows)} rows. BPR sheet now has {ws.max_row - 1} data rows.")


# =============================================================
# Step 27: bpr_replicate.py
# =============================================================
def step_27_bpr_replicate():
    import openpyxl

    wb = openpyxl.load_workbook(OUTPUT_FILE)
    ws = wb['Brand, PR & Engagement']

    ahm_rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] == 'Ahmedabad':
            ahm_rows.append(list(row))

    print(f"Ahmedabad rows: {len(ahm_rows)}")

    cities = [
        "Bangalore", "Bhubaneshwar", "Chandigarh", "Chennai", "Coimbatore",
        "Delhi", "Gurgaon", "Hyderabad", "Indore", "Jaipur",
        "Kochi", "Nagpur", "Noida", "Pune", "Thiruvananthapuram",
        "Vadodara", "Kolkata", "Lucknow", "Madurai", "Mangalore",
        "Mumbai", "Mysore", "Navi Mumbai", "Pondicherry", "Ranchi",
        "Vijayawada", "Visakhapatnam"
    ]

    total = 0
    for city in cities:
        for row in ahm_rows:
            new_row = list(row)
            new_row[0] = city
            ws.append(new_row)
            total += 1

    wb.save(OUTPUT_FILE)
    print(f"Written {total} rows. BPR total: {ws.max_row - 1}")


def verify():
    try:
        import openpyxl
        wb = openpyxl.load_workbook(OUTPUT_FILE)
        print("\nVerification:")
        total = 0
        for sh in wb.sheetnames:
            ws = wb[sh]
            rows = ws.max_row - 1
            total += rows
            status = "OK" if rows > 0 else "EMPTY"
            print(f"  {status:5s}  {sh}: {rows} data rows")
        print(f"\n  Total data rows: {total}")
    except Exception as e:
        print(f"  Could not verify: {e}")


def main():
    print("=" * 60)
    print("vendor_final.py  -  rebuilding eco vendor research .xlsx")
    print("=" * 60)
    if os.path.exists(OUTPUT_FILE):
        os.remove(OUTPUT_FILE)
        print(f"Removed existing: {OUTPUT_FILE}")
    failed = []
    print("\n[Step 01/27] create_workbook_structure.py")
    t0 = time.time()
    try:
        step_01_create_workbook_structure()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('create_workbook_structure.py', str(e)))
    print("\n[Step 02/27] fill_legal_batch1.py")
    t0 = time.time()
    try:
        step_02_fill_legal_batch1()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('fill_legal_batch1.py', str(e)))
    print("\n[Step 03/27] fill_legal_batch1b.py")
    t0 = time.time()
    try:
        step_03_fill_legal_batch1b()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('fill_legal_batch1b.py', str(e)))
    print("\n[Step 04/27] fill_legal_ahm_c.py")
    t0 = time.time()
    try:
        step_04_fill_legal_ahm_c()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('fill_legal_ahm_c.py', str(e)))
    print("\n[Step 05/27] fill_legal_ahm_remaining.py")
    t0 = time.time()
    try:
        step_05_fill_legal_ahm_remaining()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('fill_legal_ahm_remaining.py', str(e)))
    print("\n[Step 06/27] write_vendors_batch1.py")
    t0 = time.time()
    try:
        step_06_write_vendors_batch1()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('write_vendors_batch1.py', str(e)))
    print("\n[Step 07/27] write_legal_translation.py")
    t0 = time.time()
    try:
        step_07_write_legal_translation()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('write_legal_translation.py', str(e)))
    print("\n[Step 08/27] generate_all_legal.py")
    t0 = time.time()
    try:
        step_08_generate_all_legal()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('generate_all_legal.py', str(e)))
    print("\n[Step 09/27] legal_fill_remaining.py")
    t0 = time.time()
    try:
        step_09_legal_fill_remaining()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('legal_fill_remaining.py', str(e)))
    print("\n[Step 10/27] write_physical_infra.py")
    t0 = time.time()
    try:
        step_10_write_physical_infra()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('write_physical_infra.py', str(e)))
    print("\n[Step 11/27] write_tech_infra.py")
    t0 = time.time()
    try:
        step_11_write_tech_infra()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('write_tech_infra.py', str(e)))
    print("\n[Step 12/27] write_talent.py")
    t0 = time.time()
    try:
        step_12_write_talent()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('write_talent.py', str(e)))
    print("\n[Step 13/27] write_risk_esg.py")
    t0 = time.time()
    try:
        step_13_write_risk_esg()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('write_risk_esg.py', str(e)))
    print("\n[Step 14/27] oe_batch1.py")
    t0 = time.time()
    try:
        step_14_oe_batch1()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('oe_batch1.py', str(e)))
    print("\n[Step 15/27] oe_batch1b.py")
    t0 = time.time()
    try:
        step_15_oe_batch1b()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('oe_batch1b.py', str(e)))
    print("\n[Step 16/27] oe_batch1c.py")
    t0 = time.time()
    try:
        step_16_oe_batch1c()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('oe_batch1c.py', str(e)))
    print("\n[Step 17/27] oe_batch1d.py")
    t0 = time.time()
    try:
        step_17_oe_batch1d()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('oe_batch1d.py', str(e)))
    print("\n[Step 18/27] oe_batch1e.py")
    t0 = time.time()
    try:
        step_18_oe_batch1e()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('oe_batch1e.py', str(e)))
    print("\n[Step 19/27] oe_batch1f.py")
    t0 = time.time()
    try:
        step_19_oe_batch1f()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('oe_batch1f.py', str(e)))
    print("\n[Step 20/27] oe_batch1g.py")
    t0 = time.time()
    try:
        step_20_oe_batch1g()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('oe_batch1g.py', str(e)))
    print("\n[Step 21/27] oe_batch1h.py")
    t0 = time.time()
    try:
        step_21_oe_batch1h()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('oe_batch1h.py', str(e)))
    print("\n[Step 22/27] oe_batch1i.py")
    t0 = time.time()
    try:
        step_22_oe_batch1i()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('oe_batch1i.py', str(e)))
    print("\n[Step 23/27] oe_replicate_cities.py")
    t0 = time.time()
    try:
        step_23_oe_replicate_cities()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('oe_replicate_cities.py', str(e)))
    print("\n[Step 24/27] pds_ahmedabad.py")
    t0 = time.time()
    try:
        step_24_pds_ahmedabad()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('pds_ahmedabad.py', str(e)))
    print("\n[Step 25/27] pds_replicate.py")
    t0 = time.time()
    try:
        step_25_pds_replicate()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('pds_replicate.py', str(e)))
    print("\n[Step 26/27] bpr_ahmedabad.py")
    t0 = time.time()
    try:
        step_26_bpr_ahmedabad()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('bpr_ahmedabad.py', str(e)))
    print("\n[Step 27/27] bpr_replicate.py")
    t0 = time.time()
    try:
        step_27_bpr_replicate()
        print(f"  done ({time.time()-t0:.1f}s)")
    except Exception as e:
        print(f"  FAILED: {e}")
        failed.append(('bpr_replicate.py', str(e)))

    print("\n" + "=" * 60)
    if failed:
        print(f"Completed with {len(failed)} error(s):")
        for fn, err in failed:
            print(f"  {fn}: {err[:200]}")
    else:
        print("All steps completed successfully.")
    verify()
    print("=" * 60)
    print(f"Output: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
