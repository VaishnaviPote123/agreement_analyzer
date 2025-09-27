from docx import Document
from docx2pdf import convert
import os

def create_filled_rental_agreement(details, docx_path="Rental_Agreement_Filled.docx", pdf_path="Rental_Agreement_Filled.pdf"):
    # Create Word Document
    doc = Document()

    # Title
    doc.add_heading('House Rental Agreement', level=1)

    # Intro
    doc.add_paragraph(
        f"This Rental Agreement is made and executed on this {details['execution_date']} "
        f"at {details['city_state']}, between:"
    )

    # Parties
    doc.add_heading('Landlord:', level=2)
    doc.add_paragraph(
        f"{details['landlord_name']}, son/daughter of {details['landlord_parent']}, "
        f"residing at {details['landlord_address']}, hereinafter referred to as the "
        f"“Landlord”."
    )

    doc.add_heading('Tenant:', level=2)
    doc.add_paragraph(
        f"{details['tenant_name']}, son/daughter of {details['tenant_parent']}, "
        f"residing at {details['tenant_address']}, hereinafter referred to as the "
        f"“Tenant”."
    )

    # Clauses
    sections = {
        "1. Premises": f"The Landlord hereby agrees to let out to the Tenant the residential premises situated at "
                       f"{details['property_address']}, together with all fixtures and fittings, for residential purposes only.",

        "2. Term of Tenancy": f"This Agreement shall commence on {details['start_date']} and shall be valid for a fixed period "
                              f"of {details['duration_months']} months, expiring on {details['end_date']}, unless renewed by mutual consent.",

        "3. Rent": f"- The Tenant shall pay the Landlord a monthly rent of ₹{details['rent_amount']}.\n"
                   f"- Rent shall be payable in advance on or before the {details['due_date']} of each month.",

        "4. Security Deposit": f"- The Tenant has deposited with the Landlord a sum of ₹{details['security_deposit']} as a refundable security deposit.\n"
                               f"- The deposit shall be refunded to the Tenant at the time of vacating the premises, subject to deductions for damages, unpaid bills, or arrears of rent.",

        "5. Utilities & Maintenance": f"- The {details['utility_responsibility']} shall bear charges for electricity, water, and society/maintenance fees.\n"
                                      f"- The Landlord shall be responsible for major structural repairs.\n"
                                      f"- The Tenant shall keep the premises clean and in good condition.",

        "6. Use of Premises": "- The Tenant shall use the premises only for residential purposes.\n"
                              "- The Tenant shall not sublet, assign, or transfer the premises without written consent of the Landlord.\n"
                              "- The Tenant shall not engage in unlawful activities in the premises.",

        "7. Special Conditions": f"- {details['special_conditions']}",

        "8. Termination": "- Either party may terminate this Agreement by giving 1 month written notice.\n"
                          "- Upon termination, the Tenant shall vacate the premises and hand over peaceful possession to the Landlord.",

        "9. Renewal": "This Agreement may be renewed on mutual consent with revised terms and conditions as may be agreed upon in writing.",

        "10. Governing Law": "This Agreement shall be governed by and construed in accordance with the laws of India."
    }

    for title, text in sections.items():
        doc.add_heading(title, level=2)
        doc.add_paragraph(text)

    # Signatures
    doc.add_heading('Signatures', level=2)
    doc.add_paragraph(
        f"Landlord’s Signature: ______________________\n"
        f"Name: {details['landlord_name']}\n"
        "Date: ______________________\n\n"
        f"Tenant’s Signature: ______________________\n"
        f"Name: {details['tenant_name']}\n"
        "Date: ______________________\n\n"
        "Witnesses:\n"
        "1. ______________________ (Name & Signature)\n"
        "2. ______________________ (Name & Signature)"
    )

    # Save Word file
    doc.save(docx_path)
    print(f"✅ Word file saved: {docx_path}")

    # Convert to PDF (Windows/Mac only via Microsoft Word)
    try:
        convert(docx_path, pdf_path)
        print(f"✅ PDF file saved: {pdf_path}")
    except Exception as e:
        print("⚠️ Could not convert to PDF automatically.")
        print("Install Microsoft Word (Windows/Mac) or use an online converter.")
        print(f"Error: {e}")


# Example usage
if __name__ == "__main__":
    details = {
        "execution_date": "25th September 2025",
        "city_state": "Pune, Maharashtra",
        "landlord_name": "Mr. Rajesh Kumar",
        "landlord_parent": "Late Shyam Kumar",
        "landlord_address": "10, MG Road, Pune",
        "tenant_name": "Ms. Priya Sharma",
        "tenant_parent": "Mr. Ramesh Sharma",
        "tenant_address": "202, Green Apartments, Pune",
        "property_address": "202, Green Apartments, Pune, Maharashtra",
        "rent_amount": "15000",
        "security_deposit": "50000",
        "start_date": "1st October 2025",
        "end_date": "31st August 2026",
        "duration_months": "11",
        "due_date": "5th",
        "utility_responsibility": "Tenant",
        "special_conditions": "No pets allowed"
    }

    create_filled_rental_agreement(details)
