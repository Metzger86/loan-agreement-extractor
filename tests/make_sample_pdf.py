"""Builds a small, entirely fictional credit agreement PDF for offline testing."""

from pathlib import Path

import pymupdf

FILLER = (
    "Each Loan Party represents and warrants to the Administrative Agent and the Lenders that the "
    "statements set forth in this Article are true and correct as of the date hereof. "
) * 14

PAGES = [
    """CREDIT AGREEMENT

dated as of March 15, 2025

among

NORTHWIND PARENT HOLDINGS, LLC,
as Holdings,

NORTHWIND INDUSTRIES, INC.,
as the Borrower,

THE LENDERS PARTY HERETO,

and

EXAMPLE CAPITAL BANK, N.A.,
as Administrative Agent and Collateral Agent

SAMPLE SECURITIES LLC and DEMO BANK PLC,
as Joint Lead Arrangers and Joint Bookrunners""",
    """TABLE OF CONTENTS
Article I Definitions .......... 3
Article II The Credits .......... 5
Article VI Financial Covenant .......... 8
Article IX Assignments .......... 9""",
    """ARTICLE I - DEFINITIONS

"Applicable Rate" means (a) with respect to any Term B Loan, 3.25% per annum for Term SOFR Loans and 2.25% per annum for ABR Loans, and (b) with respect to any Revolving Loan, the applicable percentage per annum set forth below, based upon the First Lien Net Leverage Ratio: Level I, greater than 4.50:1.00, 3.00% for Term SOFR Loans and 2.00% for ABR Loans; Level II, less than or equal to 4.50:1.00, 2.75% for Term SOFR Loans and 1.75% for ABR Loans.

"Closing Date" means March 15, 2025.

"Commitment Fee Rate" means 0.375% per annum on the average daily unused amount of the Revolving Commitments.""",
    """"Interest Period" means, with respect to any Term SOFR Borrowing, the period commencing on the date of such Borrowing and ending on the numerically corresponding day in the calendar month that is one, three or six months thereafter, as the Borrower may elect.

"Maturity Date" means (a) with respect to the Term B Loans, March 15, 2032 and (b) with respect to the Revolving Commitments, March 15, 2030.

"Term SOFR" means the Term SOFR Reference Rate for a tenor comparable to the applicable Interest Period; provided that if Term SOFR shall be less than 0.50%, such rate shall be deemed to be 0.50% with respect to Term B Loans and 0.00% with respect to Revolving Loans.""",
    """ARTICLE II - THE CREDITS

Section 2.01 Commitments. Subject to the terms and conditions set forth herein, each Term B Lender agrees to make a Term B Loan to the Borrower on the Closing Date in an aggregate principal amount of $750,000,000. Each Revolving Lender agrees to make Revolving Loans in Dollars in an aggregate principal amount not to exceed $150,000,000 at any time outstanding.

Section 2.10 Amortization of Term Loans. The Borrower shall repay Term B Loans on the last Business Day of each March, June, September and December, commencing June 30, 2025, in an amount equal to 0.25% of the aggregate principal amount of the Term B Loans outstanding on the Closing Date, with the balance due on the Maturity Date.""",
    """Section 2.12 Fees. The Borrower agrees to pay to the Administrative Agent for the account of each Revolving Lender a commitment fee at the Commitment Fee Rate, payable quarterly in arrears. The Borrower shall pay a letter of credit participation fee at the Applicable Rate for Term SOFR Revolving Loans and a fronting fee of 0.125% per annum to each Issuing Bank.

Section 2.13 Interest. Interest on each Loan shall be payable in arrears on each Interest Payment Date. All interest hereunder shall be computed on the basis of a year of 360 days, except that interest computed by reference to the Alternate Base Rate at times when it is based on the Prime Rate shall be computed on the basis of a year of 365 days.""",
    """Section 2.11(f) Repricing Transaction. In the event that, on or prior to the date that is six months after the Closing Date, the Borrower effects any Repricing Transaction, the Borrower shall pay a prepayment premium of 1.00% of the aggregate principal amount of the Term B Loans so prepaid.

Section 2.17 Security. The Obligations are secured by a first priority lien on substantially all assets of the Loan Parties, subject to the Collateral and Guarantee Requirement.""",
    "ARTICLE III - REPRESENTATIONS AND WARRANTIES\n\n" + FILLER,
    """ARTICLE VI - FINANCIAL COVENANT

Section 6.12 First Lien Net Leverage Ratio. Solely with respect to the Revolving Facility, if on the last day of any fiscal quarter the aggregate Revolving Exposure exceeds 35% of the Revolving Commitments, the Borrower shall not permit the First Lien Net Leverage Ratio to exceed 6.75:1.00.""",
    """ARTICLE IX - ASSIGNMENTS

Section 9.04(b) Assignments by Lenders. Any Lender may assign all or a portion of its rights and obligations under this Agreement with the prior written consent of the Borrower (provided that no consent of the Borrower shall be required for an assignment to a Lender, an Affiliate of a Lender, an Approved Fund or, if an Event of Default has occurred and is continuing, any other assignee) and the Administrative Agent. The amount of the Commitment or Loans of the assigning Lender shall not be less than $1,000,000 in the case of Term B Loans and $5,000,000 in the case of Revolving Loans.

Section 9.09 Governing Law. This Agreement shall be construed in accordance with and governed by the law of the State of New York.""",
    """APPENDIX A - COMMITMENTS

Term B Loan Commitments
Example Capital Bank, N.A.          $400,000,000.00     53.333333333%
Sample Securities Funding LLC       $250,000,000.00     33.333333333%
Demo Bank PLC                       $100,000,000.00     13.333333334%
Total                               $750,000,000.00    100.000000000%

Revolving Commitments
Example Capital Bank, N.A.           $90,000,000.00     60.000000000%
Demo Bank PLC                        $60,000,000.00     40.000000000%
Total                               $150,000,000.00    100.000000000%""",
]


def main() -> None:
    out = Path(__file__).with_name("sample_credit_agreement.pdf")
    doc = pymupdf.open()
    for i, text in enumerate(PAGES, 1):
        page = doc.new_page(width=595, height=842)
        page.insert_textbox(pymupdf.Rect(60, 60, 535, 780), text, fontsize=10.5, fontname="helv")
        page.insert_text((290, 815), str(i), fontsize=9)
    doc.save(out)
    print(f"Wrote {out} ({len(PAGES)} pages)")


if __name__ == "__main__":
    main()
