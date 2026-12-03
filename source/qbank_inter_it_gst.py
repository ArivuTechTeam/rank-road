"""
CA Intermediate — Income Tax (IT) & GST Question Bank
Key format: "IT-{chapter}-{unit_index}" and "GST-{chapter}-{unit_index}"
6 MCQs per unit. ans = 0-based index of correct option.
"""

QUESTIONS = {

    # ─────────────────────────────────────────────────
    # INCOME TAX
    # ─────────────────────────────────────────────────

    "IT-1-0": [
        {
            "q": "Under the Income Tax Act, 1961, 'Previous Year' for a newly set-up business started on 1 November 2024 will end on:",
            "opts": ["31 October 2025", "31 March 2025", "31 October 2024", "1 April 2025"],
            "ans": 1
        },
        {
            "q": "Assessment Year 2025-26 corresponds to income earned during Previous Year:",
            "opts": ["1 April 2025 – 31 March 2026", "1 April 2024 – 31 March 2025", "1 April 2023 – 31 March 2024", "1 January 2025 – 31 December 2025"],
            "ans": 1
        },
        {
            "q": "Under the new tax regime u/s 115BAC for AY 2025-26, the basic exemption limit for an individual below 60 years is:",
            "opts": ["₹2,50,000", "₹3,00,000", "₹5,00,000", "₹2,00,000"],
            "ans": 1
        },
        {
            "q": "Under section 115BAC (new regime), which of the following deductions is NOT available?",
            "opts": ["Standard deduction of ₹75,000 for salaried employees", "Deduction u/s 80CCD(2) — employer's NPS contribution", "Deduction u/s 80C for LIC premium", "Deduction u/s 80JJAA for new employment"],
            "ans": 2
        },
        {
            "q": "Income of a previous year is generally assessed in the immediately following assessment year. Which of the following is an EXCEPTION to this rule?",
            "opts": ["Salary income", "Income of a non-resident from shipping business", "Capital gains on listed securities", "Income from house property"],
            "ans": 1
        },
        {
            "q": "For AY 2025-26, the surcharge rate for an individual with total income between ₹50 lakh and ₹1 crore under the old regime is:",
            "opts": ["10%", "15%", "25%", "37%"],
            "ans": 0
        },
    ],

    "IT-2-0": [
        {
            "q": "An individual is said to be a Resident and Ordinarily Resident (ROR) in India for a previous year if he has been a resident in India for at least:",
            "opts": ["2 out of 10 preceding years AND 730 days in 7 preceding years", "2 out of 7 preceding years AND 729 days in 7 preceding years", "2 out of 10 preceding years AND 729 days in 7 preceding years", "3 out of 10 preceding years AND 730 days in 7 preceding years"],
            "ans": 2
        },
        {
            "q": "Mr. A, an Indian citizen, leaves India for employment abroad on 10 May 2024. His stay in India during PY 2024-25 is 40 days. His residential status for AY 2025-26 is:",
            "opts": ["Resident and Ordinarily Resident", "Resident but Not Ordinarily Resident", "Non-Resident", "Deemed Resident u/s 6(1A)"],
            "ans": 2
        },
        {
            "q": "Income deemed to accrue or arise in India under section 9 includes income from a business connection in India. Which of the following is NOT covered under section 9?",
            "opts": ["Dividend paid by an Indian company", "Salary for services rendered in India", "Interest paid by a non-resident for a loan used outside India for a business outside India", "Royalty paid by the Government of India"],
            "ans": 2
        },
        {
            "q": "A foreign company is resident in India if:",
            "opts": ["Its Place of Effective Management (POEM) is in India during the previous year", "More than 50% of its shares are held by Indian residents", "Its registered office is in India", "It carries on any business in India"],
            "ans": 0
        },
        {
            "q": "For a Not Ordinarily Resident (NOR) individual, income accruing outside India from a business controlled in India is:",
            "opts": ["Fully taxable in India", "Exempt in India", "Taxable only if remitted to India", "Taxable at a flat rate of 30%"],
            "ans": 0
        },
        {
            "q": "An HUF is treated as resident in India if:",
            "opts": ["Karta is resident in India", "Control and management of its affairs is wholly or partly in India", "All coparceners are residents in India", "Its income partly accrues in India"],
            "ans": 1
        },
    ],

    "IT-3-0": [
        {
            "q": "Mr. Raj receives Basic Salary ₹6,00,000, HRA ₹2,40,000. He pays rent of ₹1,80,000 p.a. in Delhi. The exempt HRA is:",
            "opts": ["₹1,80,000", "₹2,40,000", "₹1,20,000", "₹60,000"],
            "ans": 2
        },
        {
            "q": "Standard deduction available to a salaried employee under the new regime (115BAC) for AY 2025-26 is:",
            "opts": ["₹50,000", "₹75,000", "₹1,00,000", "No standard deduction is allowed"],
            "ans": 1
        },
        {
            "q": "Free use of motor car (above 1600 cc engine) for both official and personal use, driver provided — the perquisite value per month is:",
            "opts": ["₹1,800", "₹2,400", "₹3,300", "₹1,200"],
            "ans": 2
        },
        {
            "q": "Gratuity received by a government employee on retirement is:",
            "opts": ["Fully taxable", "Exempt up to ₹20 lakh", "Fully exempt", "Exempt up to ₹10 lakh"],
            "ans": 2
        },
        {
            "q": "Transport Allowance given to a handicapped employee is exempt up to per month:",
            "opts": ["₹1,600", "₹3,200", "₹1,000", "Fully taxable"],
            "ans": 1
        },
        {
            "q": "Leave encashment received by a non-government employee at the time of retirement is exempt up to a maximum of:",
            "opts": ["₹3,00,000", "₹10,00,000", "₹25,00,000", "₹20,00,000"],
            "ans": 2
        },
    ],

    "IT-3-1": [
        {
            "q": "Annual value of a self-occupied house property (used throughout the year) is:",
            "opts": ["Fair Rent", "Municipal Value", "Nil", "Standard Rent"],
            "ans": 2
        },
        {
            "q": "Mr. X owns a house let out at ₹20,000 p.m. Municipal value = ₹2,10,000, Fair rent = ₹2,40,000, Standard rent = ₹2,20,000. The Gross Annual Value is:",
            "opts": ["₹2,40,000", "₹2,20,000", "₹2,40,000 (actual rent being higher)", "₹2,10,000"],
            "ans": 1
        },
        {
            "q": "Deduction allowed on account of interest on borrowed capital for a self-occupied property (loan taken after 1.4.1999 for construction completed within 5 years) is:",
            "opts": ["₹30,000", "₹1,50,000", "₹2,00,000", "No limit"],
            "ans": 2
        },
        {
            "q": "A property is let out for 8 months and self-occupied for 4 months during the year. The Annual Value will be:",
            "opts": ["Proportionate to 8 months' actual rent", "Based on 8 months' rent minus municipal taxes for 8 months", "Full year's expected rent minus unrealized rent if conditions met", "Nil since partly self-occupied"],
            "ans": 2
        },
        {
            "q": "Standard deduction allowed from Net Annual Value of a let-out house property is:",
            "opts": ["20% of NAV", "30% of NAV", "25% of NAV", "Actual repairs subject to 1/6th of NAV"],
            "ans": 1
        },
        {
            "q": "Loss from house property that cannot be set off during the year can be carried forward for a maximum of:",
            "opts": ["4 years", "8 years", "6 years", "Indefinitely"],
            "ans": 1
        },
    ],

    "IT-3-2": [
        {
            "q": "Under section 40A(3), cash payments to a single person in a day exceeding ₹10,000 are disallowed at what percentage?",
            "opts": ["20%", "50%", "100%", "30%"],
            "ans": 2
        },
        {
            "q": "Depreciation on a new plant & machinery (not a car) eligible for additional depreciation u/s 32(1)(iia) for a manufacturing unit in the first year is:",
            "opts": ["20% additional on WDV", "20% additional on actual cost", "10% additional on actual cost", "15% additional on WDV"],
            "ans": 1
        },
        {
            "q": "Expenditure on scientific research related to the assessee's business u/s 35(1)(i) is allowed as deduction at:",
            "opts": ["100%", "150%", "200%", "125%"],
            "ans": 0
        },
        {
            "q": "Payment of salary to a partner of a firm is allowed as deduction subject to conditions. The maximum deduction on book profit up to ₹3,00,000 (or if loss) is:",
            "opts": ["90% of book profit or ₹1,50,000, whichever is higher", "60% of book profit or ₹1,50,000, whichever is higher", "75% of book profit or ₹1,50,000, whichever is higher", "100% of book profit or ₹1,50,000, whichever is higher"],
            "ans": 0
        },
        {
            "q": "Under section 43B, deduction for employer's contribution to Provident Fund is allowed in the year:",
            "opts": ["In which it is accrued in the books", "In which actual payment is made or due date, whichever is earlier", "In which actual payment is made on or before the due date of filing return", "In which the liability is determined"],
            "ans": 2
        },
        {
            "q": "Presumptive taxation under section 44AD applies to eligible businesses with gross turnover not exceeding:",
            "opts": ["₹1 crore", "₹2 crore", "₹3 crore", "₹50 lakh"],
            "ans": 1
        },
    ],

    "IT-3-3": [
        {
            "q": "A residential house purchased for ₹50,00,000 in June 2015 is sold for ₹1,20,00,000 in December 2024. CII for 2015-16 = 254; 2024-25 = 363. The indexed cost of acquisition is approximately:",
            "opts": ["₹71,46,063", "₹68,42,000", "₹75,00,000", "₹50,00,000"],
            "ans": 0
        },
        {
            "q": "Section 54 exemption on LTCG from sale of a residential house is available if the assessee purchases/constructs a new residential house within:",
            "opts": ["1 year before or 2 years after (purchase) / 3 years after (construction)", "2 years before or 3 years after (purchase) / 2 years after (construction)", "1 year before or 3 years after (purchase) / 3 years after (construction)", "2 years before or 2 years after (purchase) / 3 years after (construction)"],
            "ans": 0
        },
        {
            "q": "Section 54EC exemption is available when LTCG is invested in specified bonds within 6 months. The maximum investment allowed in a financial year is:",
            "opts": ["₹50 lakh", "₹1 crore", "₹25 lakh", "No limit"],
            "ans": 0
        },
        {
            "q": "Short-term capital gains on equity shares sold on a recognised stock exchange (STT paid) are taxable at:",
            "opts": ["15% u/s 111A", "20% u/s 112A", "30% at slab rates", "20% with indexation"],
            "ans": 0
        },
        {
            "q": "Under section 54F, the entire LTCG is exempt if the assessee does NOT own more than how many residential houses on the date of transfer (other than the new asset)?",
            "opts": ["One", "Two", "Three", "No restriction"],
            "ans": 0
        },
        {
            "q": "Slump sale is governed by section 50B. The cost of acquisition of the undertaking is taken as its:",
            "opts": ["Book value of assets minus liabilities", "Net Worth (WDV of assets minus liabilities)", "Fair Market Value on date of sale", "Purchase consideration received"],
            "ans": 1
        },
    ],

    "IT-3-4": [
        {
            "q": "Dividends received from a domestic company are taxable in the hands of the shareholder at:",
            "opts": ["Exempt since DDT abolished", "Flat 10%", "Applicable slab rates", "15% if holding > 1 year"],
            "ans": 2
        },
        {
            "q": "Cash gift of ₹60,000 received from a non-relative friend on the occasion of marriage is:",
            "opts": ["Fully exempt", "Exempt up to ₹50,000; balance taxable", "Fully taxable", "Taxable only if more than ₹2,00,000"],
            "ans": 2
        },
        {
            "q": "Winning from lottery of ₹5,00,000 is taxable under section 115BB at:",
            "opts": ["Slab rates", "30% flat (plus surcharge & cess)", "20% flat", "10% flat"],
            "ans": 1
        },
        {
            "q": "Gifts received from a relative are exempt regardless of amount. Which of the following is NOT a 'relative' for this purpose?",
            "opts": ["Brother's wife", "Mother's sister", "Friend's spouse", "Father's brother"],
            "ans": 2
        },
        {
            "q": "Unexplained cash credits u/s 68 are chargeable to tax at a flat rate of:",
            "opts": ["30%", "60%", "45%", "20%"],
            "ans": 1
        },
        {
            "q": "Interest on enhanced compensation received on compulsory acquisition of a capital asset is taxable under:",
            "opts": ["Capital Gains", "Income from Other Sources", "Business Income", "Exempt under section 10(37)"],
            "ans": 1
        },
    ],

    "IT-4-0": [
        {
            "q": "Income of a minor child (from manual work) is:",
            "opts": ["Clubbed with higher earning parent", "Taxable in minor's own hands", "Exempt fully", "Clubbed with the parent who last claimed the deduction"],
            "ans": 1
        },
        {
            "q": "Income earned by a minor from an activity involving application of special skills is:",
            "opts": ["Clubbed with income of parent", "Taxable in minor's hands", "Exempt under section 10(32)", "Taxable at 15% flat rate"],
            "ans": 1
        },
        {
            "q": "Clubbing of income of spouse applies when assets are transferred without adequate consideration. The exemption available from clubbed income per minor child per year is:",
            "opts": ["₹1,500", "₹2,500", "₹5,000", "No exemption"],
            "ans": 0
        },
        {
            "q": "Mr. A transfers a house to his son's wife (daughter-in-law) without consideration. Rental income from the house will be clubbed with:",
            "opts": ["Mr. A", "Son", "Daughter-in-law", "Not clubbed; taxable in daughter-in-law's hands"],
            "ans": 0
        },
        {
            "q": "Revocable transfer provisions for clubbing apply when:",
            "opts": ["Transfer can be revoked within 6 years", "Transfer is irrevocable during the transferor's lifetime", "Transfer is revocable at any time during the life of the transferee", "Transfer is made to a trust"],
            "ans": 2
        },
        {
            "q": "Income from assets transferred to HUF by a member without adequate consideration is clubbed with the income of:",
            "opts": ["HUF", "The member who transferred", "Karta of HUF", "Not clubbed at all"],
            "ans": 1
        },
    ],

    "IT-5-0": [
        {
            "q": "Loss under head 'Capital Gains' (long-term) can be set off against:",
            "opts": ["Any head of income in the same year", "Long-term capital gains only", "Both short-term and long-term capital gains", "Business income only"],
            "ans": 1
        },
        {
            "q": "Loss from speculative business can be set off against:",
            "opts": ["All business income", "Speculative business income only", "Any income except salary", "Capital gains"],
            "ans": 1
        },
        {
            "q": "Unabsorbed depreciation can be carried forward for:",
            "opts": ["8 years", "4 years", "Indefinite number of years", "6 years"],
            "ans": 2
        },
        {
            "q": "Loss from owning and maintaining race horses can be carried forward for:",
            "opts": ["4 years", "8 years", "6 years", "Cannot be carried forward"],
            "ans": 0
        },
        {
            "q": "Business loss (non-speculative) can be carried forward and set off only against:",
            "opts": ["Income from business or profession in future years", "Any head of income in future years", "Capital gains in future years", "Speculative income only"],
            "ans": 0
        },
        {
            "q": "To carry forward a loss (other than unabsorbed depreciation), the return must be filed:",
            "opts": ["By 31st July of the assessment year", "By the due date specified u/s 139(1)", "By 31st December of the assessment year", "Within 2 years from the end of relevant assessment year"],
            "ans": 1
        },
    ],

    "IT-6-0": [
        {
            "q": "Under section 80C, the maximum deduction allowed (including 80CCC and 80CCD(1)) is:",
            "opts": ["₹1,00,000", "₹1,50,000", "₹2,00,000", "₹2,50,000"],
            "ans": 1
        },
        {
            "q": "Section 80D allows deduction for health insurance premium. For a resident senior citizen (no insurance, medical expenditure incurred), the deduction allowed is:",
            "opts": ["₹25,000", "₹50,000", "₹1,00,000", "₹30,000"],
            "ans": 1
        },
        {
            "q": "Deduction u/s 80G for donation to PM National Relief Fund is at:",
            "opts": ["50% without qualifying limit", "100% without qualifying limit", "50% subject to 10% of Adjusted Gross Total Income", "100% subject to 10% of Adjusted Gross Total Income"],
            "ans": 1
        },
        {
            "q": "Chapter VI-A deductions are NOT available under the new tax regime u/s 115BAC EXCEPT:",
            "opts": ["80C (LIC, PPF, ELSS)", "80CCD(2) — employer contribution to NPS", "80D (health insurance)", "80G (donations)"],
            "ans": 1
        },
        {
            "q": "Section 80TTA allows deduction on interest from savings bank accounts for non-senior citizens up to:",
            "opts": ["₹5,000", "₹10,000", "₹25,000", "₹50,000"],
            "ans": 1
        },
        {
            "q": "Section 80JJAA deduction for employment of new employees is available to an assessee whose gross total income includes profits of a business where accounts are audited u/s 44AB. The deduction is:",
            "opts": ["30% of additional employee cost for 1 year", "30% of additional employee cost for 3 years", "50% of additional employee cost for 3 years", "100% of additional employee cost for 1 year"],
            "ans": 1
        },
    ],

    "IT-7-0": [
        {
            "q": "Interest u/s 234B is levied at 1% per month when advance tax paid is less than what percentage of assessed tax?",
            "opts": ["75%", "80%", "90%", "100%"],
            "ans": 2
        },
        {
            "q": "An individual (not covered by presumptive taxation) must pay at least what percentage of advance tax by 15 September of the previous year?",
            "opts": ["15%", "30%", "45%", "60%"],
            "ans": 2
        },
        {
            "q": "Interest u/s 234A for delay in filing return is charged at 1% per month on:",
            "opts": ["Assessed tax", "Tax on total income as per return", "Tax on total income minus advance tax and TDS", "Self-assessment tax payable"],
            "ans": 2
        },
        {
            "q": "TDS under section 194C for payment to a contractor (resident individual) is deducted at:",
            "opts": ["1%", "2%", "5%", "10%"],
            "ans": 0
        },
        {
            "q": "TCS under section 206C(1H) is collected by seller on sale of goods if the aggregate value exceeds ₹50 lakh in a financial year. The rate applicable is:",
            "opts": ["0.1%", "1%", "0.5%", "2%"],
            "ans": 0
        },
        {
            "q": "Section 192 requires the employer to deduct TDS on salary. The TDS is deducted at:",
            "opts": ["Flat rate of 20%", "Average rate of income tax based on estimated income", "10% for income up to ₹10 lakh", "30% for all salaried employees"],
            "ans": 1
        },
    ],

    "IT-8-0": [
        {
            "q": "The due date for filing return of income for a company (not required to furnish a report u/s 92E) for AY 2025-26 is:",
            "opts": ["31 July 2025", "31 October 2025", "30 September 2025", "31 December 2025"],
            "ans": 1
        },
        {
            "q": "An updated return u/s 139(8A) can be filed within how many years from the end of the relevant assessment year?",
            "opts": ["1 year", "2 years", "3 years", "4 years"],
            "ans": 1
        },
        {
            "q": "Fee u/s 234F for late filing of return when total income exceeds ₹5 lakh (filed after 31 December) is:",
            "opts": ["₹1,000", "₹5,000", "₹10,000", "₹2,000"],
            "ans": 2
        },
        {
            "q": "A belated return u/s 139(4) for AY 2025-26 can be filed up to:",
            "opts": ["31 March 2026", "31 December 2025", "31 March 2027", "31 July 2025"],
            "ans": 0
        },
        {
            "q": "An assessee cannot carry forward losses (other than unabsorbed depreciation) if the return is:",
            "opts": ["Filed on time u/s 139(1)", "Filed as a belated return u/s 139(4)", "Revised u/s 139(5)", "Filed as an updated return u/s 139(8A)"],
            "ans": 1
        },
        {
            "q": "Additional tax payable on filing an updated return u/s 139(8A) if filed after 24 months from end of relevant AY is:",
            "opts": ["25% of aggregate of tax and interest", "50% of aggregate of tax and interest", "10% of tax", "No additional tax"],
            "ans": 1
        },
    ],

    "IT-9-0": [
        {
            "q": "Mr. A has: Salary income ₹8,00,000; LTCG (sec 112A) ₹1,20,000; Interest income ₹40,000. Under the old regime, Gross Total Income is:",
            "opts": ["₹9,60,000", "₹9,20,000", "₹8,40,000", "₹9,40,000"],
            "ans": 0
        },
        {
            "q": "An individual with total income of ₹12,00,000 under new regime (AY 2025-26) will pay tax (before rebate/cess) of:",
            "opts": ["₹1,20,000", "₹90,000", "₹1,50,000", "₹80,000"],
            "ans": 0
        },
        {
            "q": "Rebate u/s 87A under the new regime (AY 2025-26) is available if total income does not exceed:",
            "opts": ["₹5,00,000", "₹7,00,000", "₹7,27,777", "₹10,00,000"],
            "ans": 1
        },
        {
            "q": "A resident individual (below 60 years) under old regime with total income ₹5,50,000 (after all deductions including 80C of ₹1,50,000) claims rebate u/s 87A. Tax payable (including 4% cess) is:",
            "opts": ["Nil", "₹2,500", "₹5,200", "₹10,400"],
            "ans": 0
        },
        {
            "q": "The marginal relief is available when surcharge makes the tax exceed the incremental income beyond the threshold. Marginal relief ensures that:",
            "opts": ["Surcharge does not exceed 15% of income", "Tax including surcharge does not exceed tax at threshold + income above threshold", "Effective rate of tax is capped at 30%", "Surcharge is not levied if income is below ₹1 crore"],
            "ans": 1
        },
        {
            "q": "An individual wants to opt for the new tax regime u/s 115BAC for AY 2025-26 and has business income. The option must be exercised by:",
            "opts": ["Filing Form 10-IEA before the due date of filing return", "Filing Form 10-IE before the due date", "No specific form; default is new regime", "Before 31 March of the previous year"],
            "ans": 0
        },
    ],

    # ─────────────────────────────────────────────────
    # GST
    # ─────────────────────────────────────────────────

    "GST-1-0": [
        {
            "q": "The constitutional amendment that paved the way for GST was inserted by the Constitution (_____ Amendment) Act, 2016:",
            "opts": ["100th", "101st", "99th", "102nd"],
            "ans": 1
        },
        {
            "q": "Article 246A of the Constitution confers power to levy GST on:",
            "opts": ["Only Parliament", "Only State Legislatures", "Both Parliament and State Legislatures concurrently (with Parliament having exclusive power over inter-state supply)", "GST Council exclusively"],
            "ans": 2
        },
        {
            "q": "Which of the following is levied exclusively by the Centre under GST?",
            "opts": ["CGST", "SGST", "IGST", "UTGST"],
            "ans": 2
        },
        {
            "q": "The GST Council is constituted under which Article of the Constitution of India?",
            "opts": ["Article 279", "Article 279A", "Article 246A", "Article 269A"],
            "ans": 1
        },
        {
            "q": "Petroleum crude, high speed diesel, motor spirit, natural gas, and aviation turbine fuel are currently:",
            "opts": ["Fully included in GST", "Excluded from GST till GST Council recommends inclusion", "Taxed at 0% under GST", "Taxed under central excise only"],
            "ans": 1
        },
        {
            "q": "IGST on import of goods is levied under which Act and is in addition to Basic Customs Duty?",
            "opts": ["CGST Act, 2017", "Customs Act, 1962", "IGST Act, 2017", "Special Economic Zones Act, 2005"],
            "ans": 2
        },
    ],

    "GST-2-0": [
        {
            "q": "M/s ABC supplies goods worth ₹5,00,000 and provides installation services of ₹50,000 as part of the same contract. Installation is ancillary. This is a:",
            "opts": ["Mixed supply taxed at highest rate", "Composite supply taxed at the rate applicable to principal supply (goods)", "Two separate supplies taxed independently", "Exempt supply"],
            "ans": 1
        },
        {
            "q": "A company provides a New Year gift hamper containing chocolates, dry fruits, and a cosmetics kit for a single price of ₹2,000. Each item is independently marketable. This is a:",
            "opts": ["Composite supply", "Mixed supply taxed at the highest GST rate among items", "Exempt supply", "Zero-rated supply"],
            "ans": 1
        },
        {
            "q": "Permanent transfer of business assets on which ITC has been availed is treated under Schedule I as:",
            "opts": ["Exempt supply", "Supply even without consideration", "Goods disposal, taxable only if consideration received", "Not a supply"],
            "ans": 1
        },
        {
            "q": "Services listed in Schedule III (activities neither supply of goods nor services) include:",
            "opts": ["Renting of immovable property", "Services by an employee to employer in the course of employment", "Transportation of passengers by air", "Legal consultancy services"],
            "ans": 1
        },
        {
            "q": "A company sells a car (used for business) on which ITC was not availed. This is:",
            "opts": ["Taxable supply", "Not a supply since ITC was not availed", "Exempt supply", "Zero-rated supply"],
            "ans": 0
        },
        {
            "q": "Import of services by a taxable person for a consideration in the course of business is:",
            "opts": ["Outside the scope of GST", "An inter-state supply liable to IGST", "An intra-state supply liable to CGST + SGST", "Exempt since the supplier is outside India"],
            "ans": 1
        },
    ],

    "GST-3-0": [
        {
            "q": "Under Reverse Charge Mechanism (RCM) u/s 9(3), services supplied by an advocate to a business entity are taxed on:",
            "opts": ["Advocate (supplier)", "Business entity (recipient)", "Both equally", "Neither; it is exempt"],
            "ans": 1
        },
        {
            "q": "The composition scheme under section 10 is available to manufacturers and traders with aggregate turnover in the preceding FY not exceeding:",
            "opts": ["₹75 lakh", "₹1.5 crore", "₹1 crore", "₹2 crore"],
            "ans": 1
        },
        {
            "q": "A composition dealer receives an inward supply of goods from an unregistered person. Under section 9(4), which of the following is correct?",
            "opts": ["The composition dealer must pay GST under RCM on such supply", "The supply is exempt since the supplier is unregistered", "The composition dealer is not liable as it is covered under composition scheme", "IGST is applicable on such supply"],
            "ans": 0
        },
        {
            "q": "A composition dealer CANNOT:",
            "opts": ["Pay tax at a fixed rate on turnover", "Issue a tax invoice and collect tax from customers", "Make inter-state purchases", "File quarterly returns"],
            "ans": 1
        },
        {
            "q": "CGST/SGST is levied on the supply of goods or services or both under section 9(1) on the basis of:",
            "opts": ["Maximum Retail Price", "Transaction value u/s 15", "Wholesale price", "Cost of production plus 10%"],
            "ans": 1
        },
        {
            "q": "An e-commerce operator is required to collect TCS under GST u/s 52. If a supplier makes supplies through the e-commerce platform, the liability to pay GST:",
            "opts": ["Lies only with the e-commerce operator", "Lies only with the supplier", "Lies with the supplier, but TCS is deducted by the operator and paid to the government", "Is shared equally between operator and supplier"],
            "ans": 2
        },
    ],

    "GST-4-0": [
        {
            "q": "Supply of goods between two registered dealers located in different states is treated as:",
            "opts": ["Intra-state supply liable to CGST + SGST", "Inter-state supply liable to IGST", "Zero-rated supply", "Exempt supply"],
            "ans": 1
        },
        {
            "q": "A Delhi-based company provides IT services to a Mumbai company. The place of supply of services is:",
            "opts": ["Delhi (location of supplier)", "Mumbai (location of recipient)", "Either, at the option of supplier", "New Delhi, being the capital"],
            "ans": 1
        },
        {
            "q": "Place of supply for services directly in relation to an immovable property (e.g., architect services for a building in Goa) is:",
            "opts": ["Location of supplier", "Location of recipient", "Location of the immovable property (Goa)", "Place of contract signing"],
            "ans": 2
        },
        {
            "q": "Place of supply for transportation of goods where the destination is not known is:",
            "opts": ["Location of supplier", "Location where goods are handed over to the transporter", "Location of consignee", "Location of the transporter"],
            "ans": 1
        },
        {
            "q": "Supply of goods where movement is not involved (e.g., goods assembled at site): the place of supply is:",
            "opts": ["Location of supplier", "Location where goods are assembled or installed", "Location of recipient", "Location of the buyer's registered office"],
            "ans": 1
        },
        {
            "q": "A Maharashtra company hires a Delhi-based event management company to hold an event in Pune. The event management services — place of supply is:",
            "opts": ["Delhi (supplier's location)", "Maharashtra / Pune (place where event is held)", "Location of recipient's principal place of business", "Place where contract is executed"],
            "ans": 1
        },
    ],

    "GST-5-0": [
        {
            "q": "Services provided by a government school to its students are:",
            "opts": ["Taxable at 5%", "Exempt under GST", "Zero-rated", "Taxable at 12%"],
            "ans": 1
        },
        {
            "q": "Healthcare services provided by a clinical establishment (hospital) are:",
            "opts": ["Exempt under GST", "Taxable at 5%", "Taxable at 12%", "Zero-rated supply"],
            "ans": 0
        },
        {
            "q": "Transport of passengers by a stage carriage (non-air conditioned) is:",
            "opts": ["Taxable at 5%", "Exempt", "Taxable at 12%", "Taxable at 18%"],
            "ans": 1
        },
        {
            "q": "Services of a sub-contractor to the main contractor for construction of an affordable residential apartment under the CLSS scheme attract GST at:",
            "opts": ["Exempt", "1% (without ITC)", "12% (with ITC)", "18%"],
            "ans": 1
        },
        {
            "q": "Interest on loans and advances is:",
            "opts": ["Taxable at 18%", "Exempt under GST notification", "Taxable at 12%", "Zero-rated"],
            "ans": 1
        },
        {
            "q": "Sale of land is:",
            "opts": ["Taxable at 12% under Schedule II", "Exempt — neither supply of goods nor services per Schedule III", "Taxable at 5%", "Zero-rated"],
            "ans": 1
        },
    ],

    "GST-6-0": [
        {
            "q": "M/s X issues an invoice on 5 January 2025 and receives payment on 10 February 2025. The service is completed on 20 January 2025. Time of supply of services is:",
            "opts": ["5 January 2025 (date of invoice)", "20 January 2025 (date of completion)", "10 February 2025 (date of payment)", "31 January 2025 (30 days from invoice)"],
            "ans": 0
        },
        {
            "q": "For goods supplied under a continuous supply contract, the invoice is to be issued before or at the time the supplier becomes liable to issue it. If not issued, time of supply is:",
            "opts": ["Date of invoice", "Date of receipt of payment, whichever is earlier", "Date on which payment is due or date of payment receipt, whichever is earlier", "Date of delivery of goods"],
            "ans": 2
        },
        {
            "q": "Under RCM, the time of supply of goods is the EARLIEST of: date of receipt of goods, date of payment, or:",
            "opts": ["Date of invoice of supplier", "Date of debit in books of recipient", "30 days from date of issue of invoice by supplier", "Date of filing GSTR-3B"],
            "ans": 2
        },
        {
            "q": "An advance of ₹2,00,000 is received by a service provider on 1 March 2025, and the invoice is raised on 10 April 2025. The time of supply for the advance amount is:",
            "opts": ["1 March 2025", "10 April 2025", "31 March 2025", "Date of completion of service"],
            "ans": 0
        },
        {
            "q": "For supply of vouchers that are identifiable at the time of issue (single-purpose voucher), the time of supply is:",
            "opts": ["Date of redemption", "Date of issue of voucher", "Date of payment", "Date of invoice"],
            "ans": 1
        },
        {
            "q": "Under RCM for services, the time of supply is the EARLIEST of: date of payment, 60 days from date of invoice, or:",
            "opts": ["Date of debit in books of accounts", "Date of receipt of services", "Date of filing return", "Date of advance payment"],
            "ans": 0
        },
    ],

    "GST-7-0": [
        {
            "q": "M/s ABC supplies goods for ₹1,00,000. Additional charges: packing ₹2,000; freight ₹5,000 (shown separately in invoice); insurance ₹1,000. The transaction value for GST is:",
            "opts": ["₹1,00,000", "₹1,07,000", "₹1,02,000", "₹1,05,000"],
            "ans": 1
        },
        {
            "q": "A trade discount of ₹5,000 is given at the time of sale and is recorded in the invoice. This discount:",
            "opts": ["Is included in transaction value and taxable", "Is deductible from transaction value", "Is allowed as deduction only if less than 10%", "Is taxable at a concessional rate"],
            "ans": 1
        },
        {
            "q": "Post-sale discount given without any pre-agreement linked to the original supply is:",
            "opts": ["Deductible from taxable value via credit note", "Not deductible; ITC must be reversed by recipient", "Deductible without any ITC reversal requirement", "Treated as separate supply"],
            "ans": 1
        },
        {
            "q": "Subsidies provided by the Central Government and State Governments are:",
            "opts": ["Included in transaction value", "Excluded from transaction value", "Taxable at 50% of subsidy amount", "Taxable only if amount exceeds ₹1 lakh"],
            "ans": 1
        },
        {
            "q": "Where goods are supplied between related persons and the transaction value is not acceptable, the valuation is done as per the GST Valuation Rules. The first alternative method in such cases is:",
            "opts": ["Cost plus 10% method", "Comparable uncontrolled price method", "Open market value", "Residual method"],
            "ans": 2
        },
        {
            "q": "Interest or penalty for delayed payment of consideration is:",
            "opts": ["Exempt from GST", "Included in the value of supply", "Taxable as a separate service at 18%", "Treated as financial service exempt under GST"],
            "ans": 1
        },
    ],

    "GST-8-0": [
        {
            "q": "M/s X purchases inputs worth ₹10,00,000 (GST ₹1,80,000). Out of total inputs, 40% are used for exempt supply and 60% for taxable supply. ITC eligible is:",
            "opts": ["₹1,80,000", "₹1,08,000", "₹72,000", "₹90,000"],
            "ans": 1
        },
        {
            "q": "ITC on motor vehicles (up to 13 persons seating capacity) is blocked u/s 17(5) EXCEPT when used for:",
            "opts": ["Personal use by directors", "Transportation of employees to office", "Further supply (dealing in motor vehicles)", "Business meetings"],
            "ans": 2
        },
        {
            "q": "ITC on food and beverages supplied to employees is:",
            "opts": ["Available fully", "Blocked u/s 17(5) unless obligatory under law", "Available up to 50%", "Available only for manufacturers"],
            "ans": 1
        },
        {
            "q": "A registered person avails ITC on capital goods. The capital goods are used exclusively for exempt supplies. The ITC should be:",
            "opts": ["Availed fully and adjusted later", "Not availed", "Availed and reversed in monthly return with interest", "Availed and reduced at the rate of 5% per quarter"],
            "ans": 1
        },
        {
            "q": "ITC cannot be availed after the EARLIER of the date of filing annual return or the ___ of November of the following financial year:",
            "opts": ["30th", "31st", "1st", "15th"],
            "ans": 1
        },
        {
            "q": "M/s ABC receives an invoice of ₹5,00,000 + GST ₹90,000. It pays ₹2,00,000 to the supplier and ₹40,000 GST to the government. What is the ITC eligible?",
            "opts": ["₹90,000 (full ITC since invoice received)", "₹40,000 (proportionate to payment made)", "₹36,000 (proportionate to goods-value payment)", "No ITC until full payment"],
            "ans": 0
        },
    ],

    "GST-9-0": [
        {
            "q": "The threshold limit for mandatory GST registration for a supplier of goods in a normal category state is:",
            "opts": ["₹10 lakh", "₹20 lakh", "₹40 lakh", "₹1 crore"],
            "ans": 2
        },
        {
            "q": "A person making ONLY exempt supplies crossing the threshold limit is:",
            "opts": ["Mandatorily required to register", "Not required to register", "Required to register as a casual taxable person", "Required to file a letter of intimation"],
            "ans": 1
        },
        {
            "q": "A person supplying goods through an e-commerce operator (not being an operator collecting TCS u/s 52) is required to register:",
            "opts": ["Only if turnover exceeds ₹40 lakh", "Compulsorily, irrespective of turnover", "Only in the state of e-commerce operator", "Only if goods are taxable at above 12%"],
            "ans": 1
        },
        {
            "q": "A casual taxable person must apply for registration at least how many days before the commencement of business?",
            "opts": ["5 days", "7 days", "15 days", "30 days"],
            "ans": 0
        },
        {
            "q": "GSTIN is a 15-digit alphanumeric code. The first two digits represent:",
            "opts": ["Type of taxpayer", "State code as per Indian Census", "Nature of supply", "Year of registration"],
            "ans": 1
        },
        {
            "q": "Registration can be cancelled by the proper officer if a taxpayer has not filed returns for how many consecutive months (for monthly filers)?",
            "opts": ["3 months", "6 months", "9 months", "12 months"],
            "ans": 1
        },
    ],

    "GST-10-0": [
        {
            "q": "A tax invoice must be issued by a registered supplier of goods at the time of:",
            "opts": ["Receipt of advance payment only", "Removal of goods or delivery, whichever is earlier", "Filing of GSTR-1", "Month-end consolidation"],
            "ans": 1
        },
        {
            "q": "A credit note under GST can be issued when:",
            "opts": ["Goods are returned by the recipient", "Tax charged in the original invoice is more than the tax payable", "Both (A) and (B)", "Only when instructed by the tax authority"],
            "ans": 2
        },
        {
            "q": "The last date for issuing a credit note relating to a supply made in FY 2024-25 (to be reflected in returns) is:",
            "opts": ["30 September 2025", "31 October 2025", "31 March 2026", "30 November 2025"],
            "ans": 1
        },
        {
            "q": "A debit note is issued when:",
            "opts": ["Tax charged in the original invoice is less than the tax payable", "Goods are returned by the customer", "Payment is delayed by the recipient", "Discount is given after sale"],
            "ans": 0
        },
        {
            "q": "An Input Service Distributor (ISD) distributes ITC using an ISD invoice. The distribution is made in the ratio of:",
            "opts": ["Turnover of each unit to aggregate turnover", "Equal distribution among all units", "Turnover of concerned unit to aggregate turnover in the preceding FY", "Headcount of each unit"],
            "ans": 2
        },
        {
            "q": "A bank issues a consolidated tax invoice to its retail customers at the end of a month instead of individual invoices. This is known as:",
            "opts": ["Revised invoice", "Supplementary invoice", "Consolidated invoice under special RBI dispensation", "Permitted under CGST Rules for banking companies"],
            "ans": 3
        },
    ],

    "GST-11-0": [
        {
            "q": "Every registered person must maintain accounts and records at:",
            "opts": ["Their principal place of business only", "Each place of business or on a system accessible from each place of business", "Their chartered accountant's office", "The jurisdictional GST office"],
            "ans": 1
        },
        {
            "q": "The period for which accounts and records must be retained under GST is:",
            "opts": ["5 years from the due date of filing annual return for the relevant year", "6 years from the due date of filing annual return for the relevant year", "7 years from the due date of filing annual return for the relevant year", "10 years from the date of filing"],
            "ans": 1
        },
        {
            "q": "An owner/operator of a warehouse or godown storing goods of taxable persons is required to:",
            "opts": ["Register under GST", "Maintain records of consignors and consignees in the prescribed form", "File monthly returns", "Submit quarterly declarations to GST officer"],
            "ans": 1
        },
        {
            "q": "A manufacturer must maintain which of the following accounts mandatorily under GST?",
            "opts": ["Production accounts and accounts of raw material and finished goods only", "Stock accounts, production accounts, accounts of waste/scrap, ITC register, and output tax register", "Only sales and purchase ledger as per Companies Act", "Stock account and bank account"],
            "ans": 1
        },
        {
            "q": "Electronic records maintained by a registered person must be authenticated using:",
            "opts": ["A simple password", "Digital signature", "OTP from Aadhaar", "Written certification of a CA"],
            "ans": 1
        },
        {
            "q": "Records required to be kept by a transporter (not registered under GST) for each consignment include:",
            "opts": ["GSTR-1 details of sender", "GR/consignment note number and details of goods, origin, destination, and GSTIN of consignor/consignee", "E-way bill filing details only", "Copy of GST payment challan"],
            "ans": 1
        },
    ],

    "GST-12-0": [
        {
            "q": "An e-way bill is required when the value of goods (including GST) in a consignment exceeds:",
            "opts": ["₹10,000", "₹25,000", "₹50,000", "₹1,00,000"],
            "ans": 2
        },
        {
            "q": "An e-way bill for a consignment transported by road (less than 100 km within the state) is valid for:",
            "opts": ["12 hours", "1 day", "2 days", "3 days"],
            "ans": 1
        },
        {
            "q": "Who is primarily responsible for generating the e-way bill?",
            "opts": ["The transporter", "The registered consignor", "The GST officer at the check-post", "The consignee"],
            "ans": 1
        },
        {
            "q": "E-way bill is NOT required for the movement of which of the following goods?",
            "opts": ["Electronic components", "Exempt goods (e.g., fresh vegetables, fruits)", "Machinery worth ₹60,000", "Furniture worth ₹1,00,000"],
            "ans": 1
        },
        {
            "q": "An e-way bill once generated can be cancelled within:",
            "opts": ["24 hours, provided it has not been verified in transit", "48 hours", "72 hours", "It cannot be cancelled"],
            "ans": 0
        },
        {
            "q": "Where goods are transported by railways, the e-way bill must be generated:",
            "opts": ["Before the commencement of movement of goods", "Within 24 hours of departure of the train", "After delivery of goods", "At the destination railway station"],
            "ans": 0
        },
    ],

    "GST-13-0": [
        {
            "q": "The Electronic Cash Ledger under GST reflects:",
            "opts": ["ITC available to the taxpayer", "Tax payments made in cash (through challans)", "Total output tax liability", "Advances received from customers"],
            "ans": 1
        },
        {
            "q": "The correct order of utilisation of IGST ITC under GST is:",
            "opts": ["IGST first, then CGST, then SGST", "CGST first, then SGST, then IGST", "IGST first, then SGST, then CGST", "CGST first, then IGST, then SGST"],
            "ans": 0
        },
        {
            "q": "CGST ITC can be used to pay:",
            "opts": ["CGST and IGST (after exhausting for CGST)", "CGST, IGST, and SGST", "Only CGST", "CGST and SGST equally"],
            "ans": 0
        },
        {
            "q": "Interest under section 50 of CGST Act is levied at ___% per annum on delayed payment of GST:",
            "opts": ["12%", "18%", "24%", "15%"],
            "ans": 1
        },
        {
            "q": "A taxpayer's Electronic Credit Ledger balance cannot be used for payment of:",
            "opts": ["IGST on outward supply", "Interest, penalty, or fees", "CGST on outward supply", "SGST on outward supply"],
            "ans": 1
        },
        {
            "q": "Where a person has wrongly availed and utilised ITC, the interest rate applicable (in addition to tax) is:",
            "opts": ["18% per annum", "24% per annum", "12% per annum", "36% per annum"],
            "ans": 1
        },
    ],

    "GST-14-0": [
        {
            "q": "TDS under GST u/s 51 is applicable on contracts exceeding ₹2.5 lakh for supply of goods or services by:",
            "opts": ["All registered taxpayers", "Government departments, local authorities, and notified PSUs", "Only listed companies", "Only composition dealers"],
            "ans": 1
        },
        {
            "q": "The rate of TDS under GST for intra-state supply is:",
            "opts": ["1% CGST + 1% SGST", "2% CGST + 2% SGST", "0.5% CGST + 0.5% SGST", "2% IGST"],
            "ans": 0
        },
        {
            "q": "TDS under GST is deposited by the deductor by the _____ of the following month:",
            "opts": ["10th", "20th", "10th", "7th"],
            "ans": 0
        },
        {
            "q": "TCS under section 52 of CGST Act is collected by e-commerce operators at the rate of:",
            "opts": ["1% (0.5% CGST + 0.5% SGST) on the net value of taxable supplies", "2% on gross sales", "0.1% on the total value", "5% on commissions earned"],
            "ans": 0
        },
        {
            "q": "An e-commerce operator fails to collect TCS on a supply made through its platform. Liability to pay such tax falls on:",
            "opts": ["The supplier alone", "The operator alone", "Both operator and supplier jointly and severally", "The recipient of goods"],
            "ans": 1
        },
        {
            "q": "A supplier whose supplies are made through an e-commerce operator can claim credit of TCS collected by the operator in his:",
            "opts": ["Electronic Cash Ledger after filing GSTR-8 by operator", "Electronic Credit Ledger after verification", "GSTR-1 of the month of supply", "Annual return only"],
            "ans": 0
        },
    ],

    "GST-15-0": [
        {
            "q": "GSTR-1 (statement of outward supplies) is filed by monthly filers by:",
            "opts": ["10th of the following month", "11th of the following month", "15th of the following month", "20th of the following month"],
            "ans": 1
        },
        {
            "q": "GSTR-3B (summary return) for monthly filers is due by:",
            "opts": ["10th of the following month", "11th of the following month", "20th of the following month", "15th of the following month"],
            "ans": 2
        },
        {
            "q": "The annual return in Form GSTR-9 is required to be filed by registered persons (turnover exceeding ₹2 crore) by:",
            "opts": ["30 September following the end of the financial year", "31 December following the end of the financial year", "31 March of the next financial year", "31 October following the end of the financial year"],
            "ans": 0
        },
        {
            "q": "Late fee for delay in filing GSTR-3B when there is no tax liability is:",
            "opts": ["₹50 per day (₹25 CGST + ₹25 SGST), subject to a maximum of ₹2,000", "₹100 per day", "No late fee", "₹200 per day"],
            "ans": 0
        },
        {
            "q": "GSTR-9C is a reconciliation statement between the annual return and audited accounts. It is applicable to taxpayers with annual aggregate turnover exceeding:",
            "opts": ["₹2 crore", "₹5 crore", "₹10 crore", "₹1 crore"],
            "ans": 1
        },
        {
            "q": "A taxpayer opts for the QRMP scheme (Quarterly Return Monthly Payment). He files GSTR-1 on a quarterly basis and pays tax monthly. The monthly payment for the first two months is made via:",
            "opts": ["Filing GSTR-3B each month", "Filing Form PMT-06 challan by the 25th of the following month", "Filing GSTR-2B each month", "Auto-debit from the Electronic Credit Ledger"],
            "ans": 1
        },
    ],

}

if __name__ == "__main__":
    total_units = len(QUESTIONS)
    total_questions = sum(len(v) for v in QUESTIONS.values())
    print(f"Total units  : {total_units}")
    print(f"Total MCQs   : {total_questions}")
    # Verify every entry has exactly 6 questions and valid ans index
    errors = []
    for key, qs in QUESTIONS.items():
        if len(qs) != 6:
            errors.append(f"{key}: expected 6 questions, got {len(qs)}")
        for i, q in enumerate(qs):
            if q["ans"] not in range(4):
                errors.append(f"{key}[{i}]: ans={q['ans']} out of range")
            if len(q["opts"]) != 4:
                errors.append(f"{key}[{i}]: expected 4 options, got {len(q['opts'])}")
    if errors:
        print("ERRORS:")
        for e in errors:
            print(" ", e)
    else:
        print("All entries valid.")
