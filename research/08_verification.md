# Independent check of 40 claims

Checked 2 January 2027. Money in ₹ crore. Every model number was rerun in code from `tests/engine.py` and the workbook. Every web source below was opened unless marked "not opened".

**Result: 36 confirmed, 2 not confirmed (39, 40), 2 contradicted in part (26, 35).**

"Confirmed" means the source or the code says this. It does not mean the assumption behind it is right. Notes in the table show where a confirmed item needs careful wording.

## Table

| # | Claimed | What I found | Status | Source |
|---|---|---|---|---|
| 1 | Base: Q2 FY29, 13,771; Q2 FY29 about 176; Q4 FY29 1,105 | Q2 FY29; 13,771.3; 175.8; 1,105.2 | CONFIRMED | Model, run |
| 2 | After option cost, Q4 FY30 = -118 | -117.6 | CONFIRMED | Model, run |
| 3 | Minutes overhead 1,900: Q4 FY29, 16,081 | Q4 FY29; 16,081.3 | CONFIRMED | Model, run |
| 4 | Overhead 1,900 and order growth 4%: Q4 FY29, 16,381 | Q4 FY29; 16,381.2 | CONFIRMED | Model, run |
| 5 | Ad margin 46%: Q3 FY29, 14,348 | Q3 FY29; 14,348.0. Q2 FY29 misses by only 2.4 | CONFIRMED | Model, run |
| 6 | FY27 ad growth 18%: Q3 FY29, 14,577 | Q3 FY29; 14,576.6 | CONFIRMED | Model, run |
| 7 | Commission loss 2,000: Q4 FY29, 15,888 | Q4 FY29; 15,887.5 | CONFIRMED | Model, run |
| 8 | Items 3 and 7 together: Q1 FY30, 18,198 | Q1 FY30; 18,197.5 | CONFIRMED | Model, run |
| 9 | Item 8, more working capital, capex 1,800: Q1 FY30, 21,678 | Q1 FY30; 21,677.5 | CONFIRMED | Model, run |
| 10 | Working capital 1,500/1,000/1,000 alone: 15,271 | 15,271.3; breakeven stays Q2 FY29 | CONFIRMED | Model, run |
| 11 | Capex 1,800: 15,751 | 15,751.3; breakeven stays Q2 FY29 | CONFIRMED | Model, run |
| 12 | FY27 core growth 10%: Q3 FY29, 14,596 | Q3 FY29; 14,596.3 | CONFIRMED | Model, run |
| 13 | Freight and overhead = 85% of 1,105; without both, Q4 FY29 | 543.2 + 400 = 943.2, which is 85.3%. Without both: Q4 FY29, run-rate 162, need 16,144 | CONFIRMED | Model, run |
| 14 | EBITDA -5,891; -5.4% is about -7,880; 7,692; 4,770 | -5,891; -7,877.5; 5,891 + 1,801 = 7,692; less 2,922 = 4,770. The case gives 1,209. Total costs (1,54,781) and depreciation (1,801) come from Entrackr, not the case | CONFIRMED | Code; case p.12-13; Entrackr, opened |
| 15 | Midpoint shares = 5,28,083; market outside quick commerce 4,76,702 | 92.5% x 5,70,900 = 5,28,082.5; 83.5% = 4,76,701.5 | CONFIRMED | Code; case p.9 |
| 16 | 55% to 52% outside quick commerce; 47% to 37% of all | 55.0% to 51.7%; 46.7% to 37.0% | CONFIRMED | Code, method of `review_points.py` section 3 |
| 17 | Market outside quick commerce grows about 14.5% a year | 14.47%. The whole market grows 21.7% | CONFIRMED | Code; case p.9-10 |
| 18 | 730 + 2,000 + 2,310 + 2,117 = 7,157, against 6,700 | Sum is 7,157, over by 457. The last figure is 2,116 before rounding | CONFIRMED | Code; deck p.6 |
| 19 | Two-quarter average of Minutes orders = 1,177 | (1,148.7 + 1,206.1) / 2 = 1,177.4, under the 1,200 test | CONFIRMED | Code |
| 20 | 16,081 - 13,041 = 3,040 | 3,040. Subtraction only. I did not check 13,041, and it is not printed in the deck or stored in the workbook | CONFIRMED | Code |
| 21 | Deck p.18 refers to a "30%" claim found nowhere else | p.18: 'The "30%" counts only Cleartrip, super.money and Myntra (+880).' No other PDF page makes that claim. Other 30% figures are about different things. The claim is only in the PPTX speaker notes for slide 4 | CONFIRMED | Deck PDF and PPTX |
| 22 | "Sellers reject" +1,354 is in no appendix | p.12: "Sellers reject the new terms" and "+1,354". It is on no other page. The workbook does support it: Stress tests D44 is 15,125, less 13,771 = 1,354 | CONFIRMED | Deck p.12-32; workbook |
| 23 | Working capital at FY26 level 22,606 (+8,835), absent from p.12 | p.16: "Working capital stays at the FY26 level", Q2 FY29, 1,105, 22,606. Difference 8,835. Not on p.12 | CONFIRMED | Deck p.12, 16 |
| 24 | "Failed orders" on p.8 and 9, "failed or returned" on p.21 | p.8 and p.9: "failed orders in every 100", 14 to 12. p.21: "Failed or returned orders: 14% to 12%". Same numbers, two names | CONFIRMED | Deck p.8, 9, 21 |
| 25 | 5% trial capped at 1,130; 5% of 4,347 is 217 | p.2: "A 5% trial, capped at ₹1,130 crore a year". 5% of 4,347 = 217.4. The 4,347 is the FY30 yearly fee cut for all sellers (p.27) | CONFIRMED | Deck p.2, 27 |
| 26 | 37% and 80% of cases appear only on p.17 or p.24 | 37%: true, p.17 and p.24 only, but p.24's 37% is a different thing (share of cases missing a milestone). 80%: also on **p.23**, column "80% equity", 20,300 to 20,500. p.19 also repeats the 20,500 as "our request" | CONTRADICTED in part | Deck p.17, 19, 23, 24 |
| 27 | 2 crore at 12% over 5 years gives about 1,630-1,640 | 1,638 with one payment a year. With monthly payments it is 1,615, outside the range. The deck does not state the interest rate | CONFIRMED | Code; deck p.5 |
| 28 | Hindi voice search offered as new; case says live since 2021 | Deck p.10, under "What we offer": "Hindi voice search". Case p.8: voice search in Hindi and English, "live since 2021" | CONFIRMED | Deck p.10; case p.8 |
| 29 | Appendix 16 gives only 13 May 2027 for privacy duties | p.29: "Main privacy duties start about 13 May 2027". A separate row says the new e-commerce rules are in force since 1 January 2027, but mentions only "clearer return terms", not consent or ad labels | CONFIRMED | Deck p.29 |
| 30 | Total charges fall about ₹5; must-pay fees fall by? | Total: 304.4 to 299.2, down 5.2. Must-pay: 263.2 to 241.1, down 22.0. Optional ads and services rise 16.8 | CONFIRMED | Deck p.7; workbook, Seller orders |
| 31 | Instamart FY26: -784, -3,512, gap 2,728; six order figures | -784.0; -3,512.0; gap 2,727.9. Orders: 985, 1,025, 1,034, 1,093, 1,089, 1,192 (Q1 FY26 to Q2 FY27) | CONFIRMED | Swiggy KPI Book, opened |
| 32 | Blinkit Q1 FY27: 907, 102, gap 805 | INDmoney: 907 and 102. Trade Brains: the same. Inc42 has 102 only, and sales of 17,132, which fits the 5.3% margin. All probably trace to one company letter. Its web page does not show the 907; the full letter was not opened | CONFIRMED | INDmoney, Trade Brains, Inc42, opened |
| 33 | 6,719 is consolidated and includes Myntra; Myntra 2,657.3; option cost 2,922 | All three stated. Myntra's line alone is not a clean share of 6,719, because group accounts may remove sales between group companies | CONFIRMED | Entrackr and BestMediaInfo, opened |
| 34 | Adjusted operating loss narrowed 17%, about 1,600; exclusions | Stated. It is "before finance costs, tax, other income and exceptional items". The article is silent on depreciation and option cost | CONFIRMED | Inc42, opened |
| 35 | From 1 January 2027: consent for using consumer data, and sponsored labels | Date and labels are right. Consent is **not** needed for all data use, only for narrow uses. See below | CONTRADICTED in part | Official gazette, opened |
| 36 | Quick commerce 16-17% of e-retail; growth 19-21% | Both stated, growth for the year 2025 | CONFIRMED | Bain, opened |
| 37 | Walmart International ads +20% in May-July 2026, led by Flipkart Ads; -15% in August-October on sale timing | Both stated. The -15% is from a trade site, not checked against Walmart's own release | CONFIRMED | Walmart and PPC Land, opened |
| 38 | Retail media +30% in 2026 and 2027, to 42,870 | Stated, as a WPP Media forecast. WPP's own report was not opened | CONFIRMED | Open magazine, opened |
| 39 | Zero commission under ₹1,000, announced 14 November 2025, covered all products | Date confirmed. Scope is unclear: the same article says "all products" in one place and "eligible products" in another, and does not explain "eligible" | NOT CONFIRMED (scope) | Outlook Business, opened |
| 40 | Amazon India refunds its own fee when it misses an Easy Ship pickup | Two third-party guides say the **cancellation fee** charged to the seller can be refunded. They disagree on how: one says automatic if the order is in Amazon's missed-pickup report, the other says the seller must claim. No official Amazon page confirms it | NOT CONFIRMED | Both guides opened; Amazon pages returned no content |

## Item 35 in full: the e-commerce rules

Main source: the Gazette of India, G.S.R. 789(E), 9 September 2026, English page 6, read on the Department of Consumer Affairs site:
https://consumeraffairs.gov.in/public/upload/files/E%20Commerce%20Amendment%20Rules%202026_1789127949.pdf

The start date comes from the government press release (a copy on LiveLaw) and the TaxGuru copy of the rules. I did not read the gazette's own start-date line.

**What the new rule 5(6) says.** A marketplace may not use information it has collected:

- (a) to sell goods, by any seller, related or not, that carry a brand or name shared with the marketplace; or
- (b) to promote or advertise a seller as being associated with the marketplace, unless it has "express and affirmative consent" from the shoppers concerned.

**The sources differ on (a).** In the gazette, the consent words sit inside (b) only. Read that way, use (a) is banned even with consent. Khaitan reads it the other way: common-brand sales are allowed with consent. The press release only says "specified purposes". A lawyer should settle this.

**Ad labels.** Rule 4(12): sponsored listings must be "distinctly identified with clear and prominent disclosures". This covers every e-commerce company, so it applies to the ad growth in the plan.

**Is a shared rewards plan affected?**

- The data rule does not mention rewards plans, shared logins or sharing data between group companies. It does not ban them or require consent for them as such.
- It would matter if data from the plan is used to sell goods under a Flipkart-type brand name, or to advertise a seller as linked to Flipkart.
- Rule 5(7) bans bundled fees for unrelated services, but exempts loyalty and membership programmes and their benefits. That helps a paid plan such as Black.
- Consent for a shared login comes from the separate privacy law. Khaitan puts its start at May 2027, which matches the deck.

Also opened: Khaitan & Co note, SCC Online, TaxGuru, Chambers article. All describe this one set of rules, so they are not independent evidence. The press release on pib.gov.in itself refused access.

## Item 40: does any rival pay sellers a fixed sum?

Two searches found no marketplace that automatically pays sellers a fixed cash credit for a missed pickup. This is "not found", not proof that none exists. Official policy pages for Meesho, Shopee and Lazada were not checked.

The closest thing found is Shiprocket RevProtect. It credits sellers automatically, but for late **delivery** and returns, not missed pickups. Sellers pay ₹39 a shipment for it, and Shiprocket is a shipping service, not a marketplace.

## What is not confirmed or contradicted, and what it means

| # | Problem | What it means for the claim |
|---|---|---|
| 26 | The 80% funding figure is also on p.23 | Do not say it appears only on p.17 or p.24. The related point still holds: the main slides (p.2-12) never say the base funding is enough in only 37% of cases |
| 35 | The rules do not require consent for all use of shopper data | Do not say "all data use needs consent from 1 January 2027". Say consent covers promoting a seller as linked to the marketplace, and that own-brand sales are restricted. The shared rewards plan is not directly caught. The ad label duty is real and missing from the deck |
| 39 | "All products" and "eligible products" appear in the same article | The 14 November 2025 date is safe. Say "products under ₹1,000", as the case does (p.6), and do not say every product was covered |
| 40 | No official Amazon page, and the two guides disagree | Say "seller guides report that Amazon can refund the cancellation fee". Do not state it as Amazon policy. "We found no rival that pays sellers automatically" (p.26) needs care, because one guide describes an automatic fee refund. "No rival found that pays a fixed cash credit" is safer |

## Smaller cautions on confirmed items

- **20:** the 13,041 figure was not checked, only the subtraction.
- **21:** the missing "30%" claim is in the PPTX speaker notes for slide 4, so it may still be spoken aloud.
- **27:** 1,630 works only with one payment a year at 12%, and the deck does not show that rate.
- **32, 37, 38:** each rests on press reports for at least one number, not the company's own document.
