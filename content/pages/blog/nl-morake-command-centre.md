---
type: PostLayout
title: NL Morake Command Centre (MVP → Scale) Specification
slug: nl-morake-command-centre-spec
date: '2025-01-15'
excerpt: >-
  Complete MVP-to-scale specification, Excel-driven artifacts, data model,
  API contracts, UI wireframes, compliance checklist, and delivery plan for
  NL Morake’s Command Centre.
featuredImage:
  url: /images/abstract-feature1.svg
  altText: Command Centre spec
  type: ImageBlock
  styles:
    self:
      borderRadius: medium
content: >-
  # NL Morake Command Centre — Complete Specification (MVP → Scale)

  > **Purpose:** A regulated, audit-ready command centre for NL Morake’s unlisted
  banking service, combining Excel-driven ledgers/templates with a SaaS
  front-end, backend services, integrations, and operational controls.
  Any compliance-sensitive choice is flagged as **requires legal/compliance sign-off**.

  ---

  ## 1. Executive Summary & MVP Scope

  **MVP Target:** 5–10 clients, multi-currency, card issuance & lifecycle,
  FX/crypto swaps, fee & commission automation, reconciliation, and audit-ready
  compliance controls. The MVP ships with Excel-driven ledgers and reports to
  de-risk early operations while the SaaS system matures.

  **Core MVP Capabilities (must-haves):**
  - Client onboarding with KYC document capture, verification flags, and
    risk rating. **(requires legal/compliance sign-off)**
  - Multi-currency support: USD, EUR, GBP, ZAR, AED, KES, NGN, GHS (expandable).
  - Transaction capture for on-chain, off-chain, SWIFT/ACH, and card charges.
  - FX manager with live/manual rates, spreads, timestamped history.
  - Fee engine with fixed/percent/tiered models and per-client overrides.
  - Crypto swap workflow with market rate fetch, fee calc, double-entry ledger.
  - Card issuance register and lifecycle management (request → KYC → provision →
    activate → settle → chargeback/dispute). **(requires legal/compliance sign-off)**
  - Reconciliation workbook and exception queue.
  - Role-based access control (RBAC), immutable audit logs.
  - Notifications & webhooks for lifecycle events.

  **Scale Path (100–500+ clients):**
  - Replace Excel-ledger storage with full sub-ledger + GL service.
  - Automated statement ingestion and ML-assisted reconciliation.
  - Multi-entity/geo deployment with data residency.
  - Advanced AML/transaction monitoring, case management, and workflow
    orchestration. **(requires legal/compliance sign-off)**

  ---

  ## 2. End-to-End Architecture (ASCII Diagram + Components)

  ```
  [Client UI (SaaS)] ──> [API Gateway/Auth] ──> [Core Services]
         |                              |           |-- Onboarding/KYC
         |                              |           |-- Accounts & Ledger
         |                              |           |-- FX & Fees Engine
         |                              |           |-- Swaps Engine
         |                              |           |-- Cards & Limits
         |                              |           |-- Commissions
         |                              |           |-- Invoicing & Exports
         |                              |           |-- Reconciliation
         |                              |           |-- Audit & Monitoring
         |                              |
         |                              +--> [Webhooks/Notifications]
         |
         +--> [Excel Templates & Imports/Exports]

  [Integrations]
    ├─ Bank Rails (SWIFT/ACH/SEPA) **requires vendor contracts**
    ├─ Card Issuer API **requires issuer approval**
    ├─ Crypto Liquidity/Node Provider **requires legal/compliance sign-off**
    ├─ Sanctions/PEP Screening **requires compliance sign-off**
    └─ FX Price Feeds **requires vendor contracts**
  ```

  **Component List:**
  - **Excel Artifacts:** Transaction Ledger, General Ledger, Card Issuance
    Register, Fee Schedule, FX Rate Table, Commission Schedule, Invoice/Receipt,
    Reconciliation Workbook.
  - **Database:** Postgres (MVP), with immutable audit log tables.
  - **Backend APIs:** Node/Go/Python services; async workers for settlement,
    reconciliation, webhook dispatch.
  - **Frontend:** React/Next.js SaaS dashboard with roles and audit views.
  - **Hosting:** AWS (RDS, ECS, S3, KMS) or Azure/GCP equivalents.
  - **Security:** RBAC, MFA, TLS1.2+, HSM/KMS for keys, encryption at rest.

  ---

  ## 3. Excel-Driven Artifacts (Templates + Formulas)

  ### 3.1 Transaction Ledger (Worksheet: `Tx_Ledger`)
  **Columns:**
  TxID | TimestampUTC | ClientID | AccountID | Type | Currency | Amount | FXPair |
  FXRateUsed | FeeType | FeePct | FeeFixed | FeeAmount | NetAmount | Counterparty |
  Status | SettlementDate | Reference | GL_Debit | GL_Credit | Notes

  **Sample Row:**
  TX-0001 | 2025-01-05 12:30:00 | CL-1001 | ACC-USD-01 | SWIFT | EUR |
  10000 | EUR/USD | 1.1050 | pct+fixed | 0.3% | 5 | 35 | 9965 |
  Bank XYZ | Settled | 2025-01-06 | REF-9981 | 1100 | 4000 | EUR payout

  **Formulas:**
  - `FeeAmount = IF(FeeType="pct", Amount*FeePct, IF(FeeType="fixed", FeeFixed, Amount*FeePct+FeeFixed))`
  - `NetAmount = Amount - FeeAmount`
  - `FXRateUsed = IF(FXPair<>"", VLOOKUP(FXPair, FX_Rates!A:G, 6, FALSE), "")`
  - `GL_Debit = VLOOKUP(Type, GL_Map!A:C, 2, FALSE)`
  - `GL_Credit = VLOOKUP(Type, GL_Map!A:C, 3, FALSE)`

  **Pivot Ideas:**
  - Fees by Client/Month
  - Volume by Currency Pair
  - Settlement lag (Days between Timestamp and SettlementDate)

  ### 3.2 General Ledger (Worksheet: `GL`)
  **Columns:**
  EntryID | Date | Account | Debit | Credit | TxID | Description | ClientID

  **Formula:**
  - `Balance = SUMIFS(Debit, Account, A2) - SUMIFS(Credit, Account, A2)`

  ### 3.3 Card Issuance Register (Worksheet: `Cards`)
  **Columns:**
  RequestID | ClientID | CardType | IssueDate | CardProviderID | CardPAN_Last4 |
  Status | Limit | KYC_Verified | ActivationDate | LinkedAccountID

  ### 3.4 Fee Schedule (Worksheet: `Fees`)
  **Columns:**
  FeeID | ClientID | FeeType | ModelType | Pct | FixedAmount | TierFrom | TierTo |
  AppliesTo | EffectiveDate | ExpiryDate | Notes

  **Formula:**
  - `EffectiveFee = IF(ModelType="tiered", VLOOKUP(Amount, Fee_Tiers!A:D, 4, TRUE), IF(ModelType="pct", Amount*Pct, FixedAmount))`

  ### 3.5 FX Rate Table (Worksheet: `FX_Rates`)
  **Columns:**
  Pair | Timestamp | Source | MidRate | SpreadPct | SellRate | BuyRate

  **Formulas:**
  - `SellRate = MidRate*(1+SpreadPct/100)`
  - `BuyRate = MidRate*(1-SpreadPct/100)`

  ### 3.6 Commission Schedule (Worksheet: `Commissions`)
  **Columns:**
  CommissionID | Payer | Payee | ModelType | Rate | Conditions |
  PayableOn | PaymentTermDays | Status

  ### 3.7 Invoice/Receipt Template (Worksheet: `Invoice`)
  **Fields:** Client, InvoiceID, Period, Line Items, Subtotal, Taxes,
  Total, Payment Instructions.

  ### 3.8 Reconciliation Workbook (Worksheet: `Reconciliation`)
  **Columns:**
  ExtTxID | ExtDate | ExtAmount | ExtCurrency | IntTxID | IntAmount | MatchFlag |
  Variance | Notes

  **Formulas:**
  - `IntTxID = VLOOKUP(ExtTxID, Tx_Ledger!A:U, 1, FALSE)`
  - `MatchFlag = IF(AND(ExtAmount=IntAmount, ExtCurrency=VLOOKUP(IntTxID, Tx_Ledger!A:U, 6, FALSE)), "MATCH", "MISMATCH")`

  ---

  ## 4. Data Model / Relational Schema (Entities + Example Records)

  **Core Entities:**
  - **Client**(client_id, legal_name, type, jurisdiction, primary_currency,
    kyc_status, onboarding_date)
  - **Account**(account_id, client_id, account_type, currency, balance,
    ledger_control_account)
  - **Card**(card_id, client_id, provider_card_id, type, status, limit,
    pan_last4)
  - **Transaction**(tx_id, created_at, type, amount, currency, fee_id, net_amount,
    status, ext_ref)
  - **Fee**(fee_id, description, model_type, pct, fixed_amount, applies_to)
  - **FXRate**(pair, timestamp, mid, sell_rate, buy_rate, source)
  - **SwapOrder**(swap_id, client_id, from_asset, to_asset, amount, rate_used,
    fees, status)
  - **Commission**(commission_id, related_tx, payee, amount, status)
  - **AuditLog**(log_id, actor, action, timestamp, details)

  **DDL-style Example (Transaction):**
  ```sql
  CREATE TABLE transactions (
    tx_id VARCHAR(50) PRIMARY KEY,
    created_at TIMESTAMP NOT NULL,
    type VARCHAR(30) NOT NULL,
    amount NUMERIC(18,2) NOT NULL,
    currency VARCHAR(10) NOT NULL,
    fee_id VARCHAR(50),
    net_amount NUMERIC(18,2),
    status VARCHAR(20),
    ext_ref VARCHAR(100)
  );
  ```

  **Example Record (Client):**
  CL-1001 | Morake Trading Ltd | business | ZA | ZAR | verified | 2025-01-02

  ---

  ## 5. Fee & Commission Engine Spec

  **Inputs:** client_id, tx_type, channel, amount, currency, fx_pair,
  card_type, tier, overrides.

  **Priority Order:**
  1) Client override
  2) Product/card type schedule
  3) Default fee table

  **Rule Types:**
  - Fixed fee
  - Percentage fee
  - Fixed + percentage
  - Tiered (by amount/volume)

  **Worked Example 1 — EUR SWIFT payout**
  - Amount: 10,000 EUR
  - Fee: 0.3% + 5 EUR → Fee = 10,000*0.003 + 5 = 35 EUR
  - FX spread 0.6% on EUR→USD conversion

  **Ledger (Double Entry):**
  - Debit: Client EUR balance 10,000
  - Credit: Settlement bank EUR 9,965
  - Credit: Fee revenue EUR 35

  **Worked Example 2 — Crypto Swap (0.5 BTC → USD)**
  - Market rate: 60,000 USD/BTC
  - Gross USD: 0.5 * 60,000 = 30,000
  - Swap fee 1%: 300 USD
  - Miner fee: 25 USD (variable)
  - Net USD: 29,675

  **Ledger:**
  - Debit: Client BTC wallet 0.5 BTC
  - Credit: Fiat receivable USD 30,000
  - Credit: Fee revenue USD 300
  - Credit: Network fees USD 25

  ---

  ## 6. Transaction Lifecycle Flows (Stepwise)

  **A) On-chain Swap**
  1) Client requests swap (amount, asset, destination).
  2) Fetch market rate → apply spread/fees.
  3) Display quote → confirm.
  4) Submit on-chain transaction via provider. **(requires compliance sign-off)**
  5) Record ledger entries and audit log.
  6) Post settlement and generate receipt.

  **B) Fiat SWIFT Transfer**
  1) Validate beneficiary + sanctions screening. **(requires compliance sign-off)**
  2) Check limits/risk flags.
  3) Submit payment → receive status webhook.
  4) Update ledger + reconciliation.

  **C) Card Issuance Lifecycle**
  1) Request card
  2) KYC/AML checks **(requires compliance sign-off)**
  3) Provision card (issuer API)
  4) Activate
  5) Capture spend → authorize → settle
  6) Chargeback/dispute process

  ---

  ## 7. API Contracts (Sample)

  **Auth**
  - `POST /api/v1/auth/token`
  ```json
  {"client_id":"...","client_secret":"..."}
  ```

  **Transaction Posting**
  - `POST /api/v1/transactions`
  ```json
  {"client_id":"CL-1001","type":"SWIFT","amount":10000,"currency":"EUR"}
  ```

  **FX Quote**
  - `GET /api/v1/fx/quote?pair=EUR/USD&amount=10000`

  **Swap Execution**
  - `POST /api/v1/swaps`

  **Card Provisioning**
  - `POST /api/v1/cards`

  **Reconciliation Export**
  - `GET /api/v1/reconciliation/export?date=2025-01-05`

  **Error Handling**
  ```json
  {"error_code":"KYC_REQUIRED","message":"Client requires KYC verification"}
  ```

  ---

  ## 8. SaaS UI Wireframes & Page Requirements

  - **Dashboard:** KPIs (volume, fees, open exceptions), alerts, recent activity.
  - **Client Profile:** KYC status, documents, risk rating, accounts, cards.
  - **Card Management:** requests, limits, activation, transactions, disputes.
  - **Fees Config:** schedule tables, override editor, effective dates.
  - **FX Manager:** live rates, margin settings, history charts.
  - **Swaps Console:** quote, confirm, settlement tracking.
  - **Commissions Ledger:** payable/paid, statements, export.
  - **Invoices:** PDF/Excel generation, client delivery status.
  - **Audit Logs:** immutable history, filter by actor/action.
  - **Admin/Roles:** RBAC, MFA, SSO settings.

  ---

  ## 9. Security, Compliance & Operations Checklist

  - KYC/PEP/Sanctions screening before card issuance or transfers.
  - Transaction monitoring thresholds by amount/frequency/geo.
  - Data retention policy (7–10 years) **requires legal sign-off**.
  - Encryption at rest (AES-256) & in transit (TLS1.2+).
  - HSM/KMS for key storage; key rotation policy.
  - RBAC + MFA for all operator accounts; immutable audit logs.
  - Incident response playbook and breach notification policy.
  - Backup strategy (daily + monthly snapshots), tested restores.

  ---

  ## 10. Integration Suggestions & Constraints

  - **Card Issuer APIs:** Marqeta, Enfuce, or issuer-specific APIs.
    **requires issuer approval**
  - **Banking Rails:** SWIFT via partner bank, SEPA/ACH via vendor
    **requires contracts**
  - **Crypto Provider:** Fireblocks/Anchorage or non-custodial node
    **requires legal/compliance sign-off**
  - **FX Feeds:** Refinitiv, Bloomberg, or open provider
    **requires contracts**

  ---

  ## 11. Reconciliation & Accounting Rules

  **Mapping:** Transaction types map to GL control accounts using `GL_Map`.
  **Month-End Checklist:**
  - Reconcile all external statements
  - Verify unmatched exceptions queue
  - Validate fee revenue and commission liabilities
  - Generate management reporting pack

  ---

  ## 12. Test Plan & UAT Criteria

  - **Functional:** onboarding, swaps, fees, cards, reconciliation.
  - **Load:** 100 TPS peak for swaps/transactions.
  - **Security:** penetration test, secrets rotation, audit log immutability.
  - **UAT Pass Criteria:** 0 critical defects; reconciliation match ≥ 99.5%.

  ---

  ## 13. Implementation Plan (8–12 Weeks MVP)

  **Phase 1 (Weeks 1–3):** Requirements, Excel templates, data model,
  onboarding + KYC capture, RBAC.

  **Phase 2 (Weeks 4–7):** Transaction engine, FX & fees, swap engine,
  card issuance API integration.

  **Phase 3 (Weeks 8–12):** Reconciliation, invoicing, reporting, compliance
  controls, audit logs, UAT.

  **Rough Costs (MVP):**
  - 6–8 engineers, 1 PM, 1 QA, 1 compliance lead.
  - 8–12 weeks @ $250k–$500k depending on vendor costs.

  ---

  ## 14. Prioritized Backlog (First 3 Sprints Detailed)

  **Sprint 1:**
  - Excel templates finalized
  - Client onboarding + KYC capture
  - RBAC + audit log
  - Acceptance: onboarding workflow complete with audit trail

  **Sprint 2:**
  - Transaction capture + FX rates
  - Fee engine v1
  - Acceptance: fee calc matches Excel outputs

  **Sprint 3:**
  - Swap execution
  - Card provisioning stub
  - Reconciliation workbook export
  - Acceptance: swaps post double-entry and reconcile

  ---

  ## 15. What I Need From You (Inputs)

  - Jurisdictions and legal entities
  - Currency list (MVP vs scale)
  - Preferred vendors or restrictions
  - Custody model (non-custodial?)
  - Sample CSVs (3–6 recent transactions)
  - Preferred tech stack
  - Expected monthly volumes & peak concurrency
  - Existing regulatory licenses

  ---

  ## Immediate Next Actions (10-item Checklist)

  1) Confirm jurisdictions and legal entities
  2) Confirm custody model and compliance stance
  3) Provide preferred vendor shortlist
  4) Provide sample transactions + client list
  5) Select MVP tech stack
  6) Approve KYC/AML workflow steps
  7) Define fee/commission policy and overrides
  8) Approve data retention policy
  9) Confirm reporting and export formats
  10) Align on MVP launch timeline & budget
