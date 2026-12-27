Attribute VB_Name = "CORE_Config"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Config
'------------------------------------------------------------------------------
' PURPOSE
'   Hold every layout constant the SFT engine depends on: sheet names, the
'   workbook names that locate each table, the column of each input field,
'   the width of each output table, parameter codes, the regulatory
'   reference parameter set, regime, transaction, asset and counterparty
'   codes, the expected column headers, the severity labels written to the
'   Checks sheet and the error numbers raised by the workbook macros.
'
' WHY THIS EXISTS
'   When a sheet layout changes, it changes here and nowhere else.
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Declares Public constants only; the module has no procedures and no
'   executable code.
'
' ERROR POLICY
'   Not applicable. The ERR_ constants declared here are raised by the
'   workbook macros, not by this module.
'
' DEPENDENCIES
'   None beyond the VBA library (vbObjectError in the error numbers). Every
'   other value is a literal.
'
' NOTES
'   Each declarations section opens with a comment on how its constants are
'   used: the sheet layout and the workbook names, the source of the
'   regulatory parameter set, the meaning of each code.
'
' PUBLIC SURFACE
'   None outside this VBA project. The constants are Public for in-project use
'   by CORE_Util, CORE_Engine and M_Main; Option Private Module keeps them
'   off the supported external surface.
'
' STATE OWNERSHIP
'   Constants only; no state.
'
' COMPATIBILITY
'   Excel VBA; no references beyond the defaults.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-27
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' SHEET NAMES
'------------------------------------------------------------------------------
    'Worksheet tab names, as the engine looks them up in ThisWorkbook
    Public Const SH_COVER       As String = "Cover"         'Front page, formulas only (#423)
    Public Const SH_HOME        As String = "Home"          'Start page, formulas only
    Public Const SH_README      As String = "README"        'Read-me; not used by the engine
    Public Const SH_PARAMS      As String = "Params"        'Parameters, haircut, risk-weight and FX tables
    Public Const SH_NS          As String = "NettingSets"   'Netting-set inputs
    Public Const SH_TX          As String = "Transactions"  'Transaction legs
    Public Const SH_RESULTS     As String = "Results"       'One row per netting set, and the totals
    Public Const SH_POSITIONS   As String = "Positions"     'Issues, currencies and single transactions
    Public Const SH_LEGCALC     As String = "LegCalc"       'One row per leg
    Public Const SH_CHECKS      As String = "Checks"        'Errors, warnings, information
    Public Const SH_BANKNS      As String = "BankNettingSets"           'Bank figures per netting set
    Public Const SH_RECON       As String = "Reconciliation"            'Bank netting sets against Results
    Public Const SH_BANKTX      As String = "BankTransactions"          'Bank figures per transaction
    Public Const SH_TXRECON     As String = "TransactionReconciliation" 'Bank transactions against the calculator
    Public Const SH_SUMMARIES   As String = "ReconSummary,Dashboard,Home,Cover" 'Formula-only summaries, in order

'------------------------------------------------------------------------------
' COMMON LAYOUT
'------------------------------------------------------------------------------
    'Every sheet has two narrow margin columns (A:B); rows 1:2 hold the
    'title (K-SFTs in C1, the sheet title in C2). Every table starts in
    'column C and is located through the workbook name of its first header
    'cell, with data from the next row (M_Sheets.TableHeaderRow,
    'TableFirstRow and, for the output tables, OutputFirstRow), so its rows
    'can move. Column numbers in this module (NS_, TX_, RS_ and the others)
    'count from the first table column; M_Sheets.TableCell and TableRange
    'add COL_OFFSET
    Public Const COL_OFFSET     As Long = 2     'Margin columns left of every table

    'The run summary is written to the cell of the workbook name NM_RUNINFO
    'on Results; the other names are the first header cell of each table
    Public Const NM_RUNINFO     As String = "Results_RunInfo"       'Results cell receiving the run summary line

    'The macro notice of the Cover, whose row the macros hide (#423)
    Public Const NM_COVER_NOTICE As String = "Cover_Notice"         'Cover cell of the notice

    'The inputs of the last run (#373): a completed run copies the netting
    'sets, the transactions and the Params block (NM_INPUTS_PARAMS) into
    'hidden columns of Results and writes in NM_INPUTS_ATRUN how many rows
    'of each it copied; the status line NM_RESULTS_STATUS compares every
    'input cell with its copy
    Public Const NM_INPUTS_ATRUN    As String = "Inputs_AtRun"              'Rows copied per block, blank when none
    Public Const NM_ATRUN_NS        As String = "Inputs_AtRun_NettingSets"  'Copy of the NettingSets block
    Public Const NM_ATRUN_TX        As String = "Inputs_AtRun_Transactions" 'Copy of the Transactions block
    Public Const NM_ATRUN_PARAMS    As String = "Inputs_AtRun_Params"       'Copy of the Params block
    Public Const NM_INPUTS_PARAMS   As String = "Inputs_Params"             'Columns of the Params block copied, from row 1
    Public Const NM_RESULTS_STATUS  As String = "Results_Status"            'Status line: current or OUT OF DATE

    Public Const NM_NS_HEADER   As String = "NettingSets_Header"    'NettingSets header cell "NettingSetID"
    Public Const NM_TX_HEADER   As String = "Transactions_Header"   'Transactions header cell "LegID"
    Public Const NM_RS_HEADER   As String = "Results_Header"        'Results header cell "NettingSetID"
    Public Const NM_PS_HEADER   As String = "Positions_Header"      'Positions header cell "NettingSetID"
    Public Const NM_LC_HEADER   As String = "LegCalc_Header"        'LegCalc header cell "LegID"
    Public Const NM_CK_HEADER   As String = "Checks_Header"         'Checks header cell "Severity"
    Public Const NM_BN_HEADER   As String = "BankNettingSets_Header"            'BankNettingSets header cell "NettingSetID"
    Public Const NM_BT_HEADER   As String = "BankTransactions_Header"           'BankTransactions header cell "TransactionID"
    Public Const NM_RC_HEADER   As String = "Reconciliation_Header"             'Reconciliation header cell "NettingSetID"
    Public Const NM_TR_HEADER   As String = "TransactionReconciliation_Header"  'TransactionReconciliation header cell "TransactionID"

'------------------------------------------------------------------------------
' PARAMS SHEET
'------------------------------------------------------------------------------
    'Each parameter is a row with its code under "Code" and its value under
    '"Value", read through the workbook name equal to its code
    '(M_Sheets.GetParam). The top-left cells of NM_HC_TABLE, NM_RW_TABLE
    'and NM_FX_TABLE are the header cells of the three lookup tables, each
    'running down to its first blank key
    Public Const NM_PRM_CODE        As String = "Params_Code"   'Header cell "Code"
    Public Const NM_PRM_VALUE       As String = "Params_Value"  'Header cell "Value"
    Public Const NM_HC_TABLE        As String = "HC_Table"      'Haircut table, from its header
    Public Const NM_RW_TABLE        As String = "RW_Table"      'Risk-weight table, from its header
    Public Const NM_FX_TABLE        As String = "FX_Table"      'FX table, from its header

    'Parameter codes. BD = business days; H10 = haircut for a
    '10-business-day holding period with daily remargining
    Public Const PRM_ASOF           As String = "AsOfDate"                  'Reporting date
    Public Const PRM_REPCCY         As String = "ReportingCcy"              'Reporting currency
    Public Const PRM_REGIME         As String = "Regime"                    'Default regime
    Public Const PRM_DAYSYEAR       As String = "DaysPerYear"               'Days per year, residual maturity
    Public Const PRM_HCBASE         As String = "HaircutBaseBD"             'Holding period of the H10 table, BD
    Public Const PRM_HOLD_REPO      As String = "HoldingRepoBD"             'Minimum holding period, repo-style, BD
    Public Const PRM_HOLD_CMT       As String = "HoldingCapitalMarketBD"    'Minimum holding period, other CMT, BD
    Public Const PRM_HOLD_LARGE     As String = "HoldingLargeBD"            'Holding period, large or illiquid, BD
    Public Const PRM_HFX            As String = "FXHaircut"                 'Currency-mismatch haircut, 10 BD
    Public Const PRM_NONELIG        As String = "NonEligibleHaircut"        'Haircut of non-eligible securities lent, 10 BD
    Public Const PRM_NETW           As String = "NetWeight"                 'Weight of the net exposure
    Public Const PRM_GROSSW         As String = "GrossWeight"               'Weight of the gross exposure
    Public Const PRM_NTHRESH        As String = "IssueCountThreshold"       'Share of the largest issue counted in N
    Public Const PRM_CAPRATIO       As String = "CapitalRatio"              'Own funds requirement per unit of RWA

'------------------------------------------------------------------------------
' REGULATORY PARAMETER SET
'------------------------------------------------------------------------------
    'The values a regulatory run uses, as listed in the methodology: CRE22
    '(effective 1 January 2023) and the consolidated CRR of 26.06.2026,
    'transcribed on 2026-10-24; the QCCP risk weight left it on 2026-10-30,
    'when CCP exposures were put out of scope (#248). Only the haircut table
    'is checked against the registered copies (#197; PROTOTYPE.md). A run
    'whose parameters, haircut table, risk-weight table and risk-weight
    'overrides all agree with this set is REGULATORY and names REF_SET_ID;
    'any difference makes it WHAT-IF (CORE_Engine.ClassifyRun). DaysPerYear
    'is a convention and does not change the class
    Public Const REF_SET_ID         As String = "CRE22-CRR-2026-10-30"  'Identity of the set
    Public Const RUN_REGULATORY     As String = "REGULATORY"            'Every parameter as the set
    Public Const RUN_WHATIF         As String = "WHAT-IF"               'Some parameter differs

    'Reference value of each parameter, with its source
    Public Const REF_HCBASE         As Double = 10      'CRE22.49; CRR Art. 224 Table 1 (10-day column)
    Public Const REF_HOLD_REPO      As Double = 5       'CRE22.57; CRR Art. 224(2)
    Public Const REF_HOLD_CMT       As Double = 10      'CRE22.57; CRR Art. 224(2)(c), 192(3)
    Public Const REF_HOLD_LARGE     As Double = 20      'CRE22.58; CRR Art. 224(2), 285(3)
    Public Const REF_HFX            As Double = 0.08    'CRE22.52; CRR Art. 224 Table 4
    Public Const REF_NONELIG        As Double = 0.3     'CRE22.54; CRR Art. 224(4)
    Public Const REF_NETW           As Double = 0.4     'CRE22.64-22.65; CRR Art. 220(3)
    Public Const REF_GROSSW         As Double = 0.6     'CRE22.64-22.65; CRR Art. 220(3)
    Public Const REF_NTHRESH        As Double = 0.1     'CRE22.65; CRR Art. 220(3)
    Public Const REF_CAPRATIO       As Double = 0.08    'RBC20.1; CRR Art. 92(1)(c); not registered, illustrative (D7)

    'REF_HAIRCUTS and REF_RISKWEIGHTS list each table row as KEY=value,
    'separated by ";"
    Public Const REF_HAIRCUTS       As String = "CASH=0;GOLD=0.2;EQUITY_MAIN=0.2;EQUITY_LISTED=0.3;" & _
        "DEBT_SOV_CQS1_LE1=0.005;DEBT_SOV_CQS1_1TO3=0.02;DEBT_SOV_CQS1_3TO5=0.02;" & _
        "DEBT_SOV_CQS1_5TO10=0.04;DEBT_SOV_CQS1_GT10=0.04;" & _
        "DEBT_OTH_CQS1_LE1=0.01;DEBT_OTH_CQS1_1TO3=0.03;DEBT_OTH_CQS1_3TO5=0.04;" & _
        "DEBT_OTH_CQS1_5TO10=0.06;DEBT_OTH_CQS1_GT10=0.12;" & _
        "DEBT_SEC_CQS1_LE1=0.02;DEBT_SEC_CQS1_1TO3=0.08;DEBT_SEC_CQS1_3TO5=0.08;" & _
        "DEBT_SEC_CQS1_5TO10=0.16;DEBT_SEC_CQS1_GT10=0.16;" & _
        "DEBT_SOV_CQS23_LE1=0.01;DEBT_SOV_CQS23_1TO3=0.03;DEBT_SOV_CQS23_3TO5=0.03;" & _
        "DEBT_SOV_CQS23_5TO10=0.06;DEBT_SOV_CQS23_GT10=0.06;" & _
        "DEBT_OTH_CQS23_LE1=0.02;DEBT_OTH_CQS23_1TO3=0.04;DEBT_OTH_CQS23_3TO5=0.06;" & _
        "DEBT_OTH_CQS23_5TO10=0.12;DEBT_OTH_CQS23_GT10=0.2;" & _
        "DEBT_SEC_CQS23_LE1=0.04;DEBT_SEC_CQS23_1TO3=0.12;DEBT_SEC_CQS23_3TO5=0.12;" & _
        "DEBT_SEC_CQS23_5TO10=0.24;DEBT_SEC_CQS23_GT10=0.24;" & _
        "DEBT_SOV_CQS4_ALL=0.15"    'Reference haircut table, H10 by HC_Key
    Public Const REF_RISKWEIGHTS    As String = "SOV_CQS1=0;SOV_CQS2=0.2;SOV_CQS3=0.5;SOV_CQS4=1;" & _
        "SOV_CQS5=1;SOV_CQS6=1.5;SOV_UNRATED=1;" & _
        "INST_CQS1=0.2;INST_CQS2=0.3;INST_CQS3=0.5;INST_CQS4=1;INST_CQS5=1;INST_CQS6=1.5;" & _
        "INST_ST_CQS1=0.2;INST_ST_CQS2=0.2;INST_ST_CQS3=0.2;INST_ST_CQS4=0.5;INST_ST_CQS5=0.5;" & _
        "INST_ST_CQS6=1.5;" & _
        "INST_SCRA_A=0.4;INST_SCRA_A_ENH=0.3;INST_SCRA_B=0.75;INST_SCRA_C=1.5;" & _
        "INST_ST_SCRA_A=0.2;INST_ST_SCRA_A_ENH=0.2;INST_ST_SCRA_B=0.5;INST_ST_SCRA_C=1.5;" & _
        "CORP_CQS1=0.2;CORP_CQS2=0.5;CORP_CQS3=0.75;CORP_CQS4=1;CORP_CQS5=1.5;CORP_CQS6=1.5;" & _
        "CORP_UNRATED=1"    'Reference risk-weight table, weight by RW_Key

'------------------------------------------------------------------------------
' REGIMES
'------------------------------------------------------------------------------
    'Regime codes. CRR is the only supported regime (D1; the support matrix,
    '#248): a BCBS value on Params, on a netting set or in a table row is
    'refused, and a table row applies to BOTH or CRR. RG_BCBS stays so that
    'the refusal can name it
    Public Const RG_BCBS        As String = "BCBS"  'Basel framework: refused
    Public Const RG_CRR         As String = "CRR"   'EU Capital Requirements Regulation
    Public Const RG_BOTH        As String = "BOTH"  'Table row valid in every regime
    Public Const FIRST_ASOF     As Double = 45658#  'Earliest reporting date, 2025-01-01 (D2: CRR3 applies)

'------------------------------------------------------------------------------
' TRANSACTION CODES
'------------------------------------------------------------------------------
    'Transaction types. The first four are repo-style transactions, the
    'last an other capital-market-driven transaction [CRE22.56-22.57; CRR
    'Art. 224(2)(b)-(c), 192(3)]. Secured lending is out of scope
    Public Const TT_REPO            As String = "REPO"          'Securities sold under repurchase, cash received
    Public Const TT_REVREPO         As String = "REVREPO"       'Cash lent, securities bought under resale
    Public Const TT_SECLEND         As String = "SECLEND"       'Securities lent against collateral
    Public Const TT_SECBORROW       As String = "SECBORROW"     'Securities borrowed against collateral posted
    Public Const TT_MARGINLEND      As String = "MARGINLEND"    'Margin lending against securities

    'Side of a leg: what the bank gives (E) or receives (C)
    Public Const SD_LENT            As String = "LENT"      'Lent, sold or posted by the bank: E
    Public Const SD_RECEIVED        As String = "RECEIVED"  'Borrowed, bought or held by the bank: C

    'Asset types of a leg
    Public Const AT_CASH            As String = "CASH"      'Cash
    Public Const AT_DEBT            As String = "DEBT"      'Debt security
    Public Const AT_EQUITY          As String = "EQUITY"    'Equity or convertible bond
    Public Const AT_GOLD            As String = "GOLD"      'Gold bullion
    Public Const AT_FUND            As String = "FUND"      'Unit of a fund (CIU / UCITS)
    Public Const AT_OTHER           As String = "OTHER"     'Any other asset: not eligible

    'Issuer types of a debt security, and the haircut-table category each
    'maps to: SOV to SOV, INST and CORP to OTH, SEC to SEC
    Public Const IS_SOV             As String = "SOV"   'Central government or central bank
    Public Const IS_INST            As String = "INST"  'Institution
    Public Const IS_CORP            As String = "CORP"  'Corporate and other issuers
    Public Const IS_SEC             As String = "SEC"   'Securitisation position

    'Equity listing
    Public Const EL_MAIN            As String = "MAIN"      'In a main index
    Public Const EL_LISTED          As String = "LISTED"    'Listed on a recognised exchange
    Public Const EL_OTHER           As String = "OTHER"     'Neither: not eligible

    'Months of original maturity within which a transaction is short-term
    'for the institution risk weights [CRE20.19, CRE20.21, not registered;
    'CRR Art. 120(2); Art. 121(3)(a), not registered; illustrative (D7)]
    Public Const SHORT_TERM_MONTHS  As Long = 3     'Short-term limit, months

'------------------------------------------------------------------------------
' COUNTERPARTY CODES
'------------------------------------------------------------------------------
    'Exposure class of the counterparty, the first part of a risk-weight key
    Public Const CC_SOV         As String = "SOV"   'Central government or central bank
    Public Const CC_INST        As String = "INST"  'Institution
    Public Const CC_CORP        As String = "CORP"  'Corporate
    Public Const CC_QCCP        As String = "QCCP"  'Qualifying CCP: refused, CCPs are out of scope

    'SCRA grades of an unrated institution; A_ENH is grade A with a CET1
    'ratio of at least 14% and a leverage ratio of at least 5%
    Public Const SCRA_GRADES    As String = "A A_ENH B C"   'Valid grades, separated by spaces

'------------------------------------------------------------------------------
' LEG AND POSITION STATUS
'------------------------------------------------------------------------------
    'Status of a leg
    Public Const LS_OK              As String = "OK"                'Leg used
    Public Const LS_EXCLUDED        As String = "EXCLUDED"          'Leg or its transaction rejected
    Public Const LS_NOTRECOG        As String = "NOT RECOGNISED"    'Non-eligible collateral received

    'Kind of a position
    Public Const PK_ISSUE           As String = "ISSUE"         'Positions: one security issue
    Public Const PK_CURRENCY        As String = "CURRENCY"      'Positions: one currency
    Public Const PK_TRANSACTION     As String = "TRANSACTION"   'Positions: one transaction without netting

'------------------------------------------------------------------------------
' PARAMS TABLE HEADERS
'------------------------------------------------------------------------------
    'Column positions and header texts of each lookup table, from the
    'top-left cell of its workbook name
    Public Const HC_KEY             As Long = 1     'Haircut key
    Public Const HC_H10             As Long = 6     'Haircut H10, decimal
    Public Const HC_REGIMES         As Long = 7     'BOTH or CRR
    Public Const RW_KEY             As Long = 1     'Risk-weight key
    Public Const RW_WEIGHT          As Long = 4     'Risk weight, decimal
    Public Const RW_REGIMES         As Long = 5     'BOTH or CRR

    'Expected header texts, separated by "|"
    Public Const HC_HEADERS         As String = "HC_Key|Asset type|Issuer category|Credit quality|" & _
        "Residual maturity|Haircut H10|Regimes"     'Haircut table headers
    Public Const RW_HEADERS         As String = "RW_Key|Exposure class|Grade|Risk weight|Regimes"   'Risk-weight table headers
    Public Const FX_HEADERS         As String = "Currency Code||Units of ccy per 1 unit of reporting ccy"   'FX table headers

    'The rate header of the FX table before the market quote (#397): a workbook
    'that still has it gets a note to invert every rate and rename the header
    Public Const FX_HEADER_BEFORE_MARKET    As String = "Units of reporting ccy per 1 unit"     'Old rate header

    'Download prices (#397): the source chosen beside the button on Params, the
    'hidden cells that keep the date, the source and the fingerprint of the
    'rates it wrote, and the hidden scratch column of the price formulas, 41
    'columns right of the code column C (AR). The ECB answers over HTTPS with
    'the euro reference rates of the last ECB_LOOKBACK_DAYS days
    Public Const NM_FX_SOURCE       As String = "FX_Source"             'The source Download prices uses
    Public Const NM_FX_PRICE_DATE   As String = "FX_PriceDate"          'Hidden cell: the date of the rates downloaded
    Public Const NM_FX_PRICE_SRC    As String = "FX_PriceSource"        'Hidden cell: the source of those rates
    Public Const NM_FX_PRICE_FP     As String = "FX_PriceFingerprint"   'Hidden cell: the FX table as downloaded
    Public Const FX_COL_RATE        As Long = 2                         'Rate column, right of the code column
    Public Const FX_COL_PRICE       As Long = 41                        'Scratch column AR, right of the code column
    Public Const FX_SOURCE_CLOSING  As String = "Closing price"         'Source: STOCKHISTORY closing price
    Public Const FX_SOURCE_ECB      As String = "ECB reference rate"    'Source: ECB euro reference rate
    Public Const FX_SOURCE_MANUAL   As String = "Manual"                'Rates typed or edited by hand
    Public Const FX_FP_FORMAT       As String = "FX1"                   'Version of the FX table fingerprint
    Public Const PRICE_WAIT_SECONDS As Long = 30                        'Longest wait for the prices, seconds
    Public Const ECB_LOOKBACK_DAYS  As Long = 7                         'Days before the reporting date searched

    'The daily euro reference rates of the ECB data portal, asked over HTTPS
    Public Const ECB_EXR_URL        As String = "https://data-api.ecb.europa.eu/service/data/EXR/D."   'ECB data portal

    'Header texts of the two parameter columns
    Public Const PRM_CODE_HEADER    As String = "Code"      'Params header of the code column
    Public Const PRM_VALUE_HEADER   As String = "Value"     'Params header of the value column

'------------------------------------------------------------------------------
' NETTINGSETS INPUT COLUMNS
'------------------------------------------------------------------------------
    'Column number of each field on the NettingSets sheet
    Public Const NS_ID          As Long = 1     'Netting-set ID
    Public Const NS_CPTY        As Long = 2     'Counterparty
    Public Const NS_MNA         As Long = 3     'Eligible master netting agreement (Y/N)
    Public Const NS_SETTLE      As Long = 4     'Settlement currency; blank: reporting currency
    Public Const NS_CLASS       As Long = 5     'Counterparty class: SOV, INST or CORP
    Public Const NS_CQS         As Long = 6     'Counterparty credit quality step 1-6; blank: unrated
    Public Const NS_SCRA        As Long = 7     'SCRA grade of an unrated institution
    Public Const NS_FREQ        As Long = 8     'Remargining frequency N_R, business days
    Public Const NS_LARGE       As Long = 9     'Over 5,000 trades or illiquid collateral (Y/N)
    Public Const NS_DISPUTE     As Long = 10    'Margin disputes (Y/N)
    Public Const NS_HOLDOVR     As Long = 11    'Holding period override, business days
    Public Const NS_ZEROHC      As Long = 12    '0% haircut conditions met (Y/N)
    Public Const NS_RWOVR       As Long = 13    'Risk weight override, decimal
    Public Const NS_REGIME      As Long = 14    'Regime override; blank uses Params
    Public Const NS_NCOLS       As Long = 14    'Number of input columns

    'Expected header texts, separated by "|"
    Public Const NS_HEADERS     As String = "NettingSetID|Counterparty|" & _
        "Eligible master netting agreement (Y/N)|Settlement ccy (blank = reporting)|" & _
        "Counterparty class (SOV / INST / CORP)|Counterparty CQS (1-6, blank = unrated)|" & _
        "SCRA grade (A / A_ENH / B / C)|Remargin frequency N_R (BD)|" & _
        ">5,000 trades or illiquid collateral (Y/N)|Margin disputes (Y/N)|" & _
        "Holding period override (BD)|0% haircut conditions met (Y/N)|Risk weight override|" & _
        "Regime override (blank = Params)"  'NettingSets headers

'------------------------------------------------------------------------------
' TRANSACTIONS INPUT COLUMNS
'------------------------------------------------------------------------------
    'Column number of each field on the Transactions sheet. Each row is a
    'leg: cash or one security issue given (LENT) or received (RECEIVED).
    'Legs sharing a Transaction ID form one transaction and must agree on
    'its netting set, type, start and maturity dates
    Public Const TX_LEG         As Long = 1     'Leg ID, unique
    Public Const TX_ID          As Long = 2     'Transaction ID
    Public Const TX_NS          As Long = 3     'Netting-set ID
    Public Const TX_TYPE        As Long = 4     'Transaction type: REPO, REVREPO, SECLEND, SECBORROW, MARGINLEND
    Public Const TX_START       As Long = 5     'Start (trade) date
    Public Const TX_MAT         As Long = 6     'Maturity date; blank: open
    Public Const TX_SIDE        As Long = 7     'LENT or RECEIVED
    Public Const TX_ASSET       As Long = 8     'Asset type
    Public Const TX_ISSUE       As Long = 9     'Issue ID: ISIN or internal code; blank for cash
    Public Const TX_ISSUER      As Long = 10    'Issuer type of a debt security
    Public Const TX_CQS         As Long = 11    'Credit quality step of the issue, 1-6; blank: unrated
    Public Const TX_SECMAT      As Long = 12    'Maturity date of a debt security
    Public Const TX_LISTING     As Long = 13    'Equity listing: MAIN, LISTED or OTHER
    Public Const TX_FUNDH       As Long = 14    'Fund haircut H10, decimal
    Public Const TX_MV          As Long = 15    'Market value, in the leg currency
    Public Const TX_CCY         As Long = 16    'Currency of the leg
    Public Const TX_COMMENT     As Long = 17    'Free-text comment, not read
    Public Const TX_NCOLS       As Long = 17    'Number of input columns

    'Expected header texts, separated by "|"
    Public Const TX_HEADERS     As String = "LegID|TransactionID|NettingSetID|" & _
        "Transaction type|Start date|Maturity date (blank = open)|Side (LENT / RECEIVED)|" & _
        "Asset type|Issue ID|Issuer type (SOV / INST / CORP / SEC)|Issue CQS (1-6, blank = unrated)|" & _
        "Security maturity date|Equity listing (MAIN / LISTED / OTHER)|Fund haircut H10|" & _
        "Market value|Currency|"    'Transactions headers

'------------------------------------------------------------------------------
' OUTPUT TABLE COLUMNS
'------------------------------------------------------------------------------
    'Number of columns the engine clears and writes on each output sheet,
    'and the position of the main Results columns (ResultsRows fills them
    'by literal index; no procedure reads these constants)
    Public Const RS_NCOLS       As Long = 24    'Results
    Public Const RS_ID          As Long = 1     'Results: NettingSetID, or TOTAL CRR
    Public Const RS_REGIME      As Long = 3     'Results: BCBS or CRR
    Public Const RS_ESTAR       As Long = 18    'Results: E*, the exposure value
    Public Const RS_RWA         As Long = 22    'Results: risk-weighted exposure amount
    Public Const RS_OWNFUNDS    As Long = 23    'Results: own funds requirement
    Public Const RS_STATUS      As Long = 24    'Results: status; on a TOTAL row, the VALID and withheld count
    Public Const PS_NCOLS       As Long = 18    'Positions
    Public Const LC_NCOLS       As Long = 20    'LegCalc
    Public Const CK_NCOLS       As Long = 8     'Checks
    Public Const CK_CODE        As Long = 6     'Checks: the stable code of the rule (#373)
    Public Const CK_FIELD       As Long = 7     'Checks: the input column or parameter concerned
    Public Const CK_ORIGIN      As Long = 8     'Checks: the procedure that raised the line

'------------------------------------------------------------------------------
' RECONCILIATION
'------------------------------------------------------------------------------
    'The bank sheets hold figures supplied from outside, compared after each
    'completed run with Results (per netting set) and with LegCalc and
    'Positions (per transaction) by CORE_Reconcile. Each bank sheet carries
    'its own amount scale and tolerances in three named input cells above
    'its table; a figure matches when its difference is within the absolute
    'or the relative tolerance
    Public Const NM_BN_SCALE    As String = "BankNS_Scale"      'Units per bank amount, netting sets
    Public Const NM_BN_ABSTOL   As String = "BankNS_AbsTol"     'Absolute tolerance, netting sets
    Public Const NM_BN_RELTOL   As String = "BankNS_RelTol"     'Relative tolerance, netting sets
    Public Const NM_BT_SCALE    As String = "BankTX_Scale"      'Units per bank amount, transactions
    Public Const NM_BT_ABSTOL   As String = "BankTX_AbsTol"     'Absolute tolerance, transactions
    Public Const NM_BT_RELTOL   As String = "BankTX_RelTol"     'Relative tolerance, transactions

    'Cells of each reconciliation sheet the macro writes besides its table:
    'the line describing the last reconciliation and the number of rows,
    'which the ReconSummary formulas read to size their ranges
    Public Const NM_RC_INFO     As String = "Reconciliation_RunInfo"            'Reconciliation summary line
    Public Const NM_RC_ROWS     As String = "Reconciliation_Rows"               'Reconciliation row count
    Public Const NM_TR_INFO     As String = "TransactionReconciliation_RunInfo" 'TransactionReconciliation summary line
    Public Const NM_TR_ROWS     As String = "TransactionReconciliation_Rows"    'TransactionReconciliation row count

    'BankNettingSets columns: the ID, the nine figures in the order of
    'Results columns 10 to 18, then a comment that is not read
    Public Const BN_ID          As Long = 1     'NettingSetID
    Public Const BN_FIRST       As Long = 2     'First figure: Sum E (lent)
    Public Const BN_COMMENT     As Long = 11    'Comment, not read
    Public Const BN_NCOLS       As Long = 11    'Number of columns
    Public Const BN_HEADERS     As String = "NettingSetID|Sum E (lent)|Sum C (received)|Net exposure|" & _
        "Gross exposure|N (issues)|0.4 x net|0.6 x gross / sqrt(N)|FX term|E* (EAD)|Comment"  'BankNettingSets headers

    'BankTransactions columns: the IDs, the five figures in the order of
    'Positions columns 8, 9, 16, 17 and 18, then a comment that is not read
    Public Const BT_ID          As Long = 1     'TransactionID
    Public Const BT_NS          As Long = 2     'NettingSetID; blank: not checked
    Public Const BT_FIRST       As Long = 3     'First figure: Lent / posted (E)
    Public Const BT_COMMENT     As Long = 8     'Comment, not read
    Public Const BT_NCOLS       As Long = 8     'Number of columns
    Public Const BT_HEADERS     As String = "TransactionID|NettingSetID|Lent / posted (E)|" & _
        "Received / held (C)|E x (1 + H)|C x (1 - H - Hfx)|E* (transaction)|Comment"    'BankTransactions headers

    'Bank files (CORE_BankFile, docs/methodology/BANK_FILES.md): besides
    'its header on the sheet, each column of a bank sheet is named in a file
    'by any of its aliases, listed in the column order of the sheet, ";"
    'between columns and "|" between the aliases of one column. Headers are
    'compared in lower case with only their letters and digits
    Public Const BN_FILE_ALIASES    As String = "netting_set_id|ns_id;sum_e;sum_c;net_exposure|net;" & _
        "gross_exposure|gross;n|issues;net_term;gross_term;fx_term;e_star|ead;comment"   'BankNettingSets aliases
    Public Const BT_FILE_ALIASES    As String = "transaction_id|tx_id;netting_set_id|ns_id;e|lent;c|received;" & _
        "e_adjusted;c_adjusted;e_star;comment"                                          'BankTransactions aliases

    'Cell of each bank sheet that says what the last file load did: the
    'file name, the rows read, loaded and rejected. Unlocked: the user can
    'clear it
    Public Const NM_BN_LOADINFO As String = "BankNS_LoadInfo"   'BankNettingSets, last load
    Public Const NM_BT_LOADINFO As String = "BankTX_LoadInfo"   'BankTransactions, last load

    'Columns of both reconciliation sheets. The third column is the MNA flag
    'of a netting set on Reconciliation, and the calculator's netting set
    'of a transaction on TransactionReconciliation
    Public Const RC_ID          As Long = 1     'NettingSetID or TransactionID
    Public Const RC_BANKROW     As Long = 2     'Sheet row of the bank figure
    Public Const RC_CONTEXT     As Long = 3     'MNA, or the netting set of a transaction
    Public Const RC_STATUS      As Long = 4     'Calculator status
    Public Const RC_MEASURE     As Long = 5     'Figure compared
    Public Const RC_BANK        As Long = 6     'Bank figure, in units for an amount
    Public Const RC_CALC        As Long = 7     'Calculator figure
    Public Const RC_DIFF        As Long = 8     'Absolute difference
    Public Const RC_REL         As Long = 9     'Relative difference, calculator less bank over |bank|
    Public Const RC_RESULT      As Long = 10    'Result class
    Public Const RC_NOTE        As Long = 11    'Why, when the result is not MATCH or DIFFERENCE
    Public Const RC_NCOLS       As Long = 11    'Number of columns

    'Result classes; each compared figure, or each reason an item is not
    'compared, gets exactly one
    Public Const RES_MATCH      As String = "MATCH"                     'Within a tolerance
    Public Const RES_DIFF       As String = "DIFFERENCE"                'Outside both tolerances
    Public Const RES_NOTINBANK  As String = "NOT IN BANK FILE"          'Calculator item with no bank row
    Public Const RES_MISSING    As String = "MISSING IN CALCULATOR"     'Bank item the calculator does not have
    Public Const RES_DUPLICATE  As String = "DUPLICATE"                 'ID on more than one bank row
    Public Const RES_WITHHELD   As String = "WITHHELD"                  'Netting set not VALID on Results
    Public Const RES_EXCLUDED   As String = "EXCLUDED"                  'Transaction whose legs are all excluded
    Public Const RES_INVALID    As String = "INVALID INPUT"             'Unusable bank row or figure
    Public Const RES_NA         As String = "NOT APPLICABLE"            'The calculator has no such figure

'------------------------------------------------------------------------------
' ERROR NUMBERS
'------------------------------------------------------------------------------
    'Errors raised by the workbook macros, in the project range
    'vbObjectError + 2048 to + 4095
    Public Const ERR_RUN_ACTIVE         As Long = vbObjectError + 2049  'An operation is already running
    Public Const ERR_CLEANUP_FAILED     As Long = vbObjectError + 2050  'Excel settings were not restored
    Public Const ERR_CHECKS_WRITE       As Long = vbObjectError + 2053  'Checks sheet could not be written
    Public Const ERR_FORMULA_DOMAIN     As Long = vbObjectError + 2055  'SFT_* function rejected engine inputs
    Public Const ERR_RECALC_PENDING     As Long = vbObjectError + 2056  'Inputs not recalculated before a run
    Public Const ERR_OUTPUT_LAYOUT      As Long = vbObjectError + 2058  'Output table header name missing
    Public Const ERR_INJECTED_FAULT     As Long = vbObjectError + 2059  'Test seam: a fault injected on purpose

'------------------------------------------------------------------------------
' SEVERITY LABELS
'------------------------------------------------------------------------------
    'Severity written in the first column of the Checks sheet
    Public Const SEV_ERROR  As String = "ERROR"     'Input rejected or run stopped
    Public Const SEV_WARN   As String = "WARNING"   'Input accepted with an assumption
    Public Const SEV_INFO   As String = "INFO"      'Information only
