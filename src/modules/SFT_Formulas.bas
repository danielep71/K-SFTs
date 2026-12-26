Attribute VB_Name = "SFT_Formulas"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: SFT_Formulas
'------------------------------------------------------------------------------
' PURPOSE
'   Provide the building blocks of the exposure value of securities
'   financing transactions (SFTs) under the financial collateral
'   comprehensive method, with supervisory haircuts, as worksheet functions
'
' WHY THIS EXISTS
'   The public facade of CORE_Formulas: the functions can be entered in
'   worksheet cells, so every intermediate figure of the engine can be
'   checked independently with the same calculation (#249)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - haircuts: the holding period (SFT_HoldingPeriod) and the haircut
'       scaled to it (SFT_ScaledHaircut)
'     - exposure value: one transaction (SFT_ExposureSingle) and a netting
'       set (SFT_NetExposure, SFT_GrossExposure, SFT_IssueCount,
'       SFT_ExposureNetted)
'     - capital: the own funds requirement (SFT_CapitalRequirement)
'     - a private helper that reads a range as its values (CellValues)
'   Each function delegates to the function of CORE_Formulas with the same
'   name without the SFT_ prefix.
'
' ERROR POLICY
'   Each function checks the domain of its inputs, stated in its INPUTS
'   section, and returns a worksheet error value instead of raising or
'   returning a misleading number: #NUM! for a number outside its domain,
'   #VALUE! for a value that is not a number where one is needed, #REF! for
'   ranges of different sizes, and the error itself for an error value in a
'   range. A VBA caller receives the same error value in the Variant result
'   and tests it with IsError. An overflow beyond the range of a Double
'   also gives #NUM!. A Boolean is not a number: TRUE or FALSE in a range
'   gives #VALUE!. The calculation and these checks are those of
'   CORE_Formulas.
'
' DEPENDENCIES
'   CORE_Formulas; Range.Value (late bound) and the Excel error constant
'   xlErrNum; no WorksheetFunction, so results do not depend on the Excel
'   version or the locale.
'
' NOTES
'   This module is public (no Option Private Module): its functions are
'   available to worksheet cells.
'
' PUBLIC SURFACE
'   The eight SFT_* functions, listed in docs/PUBLIC_API.txt. Their names,
'   arguments, defaults and results are a contract: changing one is a public
'   API change.
'
' STATE OWNERSHIP
'   Stateless. Results depend only on the arguments.
'
' REFERENCE
'   BCBS CRE22 (paragraph numbers in brackets); EU CRR Art. 220, 223, 224,
'   226; risk weights (illustrative) per CRE20 and CRR Part Three Title II
'   Chapter 2, not registered.
'
' COMPATIBILITY
'   Excel VBA; no references beyond the defaults.
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------


'
'------------------------------------------------------------------------------
'
'                                   HAIRCUTS
'
'------------------------------------------------------------------------------
'

Public Function SFT_HoldingPeriod( _
    ByVal MinimumBD As Double, _
    Optional ByVal LargeOrIlliquid As Boolean = False, _
    Optional ByVal Disputes As Boolean = False, _
    Optional ByVal OverrideBD As Double = 0#, _
    Optional ByVal LargeBD As Double = 20#) _
    As Variant
'
'------------------------------------------------------------------------------
'                            RESOLVE HOLDING PERIOD
'------------------------------------------------------------------------------
' PURPOSE
'   Holding period T_M of a transaction or netting set, in business days:
'     T = MinimumBD, at least LargeBD when LargeOrIlliquid,
'     at least OverrideBD when one is given, then doubled for Disputes.
'
' WHY THIS EXISTS
'   The worksheet function of CORE_Formulas.HoldingPeriod: the public
'   contract listed in docs/PUBLIC_API.txt, kept in the facade (#249)
'
' INPUTS
'   MinimumBD
'     Minimum holding period of the transaction type, business days, 1 or
'     more: 5 for repo-style transactions, 10 for other
'     capital-market-driven transactions; the longest when a netting set
'     holds both.
'
'   LargeOrIlliquid
'     True for a netting set with more than 5,000 transactions in the
'     previous quarter or with illiquid collateral.
'
'   Disputes
'     True after more than two margin-call disputes in the previous two
'     quarters lasting longer than the margin period of risk estimate.
'
'   OverrideBD
'     A longer holding period required by the supervisor or the bank,
'     business days, 0 or more; 0 for none. It never shortens T.
'
'   LargeBD
'     The holding period for LargeOrIlliquid, 1 or more; 20 by default.
'
' RETURNS
'   T_M in business days; #NUM! for an input outside its domain or a
'   doubling beyond the range of a Double.
'
' BEHAVIOR
'   Returns CORE_Formulas.HoldingPeriod for the same arguments
'
' ERROR POLICY
'   Never raises: returns the error value of CORE_Formulas.HoldingPeriod
'
' DEPENDENCIES
'   CORE_Formulas.HoldingPeriod
'
' NOTES
'   None
'
' REFERENCE
'   CRE22.57-22.58; CRR Art. 192(3), 224(2), Art. 285(3)-(4). The longest
'   minimum for a netting set holding both types is in CRE22.58 only.
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "SFT_Formulas.SFT_HoldingPeriod"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Delegate to the core
        SFT_HoldingPeriod = CORE_Formulas.HoldingPeriod( _
            MinimumBD, LargeOrIlliquid, Disputes, OverrideBD, _
            LargeBD)

End Function

Public Function SFT_ScaledHaircut( _
    ByVal H10 As Double, _
    ByVal HoldingBD As Double, _
    Optional ByVal RemarginBD As Double = 1#, _
    Optional ByVal BaseBD As Double = 10#) _
    As Variant
'
'------------------------------------------------------------------------------
'                          SCALE SUPERVISORY HAIRCUT
'------------------------------------------------------------------------------
' PURPOSE
'   Haircut for the holding period and remargining frequency of the
'   transaction, from the supervisory haircut of the table:
'     H = H10 * sqrt((N_R + T_M - 1) / BaseBD)
'
' WHY THIS EXISTS
'   The worksheet function of CORE_Formulas.ScaledHaircut: the public
'   contract listed in docs/PUBLIC_API.txt, kept in the facade (#249)
'
' INPUTS
'   H10
'     Supervisory haircut for BaseBD business days with daily remargining,
'     decimal, 0 to 1.
'
'   HoldingBD
'     Holding period T_M, business days, 1 or more.
'
'   RemarginBD
'     Business days N_R between remargining (or revaluation), 1 or more; 1
'     (daily) by default.
'
'   BaseBD
'     Holding period of the table, business days, above 0; 10 by default.
'
' RETURNS
'   The scaled haircut, decimal; #NUM! for an input outside its domain or an
'   overflow.
'
' BEHAVIOR
'   Returns CORE_Formulas.ScaledHaircut for the same arguments
'
' ERROR POLICY
'   Never raises: returns the error value of CORE_Formulas.ScaledHaircut
'
' DEPENDENCIES
'   CORE_Formulas.ScaledHaircut
'
' NOTES
'   None
'
' REFERENCE
'   CRE22.59; CRR Art. 226, which gives the same figure, to the tables'
'   rounding, from the column of Art. 224 Table 1 for the liquidation
'   period, since that column is H10 scaled by sqrt(T_M / 10). The CRR has
'   columns for 5, 10 and 20 days only; other periods extend the formula.
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "SFT_Formulas.SFT_ScaledHaircut"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Delegate to the core
        SFT_ScaledHaircut = CORE_Formulas.ScaledHaircut(H10, HoldingBD, RemarginBD, BaseBD)

End Function

'
'------------------------------------------------------------------------------
'
'                               EXPOSURE VALUE
'
'------------------------------------------------------------------------------
'

Public Function SFT_ExposureSingle( _
    ByVal E As Double, _
    ByVal He As Double, _
    ByVal C As Double, _
    ByVal Hc As Double, _
    Optional ByVal Hfx As Double = 0#) _
    As Variant
'
'------------------------------------------------------------------------------
'                     COMPUTE EXPOSURE OF ONE TRANSACTION
'------------------------------------------------------------------------------
' PURPOSE
'   Fully adjusted exposure value of one collateralised transaction:
'     E* = max(0, E * (1 + He) - C * (1 - Hc - Hfx))
'
' WHY THIS EXISTS
'   The worksheet function of CORE_Formulas.ExposureSingle: the public
'   contract listed in docs/PUBLIC_API.txt, kept in the facade (#249)
'
' INPUTS
'   E
'     Current value of what the bank lent, sold or posted, 0 or more.
'
'   He
'     Haircut of the exposure, scaled, 0 or more; for several items, the
'     value-weighted average of their haircuts [CRE22.55].
'
'   C
'     Current value of the collateral received, 0 or more.
'
'   Hc
'     Haircut of the collateral, scaled, 0 or more.
'
'   Hfx
'     Currency-mismatch haircut, scaled, 0 or more; 0 when the collateral
'     is in the currency of the exposure.
'
' RETURNS
'   E*, in the unit of E and C; #NUM! for an input outside its domain or
'   an overflow.
'
' BEHAVIOR
'   Returns CORE_Formulas.ExposureSingle for the same arguments
'
' ERROR POLICY
'   Never raises: returns the error value of CORE_Formulas.ExposureSingle
'
' DEPENDENCIES
'   CORE_Formulas.ExposureSingle
'
' NOTES
'   None
'
' REFERENCE
'   CRE22.46; CRR Art. 223(2), (3), (5).
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "SFT_Formulas.SFT_ExposureSingle"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Delegate to the core
        SFT_ExposureSingle = CORE_Formulas.ExposureSingle(E, He, C, Hc, Hfx)

End Function

Public Function SFT_NetExposure( _
    ByVal Es As Variant, _
    ByVal Hs As Variant) _
    As Variant
'
'------------------------------------------------------------------------------
'                    COMPUTE NET EXPOSURE OF A NETTING SET
'------------------------------------------------------------------------------
' PURPOSE
'   Net exposure of a netting set, the systematic component:
'     net = | sum over issues s of E_s * H_s |
'
' WHY THIS EXISTS
'   The worksheet function of CORE_Formulas.NetExposure: the public
'   contract listed in docs/PUBLIC_API.txt, kept in the facade (#249)
'
' INPUTS
'   Es
'     Range or array of the net position in each security issue, lent or
'     posted less borrowed or received, any sign.
'
'   Hs
'     Range or array of the scaled haircut of each issue, in the same order
'     and of the same size, 0 or more. Blank cells count as 0.
'
' RETURNS
'   The net exposure; #REF! for ranges of different sizes, #VALUE! for
'   text or a Boolean, #NUM! for a negative haircut, an overflow or an
'   empty array, or the first error value found.
'
' BEHAVIOR
'   Reads Es and Hs as their values when a range is given (CellValues)
'   and returns CORE_Formulas.NetExposure
'
' ERROR POLICY
'   Never raises: returns the error value of CORE_Formulas.NetExposure, and
'   #NUM! for an error while reading a range
'
' DEPENDENCIES
'   CORE_Formulas.NetExposure; CellValues; Excel error constant xlErrNum
'
' NOTES
'   None
'
' REFERENCE
'   CRE22.64-22.65; CRR Art. 220(3).
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "SFT_Formulas.SFT_NetExposure"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Turn an error while reading a range into #NUM!
        On Error GoTo Failed

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Delegate to the core, with the values of a range argument
        SFT_NetExposure = CORE_Formulas.NetExposure(CellValues(Es), CellValues(Hs))

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Return #NUM! for an error while reading a range
        SFT_NetExposure = CVErr(xlErrNum)

End Function

Public Function SFT_GrossExposure( _
    ByVal Es As Variant, _
    ByVal Hs As Variant) _
    As Variant
'
'------------------------------------------------------------------------------
'                   COMPUTE GROSS EXPOSURE OF A NETTING SET
'------------------------------------------------------------------------------
' PURPOSE
'   Gross exposure of a netting set, the idiosyncratic component:
'     gross = sum over issues s of |E_s| * H_s
'
' WHY THIS EXISTS
'   The worksheet function of CORE_Formulas.GrossExposure: the public
'   contract listed in docs/PUBLIC_API.txt, kept in the facade (#249)
'
' INPUTS
'   Es
'     As SFT_NetExposure.
'
'   Hs
'     As SFT_NetExposure.
'
' RETURNS
'   The gross exposure; the errors of SFT_NetExposure.
'
' BEHAVIOR
'   Reads Es and Hs as their values when a range is given (CellValues)
'   and returns CORE_Formulas.GrossExposure
'
' ERROR POLICY
'   Never raises: returns the error value of CORE_Formulas.GrossExposure, and
'   #NUM! for an error while reading a range
'
' DEPENDENCIES
'   CORE_Formulas.GrossExposure; CellValues; Excel error constant xlErrNum
'
' NOTES
'   None
'
' REFERENCE
'   CRE22.64-22.65; CRR Art. 220(3).
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "SFT_Formulas.SFT_GrossExposure"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Turn an error while reading a range into #NUM!
        On Error GoTo Failed

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Delegate to the core, with the values of a range argument
        SFT_GrossExposure = CORE_Formulas.GrossExposure(CellValues(Es), CellValues(Hs))

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Return #NUM! for an error while reading a range
        SFT_GrossExposure = CVErr(xlErrNum)

End Function

Public Function SFT_IssueCount( _
    ByVal Es As Variant, _
    Optional ByVal Threshold As Double = 0.1) _
    As Variant
'
'------------------------------------------------------------------------------
'                    COUNT SECURITY ISSUES OF A NETTING SET
'------------------------------------------------------------------------------
' PURPOSE
'   Number N of security issues in a netting set that count in the gross
'   term: an issue counts when its net position is not 0 and at least
'   Threshold times the largest absolute net position of the netting set.
'
' WHY THIS EXISTS
'   The worksheet function of CORE_Formulas.IssueCount: the public
'   contract listed in docs/PUBLIC_API.txt, kept in the facade (#249)
'
' INPUTS
'   Es
'     Range or array of the net position in each security issue, any sign;
'     cash positions are not passed. Blank cells count as 0.
'
'   Threshold
'     Share of the largest position, 0 to 1; 0.1 (one tenth) by default.
'
' RETURNS
'   N, 0 when every position is 0; #NUM! for a threshold outside its
'   domain or an empty array, #VALUE! for text or a Boolean, or the first
'   error value found.
'
' BEHAVIOR
'   Reads Es as its values when a range is given (CellValues)
'   and returns CORE_Formulas.IssueCount
'
' ERROR POLICY
'   Never raises: returns the error value of CORE_Formulas.IssueCount, and
'   #NUM! for an error while reading a range
'
' DEPENDENCIES
'   CORE_Formulas.IssueCount; CellValues; Excel error constant xlErrNum
'
' NOTES
'   None
'
' REFERENCE
'   CRE22.65; CRR Art. 220(3).
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "SFT_Formulas.SFT_IssueCount"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Turn an error while reading a range into #NUM!
        On Error GoTo Failed

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Delegate to the core, with the values of a range argument
        SFT_IssueCount = CORE_Formulas.IssueCount(CellValues(Es), Threshold)

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Failed:
    'Return #NUM! for an error while reading a range
        SFT_IssueCount = CVErr(xlErrNum)

End Function

Public Function SFT_ExposureNetted( _
    ByVal SumE As Double, _
    ByVal SumC As Double, _
    ByVal NetExposure As Double, _
    ByVal GrossExposure As Double, _
    ByVal N As Double, _
    Optional ByVal FXTerm As Double = 0#, _
    Optional ByVal NetWeight As Double = 0.4, _
    Optional ByVal GrossWeight As Double = 0.6) _
    As Variant
'
'------------------------------------------------------------------------------
'                      COMPUTE EXPOSURE OF A NETTING SET
'------------------------------------------------------------------------------
' PURPOSE
'   Fully adjusted exposure value of a netting set of SFTs covered by an
'   eligible master netting agreement:
'     E* = max(0, sum E - sum C + w_net * net + w_gross * gross / sqrt(N)
'                 + sum over currencies k of |E_k^fx| * Hfx)
'
' WHY THIS EXISTS
'   The worksheet function of CORE_Formulas.ExposureNetted: the public
'   contract listed in docs/PUBLIC_API.txt, kept in the facade (#249)
'
' INPUTS
'   SumE
'     Current value of all cash and securities lent, sold or posted, 0 or
'     more.
'
'   SumC
'     Current value of all cash and securities borrowed, bought or
'     received, 0 or more.
'
'   NetExposure
'     SFT_NetExposure, 0 or more.
'
'   GrossExposure
'     SFT_GrossExposure, 0 or more.
'
'   N
'     SFT_IssueCount, 0 or more and a whole number; with N = 0 the gross
'     term is 0, and GrossExposure must then be 0.
'
'   FXTerm
'     Sum over the currencies other than the settlement currency of the
'     absolute net position times the scaled currency haircut, 0 or more.
'
'   NetWeight
'     0.4 by default, 0 or more.
'
'   GrossWeight
'     0.6 by default, 0 or more.
'
' RETURNS
'   E*; #NUM! for an input outside its domain or an overflow.
'
' BEHAVIOR
'   Returns CORE_Formulas.ExposureNetted for the same arguments
'
' ERROR POLICY
'   Never raises: returns the error value of CORE_Formulas.ExposureNetted
'
' DEPENDENCIES
'   CORE_Formulas.ExposureNetted
'
' NOTES
'   None
'
' REFERENCE
'   CRE22.64-22.65; CRR Art. 220(3).
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "SFT_Formulas.SFT_ExposureNetted"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Delegate to the core
        SFT_ExposureNetted = CORE_Formulas.ExposureNetted( _
            SumE, SumC, NetExposure, GrossExposure, _
            N, FXTerm, NetWeight, GrossWeight)

End Function

'
'------------------------------------------------------------------------------
'
'                                   CAPITAL
'
'------------------------------------------------------------------------------
'

Public Function SFT_CapitalRequirement( _
    ByVal EAD As Double, _
    ByVal RiskWeight As Double, _
    Optional ByVal CapitalRatio As Double = 0.08) _
    As Variant
'
'------------------------------------------------------------------------------
'                        COMPUTE OWN FUNDS REQUIREMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Own funds requirement of an exposure under the standardised approach:
'     K = EAD * RW * CapitalRatio
'
' WHY THIS EXISTS
'   The worksheet function of CORE_Formulas.CapitalRequirement: the public
'   contract listed in docs/PUBLIC_API.txt, kept in the facade (#249)
'
' INPUTS
'   EAD
'     Exposure value E*, 0 or more.
'
'   RiskWeight
'     Risk weight of the counterparty, decimal, 0 to 12.5.
'
'   CapitalRatio
'     Own funds requirement per unit of risk-weighted exposure, 0 to 1;
'     0.08 (8%) by default.
'
' RETURNS
'   The own funds requirement; #NUM! for an input outside its domain or an
'   overflow. The risk-weighted exposure amount is
'   SFT_CapitalRequirement(EAD, RW, 1).
'
' BEHAVIOR
'   Returns CORE_Formulas.CapitalRequirement for the same arguments
'
' ERROR POLICY
'   Never raises: returns the error value of CORE_Formulas.CapitalRequirement
'
' DEPENDENCIES
'   CORE_Formulas.CapitalRequirement
'
' NOTES
'   None
'
' REFERENCE
'   CRE22.48; RBC20.1 and CRR Art. 92(1)(c), (4), not registered;
'   illustrative (D7).
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "SFT_Formulas.SFT_CapitalRequirement"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Delegate to the core
        SFT_CapitalRequirement = CORE_Formulas.CapitalRequirement(EAD, RiskWeight, CapitalRatio)

End Function

'
'------------------------------------------------------------------------------
'
'                                RANGE HELPERS
'
'------------------------------------------------------------------------------
'

Private Function CellValues( _
    ByVal Source As Variant) _
    As Variant
'
'------------------------------------------------------------------------------
'                         READ A RANGE AS ITS VALUES
'------------------------------------------------------------------------------
' PURPOSE
'   Return the values of a range, or the argument itself when it is an
'   array or a single value
'
' INPUTS
'   Source
'     A Range, an array or a scalar.
'
' RETURNS
'   Range.Value for a Range; the argument otherwise
'
' DEPENDENCIES
'   Range.Value, late bound
'
' NOTES
'   The result is set on every path: LibreOffice, which runs
'   tools/lo_regression.py, keeps a Variant result from the previous call
'   instead of starting with Empty.
'
' UPDATED
'   2026-12-26
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read the values of a Range, or take the argument as it is
        If IsObject(Source) Then
            CellValues = Source.Value
        Else
            CellValues = Source
        End If

End Function
