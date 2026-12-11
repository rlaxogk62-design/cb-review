"""금융감독원 DART XBRL 택사노미 재무제표 양식 — ⑮ 계정 매핑이 쓰는 표준계정 (tests/make_acctmap_std.py가 만든 파일 · 손으로 고치지 않는다).

출처: OpenDART 'XBRL택사노미재무제표양식' API(xbrlTaxonomy.json) — BS2 재무상태표(개별·유동/비유동법), IS2 손익계산서(개별·기능별),
IS4 손익계산서(개별·성격별 — IS2에 없는 항목만). 한 줄 = 재무제표|양식 안 번호|계정 ID|한글 이름|표시 줄|종류|IFRS 참조 번호.
종류: t 제목·합계(고르지 않음) · c 차감(본 계정과 잔액 쪽이 반대) · e 어느 쪽 잔액도 정상 · 빈칸 표시 줄의 쪽.
"""

BSNS_DE = "2018-07-01"
GOT = "2026-12-11"
REFS = [ "", "K-IFRS 1001 문단 60", "K-IFRS 1001 문단 54 (9),K-IFRS 1007 문단 45", "K-IFRS 1020 문단 24", "K-IFRS 1001 문단 54 (4),K-IFRS 1001 문단 68,K-IFRS 1001 문단 78", "K-IFRS 1001 문단 54 (8)", "K-IFRS 1001 문단 54 (8),K-IFRS 1001 문단 78 (2)", "K-IFRS 1115 문단 105", "K-IFRS 1001 문단 54 (7)", "K-IFRS 1001 문단 54 (7),K-IFRS 1001 문단 68,K-IFRS 1001 문단 78 (3)", "K-IFRS 1001 문단 54 (4)", "K-IFRS 1107 문단 8 (8)(가)", "K-IFRS 1107 문단 8 (8)(나)", "K-IFRS 1107 문단 8 (6)", "K-IFRS 1107 문단 8 (1)(나)", "K-IFRS 1107 문단 8 (1)(가)", "K-IFRS 1001 문단 54 (6),K-IFRS 1001 문단 78", "K-IFRS 1001 문단 54 (6),K-IFRS 1001 문단 78,K-IFRS 1041 문단 30", "K-IFRS 1001 문단 57", "일반기업회계기준 33.13", "일반기업회계기준 17.5", "일반기업회계기준 33.5", "K-IFRS 1039 문단 37 (1)", "K-IFRS 1001 문단 54 (10),K-IFRS 1001 문단 66", "K-IFRS 1001 문단 54 (8),K-IFRS 1001 문단 60", "K-IFRS 1001 문단 54 (8),K-IFRS 1001 문단 60 ,K-IFRS 1001 문단 78 (2)", "K-IFRS 1001 문단 54 (1),K-IFRS 1001 문단 78 (1),K-IFRS 1016 문단 37", "K-IFRS 1001 문단 54 (1),K-IFRS 1001 문단 78 (1),K-IFRS 1020 문단 24", "K-IFRS 1001 문단 54 (1),K-IFRS 1001 문단 78 (1),K-IFRS 1016 문단 30, 31", "K-IFRS 1116 문단 53 (10)", "K-IFRS 1001 문단 54 (2),K-IFRS 1040 문단 76,79", "K-IFRS 1001 문단 54 (3),K-IFRS 1036 문단 134 (1), 135 (1)", "K-IFRS 1038 문단 74", "K-IFRS 1001 문단 54 (3),K-IFRS 1038 문단 118", "K-IFRS 1001 문단 54 (3),K-IFRS 1038 문단 122 (4)", "K-IFRS 1001 문단 54 (4),K-IFRS 1001 문단 60", "K-IFRS 1019 문단 140 (1)", "K-IFRS 1001 문단 55, 문단 78,K-IFRS 1027 문단 10", "K-IFRS 1001 문단 54 (6),K-IFRS 1020 문단 24", "K-IFRS 1001 문단 54 (15),K-IFRS 1001 문단 56", "K-IFRS 1001 문단 58", "0", "K-IFRS 1001 문단 54 (11)", "K-IFRS 1001 문단 54 (11),K-IFRS 1001 문단 58", "K-IFRS 1116 문단 47 (2)", "K-IFRS 1001 문단 54 (14)", "K-IFRS 1001 문단 54 (13)", "K-IFRS 1107 문단 8 (5)(나)", "K-IFRS 1001 문단 54 (13),K-IFRS 1001 문단 58", "K-IFRS 1107 문단 8 (5)(가)", "K-IFRS 1107 문단 8 (7)", "K-IFRS 1001 문단 54 (13),K-IFRS 1039 문단 47 (3)", "K-IFRS 1001 문단 54 (12)", "K-IFRS 1001 문단 54 (12),K-IFRS 1001 문단 78 (4)", "K-IFRS 1001 문단 54 (12),K-IFRS 1001 문단 78 (4),K-IFRS 1001 문단 58", "K-IFRS 1001 문단 54 (16),K-IFRS 1001 문단 69", "일반기업회계기준 33.14", "K-IFRS 1017 문단 23", "K-IFRS 1001 문단 54 (13),K-IFRS 1001 문단 60", "K-IFRS 1019 문단 66", "K-IFRS 1019 문단 140 (2)", "K-IFRS 1001 문단 54 (18),K-IFRS 1001 문단 78 (5)", "K-IFRS 1001 문단 54 (18),K-IFRS 1001 문단 78 (5),K-IFRS 1001 문단 58", "K-IFRS 1001 문단 78 (5)", "K-IFRS 1109 문단 6.5.15,K-IFRS 1001 문단 78 (5)", "K-IFRS 1109 문단 6.5.16,K-IFRS 1001 문단 78 (5)", "K-IFRS 1001 문단 82 (1)", "K-IFRS 1001 문단 82 (1), K-IFRS 1001 문단 85", "K-IFRS 1001 문단 103, K-IFRS 1001 문단 85, K-IFRS 1001 문단 86", "K-IFRS 1001 문단 103", "K-IFRS 1001 문단 103, K-IFRS 1001 문단 한138.2, K-IFRS 1001 문단 한138.3", "K-IFRS 1001 문단 103, K-IFRS 1001 문단 85, K-IFRS 1001 문단 86 K-IFRS 1001 문단 한138.2, K-IFRS 1001 문단 한138.3", "K-IFRS 1001 문단 103, K-IFRS 1001 문단 85, K-IFRS 1001 문단 86, K-IFRS 1107 문단 20", "K-IFRS 1001 문단 103, K-IFRS 1001 문단 82", "K-IFRS 1001 문단 82 (2-1)", "K-IFRS 1001 문단 82 (3-1)", "K-IFRS 1001 문단 82 (3-2)", "K-IFRS 1107 문단 24C (2)(바)", "K-IFRS 1107 문단 20 (1)", "K-IFRS 2117 문단 15,", "K-IFRS 1029 문단 9,", "K-IFRS 1001 문단 102, 103", "K-IFRS 1012 문단 79", "K-IFRS 1105 문단 33", "K-IFRS 1001 문단 81A", "K-IFRS 1033 문단 4", "K-IFRS 1033 문단 9", "K-IFRS 1033 문단 66", "K-IFRS 1033 문단 68", "K-IFRS 1033 문단 30", "K-IFRS 1001 문단 102, K-IFRS 1001 문단 85, K-IFRS 1001 문단 86" ]
DATA = """\
BS2|0|ifrs_StatementOfFinancialPositionAbstract|재무상태표||t|0
BS2|1|ifrs_AssetsAbstract|자산||t|0
BS2|2|ifrs_CurrentAssets|유동자산||t|1
BS2|3|ifrs_CashAndCashEquivalents|현금및현금성자산|A01||2
BS2|4|ifrs_Cash|현금|A01||2
BS2|5|ifrs_CashEquivalents|현금성자산|A01||2
BS2|6|dart_GovernmentGrantsCashAndCashEquivalentsGross|정부보조금|A01|c|3
BS2|7|dart_ShortTermDepositsNotClassifiedAsCashEquivalents|단기금융상품|A02||4
BS2|8|ifrs_TradeAndOtherCurrentReceivables|매출채권 및 기타유동채권|A03||5
BS2|9|dart_ShortTermTradeReceivable|매출채권|A03||6
BS2|10|dart_AllowanceForDoubtfulAcccountShortTermTradeReceivable|대손충당금|A03|c|6
BS2|11|dart_CurrentFinanceLeaseReceivables|단기금융리스채권|A03||6
BS2|12|dart_AllowanceForDoubtfulAcccountCurrentFinanceLeaseReceivables|대손충당금|A03|c|6
BS2|13|dart_ShortTermDeferredAncillaryIncomeForLoans|단기이연대출부대수익|A03||6
BS2|14|dart_AllowanceForDoubtfulAcccountShortTermDeferredAncillaryIncomeForLoans|대손충당금|A03|c|6
BS2|15|dart_ShortTermOtherReceivables|단기미수금|A03||6
BS2|16|dart_AllowanceForDoubtfulAcccountShortTermOtherReceivables|대손충당금|A03|c|6
BS2|17|dart_ReceivablesOnConstructionContracts|공사미수금|A03||6
BS2|18|dart_AllowanceForDoubtfulAcccountReceivablesOnConstructionContracts|대손충당금|A03|c|6
BS2|19|dart_ReceivablesRealestateSales|분양미수금|A03||6
BS2|20|dart_AllowanceForDoubtfulAcccountReceivablesRealestateSales|대손충당금|A03|c|6
BS2|21|dart_ReceivablesAgent|대행미수금|A03||6
BS2|22|dart_AllowanceForDoubtfulAcccountReceivablesAgent|대손충당금|A03|c|6
BS2|23|dart_ShortTermAccruedIncome|단기미수수익|A03||6
BS2|24|dart_AllowanceForDoubtfulAcccountShortTermAccruedIncome|대손충당금|A03|c|6
BS2|25|dart_ShortTermDepositsProvided|단기보증금자산|A03||6
BS2|26|dart_AllowanceForDoubtfulAcccountShortTermDepositsProvided|대손충당금|A03|c|6
BS2|27|dart_ShortTermAdvancePayments|단기선급금|A08||6
BS2|28|dart_AllowanceForDoubtfulAcccountShortTermAdvancePayments|대손충당금|A08|c|6
BS2|29|dart_CurrentValueAddedTaxReceivables|부가가치세대급금|A08||6
BS2|30|dart_ShortTermPrepaidExpenses|단기선급비용|A08||6
BS2|31|dart_AllowanceForDoubtfulAcccountShortTermPrepaidExpenses|대손충당금|A08|c|6
BS2|32|dart_ShortTermPrepaidConstructionCosts|단기선급공사원가|A08||6
BS2|33|dart_AllowanceForDoubtfulAcccountShortTermPrepaidConstructionCosts|대손충당금|A08|c|6
BS2|34|dart_LeaseholdDeposits|단기임차보증금|A03||6
BS2|35|dart_AllowanceForDoubtfulAcccountLeaseholdDeposits|대손충당금|A03|c|6
BS2|36|dart_ShortTermContractReserve|단기공사유보금|A03||6
BS2|37|dart_CurrentWorkoutReceivable|유동회생채권|A03||6
BS2|38|dart_ShortTermDueFromCustomersForContractWork|단기미청구공사|A04||6
BS2|39|dart_AllowanceForDoubtfulAcccountShortTermDueFromCustomersForContractWork|대손충당금|A04|c|6
BS2|40|ifrs_CurrentContractAssets|유동계약자산|A04||7
BS2|41|dart_ShortTermLoans|단기대여금|A03||6
BS2|42|dart_AllowanceForDoubtfulAcccountShortTermLoans|대손충당금|A03|c|6
BS2|43|ifrs_CurrentTaxAssets|당기법인세자산|A06||6
BS2|44|ifrs_Inventories|재고자산|A07||8
BS2|45|dart_RawMaterialsGross|원재료|A07||9
BS2|46|dart_AccumulatedImpairmentLossRawMaterialsGross|평가충당금|A07|c|9
BS2|47|dart_ExperimentMaterialGross|시험재료|A07||9
BS2|48|dart_AccumulatedImpairmentLossExperimentMaterialGross|평가충당금|A07|c|9
BS2|49|dart_MerchandiseGross|상품|A07||9
BS2|50|dart_AccumulatedImpairmentLossMerchandiseGross|평가충당금|A07|c|9
BS2|51|dart_ProductionSuppliesGross|소모품|A07||9
BS2|52|dart_AccumulatedImpairmentLossProductionSuppliesGross|평가충당금|A07|c|9
BS2|53|dart_WorkInProgressGross|재공품|A07||9
BS2|54|dart_AccumulatedImpairmentLossWorkInProgressGross|평가충당금|A07|c|9
BS2|55|dart_FinishedGoodsGross|제품|A07||9
BS2|56|dart_AccumulatedImpairmentLossFinishedGoodsGross|평가충당금|A07|c|9
BS2|57|dart_SemiFinishedGoodsGross|반제품|A07||9
BS2|58|dart_AccumulatedImpairmentLossSemiFinishedGoodsGross|평가충당금|A07|c|9
BS2|59|dart_SuppliesGross|저장품|A07||9
BS2|60|dart_AccumulatedImpairmentLossSuppliesGross|평가충당금|A07|c|9
BS2|61|dart_GoodsInTransitGross|미착품|A07||9
BS2|62|dart_AccumulatedImpairmentLossGoodsInTransitGross|평가충당금|A07|c|9
BS2|63|dart_ByProductGross|부산물|A07||9
BS2|64|dart_AccumulatedImpairmentLossByProductGross|평가충당금|A07|c|9
BS2|65|dart_FinishedHousingGross|완성주택|A07||9
BS2|66|dart_AccumulatedImpairmentLossFinishedHousingGross|평가충당금|A07|c|9
BS2|67|dart_LotGross|용지|A07||9
BS2|68|dart_AccumulatedImpairmentLossLotGross|평가충당금|A07|c|9
BS2|69|dart_OtherInventoriesGross|기타재고|A07||9
BS2|70|dart_AccumulatedImpairmentLossOtherInventoriesGross|평가충당금|A07|c|9
BS2|71|ifrs_OtherCurrentFinancialAssets|기타유동금융자산|A05||10
BS2|72|dart_CurrentAvailableForSaleFinancialAssets|유동매도가능금융자산|A05||4
BS2|73|ifrs_CurrentFinancialAssetsMeasuredAtFairValueThroughOtherComprehensiveIncome|유동 기타포괄손익-공정가치 측정 금융자산|A05||11
BS2|74|ifrs_CurrentInvestmentsInEquityInstrumentsDesignatedAtFairValueThroughOtherComprehensiveIncome|유동 기타포괄손익-공정가치 측정 지정 지분상품 투자|A05||12
BS2|75|dart_CurrentFinancialAssetsHeldToMaturity|유동만기보유금융자산|A05||4
BS2|76|ifrs_CurrentFinancialAssetsAtAmortisedCost|유동 상각후원가 측정 금융자산|A05||13
BS2|77|dart_CurrentFinancialAssetHeldForTrading|유동단기매매금융자산|A05||4
BS2|78|ifrs_CurrentFinancialAssetsAtFairValueThroughProfitOrLossMandatorilyMeasuredAtFairValue|유동 당기손익-공정가치 의무 측정 금융자산|A05||14
BS2|79|dart_CurrentFinancialAssetDesignationAsAtFairValueThroughProfitOrLoss|유동당기손익인식지정금융자산|A05||4
BS2|80|ifrs_CurrentFinancialAssetsAtFairValueThroughProfitOrLossDesignatedUponInitialRecognition|유동 당기손익-공정가치 측정 지정 금융자산|A05||15
BS2|81|dart_CurrentDerivativeAsset|유동파생상품자산|A05||4
BS2|82|dart_CurrentFirmCommitmentAsset|유동확정계약자산|A05||4
BS2|83|dart_CurrentBiologicalAssetsGross|유동생물자산|A08||16
BS2|84|dart_GovernmentGrantsCurrentBiologicalAssetsGross|정부보조금|A08|c|3
BS2|85|dart_AccumulatedDepreciationCurrentBiologicalAssetsGross|감가상각누계액|A08|c|17
BS2|86|dart_AccumulatedImpairmentLossCurrentBiologicalAssetsGross|손상차손누계액|A08|c|17
BS2|87|dart_OtherCurrentAssets|기타유동자산|A08||18
BS2|88|dart_CurrentEmissionRight|유동배출권|A08||19
BS2|89|dart_GovernmentGrantsCurrentEmissionRight|정부보조금|A08|c|20
BS2|90|dart_AccumulatedImpairmentLossCurrentEmissionRight|손상차손누계액|A08|c|21
BS2|91|dart_CurrentNoncashAssetsPledgedAsCollateralForWhichTransfereeHasRightByContractOrCustomToSellOrRepledgeCollateral|양수자가 계약이나 관행에 따라 담보물을 매도하거나 다시 담보로 제공할 권리를 가지고 있는 유동 비현금담보물|A08||22
BS2|92|ifrs_NoncurrentAssetsOrDisposalGroupsClassifiedAsHeldForSaleOrAsHeldForDistributionToOwners|매각예정 또는 소유주에 대한 분배예정으로 분류된 비유동자산이나 처분자산집단|A09||23
BS2|93|ifrs_NoncurrentAssets|비유동자산||t|1
BS2|94|dart_LongTermDepositsNotClassifiedAsCashEquivalents|장기금융상품|A10||10
BS2|95|dart_LongTermTradeAndOtherNonCurrentReceivablesGross|장기매출채권 및 기타비유동채권|A11||5
BS2|96|dart_LongTermTradeReceivablesGross|장기매출채권|A11||24
BS2|97|dart_PresentValueDiscountsLongTermTradeReceivablesGross|현재가치할인차금|A11|c|25
BS2|98|dart_AllowanceForDoubtfulAcccountLongTermTradeReceivablesGross|대손충당금|A11|c|25
BS2|99|dart_NoncurrentFinanceLeaseReceivable|장기금융리스채권|A11||25
BS2|100|dart_PresentValueDiscountsNoncurrentFinanceLeaseReceivable|현재가치할인차금|A11|c|25
BS2|101|dart_AllowanceForDoubtfulAcccountNoncurrentFinanceLeaseReceivable|대손충당금|A11|c|25
BS2|102|dart_LongTermDeferredAncillaryIncomeForLoans|장기이연대출부대손익|A11|e|25
BS2|103|dart_PresentValueDiscountsLongTermDeferredAncillaryIncomeForLoans|현재가치할인차금|A11|c|25
BS2|104|dart_AllowanceForDoubtfulAcccountLongTermDeferredAncillaryIncomeForLoans|대손충당금|A11|c|25
BS2|105|dart_LongTermOtherReceivablesGross|장기미수금|A11||25
BS2|106|dart_PresentValueDiscountsLongTermOtherReceivablesGross|현재가치할인차금|A11|c|25
BS2|107|dart_AllowanceForDoubtfulAcccountLongTermOtherReceivablesGross|대손충당금|A11|c|25
BS2|108|dart_LongTermReceivablesOnConstructionContracts|장기공사미수금|A11||25
BS2|109|dart_PresentValueDiscountsLongTermReceivablesOnConstructionContracts|현재가치할인차금|A11|c|25
BS2|110|dart_AllowanceForDoubtfulAcccountLongTermReceivablesOnConstructionContracts|대손충당금|A11|c|25
BS2|111|dart_LongTermReceivablesRealestateSales|장기분양미수금|A11||25
BS2|112|dart_PresentValueDiscountsLongTermReceivablesRealestateSales|현재가치할인차금|A11|c|25
BS2|113|dart_AllowanceForDoubtfulAcccountLongTermReceivablesRealestateSales|대손충당금|A11|c|25
BS2|114|dart_LongTermReceivablesAgent|장기대행미수금|A11||25
BS2|115|dart_PresentValueDiscountsLongTermReceivablesAgent|현재가치할인차금|A11|c|25
BS2|116|dart_AllowanceForDoubtfulAcccountLongTermReceivablesAgent|대손충당금|A11|c|25
BS2|117|dart_LongTermAccruedIncomeGross|장기미수수익|A11||25
BS2|118|dart_PresentValueDiscountsLongTermAccruedIncomeGross|현재가치할인차금|A11|c|25
BS2|119|dart_AllowanceForDoubtfulAcccountLongTermAccruedIncomeGross|대손충당금|A11|c|25
BS2|120|dart_LongTermDepositsProvidedGross|장기보증금자산|A11||25
BS2|121|dart_PresentValueDiscountsLongTermDepositsProvidedGross|현재가치할인차금|A11|c|25
BS2|122|dart_AllowanceForDoubtfulAcccountLongTermDepositsProvidedGross|대손충당금|A11|c|25
BS2|123|dart_LongTermAdvancePaymentsGross|장기선급금|A20||25
BS2|124|dart_PresentValueDiscountsLongTermAdvancePaymentsGross|현재가치할인차금|A20|c|25
BS2|125|dart_AllowanceForDoubtfulAcccountLongTermAdvancePaymentsGross|대손충당금|A20|c|25
BS2|126|dart_LongTermPrepaidExpenses|장기선급비용|A20||25
BS2|127|dart_PresentValueDiscountsLongTermPrepaidExpensesGross|현재가치할인차금|A20|c|25
BS2|128|dart_AllowanceForDoubtfulAcccountLongTermPrepaidExpensesGross|대손충당금|A20|c|25
BS2|129|dart_LongTermLoansGross|장기대여금|A11||25
BS2|130|dart_PresentValueDiscountsLongTermLoansGross|현재가치할인차금|A11|c|25
BS2|131|dart_AllowanceForDoubtfulAcccountLongTermLoansGross|대손충당금|A11|c|25
BS2|132|dart_LongTermLeaseholdDeposits|장기임차보증금|A11||25
BS2|133|dart_PresentValueDiscountsLongTermLeaseholdDeposits|현재가치할인차금|A11|c|25
BS2|134|dart_AllowanceForDoubtfulAcccountLongTermLeaseholdDeposits|대손충당금|A11|c|25
BS2|135|dart_LongTermDueFromCustomersForContractWork|장기미청구공사|A19||25
BS2|136|dart_PresentValueDiscountsLongTermDueFromCustomersForContractWork|현재가치할인차금|A19|c|25
BS2|137|dart_AllowanceForDoubtfulAcccountLongTermDueFromCustomersForContractWork|대손충당금|A19|c|25
BS2|138|ifrs_NoncurrentContractAssets|비유동계약자산|A19||7
BS2|139|dart_LongTermContractReserve|장기공사유보금|A11||25
BS2|140|dart_PresentValueDiscountsLongTermContractReserve|현재가치할인차금|A11|c|25
BS2|141|dart_AllowanceForDoubtfulAcccountLongTermContractReserve|대손충당금|A11|c|25
BS2|142|dart_NonCurrentWorkoutReceivable|비유동회생채권|A11||25
BS2|143|ifrs_PropertyPlantAndEquipment|유형자산|A14||26
BS2|144|dart_LandGross|토지|A14||26
BS2|145|dart_GovernmentGrantsLandGross|정부보조금|A14|c|27
BS2|146|dart_AccumulatedImpairmentLossLandGross|손상차손누계액|A14|c|28
BS2|147|dart_BuildingsGross|건물|A14||26
BS2|148|dart_GovernmentGrantsBuildingsGross|정부보조금|A14|c|27
BS2|149|dart_AccumulatedDepreciationBuildingsGross|감가상각누계액|A14|c|28
BS2|150|dart_AccumulatedImpairmentLossBuildingsGross|손상차손누계액|A14|c|28
BS2|151|dart_BuildingIncidentalFacilitiesGross|건물부대설비|A14||26
BS2|152|dart_GovernmentGrantsBuildingIncidentalFacilitiesGross|정부보조금|A14|c|27
BS2|153|dart_AccumulatedDepreciationBuildingIncidentalFacilitiesGross|감가상각누계액|A14|c|28
BS2|154|dart_AccumulatedImpairmentLossBuildingIncidentalFacilitiesGross|손상차손누계액|A14|c|28
BS2|155|dart_FittingGross|시설물|A14||26
BS2|156|dart_GovernmentGrantsFittingGross|정부보조금|A14|c|27
BS2|157|dart_AccumulatedDepreciationFittingGross|감가상각누계액|A14|c|28
BS2|158|dart_AccumulatedImpairmentLossFittingGross|손상차손누계액|A14|c|28
BS2|159|dart_StructureGross|구축물|A14||26
BS2|160|dart_GovernmentGrantsStructureGross|정부보조금|A14|c|27
BS2|161|dart_AccumulatedDepreciationStructureGross|감가상각누계액|A14|c|28
BS2|162|dart_AccumulatedImpairmentLossStructureGross|손상차손누계액|A14|c|28
BS2|163|dart_MachineryGross|기계장치|A14||26
BS2|164|dart_GovernmentGrantsMachineryGross|정부보조금|A14|c|27
BS2|165|dart_AccumulatedDepreciationMachineryGross|감가상각누계액|A14|c|28
BS2|166|dart_AccumulatedImpairmentLossMachineryGross|손상차손누계액|A14|c|28
BS2|167|dart_VehiclesGross|차량운반구|A14||26
BS2|168|dart_GovernmentGrantsVehiclesGross|정부보조금|A14|c|27
BS2|169|dart_AccumulatedDepreciationVehiclesGross|감가상각누계액|A14|c|28
BS2|170|dart_AccumulatedImpairmentLossVehiclesGross|손상차손누계액|A14|c|28
BS2|171|dart_SupplyFacilitiesGross|공급설비|A14||26
BS2|172|dart_GovernmentGrantsSupplyFacilitiesGross|정부보조금|A14|c|27
BS2|173|dart_AccumulatedDepreciationSupplyFacilitiesGross|감가상각누계액|A14|c|28
BS2|174|dart_AccumulatedImpairmentLossSupplyFacilitiesGross|손상차손누계액|A14|c|28
BS2|175|dart_ElectronicFacilitiesGross|전산장비/전산설비|A14||26
BS2|176|dart_GovernmentGrantsElectronicFacilitiesGross|정부보조금|A14|c|27
BS2|177|dart_AccumulatedDepreciationElectronicFacilitiesGross|감가상각누계액|A14|c|28
BS2|178|dart_AccumulatedImpairmentLossElectronicFacilitiesGross|손상차손누계액|A14|c|28
BS2|179|dart_ToolsAndEquipmentGross|공구와기구|A14||26
BS2|180|dart_GovernmentGrantsToolsAndEquipmentGross|정부보조금|A14|c|27
BS2|181|dart_AccumulatedDepreciationToolsAndEquipmentGross|감가상각누계액|A14|c|28
BS2|182|dart_AccumulatedImpairmentLossToolsAndEquipmentGross|손상차손누계액|A14|c|28
BS2|183|dart_FinanceLeaseAssetGross|금융리스자산|A14||26
BS2|184|dart_GovernmentGrantsFinanceLeaseAssetGross|정부보조금|A14|c|27
BS2|185|dart_AccumulatedDepreciationFinanceLeaseAssetGross|감가상각누계액|A14|c|28
BS2|186|dart_AccumulatedImpairmentLossFinanceLeaseAssetGross|손상차손누계액|A14|c|28
BS2|187|ifrs_RightofuseAssets|사용권자산|A15||29
BS2|188|dart_RentStructureGross|임차구축물|A15||26
BS2|189|dart_GovernmentGrantsRentStructureGross|정부보조금|A15|c|27
BS2|190|dart_AccumulatedDepreciationRentStructureGross|감가상각누계액|A15|c|28
BS2|191|dart_AccumulatedImpairmentLossRentStructureGross|손상차손누계액|A15|c|28
BS2|192|dart_FixturesAndFittingsGross|집기|A14||26
BS2|193|dart_GovernmentGrantsFixturesAndFittingsGross|정부보조금|A14|c|27
BS2|194|dart_AccumulatedDepreciationFixturesAndFittingsGross|감가상각누계액|A14|c|28
BS2|195|dart_AccumulatedImpairmentLossFixturesAndFittingsGross|손상차손누계액|A14|c|28
BS2|196|dart_OfficeEquipmentGross|사무용비품|A14||26
BS2|197|dart_GovernmentGrantsOfficeEquipmentGross|정부보조금|A14|c|27
BS2|198|dart_AccumulatedDepreciationOfficeEquipmentGross|감가상각누계액|A14|c|28
BS2|199|dart_AccumulatedImpairmentLossOfficeEquipmentGross|손상차손누계액|A14|c|28
BS2|200|dart_TangibleExplorationAndEvaluationAssetsGross|유형탐사평가자산|A14||26
BS2|201|dart_GovernmentGrantsTangibleExplorationAndEvaluationAssetsGross|정부보조금|A14|c|27
BS2|202|dart_AccumulatedDepreciationTangibleExplorationAndEvaluationAssetsGross|감가상각누계액|A14|c|28
BS2|203|dart_AccumulatedImpairmentLossTangibleExplorationAndEvaluationAssetsGross|손상차손누계액|A14|c|28
BS2|204|dart_ConstructionInProgressGross|건설중인자산|A14||26
BS2|205|dart_GovernmentGrantsConstructionInProgressGross|정부보조금|A14|c|27
BS2|206|dart_AccumulatedImpairmentLossConstructionInProgressGross|손상차손누계액|A14|c|28
BS2|207|dart_RentalAssetGross|렌탈자산|A14||26
BS2|208|dart_GovernmentGrantsRentalAssetGross|정부보조금|A14|c|27
BS2|209|dart_AccumulatedDepreciationRentalAssetGross|감가상각누계액|A14|c|28
BS2|210|dart_AccumulatedImpairmentLossRentalAssetGross|손상차손누계액|A14|c|28
BS2|211|dart_ShipsGross|선박|A14||26
BS2|212|dart_GovernmentGrantsShipsGross|정부보조금|A14|c|27
BS2|213|dart_AccumulatedDepreciationShipsGross|감가상각누계액|A14|c|28
BS2|214|dart_AccumulatedImpairmentLossShipsGross|손상차손누계액|A14|c|28
BS2|215|dart_OtherPropertyPlantAndEquipmentGross|기타유형자산|A14||26
BS2|216|dart_GovernmentGrantsOtherPropertyPlantAndEquipmentGross|정부보조금|A14|c|27
BS2|217|dart_AccumulatedDepreciationOtherPropertyPlantAndEquipmentGross|감가상각누계액|A14|c|28
BS2|218|dart_AccumulatedImpairmentLossOtherPropertyPlantAndEquipmentGross|손상차손누계액|A14|c|28
BS2|219|ifrs_InvestmentProperty|투자부동산|A16||30
BS2|220|dart_GovernmentGrantsInvestmentProperty|정부보조금|A16|c|30
BS2|221|dart_AccumulatedDepreciationInvestmentProperty|감가상각누계액|A16|c|30
BS2|222|dart_AccumulatedImpairmentLossInvestmentProperty|손상차손누계액|A16|c|30
BS2|223|dart_GoodwillGross|영업권|A17||31
BS2|224|dart_AccumulatedImpairmentLossGoodwillGross|손상차손누계액|A17|c|32
BS2|225|ifrs_IntangibleAssetsOtherThanGoodwill|영업권 이외의 무형자산|A17||33
BS2|226|dart_BrandNamesGross|브랜드명|A17||33
BS2|227|dart_GovernmentGrantsBrandNamesGross|정부보조금|A17|c|34
BS2|228|dart_AccumulatedDepreciationBrandNamesGross|감가상각누계액|A17|c|33
BS2|229|dart_AccumulatedImpairmentLossBrandNamesGross|손상차손누계액|A17|c|33
BS2|230|dart_IntangibleExplorationAndEvaluationAssetsGross|무형탐사평가자산|A17||33
BS2|231|dart_GovernmentGrantsIntangibleExplorationAndEvaluationAssetsGross|정부보조금|A17|c|34
BS2|232|dart_AccumulatedDepreciationIntangibleExplorationAndEvaluationAssetsGross|감가상각누계액|A17|c|33
BS2|233|dart_AccumulatedImpairmentLossIntangibleExplorationAndEvaluationAssetsGross|손상차손누계액|A17|c|33
BS2|234|dart_MastheadsAndPublishingTitlesGross|제호와 출판표제|A17||33
BS2|235|dart_GovernmentGrantsMastheadsAndPublishingTitlesGross|정부보조금|A17|c|34
BS2|236|dart_AccumulatedDepreciationMastheadsAndPublishingTitlesGross|감가상각누계액|A17|c|33
BS2|237|dart_AccumulatedImpairmentLossMastheadsAndPublishingTitlesGross|손상차손누계액|A17|c|33
BS2|238|dart_ComputerSoftwareGross|컴퓨터소프트웨어|A17||33
BS2|239|dart_GovernmentGrantsComputerSoftwareGross|정부보조금|A17|c|34
BS2|240|dart_AccumulatedDepreciationComputerSoftwareGross|감가상각누계액|A17|c|33
BS2|241|dart_AccumulatedImpairmentLossComputerSoftwareGross|손상차손누계액|A17|c|33
BS2|242|dart_LicencesAndFranchisesGross|라이선스와 프랜차이즈|A17||33
BS2|243|dart_GovernmentGrantsLicencesAndFranchisesGross|정부보조금|A17|c|34
BS2|244|dart_AccumulatedDepreciationLicencesAndFranchisesGross|감가상각누계액|A17|c|33
BS2|245|dart_AccumulatedImpairmentLossLicencesAndFranchisesGross|손상차손누계액|A17|c|33
BS2|246|dart_CopyrightsPatentsAndOtherIndustrialPropertyRightsServiceAndOperatingRightsGross|저작권, 특허권, 기타 산업재산권, 용역운영권|A17||33
BS2|247|dart_GovernmentGrantsCopyrightsPatentsAndOtherIndustrialPropertyRightsServiceAndOperatingRightsGross|정부보조금|A17|c|34
BS2|248|dart_AccumulatedDepreciationCopyrightsPatentsAndOtherIndustrialPropertyRightsServiceAndOperatingRightsGross|감가상각누계액|A17|c|33
BS2|249|dart_AccumulatedImpairmentLossCopyrightsPatentsAndOtherIndustrialPropertyRightsServiceAndOperatingRightsGross|손상차손누계액|A17|c|33
BS2|250|dart_RecipesFormulaeModelsDesignsAndPrototypesGross|조리법, 공식, 모형, 설계 및 시제품|A17||33
BS2|251|dart_GovernmentGrantsRecipesFormulaeModelsDesignsAndPrototypesGross|정부보조금|A17|c|34
BS2|252|dart_AccumulatedDepreciationRecipesFormulaeModelsDesignsAndPrototypesGross|감가상각누계액|A17|c|33
BS2|253|dart_AccumulatedImpairmentLossRecipesFormulaeModelsDesignsAndPrototypesGross|손상차손누계액|A17|c|33
BS2|254|dart_UtilityModelRightsGross|실용신안권|A17||33
BS2|255|dart_GovernmentGrantsUtilityModelRightsGross|정부보조금|A17|c|34
BS2|256|dart_AccumulatedDepreciationUtilityModelRightsGross|감가상각누계액|A17|c|33
BS2|257|dart_AccumulatedImpairmentLossUtilityModelRightsGross|손상차손누계액|A17|c|33
BS2|258|dart_TelexAndTelephoneSubscriptionRights|전신전화가입권|A17||33
BS2|259|dart_GovernmentGrantsTelexAndTelephoneSubscriptionRights|정부보조금|A17|c|34
BS2|260|dart_AccumulatedDepreciationTelexAndTelephoneSubscriptionRights|감가상각누계액|A17|c|33
BS2|261|dart_AccumulatedImpairmentLossTelexAndTelephoneSubscriptionRights|손상차손누계액|A17|c|33
BS2|262|dart_FinishedProgramGross|완성프로그램|A17||33
BS2|263|dart_GovernmentGrantsFinishedProgramGross|정부보조금|A17|c|34
BS2|264|dart_AccumulatedDepreciationFinishedProgramGross|감가상각누계액|A17|c|33
BS2|265|dart_AccumulatedImpairmentLossFinishedProgramGross|손상차손누계액|A17|c|33
BS2|266|dart_UnfinishedProgramGross|미완성프로그램|A17||33
BS2|267|dart_GovernmentGrantsUnfinishedProgramGross|정부보조금|A17|c|34
BS2|268|dart_AccumulatedDepreciationUnfinishedProgramGross|감가상각누계액|A17|c|33
BS2|269|dart_AccumulatedImpairmentLossUnfinishedProgramGross|손상차손누계액|A17|c|33
BS2|270|dart_UsufructContributionAssetGross|사용수익기부자산|A17||33
BS2|271|dart_GovernmentGrantsUsufructContributionAssetGross|정부보조금|A17|c|34
BS2|272|dart_AccumulatedDepreciationUsufructContributionAssetGross|감가상각누계액|A17|c|33
BS2|273|dart_AccumulatedImpairmentLossUsufructContributionAssetGross|손상차손누계액|A17|c|33
BS2|274|dart_ElectronicAutomationDevelopmentGross|전산자동화개발|A17||33
BS2|275|dart_GovernmentGrantsElectronicAutomationDevelopmentGross|정부보조금|A17|c|34
BS2|276|dart_AccumulatedDepreciationElectronicAutomationDevelopmentGross|감가상각누계액|A17|c|33
BS2|277|dart_AccumulatedImpairmentLossElectronicAutomationDevelopmentGross|손상차손누계액|A17|c|33
BS2|278|dart_LandRightGross|차지권|A17||33
BS2|279|dart_GovernmentGrantsLandRightGross|정부보조금|A17|c|34
BS2|280|dart_AccumulatedDepreciationLandRightGross|감가상각누계액|A17|c|33
BS2|281|dart_AccumulatedImpairmentLossLandRightGross|손상차손누계액|A17|c|33
BS2|282|dart_MiningRightsGross|채굴권|A17||33
BS2|283|dart_GovernmentGrantsMiningRightsGross|정부보조금|A17|c|34
BS2|284|dart_AccumulatedDepreciationMiningRightsGross|감가상각누계액|A17|c|33
BS2|285|dart_AccumulatedImpairmentLossMiningRightsGross|손상차손누계액|A17|c|33
BS2|286|dart_LandUseRightGross|토지사용권|A17||33
BS2|287|dart_GovernmentGrantsLandUseRightGross|정부보조금|A17|c|34
BS2|288|dart_AccumulatedDepreciationLandUseRightGross|감가상각누계액|A17|c|33
BS2|289|dart_AccumulatedImpairmentLossLandUseRightGross|손상차손누계액|A17|c|33
BS2|290|dart_IntangibleAssetsUnderDevelopmentGross|개발 중인 무형자산|A17||33
BS2|291|dart_GovernmentGrantsIntangibleAssetsUnderDevelopmentGross|정부보조금|A17|c|34
BS2|292|dart_AccumulatedImpairmentLossIntangibleAssetsUnderDevelopmentGross|손상차손누계액|A17|c|33
BS2|293|dart_NonCurrentEmissionRightGross|비유동배출권|A17||19
BS2|294|dart_GovernmentGrantsNonCurrentEmissionRightGross|정부보조금|A17|c|20
BS2|295|dart_AccumulatedImpairmentLossNonCurrentEmissionRightGross|손상차손누계액|A17|c|21
BS2|296|dart_OtherIntangibleAssetsGross|기타무형자산|A17||33
BS2|297|dart_GovernmentGrantsOtherIntangibleAssetsGross|정부보조금|A17|c|34
BS2|298|dart_AccumulatedDepreciationOtherIntangibleAssetsGross|감가상각누계액|A17|c|33
BS2|299|dart_AccumulatedImpairmentLossOtherIntangibleAssetsGross|손상차손누계액|A17|c|33
BS2|300|ifrs_OtherNoncurrentFinancialAssets|기타비유동금융자산|A12||35
BS2|301|dart_NonCurrentAvailableForSaleFinancialAssets|비유동매도가능금융자산|A12||35
BS2|302|ifrs_NoncurrentFinancialAssetsMeasuredAtFairValueThroughOtherComprehensiveIncome|비유동 기타포괄손익-공정가치 측정 금융자산|A12||11
BS2|303|ifrs_NoncurrentInvestmentsInEquityInstrumentsDesignatedAtFairValueThroughOtherComprehensiveIncome|비유동 기타포괄손익-공정가치 측정 지정 지분상품 투자|A12||12
BS2|304|dart_NonCurrentFinancialAssetsHeldToMaturity|비유동만기보유금융자산|A12||35
BS2|305|ifrs_NoncurrentFinancialAssetsAtAmortisedCost|비유동 상각후원가 측정 금융자산|A12||13
BS2|306|dart_NonCurrentFairValueFinancialAsset|비유동당기손익인식금융자산|A12||35
BS2|307|ifrs_NoncurrentFinancialAssetsAtFairValueThroughProfitOrLossDesignatedUponInitialRecognition|비유동 당기손익-공정가치 측정 지정 금융자산|A12||15
BS2|308|ifrs_NoncurrentFinancialAssetsAtFairValueThroughProfitOrLossMandatorilyMeasuredAtFairValue|비유동 당기손익-공정가치 의무 측정 금융자산|A12||14
BS2|309|dart_NonCurrentFirmCommitmentAsset|비유동확정계약자산|A12||35
BS2|310|dart_NonCurrentDerivativeAssets|비유동파생상품자산|A12||35
BS2|311|dart_InvestedAssetForPostemploymentBenefit|퇴직급여운용자산/퇴직연금운용자산|A20||36
BS2|312|dart_DepositsForSeveranceInsurance|퇴직보험예치금|A20||36
BS2|313|ifrs_InvestmentsInSubsidiariesJointVenturesAndAssociates|종속기업, 조인트벤처와 관계기업에 대한 투자자산|A13||37
BS2|314|ifrs_InvestmentsInSubsidiaries|종속기업에 대한 투자자산|A13||37
BS2|315|ifrs_InvestmentsInJointVentures|조인트벤처에 대한 투자자산|A13||37
BS2|316|ifrs_InvestmentsInAssociates|관계기업에 대한 투자자산|A13||37
BS2|317|ifrs_InvestmentAccountedForUsingEquityMethod|지분법적용 투자지분|A13||37
BS2|318|dart_NonCurrentBiologicalAssetsGross|비유동생물자산|A20||16
BS2|319|dart_GovernmentGrantsNonCurrentBiologicalAssetsGross|정부보조금|A20|c|38
BS2|320|dart_AccumulatedDepreciationNonCurrentBiologicalAssetsGross|감가상각누계액|A20|c|17
BS2|321|dart_AccumulatedImpairmentLossNonCurrentBiologicalAssetsGross|손상차손누계액|A20|c|17
BS2|322|ifrs_DeferredTaxAssets|이연법인세자산|A18||39
BS2|323|dart_NoncurrentNoncashAssetsPledgedAsCollateralForWhichTransfereeHasRightByContractOrCustomToSellOrRepledgeCollateral|양수자가 계약이나 관행에 따라 담보물을 매도하거나 다시 담보로 제공할 권리를 가지고 있는 비유동 비현금담보물|A20||22
BS2|324|dart_OtherNonCurrentAssets|기타비유동자산|A20||40
BS2|325|ifrs_Assets|자산총계||t|41
BS2|326|ifrs_LiabilitiesAbstract|부채||t|41
BS2|327|ifrs_CurrentLiabilities|유동부채||t|1
BS2|328|ifrs_TradeAndOtherCurrentPayables|매입채무 및 기타유동채무|L01||42
BS2|329|dart_ShortTermTradePayables|단기매입채무|L01||43
BS2|330|dart_ShortTermDueToCustomersForContractWork|단기초과청구공사|L02||43
BS2|331|ifrs_CurrentContractLiabilities|유동계약부채|L02||7
BS2|332|dart_ShortTermOtherPayables|단기미지급금|L01||43
BS2|333|ifrs_DividendsPayable|미지급배당금|L01||43
BS2|334|dart_ShortTermAccruedExpenses|단기미지급비용|L01||43
BS2|335|dart_ShortTermGuaranteeDepositRent|단기임대보증금|L01||43
BS2|336|dart_ShortTermOtherGuaranteeDepositReceived|단기기타보증금|L01||43
BS2|337|dart_ShortTermWithholdings|단기예수금|L10||43
BS2|338|dart_ShortTermCollectionWithholdings|추심예수금|L10||43
BS2|339|dart_CurrentValueAddedTaxPayables|부가가치세예수금|L10||43
BS2|340|dart_ShortTermGuaranteeDepositWithholdings|단기예수보증금|L10||43
BS2|341|dart_ShortTermAdvancesCustomers|단기선수금|L10||43
BS2|342|dart_AdvancesOnConstructionContracts|공사선수금|L10||43
BS2|343|dart_AdvancesFromHouseOfficeSales|분양선수금|L10||43
BS2|344|dart_ShortTermAdvancesInvestement|투자선수금|L10||43
BS2|345|ifrs_DeferredIncomeClassifiedAsCurrent|단기이연수익|L10||43
BS2|346|dart_ShortTermIncomeReceivedInAdvance|단기선수수익|L10||43
BS2|347|dart_ShortTermRentReceivedInAdvance|단기선수임대료|L10||43
BS2|348|ifrs_ShorttermBorrowings|단기차입금|L03||43
BS2|349|ifrs_CurrentPortionOfLongtermBorrowings|유동성장기차입금|L04||43
BS2|350|dart_CurrentPortionOfLongtermOtherPayables|유동성장기미지급금|L01||43
BS2|351|dart_CurrentPortionOfBonds|유동성사채|L04||43
BS2|352|dart_CurrentPortionOfConvertibleBonds|유동성전환사채|L05||43
BS2|353|dart_CurrentPortionOfBondWithWarrant|유동성신주인수권부사채|L05||43
BS2|354|dart_CurrentPortionOfConvertibleRedeemablePreferredStockLiabilities|유동성전환상환우선주부채|L05||43
BS2|355|dart_CurrentPortionOfExchangeableBond|유동성교환사채|L05||43
BS2|356|dart_CurentPortionOfFinanceLeaseLiabilities|유동성금융리스부채|L07||43
BS2|357|ifrs_CurrentLeaseLiabilities|유동리스부채|L07||44
BS2|358|dart_CurrentWorkoutPayables|유동회생채무|L06||43
BS2|359|dart_PaymentsOfIncomeTaxesPayable|미지급법인세|L08||45
BS2|360|ifrs_CurrentTaxLiabilities|당기법인세부채|L08||45
BS2|361|ifrs_OtherCurrentFinancialLiabilities|기타유동금융부채|L06||46
BS2|362|dart_CurrentFinancialLiabilitiesHeldForTrading|유동단기매매금융부채|L06||46
BS2|363|ifrs_CurrentFinancialLiabilitiesAtFairValueThroughProfitOrLossClassifiedAsHeldForTrading|유동 단기매매정의 충족 금융부채|L06||47
BS2|364|dart_CurrentFinancialLiabilitiesDesignationAsAtFairValueThroughProfitOrLoss|유동당기손익인식지정금융부채|L06||48
BS2|365|ifrs_CurrentFinancialLiabilitiesAtFairValueThroughProfitOrLossDesignatedUponInitialRecognition|유동 당기손익-공정가치 측정 지정 금융부채|L06||49
BS2|366|ifrs_CurrentFinancialLiabilitiesAtAmortisedCost|유동 상각후원가 측정 금융부채|L06||50
BS2|367|dart_CurrentFinancialGuaranteeLiabilities|유동금융보증부채|L06||51
BS2|368|dart_CurrentDerivativeLiabilities|유동파생상품부채|L06||48
BS2|369|dart_CurrentFirmCommitmentLiabilities|유동확정계약부채|L06||48
BS2|370|ifrs_CurrentProvisions|유동충당부채|L09||52
BS2|371|ifrs_CurrentProvisionsForEmployeeBenefits|유동종업원급여충당부채|L09||53
BS2|372|dart_CurrentProvisionsForProductWarranties|유동판매보증충당부채|L09||54
BS2|373|dart_CurrentProvisionsForConstructionWarranties|유동하자보수충당부채|L09||54
BS2|374|dart_CurrentProvisionsForReturnedGoods|유동반품충당부채|L09||54
BS2|375|dart_CurrentProvisionForConstructionLosses|유동공사손실충당부채|L09||54
BS2|376|ifrs_ShorttermWarrantyProvision|단기제품보증충당부채|L09||54
BS2|377|ifrs_ShorttermRestructuringProvision|단기구조조정충당부채|L09||54
BS2|378|ifrs_ShorttermLegalProceedingsProvision|단기법적소송충당부채|L09||54
BS2|379|ifrs_ShorttermOnerousContractsProvision|단기손실부담계약충당부채|L09||54
BS2|380|ifrs_ShorttermProvisionForDecommissioningRestorationAndRehabilitationCosts|단기 사후처리, 복구, 정화 비용을 위한 충당부채|L09||54
BS2|381|ifrs_ShorttermMiscellaneousOtherProvisions|그 밖의 기타단기충당부채|L09||54
BS2|382|ifrs_LiabilitiesIncludedInDisposalGroupsClassifiedAsHeldForSale|매각예정으로 분류된 처분자산집단에 포함된 부채|L11||55
BS2|383|dart_OtherCurrentLiabilities|기타유동부채|L10||40
BS2|384|dart_CurrentEmissionLiabilities|유동배출부채|L10||56
BS2|385|ifrs_NoncurrentLiabilities|비유동부채||t|1
BS2|386|dart_LongTermTradeAndOtherNonCurrentPayables|장기매입채무 및 기타비유동채무|L12||43
BS2|387|dart_LongTermTradePayablesGross|장기매입채무|L12||43
BS2|388|dart_PresentValueDiscountsLongTermTradePayablesGross|현재가치할인차금|L12|c|43
BS2|389|dart_LongTermDueToCustomersForContractWork|장기초과청구공사|L13||43
BS2|390|ifrs_NoncurrentContractLiabilities|비유동계약부채|L13||7
BS2|391|dart_LongTermOtherPayablesGross|장기미지급금|L12||43
BS2|392|dart_PresentValueDiscountsLongTermOtherPayablesGross|현재가치할인차금|L12|c|43
BS2|393|dart_LongTermAccruedExpensesGross|장기미지급비용|L12||43
BS2|394|dart_PresentValueDiscountsLongTermAccruedExpensesGross|현재가치할인차금|L12|c|43
BS2|395|dart_LongTermGuaranteeDepositRentGross|장기임대보증금|L12||43
BS2|396|dart_PresentValueDiscountsLongTermGuaranteeDepositRentGross|현재가치할인차금|L12|c|43
BS2|397|dart_LongTermOtherGuaranteeDepositReceivedGross|장기기타보증금|L12||43
BS2|398|dart_PresentValueDiscountsLongTermOtherGuaranteeDepositReceivedGross|현재가치할인차금|L12|c|43
BS2|399|dart_LongTermWithholdingsBanks|장기예수금|L21||43
BS2|400|dart_PresentValueDiscountsLongTermWithholdingsBanks|현재가치할인차금|L21|c|43
BS2|401|dart_LongTermGuaranteeDepositWithholdings|장기예수보증금|L12||43
BS2|402|dart_PresentValueDiscountsLongTermGuaranteeDepositWithholdings|현재가치할인차금|L12|c|43
BS2|403|dart_LongTermAdvancesCustomers|장기선수금|L21||43
BS2|404|dart_PresentValueDiscountsLongTermAdvancesCustomers|현재가치할인차금|L21|c|43
BS2|405|dart_LongTermAdvancesOnConstructionContracts|장기공사선수금|L21||43
BS2|406|dart_PresentValueDiscountsLongTermAdvancesOnConstructionContracts|현재가치할인차금|L21|c|43
BS2|407|ifrs_DeferredIncomeClassifiedAsNoncurrent|장기이연수익|L21||43
BS2|408|dart_PresentValueDiscountsDeferredIncomeClassifiedAsNoncurrent|현재가치할인차금|L21|c|43
BS2|409|dart_LongTermIncomeReceivedInAdvance|장기선수수익|L21||43
BS2|410|dart_LongTermRentReceivedInAdvance|장기선수임대료|L21||43
BS2|411|dart_PresentValueDiscountsLongTermRentReceivedInAdvance|현재가치할인차금|L21|c|43
BS2|412|dart_LongTermBorrowingsGross|장기차입금|L14||48
BS2|413|dart_PresentValueDiscountsLongTermBorrowingsGross|현재가치할인차금|L14|c|48
BS2|414|dart_BondsIssued|사채|L15||48
BS2|415|dart_RedemptionPremiumOnBondsIssued|사채상환할증금|L15||48
BS2|416|dart_DiscountOnBondsIssued|사채할인발행차금|L15|c|48
BS2|417|dart_PremiumOnBondsIssued|사채할증발행차금|L15||48
BS2|418|dart_ConvertibleBonds|전환사채|L16||48
BS2|419|dart_RedemptionPremiumOnConvertibleBonds|전환사채상환할증금|L16||48
BS2|420|dart_ConversionRightsAdjustmentOfConvertibleBonds|전환사채전환권조정|L16|c|48
BS2|421|dart_DiscountOnConvertibleBonds|전환사채할인발행차금|L16|c|48
BS2|422|dart_PremiumOnConvertibleBonds|전환사채할증발행차금|L16||48
BS2|423|dart_BondWithWarrant|신주인수권부사채|L16||48
BS2|424|dart_RedemptionPremiumOnBondWithWarrant|신주인수권부사채상환할증금|L16||48
BS2|425|dart_DiscountOnBondWithWarrant|신주인수권부사채할인발행차금|L16|c|48
BS2|426|dart_PremiumOnBondWithWarrant|신주인수권부사채할증발행차금|L16||48
BS2|427|dart_ConvertibleRedeemablePreferredStockLiabilities|전환상환우선주부채|L16||48
BS2|428|dart_RedemptionPremiumOnConvertibleRedeemablePreferredStockLiabilities|전환상환우선주부채상환할증금|L16||48
BS2|429|dart_DiscountOnConvertibleRedeemablePreferredStockLiabilities|전환상환우선주부채할인발행차금|L16|c|48
BS2|430|dart_PremiumOnConvertibleRedeemablePreferredStockLiabilities|전환상환우선주부채할증발행차금|L16||48
BS2|431|dart_ExchangeableBonds|교환사채|L16||48
BS2|432|dart_RedemptionPremiumOnExchangeableBonds|교환사채상환할증금|L16||48
BS2|433|dart_ExchangeableRightsAdjustmentOfExchangeableBonds|교환사채전환권조정|L16|c|48
BS2|434|dart_DiscountOnExchangeableBonds|교환사채할인발행차금|L16|c|48
BS2|435|dart_PremiumOnExchangeableBonds|교환사채할증발행차금|L16||48
BS2|436|dart_NonCurrentFinanceLeaseLiabilities|비유동금융리스부채|L17||57
BS2|437|ifrs_NoncurrentLeaseLiabilities|비유동리스부채|L17||44
BS2|438|dart_NonCurrentWorkoutPayables|비유동회생채무|L18||48
BS2|439|ifrs_OtherNoncurrentFinancialLiabilities|기타비유동금융부채|L18||58
BS2|440|dart_NonCurrentFinancialLiabilitiesAtFairValueThroughProfitOrLoss|비유동당기손익인식금융부채|L18||48
BS2|441|ifrs_NoncurrentFinancialLiabilitiesAtFairValueThroughProfitOrLossClassifiedAsHeldForTrading|비유동 단기매매정의 충족 금융부채|L18||47
BS2|442|ifrs_NoncurrentFinancialLiabilitiesAtFairValueThroughProfitOrLossDesignatedUponInitialRecognition|비유동 당기손익-공정가치 측정 지정 금융부채|L18||49
BS2|443|ifrs_NoncurrentFinancialLiabilitiesAtAmortisedCost|비유동 상각후원가 측정 금융부채|L18||50
BS2|444|dart_NonCurrentFinancialGuaranteeLiabilities|비유동금융보증부채|L18||51
BS2|445|dart_NonCurrentDerivativeLiabilities|비유동파생상품부채|L18||48
BS2|446|dart_NonCurrentFirmCommitmentLiabilities|비유동확정계약부채|L18||48
BS2|447|ifrs_NoncurrentProvisions|비유동충당부채|L19||53
BS2|448|ifrs_NoncurrentProvisionsForEmployeeBenefits|비유동종업원급여충당부채|L19||53
BS2|449|dart_NonCurrentProvisionsForReturnedGoods|비유동반품충당부채|L19||54
BS2|450|dart_NonCurrentProvisionsForConstructionWarranties|비유동하자보수충당부채|L19||54
BS2|451|dart_NonCurrentProvisionsForProductWarranties|비유동판매보증충당부채|L19||54
BS2|452|dart_NonCurrentProvisionForConstructionLosses|비유동공사손실충당부채|L19||54
BS2|453|ifrs_LongtermWarrantyProvision|장기제품보증충당부채|L19||54
BS2|454|ifrs_LongtermRestructuringProvision|장기구조조정충당부채|L19||54
BS2|455|ifrs_LongtermLegalProceedingsProvision|장기법적소송충당부채|L19||54
BS2|456|ifrs_LongtermOnerousContractsProvision|장기손실부담계약충당부채|L19||54
BS2|457|ifrs_LongtermProvisionForDecommissioningRestorationAndRehabilitationCosts|장기 사후처리, 복구, 정화 비용을 위한 충당부채|L19||54
BS2|458|ifrs_LongtermMiscellaneousOtherProvisions|그 밖의 기타장기충당부채|L19||54
BS2|459|dart_PostemploymentBenefitObligations|퇴직급여부채|L20||59
BS2|460|dart_PresentValueOfDefinedBenefitObligation|확정급여채무의현재가치|L20||60
BS2|461|dart_FairValueOfPlanAssets|사외적립자산의공정가치|L20|c|36
BS2|462|dart_InvestedAssetForPostemploymentBenefitContraAccount|퇴직급여운용자산/퇴직연금운용자산|L20|c|36
BS2|463|dart_DepositsForSeveranceInsuranceContraAccount|퇴직보험예치금|L20|c|36
BS2|464|ifrs_DeferredTaxLiabilities|이연법인세부채|L22||39
BS2|465|dart_OtherNonCurrentLiabilities|기타비유동부채|L21||40
BS2|466|dart_NonCurrentEmissionLiabilities|비유동배출부채|L21||56
BS2|467|ifrs_Liabilities|부채총계||t|41
BS2|468|ifrs_EquityAbstract|자본||t|41
BS2|469|ifrs_IssuedCapital|자본금|E01||61
BS2|470|dart_IssuedCapitalOfCommonStock|보통주자본금|E01||62
BS2|471|dart_IssuedCapitalOfPreferredStock|우선주자본금|E01||62
BS2|472|dart_CapitalSurplus|자본잉여금|E02||62
BS2|473|ifrs_SharePremium|주식발행초과금|E02||62
BS2|474|dart_GainsCapitalReduction|감자차익|E02||62
BS2|475|dart_GainsSaleTreasuryStock|자기주식처분이익|E02||62
BS2|476|dart_ConsiderationConversionRightsCapitalSurplus|전환권대가|E02||62
BS2|477|dart_ConsiderationStockWarrantsCapitalSurplus|신주인수권대가|E02||62
BS2|478|dart_ConsiderationExchangeableRightsCapitalSurplus|교환권대가|E02||62
BS2|479|dart_OtherCapitalSurplus|기타자본잉여금|E02||62
BS2|480|dart_ElementsOfOtherStockholdersEquity|기타자본구성요소|E03|e|62
BS2|481|dart_CapitalStockSubscribe|신주청약증거금|E03||62
BS2|482|dart_DiscountStockIssuance|주식할인발행차금|E03|c|62
BS2|483|ifrs_TreasuryShares|자기주식|E03|c|62
BS2|484|dart_LossesCapitalReduction|감자차손|E03|c|62
BS2|485|dart_LossesSaleTreasuryStock|자기주식처분손실|E03|c|62
BS2|486|dart_StockOptions|주식선택권|E03||62
BS2|487|dart_NonVestingStocks|미가득주식|E03|c|62
BS2|488|dart_DebtEquitySwap|출자전환채무|E03||62
BS2|489|dart_OtherCapitalAdjustments|기타자본조정|E03|e|62
BS2|490|dart_OtherComprehensiveIncomeLossAccumulatedAmount|기타포괄손익누계액|E04|e|62
BS2|491|dart_OtherComprehensiveIncomeGainsLossesOnRevaluation|재평가잉여금|E04||62
BS2|492|dart_OtherComprehensiveIncomeGainsLossesOnRemeasurementsOfDefinedBenefitPlans|확정급여제도의 재측정손익|E04|e|62
BS2|493|dart_GainsValuationAvailableForSaleFinancialAssets|매도가능금융자산평가이익|E04||62
BS2|494|dart_LossValuationAvailableForSaleFinancialAssets|매도가능금융자산평가손실|E04|c|62
BS2|495|dart_ReserveOfGainsOnFinancialAssetsMeasuredAtFairValueThroughOtherComprehensiveIncome|기타포괄손익-공정가치 측정 금융자산 평가이익 적립금|E04||63
BS2|496|dart_ReserveOfLossesOnFinancialAssetsMeasuredAtFairValueThroughOtherComprehensiveIncome|기타포괄손익-공정가치 측정 금융자산 평가손실 적립금|E04|c|63
BS2|497|dart_ReserveOfGainsOnHedgingInstrumentsThatHedgeInvestmentsInEquityInstruments|지분상품투자에 대한 위험회피수단 평가이익 적립금|E04||63
BS2|498|dart_ReserveOfLossesOnHedgingInstrumentsThatHedgeInvestmentsInEquityInstruments|지분상품투자에 대한 위험회피수단 평가손실 적립금|E04|c|63
BS2|499|ifrs_ReserveOfChangeInValueOfTimeValueOfOptions|옵션의 시간가치 변동 적립금|E04|e|64
BS2|500|ifrs_ReserveOfChangeInValueOfForwardElementsOfForwardContracts|선도계약의 선도요소 가치 변동 적립금|E04|e|65
BS2|501|ifrs_ReserveOfChangeInValueOfForeignCurrencyBasisSpreads|외화베이시스스프레드 변동 적립금|E04|e|65
BS2|502|dart_ReserveOfGainsFromInvestmentsInEquityInstruments|지분상품투자 평가이익 적립금|E04||63
BS2|503|dart_ReserveOfLossesFromInvestmentsInEquityInstruments|지분상품투자 평가손실 적립금|E04|c|63
BS2|504|ifrs_ReserveOfChangeInFairValueOfFinancialLiabilityAttributableToChangeInCreditRiskOfLiability|신용위험 변동에 의한 금융부채 공정가치 변동 적립금|E04|e|63
BS2|505|dart_GainsCumulativeEffectForeignCurrencyTranslation|해외사업환산이익|E04||62
BS2|506|dart_LossesCumulativeEffectForeignCurrencyTranslation|해외사업환산손실|E04|c|62
BS2|507|dart_GainsValuationDerivativesCashFlowHedge|현금흐름위험회피파생상품평가이익|E04||62
BS2|508|dart_LossesValuationDerivativesCashFlowHedge|현금흐름위험회피파생상품평가손실|E04|c|62
BS2|509|dart_ComprehensiveIncomeGainsLossesEquityMethodSecurities|지분법기타포괄손익변동|E04|e|62
BS2|510|ifrs_RetainedEarnings|이익잉여금(결손금)|E05|e|62
BS2|511|dart_LegalReserve|이익준비금|E05||62
BS2|512|dart_AppropriatedRetainedEarningsOtherLegalReserves|기타법정적립금|E05||62
BS2|513|dart_VoluntaryReserves|임의적립금|E05||62
BS2|514|dart_RetainedEarningsBeforeAppropriationsAccumulatedDeficitBeforeDisposition|미처분이익잉여금(미처리결손금)|E05|e|62
BS2|515|ifrs_Equity|자본총계||t|0
BS2|516|ifrs_EquityAndLiabilities|자본과부채총계||t|0
IS2|0|ifrs_IncomeStatementAbstract|손익계산서||t|0
IS2|1|ifrs_Revenue|수익(매출액)|R01||66
IS2|2|ifrs_RevenueFromSaleOfGoods|재화의 판매로 인한 수익(매출액)|R01||67
IS2|3|dart_RevenueFromSaleOfGoodsProduct|제품매출액|R01||67
IS2|4|dart_RevenueFromSaleOfGoodsMerchandise|상품매출액|R01||67
IS2|5|dart_RevenueFromSaleOfGoodsRawMaterial|원재료매출액|R01||67
IS2|6|dart_RevenueFromSaleOfGoodsFishing|어획물매출액|R01||67
IS2|7|dart_RevenueFromSaleOfGoodsTire|타이어매출|R01||67
IS2|8|ifrs_RevenueFromRenderingOfServices|용역의 제공으로 인한 수익(매출액)|R01||67
IS2|9|dart_RevenueFromServices|용역매출액|R01||67
IS2|10|dart_RevenueFromRenderingOfServicesGame|게임매출액|R01||67
IS2|11|dart_RevenueFromRenderingOfServicesEducation|교육사업매출액|R01||67
IS2|12|dart_RevenueFromRenderingOfServicesFinanceBusiness|금융업매출액|R01||67
IS2|13|dart_RevenueFromSaleOfGoodsGasRecharge|가스충전매출액|R01||67
IS2|14|dart_RevenueFromRenderingOfServicesBroadcastBusiness|방송사업매출액|R01||67
IS2|15|dart_RevenueFromRenderingOfServicesBroadcastProgram|방송프로그램 매출액|R01||67
IS2|16|dart_RevenueFromRenderingOfServicesDistribution|물류매출액|R01||67
IS2|17|dart_RevenueFromRenderingOfServicesRental|임대수익|R01||67
IS2|18|dart_RevenueFromRenderingOfServicesProcession|임가공매출|R01||67
IS2|19|dart_RevenueFromRenderingOfServicesMovieShow|영화상영수익|R01||67
IS2|20|dart_RevenueFromSaleOfGoodsFood|외식사업매출액|R01||67
IS2|21|dart_RevenueFromRenderingOfServicesTransportation|운송매출|R01||67
IS2|22|dart_RevenueFromRenderingOfServicesMaintenance|정비매출|R01||67
IS2|23|dart_RevenueFromRenderingOfServicesCommission|수수료매출|R01||67
IS2|24|dart_RevenueFromRenderingOfServicesEducationInstitute|학원매출|R01||67
IS2|25|dart_RevenueFromNaturalResourcesExploration|해외자원개발수입|R01||67
IS2|26|dart_RevenueFromHotelService|호텔매출액|R01||67
IS2|27|ifrs_RevenueFromConstructionContracts|건설계약으로 인한 수익(매출액)|R01||67
IS2|28|dart_RevenueFromConstruction|공사수익|R01||67
IS2|29|dart_RevenueFromSaleOfGoodsRealEstate|분양매출(수익)|R01||67
IS2|30|dart_RevenueContributionToConstruction|공사부담금수익|R01||67
IS2|31|ifrs_RevenueFromRoyalties|로열티수익(매출액)|R01||67
IS2|32|ifrs_RevenueFromInterest|이자수익(매출액)|R01||67
IS2|33|ifrs_InterestRevenueCalculatedUsingEffectiveInterestMethod|유효이자율법 계산 이자수익|R01||66
IS2|34|ifrs_RevenueFromDividends|배당수익(매출액)|R01||67
IS2|35|dart_RevenueGovernmentGrant|정부보조금수익(매출액)|R01||67
IS2|36|ifrs_OtherRevenue|기타수익(매출액)|R01||67
IS2|37|ifrs_CostOfSales|매출원가|C01||68
IS2|38|dart_CostOfSalesFromSaleOfGoods|재화의 판매로 인한 수익(매출액)에 대한 매출원가|C01||68
IS2|39|dart_CostOfSalesFromSaleOfGoodsProduct|제품매출원가|C01||68
IS2|40|dart_CostOfSalesFromSaleOfGoodsMerchandises|상품매출원가|C01||68
IS2|41|dart_CostOfSalesFromSaleOfGoodsRawMaterial|원재료매출원가|C01||68
IS2|42|dart_CostOfSalesFromSaleOfGoodsFishing|어획물매출원가|C01||68
IS2|43|dart_CostOfSalesFromSaleOfGoodsTire|타이어매출원가|C01||68
IS2|44|dart_CostOfSalesFromRenderingOfServices|용역의 제공으로 인한 수익(매출액)에 대한 매출원가|C01||68
IS2|45|dart_CostOfSalesFromServices|용역매출원가|C01||68
IS2|46|dart_CostOfSalesFromRenderingOfServicesGames|게임매출원가|C01||68
IS2|47|dart_CostOfSalesFromRenderingOfServicesEducationBusiness|교육사업매출원가|C01||68
IS2|48|dart_CostOfSalesFromRenderingOfServicesFinanceBusiness|금융업매출원가|C01||68
IS2|49|dart_CostOfSalesFromSaleOfGoodsGasRecharge|가스충전매출원가|C01||68
IS2|50|dart_CostOfSalesFromRenderingOfServicesBroadcastBusiness|방송사업원가|C01||68
IS2|51|dart_CostOfSalesFromRenderingOfServicesBroadcastProgram|방송프로그램 매출원가|C01||68
IS2|52|dart_CostOfSalesFromRenderingOfServicesDistribution|물류매출원가/유통매출원가|C01||68
IS2|53|dart_CostOfSalesFromRenderingOfServicesRental|임대매출원가/임대수익원가|C01||68
IS2|54|dart_CostOfSalesFromRenderingOfServicesProcession|임가공매출원가|C01||68
IS2|55|dart_CostOfSalesFromRenderingOfServicesMovieShow|영화상영원가|C01||68
IS2|56|dart_CostOfSalesFromSaleOfGoodsFood|외식사업매출원가|C01||68
IS2|57|dart_CostOfSalesFromRenderingOfServicesTransportation|운송매출원가|C01||68
IS2|58|dart_CostOfSalesFromRenderingOfServicesMaintenance|정비매출원가|C01||68
IS2|59|dart_CostOfSalesFromRenderingOfServicesCommission|수수료매출원가|C01||68
IS2|60|dart_CostOfSalesFromRenderingOfServicesEducationInstitute|학원매출원가|C01||68
IS2|61|dart_CostOfRevenueNaturalResourcesExploration|해외자원개발원가|C01||68
IS2|62|dart_CostOfRevenueHotelService|호텔매출원가|C01||68
IS2|63|dart_CostOfSalesFromConstructionContracts|건설계약으로 인한 수익(매출액)에 대한 매출원가|C01||68
IS2|64|dart_CostOfSalesFromConstruction|공사매출원가|C01||68
IS2|65|dart_CostOfSalesFromSaleOfGoodsRealEstate|분양매출원가|C01||68
IS2|66|dart_CostOfSalesFromRoyalties|로열티수익(매출액)에 대한 매출원가|C01||68
IS2|67|dart_CostOfSalesFromInterest|이자수익(매출액)에 대한 매출원가|C01||68
IS2|68|dart_CostOfSalesFromDividends|배당수익(매출액)에 대한 매출원가|C01||68
IS2|69|dart_OtherCostOfSales|기타수익(매출액)에 대한 매출원가|C01||68
IS2|70|ifrs_GrossProfit|매출총이익||t|69
IS2|71|dart_TotalSellingGeneralAdministrativeExpenses|판매비와관리비|S01||70
IS2|72|dart_SalariesWages|급여|S01||71
IS2|73|dart_Bonus|상여|S01||71
IS2|74|dart_ProvisionForSeveranceIndemnities|퇴직급여|S01||71
IS2|75|dart_TerminationBenefits|해고급여|S01||71
IS2|76|dart_EmployeeBenefits|복리후생비|S01||71
IS2|77|dart_InsurancePremiums|보험료|S01||71
IS2|78|dart_DepreciationExpense|감가상각비|S01||71
IS2|79|dart_AmortisationExpense|무형자산상각비|S01||71
IS2|80|dart_BadDebtExpenses|대손상각비(대손충당금환입)|S01|e|71
IS2|81|dart_Commissions|지급수수료|S01||71
IS2|82|dart_AdvertisingExpenses|광고선전비|S01||71
IS2|83|dart_TrainingExpenses|교육훈련비|S01||71
IS2|84|dart_VehicleMaintenanceExpenses|차량유지비|S01||71
IS2|85|dart_PublicationExpenses|도서인쇄비|S01||71
IS2|86|dart_EntertainmentExpenses|접대비|S01||71
IS2|87|dart_RentalExpenses|임차료|S01||71
IS2|88|dart_CommunicationExpenses|통신비|S01||71
IS2|89|dart_FreightExpenses|운반비|S01||71
IS2|90|dart_TaxesDues|세금과공과|S01||71
IS2|91|dart_SupplyExpenses|소모품비|S01||71
IS2|92|dart_UtilityExpenses|수도광열비|S01||71
IS2|93|dart_RepairExpenses|수선비|S01||71
IS2|94|dart_OrdinaryDevelopmentExpense|경상개발비|S01||71
IS2|95|dart_TravelExpenses|여비교통비|S01||71
IS2|96|dart_AfterServiceExpenses|A/S비용|S01||71
IS2|97|dart_BuildingMaintenanceExpenses|건물관리비|S01||71
IS2|98|dart_SamplesExpenses|견본품비|S01||71
IS2|99|dart_ContractCancellationExpenses|계약해지손실|S01||71
IS2|100|dart_PollutionControlExpenses|공해방지비|S01||71
IS2|101|dart_LeaseExpenses|리스료|S01||71
IS2|102|dart_ImpairmentLossRecoveryOfAccountsReceivables|매출채권손상차손(환입)|S01|e|71
IS2|103|dart_AdministrativeExpensesForUnsoldHouseAndOffice|미분양주택관리비|S01||71
IS2|104|dart_ReturnedGoodsExpenses|반품비용|S01||71
IS2|105|dart_WarehouseExpenses|보관료|S01||71
IS2|106|dart_CompensationExpenses|보상비|S01||71
IS2|107|dart_HouseAndOfficeSalesAgentExpenses|분양대행수수료|S01||71
IS2|108|dart_RecruitExpenses|사원모집비|S01||71
IS2|109|dart_WorkersAccidentCompensationInsuranceExpenses|산재보험료|S01||71
IS2|110|dart_RevaluationLossOfBiologicalAsset|생물자산평가손실|S01||71
IS2|111|dart_LitigationExpenses|송무비|S01||71
IS2|112|dart_OrderGettingExpenses|수주비|S01||71
IS2|113|dart_ExperimentalResearchExpenses|시험비|S01||71
IS2|114|dart_EngagementExpenses|업무추진비|S01||71
IS2|115|dart_OutsourcingExpenses|외주용역비|S01||71
IS2|116|dart_GasAndOilExpenses|유류비|S01||71
IS2|117|dart_ElectricPowerExpense|전력비|S01||71
IS2|118|dart_ElectronicFacilitiesExpenses|전산비|S01||71
IS2|119|dart_InvestmentPropertyDepreciationExpense|투자부동산감가상각비|S01||71
IS2|120|dart_ProductWarrantyExpensesRecovery|판매보증비|S01||71
IS2|121|dart_ProductRepairExpenses|판매수리비|S01||71
IS2|122|dart_SalesPromotionExpenses|판매촉진비|S01||71
IS2|123|dart_PackingExpenses|포장비|S01||71
IS2|124|dart_ClothingExpenses|피복비|S01||71
IS2|125|dart_WarrantyExpenses|하자보수비|S01||71
IS2|126|dart_AcademicInvestigationExpenses|학술비|S01||71
IS2|127|dart_ExportOverallExpense|수출제비용|S01||71
IS2|128|dart_CeremonyExpenses|행사비|S01||71
IS2|129|dart_MembershipExpenses|협회비|S01||71
IS2|130|dart_ConferenceExpenses|회의비|S01||71
IS2|131|dart_OrdinaryTechnologyExpense|경상기술료|S01||71
IS2|132|dart_CondolenceExpense|경조금|S01||71
IS2|133|dart_ConstructionLoss|공사손실비|S01||71
IS2|134|dart_AdvertisementAgentExpense|광고대행료|S01||71
IS2|135|dart_InternationalSettleBurdenCharge|국제정산부담금|S01||71
IS2|136|dart_LicenseFee|라이센스비|S01||71
IS2|137|dart_NetworkContactSettleExpense|망접속정산비용|S01||71
IS2|138|dart_MediaPurchaseExpense|매체구입비|S01||71
IS2|139|dart_LiteratureProducingExpense|문헌제작비|S01||71
IS2|140|dart_ExpensesOfProvisionsForRestoration|복구충당부채전입액|S01||71
IS2|141|dart_ExpenseForManagementOfAffairs|사무관리비|S01||71
IS2|142|dart_MarketResearchExpense|시장조사비|S01||71
IS2|143|dart_OilExplorationExpense|유전탐사비|S01||71
IS2|144|dart_PersonalExpense|인건비|S01||71
IS2|145|dart_StampDuty|인세|S01||71
IS2|146|dart_RentalPropertyAdministrationExpense|임대자산관리비|S01||71
IS2|147|dart_LeaseholdAdministrationExpense|임차관리비|S01||71
IS2|148|dart_CopyrightExpense|저작권료|S01||71
IS2|149|dart_ExclusiveLineUseExpense|전용회선료|S01||71
IS2|150|dart_ContactLineExpense|접속료|S01||71
IS2|151|dart_ResearchExpense|조사분석비|S01||71
IS2|152|ifrs_SharebasedPaymentTransactions|주식보상비용(환입)|S01|e|71
IS2|153|dart_CarServiceExpense|지급용차료|S01||71
IS2|154|dart_ProgressExpense|진행비|S01||71
IS2|155|dart_CardLoanPurchaseExpense|카드채권매입비용|S01||71
IS2|156|dart_ClaimExpense|클레임비용|S01||71
IS2|157|dart_PrizeExpense|포상비|S01||71
IS2|158|dart_PublicRelationExpense|홍보비|S01||71
IS2|159|dart_MiscellaneousExpenses|기타판매비와관리비|S01||70
IS2|160|dart_OperatingIncomeLoss|영업이익(손실)||t|70
IS2|161|dart_OtherGains|기타이익|O01||69
IS2|162|dart_GainsOnValuationOfLongTermFinancialInstruments|금융상품평가이익|O01||72
IS2|163|dart_GainsOnDisposalsOfPropertyPlantAndEquipment|유형자산처분이익|O01||68
IS2|164|dart_ReversalsOfPropertyPlantAndEquipment|유형자산손상차손환입|O01||68
IS2|165|dart_GainsOnDisposalsOfIntangibleAssets|무형자산처분이익|O01||68
IS2|166|dart_ReversalOfImpairmentLossesOnIntangibleAssets|무형자산손상차손환입|O01||68
IS2|167|dart_GainsOnDisposalsOfHeldForTradingFinancialAssets|단기매매금융자산처분이익|O01||72
IS2|168|dart_GainsOnValuationOfHeldForTradingFinancialAssets|단기매매금융자산평가이익|O01||72
IS2|169|dart_GainsOnDisposalsOfFairValueFinancialLiabilities|당기손익인식금융부채처분이익|O01||72
IS2|170|dart_GainsOnValuationOfFairValueFinancialLiabilities|당기손익인식금융부채평가이익|O01||72
IS2|171|dart_GainsOnDisposalsOfFairValueFinancialAsset|당기손익인식금융자산처분이익|O01||72
IS2|172|dart_GainsOnValuationOfFairValueFinancialAsset|당기손익인식금융자산평가이익|O01||72
IS2|173|dart_GainsOnDisposalsOfAvailableForSaleFinancialAssets|매도가능금융자산처분이익|O01||72
IS2|174|dart_ReversalsOfImpairmentLossesOnAvailableForSaleFinancialAssets|매도가능금융자산손상차손환입|O01||72
IS2|175|dart_ReversalsOfImpairmentLossesOnInvestmentProperty|투자부동산손상차손환입|O01||68
IS2|176|dart_GainsOnDisposalsOfInvestmentProperty|투자부동산처분이익|O01||68
IS2|177|dart_GainsOnValuationOfInvestmentProperty|투자부동산평가이익|O01||68
IS2|178|dart_GainsOnValuationOfInvestmentAssets|투자자산평가이익|O01||68
IS2|179|dart_GainsOnDisposalsOfInvestments|투자자산처분이익|O01||68
IS2|180|dart_GainsOnDispositionOfReceivables|매출채권처분이익|O01||68
IS2|181|dart_GainsOnDisposalsOfInventory|재고자산처분이익|O01||68
IS2|182|dart_GainsOnDisposalsOfOtherNonCurrentAssets|기타비유동자산처분이익|O01||68
IS2|183|dart_ReversalsOfImpairmentLossesOnOtherNonCurrentAssets|기타비유동자산손상차손환입|O01||68
IS2|184|dart_GainsOnDisposalsOfNoncurrentAssetsOrDisposalGroupsClassifiedAsHeldForSale|매각예정자산처분이익|O01||68
IS2|185|dart_RevenueContributionToConstructionNonOperating|공사부담금수익(영업외)|O01||68
IS2|186|dart_GainsFromGovernmentGrants|정부보조금으로 인한 이익/보조금수익|O01||68
IS2|187|dart_ProfitsOfAssociatesAndJointVenturesAccountedForUsingEquityMethod|지분법이익|O01||73
IS2|188|dart_GainsOnSaleOfInvestmentAccountedForUsingEquityMethod|지분법투자주식처분이익|O01||68
IS2|189|dart_ReversalsOfImpairmentLossesOnAssociates|관계기업/공동기업투자손상차손환입|O01||68
IS2|190|dart_GainsOnSaleOfInvestmentsInAssociates|관계기업/공동기업투자처분이익|O01||68
IS2|191|dart_GainsOnSaleOfInvestmentsInSubsidiaries|종속기업투자주식처분이익|O01||68
IS2|192|ifrs_ReversalOfProvisionsForCostOfRestructuring|구조조정 충당부채의 환입|O01||68
IS2|193|dart_ReversalsOfProvisionsForProductWarranties|판매보증충당부채환입|O01||68
IS2|194|dart_ReversalsOfProvisionsForConstructionWarranty|하자보수충당부채환입|O01||68
IS2|195|dart_ReversalsOfProvisionsForReturnedGoods|반품충당부채환입액|O01||68
IS2|196|dart_ReversalsOfProvisionsForConstructionLosses|공사손실충당부채환입|O01||68
IS2|197|dart_ReversalsOfWarrantyProvision|제품보증충당부채환입|O01||68
IS2|198|dart_ReversalsOfLegalProceedingsProvision|법적소송충당부채환입|O01||68
IS2|199|dart_ReversalsOfOnerousContractsProvision|손실부담계약충당부채환입|O01||68
IS2|200|ifrs_OtherReversalsOfProvisions|기타충당부채의 환입|O01||68
IS2|201|dart_ReversalsOfInventories|재고자산평가손실환입|O01||68
IS2|202|dart_ReversalsOfAllowanceForOtherDoubtfulAccounts|기타대손충당금환입|O01||68
IS2|203|dart_IncomeTaxRefunds|법인세환급액|O01||68
IS2|204|dart_GainsOnReimbursementOrCompensation|보상 및 배상금수익|O01||68
IS2|205|dart_ByproductsProceeds|부산물수입|O01||68
IS2|206|dart_AmortizationOnNegativeGoodwill|염가매수차익|O01||68
IS2|207|dart_GainsFromRedemptionOfBonds|사채상환이익|O01||68
IS2|208|dart_RoyaltyIncome|기술료수입|O01||68
IS2|209|dart_GainsFromCommission|수입수수료|O01||68
IS2|210|dart_LentIncome|수입임대료|O01||68
IS2|211|dart_BountyIncome|수입장려금|O01||68
IS2|212|dart_GainsFromResearchSupportFund|연구비지원금(수익)|O01||68
IS2|213|dart_DelinquentChargeIncome|연체료수입|O01||68
IS2|214|dart_FreightIncome|운송수입|O01||68
IS2|215|dart_OperatingLeaseRevenuesNonOperating|운용리스수익|O01||68
IS2|216|dart_GainsFromAssetsContributed|자산수증이익|O01||68
IS2|217|dart_GainOnExemptionOfDebts|채무면제이익|O01||68
IS2|218|dart_RetirementPensionOperatingIncome|퇴직연금운용수익|O01||68
IS2|219|dart_GainsOnFuturesTransaction|선물거래이익|O01||68
IS2|220|dart_GainsOnTransactionOfForeignExchangeForward|통화선도거래이익|O01||68
IS2|221|dart_GainsOnValuationOfForeignExchangeForward|통화선도평가이익|O01||68
IS2|222|dart_GainsOnTransactionOfDerivativeFinancialInstrument|파생금융상품거래이익|O01||68
IS2|223|dart_GainsOnValuationOfDerivativeFinancialInstrument|파생금융상품평가이익|O01||68
IS2|224|dart_DividendIncomeNonOperating|배당금수익|O01||68
IS2|225|dart_GainArisingFromDifferenceBetweenCarryingAmountOfFinancialLiabilityExtinguishedAndConsiderationPaid|소멸된 금융부채의 장부금액과 지급된 금액 사이의 차이에서 발생한 이익|O01||72
IS2|226|dart_GainsFromBreachOfContract|위약금수입|O01||68
IS2|227|dart_GainsOnLitigationSettlements|소송사건의 이익|O01||68
IS2|228|dart_GainOnForeignExchangeTranslations|외화환산이익|O01||68
IS2|229|dart_GainsForeignCurrencyTransactions|외환차익|O01||68
IS2|230|dart_ImpairmentGainAndReversalOfImpairmentLossDeterminedInAccordanceWithIFRS9|K-IFRS 1109에 따라 결정된 손상차익 또는 손상차손환입|O01||74
IS2|231|dart_GainsArisingFromDifferenceBetweenPreviousAmortisedCostAndFairValueOfFinancialAssetsReclassifiedOutOfAmortisedCostIntoFairValueThroughProfitOrLossMeasurementCategory|상각후원가에서 당기손익-공정가치 측정 범주로 재분류된 금융자산의 상각후원가와 공정가치의 차이로 생기는 이익|O01||75
IS2|232|dart_CumulativeGainPreviouslyRecognisedInOtherComprehensiveIncomeArisingFromReclassificationOfFinancialAssetsOutOfFairValueThroughOtherComprehensiveIncomeIntoFairValueThroughProfitOrLossMeasurementCategory|기타포괄손익-공정가치에서 당기손익-공정가치 측정 금융자산으로 재분류시 기타포괄손익누적액 중 당기손익으로 재분류되는 이익|O01||76
IS2|233|dart_HedgingGainsForHedgeOfGroupOfItemsWithOffsettingRiskPositions|순포지션 위험회피이익|O01||77
IS2|234|dart_MiscellaneousIncome|잡이익|O01||68
IS2|235|dart_OtherLosses|기타손실|O02||69
IS2|236|dart_LossesOnValuationOfLongTermFinancialInstruments|금융상품평가손실|O02||68
IS2|237|dart_LossesOnDisposalsOfPropertyPlantAndEquipment|유형자산처분손실|O02||68
IS2|238|dart_WritedownsOfPropertyPlantAndEquipment|유형자산손상차손|O02||68
IS2|239|dart_LossesOnDisposalOfIntangibleAssets|무형자산처분손실|O02||68
IS2|240|dart_ImpairmentLossesOnIntangibleAssets|무형자산손상차손|O02||68
IS2|241|dart_LossesOnDisposalOfHeldForTradingFinancialAssets|단기매매금융자산처분손실|O02||72
IS2|242|dart_LossesOnValuationOfHeldForTradingFinancialAssets|단기매매금융자산평가손실|O02||72
IS2|243|dart_LossesOnDisposalOfFairValueFinancialLiabilities|당기손익인식금융부채처분손실|O02||72
IS2|244|dart_LossesOnValuationOfFairValueFinancialLiabilities|당기손익인식금융부채평가손실|O02||72
IS2|245|dart_LossesOnDisposalOfFairValueFinancialAsset|당기손익인식금융자산처분손실|O02||72
IS2|246|dart_LossesOnValuationOfFairValueFinancialAsset|당기손익인식금융자산평가손실|O02||72
IS2|247|dart_ImpairmentLossesOnAvailableForSaleFinancialAssets|매도가능금융자산손상차손|O02||72
IS2|248|dart_LossesOnDisposalOfAvailableForSaleFinancialAssets|매도가능금융자산처분손실|O02||72
IS2|249|dart_ImpairmentLossesOnInvestmentProperty|투자부동산손상차손|O02||68
IS2|250|dart_LossesOnDisposalOfInvestmentProperty|투자부동산처분손실|O02||68
IS2|251|dart_LossesOnValuationOfInvestmentProperty|투자부동산평가손실|O02||68
IS2|252|dart_LossesOnValuationOfInvestmentAssets|투자자산평가손실|O02||68
IS2|253|dart_LossesOnDisposalsOfInvestments|투자자산처분손실|O02||68
IS2|254|dart_LossesOnDispositionOfReceivables|매출채권처분손실|O02||68
IS2|255|dart_LossesOnDisposalsOfOtherNonCurrentAssets|기타비유동자산처분손실|O02||68
IS2|256|dart_LossesOnDisposalOfNonCurrentAssetsOrDisposalGroupsClassifiedAsHeldForSale|매각예정자산처분손실|O02||68
IS2|257|dart_LossesFromGovernmentGrants|정부보조금으로 인한 손실|O02||68
IS2|258|dart_LossesOfAssociatesAndJointVenturesAccountedForUsingEquityMethod|지분법손실|O02||73
IS2|259|dart_LossesOnSaleOfInvestmentAccountedForUsingEquityMethod|지분법투자주식처분손실|O02||68
IS2|260|dart_ImpairmentLossesOnAssociates|관계기업/공동기업투자손상차손|O02||68
IS2|261|dart_LossesOnSaleOfInvestmentsInAssociates|관계기업/공동기업투자처분손실|O02||68
IS2|262|dart_LossesOnSaleOfInvestmentsInSubsidiaries|종속기업투자주식처분손실|O02||68
IS2|263|ifrs_ExpenseOfRestructuringActivities|구조조정충당부채전입액|O02||68
IS2|264|dart_ExpensOfProvisionsForProductWarranties|판매보증충당부채전입액|O02||68
IS2|265|dart_ExpenseOfProvisionForConstructionWarranty|하자보수충당부채전입액|O02||68
IS2|266|dart_ExpensesOfProvisionsForReturnedGoods|반품충당부채전입액|O02||68
IS2|267|dart_ExpenseOfProvisionForConstructionLosses|공사손실충당부채전입액|O02||68
IS2|268|dart_ExpenseOfWarrantyProvision|제품보증충당부채전입액|O02||68
IS2|269|dart_ExpenseOfLegalProceedingsProvision|법적소송충당부채전입액|O02||68
IS2|270|dart_ExpenseOfOnerousContractsProvision|손실부담계약충당부채전입액|O02||68
IS2|271|dart_TransferToRserveForLossFromCompensationOfDamage|손해배상충당부채전입액|O02||68
IS2|272|dart_CompensationForDamage|손해배상금|O02||68
IS2|273|dart_OtherExpenseOfProvisions|기타충당부채의 전입액|O02||68
IS2|274|dart_WritedownsOfInventories|재고자산평가손실|O02||68
IS2|275|dart_AllowanceForOtherDoubtfulAccounts|기타의대손상각비|O02||68
IS2|276|dart_LossesFromRedemptionOfBonds|사채상환손실|O02||68
IS2|277|dart_LossesOnExemptionOfDebts|채무면제손실|O02||68
IS2|278|dart_LossesOnFuturesTransaction|선물거래손실|O02||68
IS2|279|dart_LossesOnTransactionOfForeignExchangeForward|통화선도거래손실|O02||68
IS2|280|dart_LossesOnValuationOfForeignExchangeForward|통화선도평가손실|O02||68
IS2|281|dart_LossesOnTransactionOfDerivativeFinancialInstrument|파생금융상품거래손실|O02||68
IS2|282|dart_LossesOnValuationOfDerivativeFinancialInstrument|파생금융상품평가손실|O02||68
IS2|283|dart_LossArisingFromDifferenceBetweenCarryingAmountOfFinancialLiabilityExtinguishedAndConsiderationPaid|소멸된 금융부채의 장부금액과 지급된 금액 사이의 차이에서 발생한 손실|O02||72
IS2|284|dart_LossesOnLitigationSettlements|소송사건의 비용|O02||68
IS2|285|dart_Donations|기부금|O02||68
IS2|286|dart_LossOnForeignExchangeTranslations|외화환산손실|O02||68
IS2|287|dart_LossesForeignCurrencyTransactions|외환차손|O02||68
IS2|288|dart_ImpairmentLossDeterminedInAccordanceWithIFRS9|K-IFRS 1109에 따라 결정된 손상차손|O02||74
IS2|289|dart_LossesArisingFromDifferenceBetweenPreviousAmortisedCostAndFairValueOfFinancialAssetsReclassifiedOutOfAmortisedCostIntoFairValueThroughProfitOrLossMeasurementCategory|상각후원가에서 당기손익-공정가치 측정 범주로 재분류된 금융자산의 상각후원가와 공정가치의 차이로 생기는 손실|O02||75
IS2|290|dart_CumulativeLossPreviouslyRecognisedInOtherComprehensiveIncomeArisingFromReclassificationOfFinancialAssetsOutOfFairValueThroughOtherComprehensiveIncomeIntoFairValueThroughProfitOrLossMeasurementCategory|기타포괄손익-공정가치에서 당기손익-공정가치 측정 금융자산으로 재분류시 기타포괄손익누적액 중 당기손익으로 재분류되는 손실|O02||76
IS2|291|dart_HedgingLossesForHedgeOfGroupOfItemsWithOffsettingRiskPositions|순포지션 위험회피손실|O02||77
IS2|292|dart_MiscellaneousLosses|잡손실|O02||68
IS2|293|ifrs_FinanceIncome|금융수익|F01||68
IS2|294|dart_InterestIncomeFinanceIncome|이자수익|F01||68
IS2|295|dart_GainsOnSaleOfInvestmentsInAssociatesFinancialIncome|관계기업/공동기업투자처분이익(금융수익)|F01||68
IS2|296|dart_GainsFromFinancialGuaranteeFinancialIncome|금융보증(계약)수익|F01||68
IS2|297|dart_OtherFinancialIncome|기타금융수익|F01||68
IS2|298|dart_GainsOnDisposalsOfShortTermFinancialInstrumentsFinancialIncome|단기금융상품처분이익(금융수익)|F01||72
IS2|299|dart_GainsOnValuationOfShortTermFinancialInstrumentsFinancialIncome|단기금융상품평가이익(금융수익)|F01||72
IS2|300|dart_GainsOnDisposalsOfHeldForTradingFinancialAssetsFinancialIncome|단기매매금융자산처분이익(금융수익)|F01||72
IS2|301|dart_GainsOnValuationOfHeldForTradingFinancialAssetsFinancialIncome|단기매매금융자산평가이익(금융수익)|F01||72
IS2|302|dart_GainsOnValuationOfShortTermInvestmentAssetsFinancialIncome|단기투자자산평가이익(금융수익)|F01||72
IS2|303|dart_GainsOnDisposalsOfFairValueFinancialAssetFinancialIncome|당기손익인식금융자산처분이익(금융수익)|F01||72
IS2|304|dart_GainsOnValuationOfFairValueFinancialAssetFinancialIncome|당기손익인식금융자산평가이익(금융수익)|F01||72
IS2|305|dart_ReversalsOfImpairmentLossesOnAvailableForSaleFinancialAssetsFinancialIncome|매도가능금융자산손상차손환입(금융수익)|F01||72
IS2|306|dart_GainsOnDisposalsOfAvailableForSaleFinancialAssetsFinancialIncome|매도가능금융자산처분이익(금융수익)|F01||72
IS2|307|dart_DividendIncome|배당금수익(금융수익)|F01||68
IS2|308|dart_GainsFromRedemptionOfBondsFinancialIncome|사채상환이익(금융수익)|F01||72
IS2|309|dart_GainsOnForeignExchangeTranslationsFinancialIncome|외화환산이익(금융수익)|F01||68
IS2|310|dart_GainsOnForeignCurrencyTransactionsFiancialIncome|외환차익(금융수익)|F01||68
IS2|311|dart_GainsOnExemptionOfDebtsFinancialIncome|채무면제이익(금융수익)|F01||72
IS2|312|dart_GainsOnAdjustmentOfDebtsFinancialIncome|채무조정이익(금융수익)|F01||72
IS2|313|dart_GainsOnTransactionOfForeignExchangeForwardFinancialIncome|통화선도거래이익(금융수익)|F01||72
IS2|314|dart_GainsOnValuationOfForeignExchangeForwardFinancialIncome|통화선도평가이익(금융수익)|F01||72
IS2|315|dart_GainsOnTransactionOfDerivativeFinancialInstrumentsFinancialIncome|파생상품거래이익(금융수익)|F01||72
IS2|316|dart_GainsOnValuationOfDerivativeLiabilitiesFinancialIncome|파생부채평가이익(금융수익)|F01||72
IS2|317|dart_GainsOnValuationOfDerivativeFinancialInstrumentsFinancialIncome|파생상품평가이익(금융수익)|F01||72
IS2|318|ifrs_FinanceCosts|금융원가|F02||73
IS2|319|dart_InterestExpenseFinanceExpense|이자비용|F02||68
IS2|320|dart_LossesFromFinancialGuaranteeFinanceExpense|금융보증비용(손실)|F02||68
IS2|321|dart_FinancialCommissions|금융지급수수료|F02||68
IS2|322|dart_OtherFinancialExpenses|기타금융비용|F02||68
IS2|323|dart_LossesOnDisposalsOfHeldForTradingFinancialAssetsFinancialExpense|단기매매금융자산처분손실(금융원가)|F02||72
IS2|324|dart_LossesOnValuationOfHeldForTradingFinancialAssetsFinancialExpense|단기매매금융자산평가손실(금융원가)|F02||72
IS2|325|dart_LossesOnDisposalsOfShortTermInvestmentAssetsFinancialExpense|단기투자자산처분손실(금융원가)|F02||72
IS2|326|dart_LossesOnValuationOfShortTermInvestmentAssetsFinancialExpense|단기투자자산평가손실(금융원가)|F02||72
IS2|327|dart_LossesOnDisposalsOfFairValueFinancialAssetFinancialExpense|당기손익인식금융자산처분손실(금융원가)|F02||72
IS2|328|dart_LossesOnValuationOfFairValueFinancialAssetFinancialExpense|당기손익인식금융자산평가손실(금융원가)|F02||72
IS2|329|dart_ImpairmentLossesOnAvailableForSaleFinancialAssetsFinancialExpense|매도가능금융자산손상차손(금융원가)|F02||72
IS2|330|dart_LossesOnDisposalsOfAvailableForSaleFinancialAssetsFinancialExpense|매도가능금융자산처분손실(금융원가)|F02||72
IS2|331|dart_LossesOnDispositionOfReceivablesFinancialExpense|매출채권처분손실(금융원가)|F02||68
IS2|332|dart_FinancialGuaranteeFinancialExpense|보증료(금융원가)|F02||68
IS2|333|dart_LossesFromRedemptionOfBondsFinancialExpense|사채상환손실(금융원가)|F02||72
IS2|334|dart_LossesFromAdjustmentOfBondsFinancialExpense|사채조정손실(금융원가)|F02||72
IS2|335|dart_LossesOnForeignExchangeTranslationsFinancialExpense|외화환산손실(금융원가)|F02||68
IS2|336|dart_LossesOnForeignCurrencyTransactionsFiancialExpense|외환차손(금융원가)|F02||68
IS2|337|dart_LossesOnTransactionOfForeignExchangeForwardFinancialExpense|통화선도거래손실(금융원가)|F02||72
IS2|338|dart_LossesOnValuationOfForeignExchangeForwardFiancialExpense|통화선도평가손실(금융원가)|F02||72
IS2|339|dart_LossesOnTransactionOfDerivativeFinancialInstrumentsFinancialExpense|파생상품거래손실(금융원가)|F02||72
IS2|340|dart_LossesOnValuationOfDerivativeFinancialInstrumentsFinancialExpense|파생상품평가손실(금융원가)|F02||72
IS2|341|ifrs_GainsArisingFromDerecognitionOfFinancialAssetsMeasuredAtAmortisedCost|상각후원가로 측정하는 금융자산의 제거로부터 발생한 이익|O01||78
IS2|342|ifrs_LossesArisingFromDerecognitionOfFinancialAssetsMeasuredAtAmortisedCost|상각후원가로 측정하는 금융자산의 제거로부터 발생한 손실|O02||78
IS2|343|ifrs_DifferenceBetweenCarryingAmountOfNoncashAssetsDistributedAndCarryingAmountOfDividendsPayable|분배할 비현금자산의 장부금액과 미지급배당금의 장부금액의 차이|O01|e|79
IS2|344|ifrs_GainsLossesOnNetMonetaryPosition|순화폐성자산에 대한 이익(손실)|O01|e|80
IS2|345|ifrs_OtherIncomeExpenseFromSubsidiariesJointlyControlledEntitiesAndAssociates|종속기업, 공동지배기업과 관계기업으로부터의 기타수익(비용)|O01|e|73
IS2|346|ifrs_GainsLossesArisingFromDifferenceBetweenPreviousCarryingAmountAndFairValueOfFinancialAssetsReclassifiedAsMeasuredAtFairValue|공정가치로 측정된 재분류된 금융자산의 전기 장부금액과 공정가치의 차이로부터 발생한 이익(손실)|O01|e|78
IS2|347|ifrs_ProfitLossBeforeTax|법인세비용차감전순이익(손실)||t|81
IS2|348|ifrs_IncomeTaxExpenseContinuingOperations|법인세비용|T01|e|82
IS2|349|ifrs_ProfitLossFromContinuingOperations|계속영업이익(손실)||t|83
IS2|350|ifrs_ProfitLossFromDiscontinuedOperations|중단영업이익(손실)||t|83
IS2|351|ifrs_ProfitLoss|당기순이익(손실)||t|84
IS2|352|ifrs_EarningsPerShareAbstract|주당이익||t|85
IS2|353|ifrs_BasicEarningsLossPerShare|기본주당이익(손실)||t|86
IS2|354|ifrs_BasicEarningsLossPerShareFromContinuingOperations|계속영업기본주당이익(손실)||t|87
IS2|355|ifrs_BasicEarningsLossPerShareFromDiscontinuedOperations|중단영업기본주당이익(손실)||t|88
IS2|356|ifrs_DilutedEarningsLossPerShare|희석주당이익(손실)||t|89
IS2|357|ifrs_DilutedEarningsLossPerShareFromContinuingOperations|계속영업희석주당이익(손실)||t|87
IS2|358|ifrs_DilutedEarningsLossPerShareFromDiscontinuedOperations|중단영업희석주당이익(손실)||t|88
IS4|37|dart_OperatingExpenses|영업비용|N01||90
IS4|38|ifrs_ChangesInInventoriesOfFinishedGoodsAndWorkInProgress|제품과 재공품의 변동|N01||90
IS4|39|ifrs_OtherWorkPerformedByEntityAndCapitalised|기업이 수행한 용역으로서 자본화되어 있는 부분|N01||90
IS4|40|ifrs_RawMaterialsAndConsumablesUsed|원재료와 소모품의 사용액|N01||90
IS4|41|ifrs_EmployeeBenefitsExpense|종업원급여비용|N01||90
IS4|42|ifrs_WagesAndSalaries|급여|N01||90
IS4|43|ifrs_SocialSecurityContributions|사회보장분담금|N01||90
IS4|45|ifrs_OtherShorttermEmployeeBenefits|기타단기종업원급여|N01||90
IS4|46|ifrs_PostemploymentBenefitExpenseDefinedContributionPlans|퇴직급여비용, 확정기여제도|N01||90
IS4|47|ifrs_PostemploymentBenefitExpenseDefinedBenefitPlans|퇴직급여비용, 확정급여제도|N01||90
IS4|48|ifrs_TerminationBenefitsExpense|해고급여비용|N01||90
IS4|51|ifrs_OtherLongtermBenefits|기타장기급여|N01||90
IS4|52|ifrs_OtherEmployeeExpense|기타종업원비용|N01||90
"""
