'Profitability and Concession Calcs
IgnoreValidationErrors

'Set code variables
Dim channel As String = [2626]
Dim dType As String = [MORNET.X67]
Dim Coupon As Decimal
Dim Strip As Decimal
Dim rate As Decimal = [#3]
Dim deal As String = [CX.MSR.DEAL]
Dim contract As String = [CX.ML.CONTRACT.NBR]
Dim sellerID As String = [CX.ML.SELLER.ID]
Dim lType As String = [1172]
Dim product As String = [1401]
Dim lPos As String = [420]

'Set Variable Expense and Fixed Expense by Channel and Doc Type
'Wholesale Var and Fixed Costs Streamline
If channel="Banked - Wholesale" And dType.contains("Stream") Then
    [CX.LOANPROFIT.3]=0.93
    [CX.LOANPROFIT.19]=11389
'Wholesale Var and Fixed Costs Full Doc
Else If channel="Banked - Wholesale" And Not dType.contains("Stream") Then
    [CX.LOANPROFIT.3]=0.93
    [CX.LOANPROFIT.19]=11389
'Correspondent Var and Fixed Costs Streamline
Else If channel="Correspondent" And dType.contains("Stream") Then
    [CX.LOANPROFIT.3]=2.29
    [CX.LOANPROFIT.19]=7987
'Correspondent Var and Fixed Costs Full Doc
Else If channel="Correspondent" And Not dType.contains("Stream") Then
    [CX.LOANPROFIT.3]=2.29
    [CX.LOANPROFIT.19]=7987
'Retail branches/channels Var and Fixed Costs Streamline
Else If channel = "Banked - Retail" And dType.contains("Stream") Then
    [CX.LOANPROFIT.3]=1.32
    [CX.LOANPROFIT.19]=5256
'Retail branches/channels Var and Fixed Costs Full Doc
Else If channel = "Banked - Retail" And Not dType.contains("Stream") Then
    [CX.LOANPROFIT.3]=1.64
    [CX.LOANPROFIT.19]=6264
End If

'Determine the Coupon for GNMA Pool based on interest rate ranges and then calculate Service Strip = Int Rate minus Coupon minus GFee of .06
Coupon = Pick(Range(rate,3.126,3.626,4.126,4.626,5.126,5.626,6.126,6.626,7.126,7.626,8.126,8.626,99),2.5,3,3.5,4,4.5,5,5.5,6,6.5,7,7.5,8,8.5)
Strip = Pick(Range(rate-Coupon-.06,0.200,0.330,0.450,0.580,99),19,32,44,57,69)

'Calculate MS Pool ID with Strips for Unencumbered
'Added MSR Deal field as master ID, then defer to Contract # or Pool # if MSR Deal is null
If deal <> "" And deal <> "Unencumbered" Then
    [CX.MSR.POOL] = deal
    'Exceptions
    If deal = "CMS 6" Or deal = "CMS 7" Or deal = "CMS 8" Or deal = "CMS 9" Or deal = "CMS 10" Or deal = "CMS 11" Or deal = "CMS 12" Or deal = "CMS 13" Then
        [CX.MSR.POOL] = "CMS 6-13 Elliott"
    Else If Left(deal,3) = "CMS" And deal <> "CMS 1" And deal <> "CMS 2" And deal <> "CMS 3" And deal <> "CMS 4" And deal <> "CMS 5" And deal <> "CMSbuybackPEG" Then
        [CX.MSR.POOL] = "CMS 14+ Elliott"
    Else If deal = "GNMA MSS 1" Then
        [CX.MSR.POOL] = "GNMA"
    Else If deal = "Nationwide FNMA" Then
        [CX.MSR.POOL] = "Nationwide FNMA"
    Else If deal = "Nationwide GNMA" Then
        [CX.MSR.POOL] = "Nationwide GNMA"
    Else If deal = "GuaranteedRate" Then
        [CX.MSR.POOL] = "GTR 1"
    Else If deal = "Chase 1" Or deal = "Chase 2" Or deal = "Citi 1" Or deal = "CMS 1" Or deal = "BLK_Buyback2_CM" Or deal = "NetworkCapital_" Then
        [CX.MSR.POOL] = "All Others " & Strip
    Else If (deal = "Chase 5" Or deal = "VardeBuyback") And (product.StartsWith("C") Or product.Contains("CONF") Or product.Contains("LPMI")) Then
        [CX.MSR.POOL] = "All Others 19"
    End If
    
Else 'If MSR Deal is empty, defer to old Contract/Pool number if available
    If contract = "BAC0415" Or contract = "BAC2013" Or contract = "4000164194" Or contract = "4000219155" Or contract = "BAC1215" Or sellerID = "BAC1" Or sellerID = "BofA 1" Then
        [CX.MSR.POOL] = "BofA 1"
    Else If contract = "BAC1216" Or sellerID = "BofA 2" Or sellerID = "MSR3" Then
        [CX.MSR.POOL] = "BofA 2"
    Else If contract = "CHAS0214" Or contract = "CHAS1213" Or contract = "CHAS50214" Or contract = "MSR" Or sellerID = "CHAS0214" Or sellerID = "CHAS1213" Then
        '[CX.MSR.POOL] = "Chase 1"
        [CX.MSR.POOL] = "All Others " & Strip
    Else If contract = "CHAS1014" Or contract = "CHAS0215" Or sellerID = "MSR" Then
        [CX.MSR.POOL] = "Chase 2"
    Else If contract = "CHAS1015" Then
        [CX.MSR.POOL] = "Chase 3"
    Else If contract = "CHAS1116" Or contract = "Chas0217" Or sellerID = "Chase 4"Then
        [CX.MSR.POOL] = "Chase 4"
    Else If contract = "CITI1114" Or contract = "CITI0415" Or contract = "CITI0216" Or sellerID = "MSR2" Then
        [CX.MSR.POOL] = "Citi 1"
    Else If contract = "80114" Or contract = "80214" Or contract = "6000042099" Or contract = "6000005697" Or sellerID = "GMA1" Or sellerID = "GNMA" Then
        [CX.MSR.POOL] = "GNMA"
        'If there is prior loan number and there is no MSR Deal ID, then mark as "Unknown"
    Else If [CX.CMSPAIDOFFYESNO] = "Y" And deal = "" Then
        [CX.MSR.POOL] = "Unknown"
        'Assume Strip 19 for all Conventional, Non-Agency, Jumbo
    Else If lType <> "Conventional" Then
        [CX.MSR.POOL] = "All Others " & Strip
    Else
        [CX.MSR.POOL] = "All Others 19"
    End If
End If

'Set any pool special pricing codes
If deal = "Chase5" Or deal = "Chase 5" Then
    [CX.LOCK.SPECIALPRICING] = 5
Else If deal = "GuaranteedRate" Then
    [CX.LOCK.SPECIALPRICING] = 6
Else
    [CX.LOCK.SPECIALPRICING] = 0
End If

'Set Type Code based on Loan Type for Lookup Pick Lists below as follows: 0=FHA, 1=VA, 2=USDA, 3=Conf Conv, 4=Non-Agency or Jumbo
Dim Type As Integer
Type = Match(lType,"FHA", "VA","FarmersHomeAdministration","Conventional","Other")
If Left(product,1) = "N" Or Left(product,1) = "J" Then
    Type = 4
End If

'Set MSR Expense for Encumbered Loans based on Gain On Sale Share (GOSS) if there is a value in the field
Dim GOSS As Decimal = 0
GOSS = [#CX.MSR.GOSREFIAMOUNT]/[#2]*100
[CX.LOANPROFIT.18]=GOSS

Dim pool As String = [CX.MSR.POOL]
'Set Var MSR Pool Expense, and Pool SRP Revenue by looking up Loan Type Profit.18 is Expense and Profit.16 is Revenue
If pool = "Unknown" Or (product.StartsWith("S") Or lPos = "SecondLien") Then
    [CX.LOANPROFIT.16]=0
    
Else If pool = "All Others 19" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.676,0.481,0.676,0.690,0)
    
Else If pool = "All Others 32" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.961,0.775,0.961,0.981,0)
    
Else If pool = "All Others 44" Then
    [CX.LOANPROFIT.16]=Pick(Type,1.246,1.069,1.246,1.271,0)
    
Else If pool = "All Others 57" Then
    [CX.LOANPROFIT.16]=Pick(Type,1.532,1.363,1.532,1.562,0)
    
Else If pool = "All Others 69" Then
    [CX.LOANPROFIT.16]=Pick(Type,1.817,1.657,1.817,1.853,0)
    
Else If pool = "Chase 1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.665,0.469,0.665,0.678,0.750)
    
Else If pool = "Chase 2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.380,0.175,0.380,0.387,0.750)
    
Else If pool = "Chase 3" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.357,0.151,0.357,0.364,0.750)
    
Else If pool = "Chase 4" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.619,0.422,0.619,0.632,0.750)
    
Else If pool = "Chase 5" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.384,0.179,0.384,0.392,0.750)

Else If pool = "VardeBuyback" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.384,0.179,0.384,0.392,0.750)
    
Else If pool = "Citi 1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.471,0.269,0.471,0.480,0.750)
    
Else If pool = "BofA 1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.380,0.175,0.380,0.387,0.750)
    
Else If pool = "BofA 2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.522,0.322,0.522,0.533,0.750)
    
Else If pool = "BofA 3" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.539,0.339,0.539,0.550,0.750)
    
Else If pool = "BofA 4" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.457,0.255,0.457,0.466,0.750)
    
Else If pool = "BONY PLS" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.539,0.339,0.539,0.550,0.750)
    
Else If pool = "GNMA" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.528,0.328,0.528,0.539,0.750)
    
Else If pool = "CMS 1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.380,0.175,0.380,0.387,0.750)
    
Else If pool = "CMS 2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.425,0.222,0.425,0.434,0.750)
    
Else If pool = "CMS 3" Then 'Use CMS 3 Citi
    [CX.LOANPROFIT.16]=Pick(Type,0.813,0.622,0.813,0.829,0.750)
    
Else If pool = "CMS 4" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.425,0.222,0.425,0.434,0.750)
    
Else If pool = "CMS 5" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.528,0.328,0.528,0.539,0.750)
    
Else If pool = "CMS 6-13 Elliott" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.528,0.328,0.528,0.539,0.750)
    
Else If pool = "CMS 14+ Elliott" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.471,0.269,0.471,0.480,0.750)
    
Else If pool = "MMC" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.471,0.269,0.471,0.480,0.750)
    
Else If pool = "MMI" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.471,0.269,0.471,0.480,0.750)
    
Else If pool = "Nationwide FNMA" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.437,0.234,0.437,0.445,0.750)
    
Else If pool = "Nationwide GNMA" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.722,0.528,0.722,0.736,0.750)
    
Else If pool = "GTR 1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.380,0.175,0.380,0.387,0.750)
    
Else If pool = "BLK_Buyback_SNC" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.401,0.196,0.401,0.409,0.750)
    
Else If pool = "BLK_Buyback_Pro" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.400,0.196,0.400,0.408,0.750)
    
Else If pool = "Interlinc_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.405,0.201,0.405,0.413,0.750)
    
Else If pool = "GTHome1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.334,0.128,0.334,0.341,0.750)
    
Else If pool = "NFM1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.402,0.198,0.402,0.411,0.750)
    
Else If pool = "BayEquity1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.402,0.198,0.402,0.411,0.750)
    
Else If pool = "AFR_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.412,0.208,0.412,0.420,0.750)
    
Else If pool = "Guild_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.345,0.139,0.345,0.352,0.750)
    
Else If pool = "Mason1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.402,0.198,0.402,0.411,0)
    
Else If pool = "BLK_Buyback_Ala" Or pool = "BLK_Buyback_Ana" Or pool = "BLK_Buyback2_Sa" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.520,0.319,0.520,0.530,0)
    
Else If pool = "BLK_Buyback2_CM" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.402,0.198,0.402,0.411,0)
    
Else If pool = "MMMC1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.402,0.198,0.402,0.411,0.750)
    
Else If pool = "VanDyk1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.334,0.128,0.334,0.341,0.750)
    
Else If pool = "BLK_Buyback2_Pr" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.505,0.304,0.505,0.515,0.750)
    
Else If pool = "BLK_Buyback2_Sa" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.520,0.319,0.520,0.530,0.750)
    
Else If pool = "FGMC_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.442,0.239,0.442,0.451,0.750)
    
Else If pool = "Direct_1" Or pool = "DMC_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.345,0.139,0.345,0.352,0.750)
    
Else If pool = "TMS_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.341,0.135,0.341,0.348,0.750)
    
Else If pool = "Homebridge_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.437,0.234,0.437,0.445,0.750)
    
Else If pool = "Plaza_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.391,0.186,0.391,0.399,0.750)
    
Else If pool = "RKT_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.402,0.198,0.402,0.411,0.750)
    
Else If pool = "Essex_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.395,0.190,0.395,0.402,0.750)
    
Else If pool = "UWM_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.402,0.198,0.402,0.411,0.750)
    
Else If pool = "Essex_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.400,0.196,0.400,0.408,0.750)
    
Else If pool = "Prophet 5" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.380,0.175,0.380,0.387,0.750)
    
Else If pool = "RSLI 6" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.380,0.175,0.380,0.387,0.750)
    
Else If pool = "Cornerstone_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.402,0.198,0.402,0.410,0.750)
    
Else If pool = "Essex_3" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.357,0.151,0.357,0.364,0.750)
    
Else If pool = "Homestar_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.425,0.222,0.425,0.434,0.750)
    
Else If pool.Contains("VeteransUnited_") Or pool = "VetUnited_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.379,0.174,0.379,0.387,0.750)
    
Else If pool = "VetUnited_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.334,0.128,0.334,0.341,0.750)
    
Else If pool = "LeaderOne_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.517,0.316,0.517,0.527,0.750)
    
Else If pool = "Weichert_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.357,0.151,0.357,0.364,0.750)
    
Else If pool = "Homeside_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.382,0.177,0.382,0.390,0.750)
    
Else If pool = "Origin_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.585,0.387,0.585,0.597,0.750)
    
Else If pool = "Norcom_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.380,0.175,0.380,0.387,0.750)
    
Else If pool = "Amerifirst_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.397,0.192,0.397,0.405,0.750)
    
Else If pool = "Amerifirst_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.391,0.186,0.391,0.399,0.750)
    
Else If pool = "UnionHome_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.377,0.172,0.377,0.385,0.750)
    
Else If pool = "TIAA_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.328,0.122,0.328,0.335,0.750)
    
Else If pool = "Ruoff_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.425,0.222,0.425,0.434,0.750)
    
Else If pool = "Embrace_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.408,0.204,0.408,0.416,0.750)
    
Else If pool = "Embrace_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.311,0.104,0.311,0.318,0.750)
    
Else If pool = "Castle&Cooke_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.442,0.239,0.442,0.451,0.750)
    
Else If pool = "TotalMortgage_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.323,0.116,0.323,0.329,0.750)
    
Else If pool = "UWM_2_PEMZ2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.345,0.139,0.345,0.352,0.750)
    
Else If pool = "UWM_2_PEMZ3" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.345,0.139,0.345,0.352,0.750)
    
Else If pool = "UWM_2_PMSR" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.345,0.139,0.345,0.352,0.750)
    
Else If pool = "UWM_3" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.243,0.034,0.243,0.248,0.750)
    
Else If pool = "UWM_4" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.243,0.034,0.243,0.248,0.750)
    
Else If pool = "GHM_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.380,0.175,0.380,0.387,0.750)
    
Else If pool = "PrimeLending_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.402,0.198,0.402,0.411,0.750)
    
Else If pool = "PrimeLending_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.389,0.184,0.389,0.397,0.750)

Else If pool = "PrimeLending_3" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.334,0.128,0.334,0.341,0.750)
    
Else If pool = "RightStart_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.517,0.316,0.517,0.527,0.750)
    
Else If pool = "RKT_3" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.317,0.110,0.317,0.323,0.750)
    
Else If pool = "Plaza_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.325,0.118,0.325,0.331,0.750)
    
Else If pool = "FCM_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.391,0.186,0.391,0.399,0.750)
    
Else If pool.Contains("GuaranteedRate_") Then
    [CX.LOANPROFIT.16]=Pick(Type,0.351,0.145,0.351,0.358,0.750)
    
Else If pool = "DHI_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.357,0.151,0.357,0.364,0.750)

Else If pool = "DHI_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.357,0.151,0.357,0.364,0.750)

Else If pool = "DHI_3" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.309,0.102,0.309,0.315,0.750)

Else If pool = "DHI_4" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.243,0.034,0.243,0.248,0.750)
    
Else If pool = "VanDyk_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.377,0.172,0.377,0.385,0.750)
    
Else If pool = "RKT_4" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.300,0.092,0.300,0.306,0.750)
    
Else If pool = "RKT_4" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.300,0.092,0.300,0.306,0.750)
    
Else If pool = "D&K_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.391,0.186,0.391,0.399,0.750)
    
Else If pool = "Benchmark_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.311,0.104,0.311,0.317,0.750)
    
Else If pool = "Oceanside_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.357,0.151,0.357,0.364,0.750)
    
Else If pool = "Chickasaw_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.345,0.139,0.345,0.352,0.750)
    
Else If pool = "GTR_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.380,0.175,0.380,0.387,0.750)
    
Else If pool = "HomeAmerican_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.357,0.151,0.357,0.364,0.750)
    
Else If pool = "University_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.357,0.151,0.357,0.364,0.750)
    
Else If pool = "Northpointe_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.382,0.178,0.382,0.390,0.750)
    
Else If pool = "RKT_2_RSLI" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.380,0.175,0.380,0.387,0.750)
    
Else If pool = "Ruoff_1_PMSO" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.425,0.222,0.425,0.434,0.750)
    
Else If pool = "Ruoff_1_UMINN" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.425,0.222,0.425,0.434,0.750)
    
Else If pool = "RKT_2_Prophet" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.380,0.175,0.380,0.387,0.750)
    
Else If pool = "UniversityBank_1" Or pool = "UniversityBank_" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.357,0.151,0.357,0.364,0.750)
    
Else If pool = "MI_Financial_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.300,0.092,0.300,0.306,0.750)
    
Else If pool = "HiTech_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.334,0.128,0.334,0.341,0.750)
    
Else If pool = "Genway_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.288,0.081,0.288,0.294,0.750)

Else If pool = "Genway_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.266,0.057,0.266,0.271,0.750)
    
Else If pool = "Genway_3" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.280,0.072,0.280,0.286,0.750)
    
Else If pool = "Lower_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.357,0.151,0.357,0.364,0.750)
    
Else If pool = "Axia_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.300,0.092,0.300,0.306,0.750)
    
Else If pool = "Gateway_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.311,0.104,0.311,0.318,0.750)
    
Else If pool = "OneTrust_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.323,0.116,0.323,0.329,0.750)
    
Else If pool = "Movement_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.343,0.136,0.343,0.350,0.750)

Else If pool = "Acopia_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.397,0.192,0.397,0.405,0.750)
    
Else If pool = "BLKbuybackPEG" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.450,0.247,0.450,0.459,0.000)
    
Else If pool = "Chickasaw_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.311,0.104,0.311,0.317,0.750)

Else If pool = "GMFS_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.300,0.092,0.300,0.306,0.750)
    
Else If pool = "GMFS_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.311,0.104,0.311,0.318,0.750)

Else If pool = "MMI_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.291,0.083,0.291,0.297,0.750)
    
Else If pool = "CMSbuybackPEG" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.397,0.192,0.397,0.405,0.750)
    
Else If pool = "Renasant_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.385,0.181,0.385,0.393,0.750)

Else If pool = "HomeStreet_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.266,0.057,0.266,0.271,0.750)
    
Else If pool = "Genway_4" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.288,0.081,0.288,0.294,0.750)

Else If pool = "PennyMac_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.254,0.045,0.254,0.259,0.750)
    
Else If pool = "Essex_4" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.266,0.057,0.266,0.271,0.750)
    
Else If pool = "Cornerstone_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.246,0.036,0.246,0.251,0.750)
    
Else If pool = "Genway_5" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.283,0.075,0.283,0.288,0.750)
    
Else If pool = "APM_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.294,0.086,0.294,0.300,0.750)
    
Else If pool = "Essex_5" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.368,0.163,0.368,0.376,0.750)
    
Else If pool = "VetUnited_3" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.363,0.157,0.363,0.370,0.750)
    
Else If pool = "Norcom_2" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.414,0.210,0.414,0.422,0.750)
    
Else If pool = "Selene_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.323,0.116,0.323,0.329,0.750)
    
Else If pool = "VetUnited_4" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.354,0.148,0.354,0.361,0.750)
    
Else If pool = "DHI_5" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.243,0.034,0.243,0.248,0.750)
    
Else If pool = "SWBC_1" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.266,0.058,0.266,0.271,0.750)
    
Else If pool = "Genway_6" Then
    [CX.LOANPROFIT.16]=Pick(Type,0.288,0.081,0.288,0.294,0.750)    

Else
    [CX.LOANPROFIT.16]=0
End If

'Set Affiliate Fee Revenue which varies by loan purpose -- Removed per Andrew Taffet on 3/14/19 -- JGillis
[CX.LOANPROFIT.13]=0

'For FHA Streamlines in Retail, sales must get borrower to bring 70% of the PITI to closing -- below tests for this rule which will be used in the Approval levels below
Dim StreamlineTest As String = ""
If channel = "Banked - Retail" And lType <> "VA" And dType.contains("Stream") And [#142] >= (0.70*([#CD1.X14])) Then
    StreamlineTest = "Y"
Else If channel = "Banked - Retail" And lType = "VA" And dType.contains("Stream") Then
    StreamlineTest = "Y"
Else
    StreamlineTest = "N"
End If

Dim profit As Decimal = [#CX.LOANPROFIT.27]
Dim waivers As Decimal = [#CX.WAIVER.55]
Dim waivers2 As Decimal = [#CX.WAIVER.52]

'Set Approval Levels - All
'Correspondent, Second Lien loans, Non-Agency loans and Jumbo loans get Level 6 as concessions are against policy
If channel = "Correspondent" Or Left(product,1) = "N" Or Left(product,1) = "J" Or Left(product,1) = "S" Then
    [CX.WAIVER.43] = "6"
    
    'Set to Level 6 on Retail/Wholesale Loans on Conventional Loans (excluding Non-Agency, CES, or Construction) when FICO < 620, effective with rate lock >= 6/23
Else If (channel = "Banked - Retail" Or channel = "Banked - Wholesale") And [@761] >= #06/23/2026# And lType = "Conventional" And product.StartsWith("C") And Not([19].Contains("Construction")) And [#VASUMM.X23] < 620 Then
    [CX.WAIVER.43] = "6"
    
    'Set Approval Levels for Retail all branch channels
Else If channel = "Banked - Retail" Then
    'Level 6 requirements: a) All loans that have less than $0 profit after Variable Costs; b) Streamlines (non-IRRRL) that aren't more than $1250 profit after Variable Costs; IRRRLs that aren't more than $1500 profit after Variable Costs; 
    'c) Full Doc loans that aren't more than $1100 profit after Variable Costs; d) Streamlines that don't pass the Streamline Test for PITI; d) Concessions over $5000 regardless of profitability
    If profit < 0 Or (Not product.ToUpper.Contains("IRRRL") And dType = "StreamlineRefinance" And profit < 1250) Or (product.ToUpper.Contains("IRRRL") And profit < 1500) Or _
    (dType = "FullDocumentation" And profit < 1100) Or (dType = "StreamlineRefinance" And StreamlineTest <> "Y") Or waivers2 > 5000 Then
        [CX.WAIVER.43] = "6"
        
        'Level 6 requirements: Concessions above 3% that pass the above requirements
    Else If waivers > 3.00 Then
        [CX.WAIVER.43] = "6"
        
        'Level 4 requirements: a) FHA/USDA Streamlines profit after Variable Costs $1250 or more; b) Full Doc loans profit after Variable Costs $1100 or more;
        'c) Concessions between 0.25% And 3%; d) Total requested concessions below $5000; e) VA IRRRL Loans profit after Variable Costs $1500 or more
    Else If (Not product.ToUpper.Contains("IRRRL") And dType = "StreamlineRefinance" And profit >= 1250) Or (product.ToUpper.Contains("IRRRL") And profit >= 1500) Or _
    (dType = "FullDocumentation" And profit >= 1100) Then
        [CX.WAIVER.43] = "4"
    Else If waivers <= 3.00 And waivers > 0.25  Then
        [CX.WAIVER.43] = "4"
    Else If waivers2 <= 5000 Then
        [CX.WAIVER.43] = "4"
        
        'Level 3 requirements: Concessions between 0.125% and 0.25%
    Else If waivers <= 0.25 And waivers > 0.125 Then
        [CX.WAIVER.43] = "3"
        
        'Level 1 is everything else
    Else
        [CX.WAIVER.43] = "1"
    End If 'End Retail
    
    'Set Approval Levels for Wholesale
Else If channel = "Banked - Wholesale" Then
    'Level 6 requirements: a) All loans that have less than $0 profit after Variable Costs; b) loans that aren't more than $1500 profit after Variable Costs; c) Concessions over $5000 regardless of profitability
    If profit < 0 Or (Not product.ToUpper.Contains("IRRRL") And profit < 1500) Or (product.ToUpper.Contains("IRRRL") And profit < 2250) Or waivers2 > 5000 Then
        [CX.WAIVER.43] = "6"
        
        'Level 6 requirements: Concessions above 1% that pass the above requirements
    Else If waivers > 1.00 Then
        [CX.WAIVER.43] = "6"
        
        'Level 4 requirements: a) Non-VA IRRRL Loans profit after Variable Costs $1500 or more; b) Concessions between 0.25% and 1%; 
        'c) Total requested concessions below $5000; d) VA IRRRL Loans profit after Variable Costs $2250 or more
    Else If (Not product.ToUpper.Contains("IRRRL") And profit >= 1500) Or (product.ToUpper.Contains("IRRRL") And profit >= 2250) Then
        [CX.WAIVER.43] = "4"
    Else If waivers <= 1.00 And waivers > 0.25 Then
        [CX.WAIVER.43] = "4"
    Else If waivers2 <= 5000 Then
        [CX.WAIVER.43] = "4"
        
        'Level 3 requirements: Concessions between 0.125% and 0.25%
    Else If waivers <= 0.25 And waivers > 0.125 Then
        [CX.WAIVER.43] = "3"
        
        'Level 1 is everything else
    Else
        [CX.WAIVER.43] = "1"
    End If 'End Wholesale
End If