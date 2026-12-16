' ENCOMPASS FEE VARIANCE CONSOLIDATION TRIGGER

Dim catAdmin As Decimal = 0
Dim catAttorney As Decimal = 0
Dim catCPL As Decimal = 0
Dim catDelivery As Decimal = 0
Dim catDocPrep As Decimal = 0
Dim catDocStorage As Decimal = 0
Dim catEndorsement As Decimal = 0
Dim catLendersPolicy As Decimal = 0
Dim catNotary As Decimal = 0
Dim catOwnersPolicy As Decimal = 0
Dim catPayoff As Decimal = 0
Dim catSalesTax As Decimal = 0
Dim catSettlement As Decimal = 0
Dim catTitleBinder As Decimal = 0
Dim catTitleSearch As Decimal = 0
Dim catWire As Decimal = 0
Dim catFLSurcharge As Decimal = 0

Dim feeName As String
Dim feeAmount As Decimal

' Line 1
feeName = [NEWHUD.X951]
feeAmount = [#NEWHUD.X952]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 2
feeName = [NEWHUD.X960]
feeAmount = [#NEWHUD.X961]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 3
feeName = [NEWHUD.X969]
feeAmount = [#NEWHUD.X970]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 4
feeName = [NEWHUD.X978]
feeAmount = [#NEWHUD.X979]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 5
feeName = [NEWHUD.X987]
feeAmount = [#NEWHUD.X988]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 6
feeName = [NEWHUD.X996]
feeAmount = [#NEWHUD.X997]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 7
feeName = [NEWHUD.X809]
feeAmount = [#NEWHUD.X810]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 8
feeName = [NEWHUD.X811]
feeAmount = [#NEWHUD.X812]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 9
feeName = [NEWHUD.X813]
feeAmount = [#NEWHUD.X814]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 10
feeName = [NEWHUD.X815]
feeAmount = [#NEWHUD.X816]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 11
feeName = [NEWHUD.X817]
feeAmount = [#NEWHUD.X818]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 12
feeName = [NEWHUD.X208]
feeAmount = [#NEWHUD.X215]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 13
feeName = [NEWHUD.X209]
feeAmount = [#NEWHUD.X216]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 14
feeName = [1762]
feeAmount = [#1763]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 15
feeName = [1767]
feeAmount = [#1768]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 16
feeName = [1772]
feeAmount = [#1773]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 17
feeName = [1777]
feeAmount = [#1778]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 18
feeName = [NEWHUD.X1602]
feeAmount = [#NEWHUD.X1604]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Line 19
feeName = [NEWHUD.X1610]
feeAmount = [#NEWHUD.X1612]
If feeName = "Admin Processing Fee" Or feeName = "Closing Coordination Fee" Or feeName = "Coordination Fee" Or feeName = "Loan Tie In" Or feeName = "Loan Tie-In" Or feeName = "Transaction Coordination Fee" Then
  catAdmin = catAdmin + feeAmount
ElseIf feeName = "Attorney Approval Letter" Or feeName = "Attorney Fee" Or feeName = "Closing Attorney Fee" Then
  catAttorney = catAttorney + feeAmount
ElseIf feeName = "Closing Protection Letter" Or feeName = "Closing Protection Letter Borrower" Or feeName = "Closing Protection Letter Buyer" Or feeName = "Closing Protection Letter Fee" Or feeName = "Closing Protection Letter Lender" Then
  catCPL = catCPL + feeAmount
ElseIf feeName = "Courier/Messenger Fees" Or feeName = "Messenger/ Courier Fee" Or feeName = "Overnight Fees" Or feeName = "E-Doc Fee" Or feeName = "Electronic Mail" Or feeName = "Recording Service Fee" Then
  catDelivery = catDelivery + feeAmount
ElseIf feeName = "Deed Prep Fee" Or feeName = "Document Preparation Fee" Or feeName = "Power Of Attorney" Or feeName = "Quit Claim Deed" Then
  catDocPrep = catDocPrep + feeAmount
ElseIf feeName = "Archive Fee" Or feeName = "Document Storage Archive Copies" Then
  catDocStorage = catDocStorage + feeAmount
ElseIf feeName = "Endorsement Fee" Or feeName = "Endorsement Fee - IA" Or feeName = "Title Endorsement Fee" Or feeName = "Title Endorsement Fees" Or feeName = "Title Endorsements" Then
  catEndorsement = catEndorsement + feeAmount
ElseIf feeName = "Iowa Title Guarantee Fee" Or feeName = "Lender's Title Policy" Or feeName = "State Policy Fee Lenders" Then
  catLendersPolicy = catLendersPolicy + feeAmount
ElseIf feeName = "Additional Notary Fee" Or feeName = "Document Signing Fee" Or feeName = "Notary Fee" Or feeName = "Notary Fee NJ" Or feeName = "Signing Fee" Then
  catNotary = catNotary + feeAmount
ElseIf feeName = "Owner's Title Policy" Or feeName = "State Policy Fee Owners" Then
  catOwnersPolicy = catOwnersPolicy + feeAmount
ElseIf feeName = "Demand Fee" Or feeName = "Loan Payoff" Or feeName = "Payoff Demand Fee" Or feeName = "Release Services" Or feeName = "Reconveyance Fee" Then
  catPayoff = catPayoff + feeAmount
ElseIf feeName = "Sales Tax Settlement Services" Or feeName = "Sales Tax Title Insurance" Then
  catSalesTax = catSalesTax + feeAmount
ElseIf feeName = "Closing Fee" Or feeName = "Courtesy Closing Services" Or feeName = "Disbursement Fee" Or feeName = "Escrow Fee" Or feeName = "Settlement Fee" Or feeName = "Title Services Fee" Then
  catSettlement = catSettlement + feeAmount
ElseIf feeName = "Title Binder Commitment" Or feeName = "Title Insurance Binder" Then
  catTitleBinder = catTitleBinder + feeAmount
ElseIf feeName = "Abstract Fee - IA" Or feeName = "Abstract or Title Search" Or feeName = "Bankruptcy Search" Or feeName = "Exam/Search/Abstract/Report Fee" Or feeName = "Government Lien Search" Or feeName = "Lien Search" Or feeName = "Municipal Lien Search" Or feeName = "Patriot Search" Or feeName = "Tax Search" Or feeName = "Tidelands Search NJ" Or feeName = "Title Examination" Or feeName = "Title Examination - IA" Or feeName = "Title Search Abstract" Or feeName = "Upper Court Search" Or feeName = "Chain of Title" Or feeName = "Flood Certification Fee" Then
  catTitleSearch = catTitleSearch + feeAmount
ElseIf feeName = "Wire Fee" Or feeName = "Wire/ Check Fee" Then
  catWire = catWire + feeAmount
ElseIf feeName = "Assessment Surcharge FL" Or feeName = "FL Surcharge" Then
  catFLSurcharge = catFLSurcharge + feeAmount
End If

' Set Fee Variance fields (categorized)
[CX.CURRENTAMT.1100.1A] = catAdmin
[CX.CURRENTAMT.1100.2A] = catAttorney
[CX.CX.CURRENTAMT.1100.3A] = catCPL
[CX.CX.CURRENTAMT.1100.4A] = catDelivery
[CX.CX.CURRENTAMT.1100.5A] = catDocPrep
[CX.CX.CURRENTAMT.1100.6A] = catDocStorage
[CX.CX.CURRENTAMT.1100.10A] = catEndorsement
[CX.CURRENTAMT.1100.11A] = catLendersPolicy
[CX.CURRENTAMT.1100.12A] = catNotary
[CX.CURRENTAMT.1100.13A] = catOwnersPolicy
[CX.CURRENTAMT.1100.14A] = catPayoff
[CX.CURRENTAMT.1100.19A] = catSalesTax
[CX.CURRENTAMT.1100.20A] = catSettlement
[CX.CURRENTAMT.1100.21A] = catTitleBinder
[CX.CURRENTAMT.1100.22A] = catTitleSearch
[CX.CURRENTAMT.1100.23A] = catWire
[CX.CURRENTAMT.1100.24A] = catFLSurcharge

'Clear Fee Varince Current Amounts First
[CX.CURRENTAMT.1100.25A] = 0.00
[CX.CURRENTAMT.1100.26A] = 0.00
[CX.CURRENTAMT.1100.27A] = 0.00
[CX.CURRENTAMT.1100.28A] = 0.00
[CX.CURRENTAMT.1100.29A] = 0.00
[CX.CURRENTAMT.1100.30A] = 0.00
[CX.CURRENTAMT.1100.31A] = 0.00
[CX.CURRENTAMT.1100.32A] = 0.00
[CX.CURRENTAMT.1100.33A] = 0.00
[CX.CURRENTAMT.1100.34A] = 0.00

' Individual fees scrubbing (non-categorized, 1:1 field mapping)
' Line 1
feeName = [NEWHUD.X951]
feeAmount = [#NEWHUD.X952]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 2
feeName = [NEWHUD.X960]
feeAmount = [#NEWHUD.X961]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 3
feeName = [NEWHUD.X969]
feeAmount = [#NEWHUD.X970]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 4
feeName = [NEWHUD.X978]
feeAmount = [#NEWHUD.X979]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 5
feeName = [NEWHUD.X987]
feeAmount = [#NEWHUD.X988]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 6
feeName = [NEWHUD.X996]
feeAmount = [#NEWHUD.X997]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 7
feeName = [NEWHUD.X809]
feeAmount = [#NEWHUD.X810]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 8
feeName = [NEWHUD.X811]
feeAmount = [#NEWHUD.X812]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 9
feeName = [NEWHUD.X813]
feeAmount = [#NEWHUD.X814]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 10
feeName = [NEWHUD.X815]
feeAmount = [#NEWHUD.X816]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 11
feeName = [NEWHUD.X817]
feeAmount = [#NEWHUD.X818]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 12
feeName = [NEWHUD.X208]
feeAmount = [#NEWHUD.X215]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 13
feeName = [NEWHUD.X209]
feeAmount = [#NEWHUD.X216]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 14
feeName = [1762]
feeAmount = [#1763]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 15
feeName = [1767]
feeAmount = [#1768]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 16
feeName = [1772]
feeAmount = [#1773]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 17
feeName = [1777]
feeAmount = [#1778]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 18
feeName = [NEWHUD.X1602]
feeAmount = [#NEWHUD.X1604]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If

' Line 19
feeName = [NEWHUD.X1610]
feeAmount = [#NEWHUD.X1612]
If feeName = "CEMA NY" Then
  [CX.CURRENTAMT.1100.25A] = feeAmount
ElseIf feeName = "Guaranty Fee" Then
  [CX.CURRENTAMT.1100.26A] = feeAmount
ElseIf feeName = "Illinois Anti-Predatory" Then
  [CX.CURRENTAMT.1100.27A] = feeAmount
ElseIf feeName = "Roof Inspection" Then
  [CX.CURRENTAMT.1100.28A] = feeAmount
ElseIf feeName = "Septic Inspection" Then
  [CX.CURRENTAMT.1100.29A] = feeAmount
ElseIf feeName = "Subordination Fee - IA" Then
  [CX.CURRENTAMT.1100.30A] = feeAmount
ElseIf feeName = "Survey Fee - Title Required" Then
  [CX.CURRENTAMT.1100.31A] = feeAmount
ElseIf feeName = "Tax Certification Fee" Then
  [CX.CURRENTAMT.1100.32A] = feeAmount
ElseIf feeName = "Title Insurance Enforcement Fund Fee" Then
  [CX.CURRENTAMT.1100.33A] = feeAmount
ElseIf feeName = "Title Update Fee" Then
  [CX.CURRENTAMT.1100.34A] = feeAmount
End If