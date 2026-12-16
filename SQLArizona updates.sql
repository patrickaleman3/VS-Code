SELECT a.[LoanNumber]
	,a.[OriginatorAddressLineText]
	,a.[MilestoneCurrentName]
	,b.[LoanFolder]
  FROM [EncompassDataConnect].[elliedb].[Loan] a, [EncompassDataConnect].[elliedb].[LoanMetadata] b
  Where a.EncompassId = b.EncompassId 
  And OriginatorAddressLineText like '%Juniper%'
  And b.[LoanFolder] in ('Active','Prospects','Active PreApproval','Employee Loans')
  And a.[MilestoneFundedDate] is null 
  Order By LoanNumber Desc