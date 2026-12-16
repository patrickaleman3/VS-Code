SELECT TOP (1000) 
	MAX([StringValue]) AS StringValue,
    MAX([Id]) AS Id,
    MAX([DateValue]) AS DateValue,
    MAX([FieldName]) AS FieldName,
    MAX([NumericValue]) AS NumericValue,
    MAX([ModifiedUtc]) AS ModifiedUtc,
    MAX([CreatedUtc]) AS CreatedUtc,
    MAX([DcModifiedUtc]) AS DcModifiedUtc,
    MAX([CustomFieldId]) AS CustomFieldId
      ,[EncompassId]
  FROM [EncompassDataConnect].[elliedb].[CustomField]
  WHERE FieldName in ('CX.RM.AUDIT.STATUS','CX.RECORDINGFEEAUDITSTATUS','CX.RECORDINGFEEAUDITSTART','CX.RECORDINGFEEAUDIT','CX.CDAUDITSTATUS','CX.CDAUDITSTARTDATE','CX.CDAUDITCOMPLETEDDATE','CX.RM.FC.AUDITSTATUS','CX.PC.PREINVESTORAUDITSTATUS','CX.PC.PREINVSTARTED','CX.PC.PREINVCOMPLETED')
  GROUP BY EncompassId
  ORDER BY CreatedUtc DESC

