CREATE TABLE [dbo].[opco_learning_obj_perf] (
    [TrainingTitle]       NVARCHAR(MAX)    NULL,
    [TrainingType]        NVARCHAR(MAX)    NULL,
    [TrainingProvider]    NVARCHAR(MAX)    NULL,
    [CreatedByName]       NVARCHAR(MAX)    NULL,
    [TrainingCreatedDate] [DATETIME2](7)   NULL,
    [TrainingObjectID]    NVARCHAR(MAX)    NULL,        
    [MobileCompatible]    NVARCHAR(5)      NULL,
    [LastModifiedDate]    [DATETIME2](7)   NULL,
    [SourceReportDate]    DATE             NULL
);
