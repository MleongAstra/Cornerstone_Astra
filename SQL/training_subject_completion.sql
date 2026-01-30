CREATE TABLE [dbo].[training_subject_completion] (
    [TrainingTitle]           NVARCHAR(MAX)    NULL,
    [TrainingType]            NVARCHAR(MAX)    NULL,
    [TrainingProvider]        NVARCHAR(MAX)    NULL,
    [TrainingObjectID]        NVARCHAR(MAX)    NULL,
    [TrainingSubject]         NVARCHAR(MAX)    NULL,
    [UserID]                  NVARCHAR(MAX)    NULL,
    [Language]                NVARCHAR(MAX)    NULL,
    [TranscriptStatus]        NVARCHAR(MAX)    NULL,
    [TranscriptCompletedDate] DATETIME2(7)     NULL,
    [SourceReportDate]        DATE             NULL
);