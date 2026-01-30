CREATE TABLE dbo.active_users_current (
    [UserFullName] NVARCHAR(255) NULL,
    [UserEmail] NVARCHAR(255) NULL,
    [Division] NVARCHAR(255) NULL,
    [Position] NVARCHAR(255) NULL,
    [EmployeeClassification] NVARCHAR(255) NULL,
    [Location] NVARCHAR(255) NULL,
    [RequiredApprovals] INT NULL,
    [UserStatus] NVARCHAR(50) NULL,
    [UserLastAccess] DATE NULL,
    [OpCo] NVARCHAR(255) NULL,
    [ActivationStartdate] DATE NULL,
    [SourceReportDate] DATE NULL
);