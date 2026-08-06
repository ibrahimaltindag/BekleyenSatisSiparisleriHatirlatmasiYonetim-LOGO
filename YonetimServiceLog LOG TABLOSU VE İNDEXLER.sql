USE BekleyenSiparisler;
GO

CREATE TABLE dbo.YonetimServiceLog
(
    Id BIGINT IDENTITY(1,1) NOT NULL PRIMARY KEY,
    LogDate DATETIME NOT NULL CONSTRAINT DF_YonetimServiceLog_LogDate DEFAULT (GETDATE()),
    JobName NVARCHAR(100) NOT NULL,
    Status NVARCHAR(30) NOT NULL,
    Success BIT NOT NULL,
    Detail NVARCHAR(MAX) NULL,
    MachineName NVARCHAR(100) NULL,
    ServiceName NVARCHAR(100) NULL
);
GO

CREATE INDEX IX_YonetimServiceLog_LogDate
ON dbo.YonetimServiceLog (LogDate DESC);
GO

CREATE INDEX IX_YonetimServiceLog_JobName_LogDate
ON dbo.YonetimServiceLog (JobName, LogDate DESC);
GO