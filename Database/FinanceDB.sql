CREATE TABLE AccountTransaction ( 
	SnapshotDate date NULL,
	TransactionID nvarchar(50) NULL,
	日期 date NULL,
	AccountID nvarchar(50) NULL,
	帳戶 nvarchar(50) NULL,
	SourceAccountID nvarchar(50) NULL,
	來源帳戶 nvarchar(50) NULL,
	CategoryID nvarchar(50) NULL,
	主子項目 nvarchar(250) NULL,
	支出 bigint NULL,
	收入 bigint NULL,
	描述 nvarchar(250) NULL,
	UploadTimestamp datetime NULL
)
;

CREATE TABLE ExpenseCategory ( 
	主子項目 nvarchar(250) NULL,
	ExpenseCategoryName nvarchar(50) NULL
)
;

CREATE TABLE AUSAccountTransaction ( 
	AccountName nvarchar(50) NULL,
	TrasactionDate date NULL,
	CategoryName nvarchar(50) NULL,
	PayeeName nvarchar(50) NULL,
	Description nvarchar(250) NULL,
	Debit money NULL,
	Credit money NULL,
	GST money NULL,
	ABN nvarchar(50) NULL,
	UploadTimestamp datetime NULL
)
;

CREATE TABLE AUSExpenseCategory ( 
	CategoryName nvarchar(250) NULL,
	ExpenseCategoryName nvarchar(50) NULL
)
;