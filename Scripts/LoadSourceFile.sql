declare @messagebody XML

select @messagebody = convert(xml, BulkColumn, 2) 
from openrowset(bulk 'D:\version_control\github\misc\finance\SourceData\<~file name>', single_blob) as x

insert into dbo.AccountTransaction
select
  convert(date,substring('<~file name>', 11,8)) as SnapshotDate,
  trn.TransactionID,
  trn.日期,
  trn.AccountID,
  acc.帳戶,
  trn.SourceAccountID,
  sacc.來源帳戶,
  trn.CategoryID,
  cat.主子項目,
  trn.支出,
  trn.收入,
  trn.描述,
  getdate() as UploadTimestamp
from
(
  select
    -- '[1]' is required because there can be multiple TransactionID
    a.value(N'(./TransactionID/@ID)[1]', N'nvarchar(50)') as TransactionID,
    a.value(N'(./AccountID/@ID)[1]', N'nvarchar(50)') as AccountID,
    case
      when a.value(N'(./TransactionType/@Type)[1]', N'money') = 3
      then a.value(N'(./AccountID/@ID)[2]', N'nvarchar(50)')
      else null
    end as [SourceAccountID],
    a.value(N'(./CategoryID/@ID)[1]', N'nvarchar(250)') as CategoryID,
    a.value('@Date', N'date') as [日期],
    case
      when a.value(N'(./TransactionType/@Type)[1]', N'money') = 2
      then a.value(N'(@Amount)', N'money') * -1
      when a.value(N'(./TransactionType/@Type)[1]', N'money') = 3
      then a.value(N'(@Amount)', N'money')
      else 0 
    end as [支出],
    case
      when a.value(N'(./TransactionType/@Type)[1]', N'money') = 1
      then a.value(N'(@Amount)', N'money')
      else 0 
    end as [收入],
    a.value(N'./@Comment', N'nvarchar(250)') as [描述]
  from @messagebody.nodes('/AceMoneyDocument/TransactionCollection/Transaction') as r(a)
) as trn
left outer join
(
  select *
  from
  (
    select
      a.value(N'(./AccountID/@ID)[1]', N'nvarchar(50)') as AccountID,
      a.value(N'(@Name)', N'nvarchar(50)') as [帳戶]
    from @messagebody.nodes('/AceMoneyDocument/AccountCollection/Account') as r(a)
  ) as acc
) as acc
on trn.AccountID = acc.AccountID
left outer join
(
  select *
  from
  (
    select
      a.value(N'(./AccountID/@ID)[1]', N'nvarchar(50)') as AccountID,
      a.value(N'(@Name)', N'nvarchar(50)') as [來源帳戶]
    from @messagebody.nodes('/AceMoneyDocument/AccountCollection/Account') as r(a)
  ) as sacc
) as sacc
on trn.SourceAccountID = sacc.AccountID
left outer join
(
  select *
  from
  (
     select
       a.value(N'(./CategoryID/@ID)[1]', N'nvarchar(50)') as CategoryID,
       a.value(N'(@Name)', N'nvarchar(50)') as [主子項目]
     from @messagebody.nodes('/AceMoneyDocument/CategoryCollection/Category') as r(a)
  ) as cat
) as cat
on trn.CategoryID = cat.CategoryID


insert into dbo.AccountTransaction
select
  convert(date,substring('<~file name>', 11,8)) as SnapshotDate,
  trn.TransactionID,
  trn.日期,
  trn.AccountID,
  acc.帳戶,
  trn.SourceAccountID,
  sacc.來源帳戶,
  trn.CategoryID,
  cat.主子項目,
  trn.支出,
  trn.收入,
  trn.描述,
  getdate() as UploadTimestamp
from
(
  select
    -- '[1]' is required because there can be multiple TransactionID
    a.value(N'(./TransactionID/@ID)[1]', N'nvarchar(50)') as TransactionID,
    a.value(N'(./AccountID/@ID)[2]', N'nvarchar(50)') as AccountID,
    a.value(N'(./AccountID/@ID)[1]', N'nvarchar(50)') as SourceAccountID,
    a.value(N'(./CategoryID/@ID)[1]', N'nvarchar(250)') as CategoryID,
    a.value('@Date', N'date') as [日期],
    0 as [支出],
    a.value(N'(@TransferAmount)', N'money') as [收入],
    a.value(N'./@Comment', N'nvarchar(250)') as [描述]
  from @messagebody.nodes('/AceMoneyDocument/TransactionCollection/Transaction') as r(a)
  where a.value(N'(./TransactionType/@Type)[1]', N'money') = 3
) as trn
left outer join
(
  select *
  from
  (
    select
      a.value(N'(./AccountID/@ID)[1]', N'nvarchar(50)') as AccountID,
      a.value(N'(@Name)', N'nvarchar(50)') as [帳戶]
    from @messagebody.nodes('/AceMoneyDocument/AccountCollection/Account') as r(a)
  ) as acc
) as acc
on trn.AccountID = acc.AccountID
left outer join
(
  select *
  from
  (
    select
      a.value(N'(./AccountID/@ID)[1]', N'nvarchar(50)') as AccountID,
      a.value(N'(@Name)', N'nvarchar(50)') as [來源帳戶]
    from @messagebody.nodes('/AceMoneyDocument/AccountCollection/Account') as r(a)
  ) as sacc
) as sacc
on trn.SourceAccountID = sacc.AccountID
left outer join
(
  select *
  from
  (
     select
       a.value(N'(./CategoryID/@ID)[1]', N'nvarchar(50)') as CategoryID,
       a.value(N'(@Name)', N'nvarchar(50)') as [主子項目]
     from @messagebody.nodes('/AceMoneyDocument/CategoryCollection/Category') as r(a)
  ) as cat
) as cat
on trn.CategoryID = cat.CategoryID
