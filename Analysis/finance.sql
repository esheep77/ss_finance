-- Identify monthly income and expense
select datepart(yyyy,日期) as 年, datepart(mm,日期) as 月, SUM(收入) as 收入, SUM(支出) as 支出
from
(
  select *
  from dbo.AccountTransaction
  where SourceAccountID is null
  and 帳戶 not in ('匯豐澳幣','富邦美金','國泰美金','富邦澳幣','富邦日幣','美金定存','澳幣定存')
  and SnapshotDate = '2026-05-20'
  union
  -- This is for getting the converted $NTW (from $AUD) income amount.
  select *
  from dbo.AccountTransaction
  where 來源帳戶 in ('匯豐澳幣','富邦美金','國泰美金','富邦澳幣','富邦日幣','美金定存','澳幣定存')
  and 帳戶 in ('匯豐活存','富邦活存','國泰活存')
  and SnapshotDate = '2026-05-20'
) trn
group by datepart(yyyy,日期), datepart(mm,日期)
order by datepart(yyyy,日期), datepart(mm,日期)

-- Total balance of an account
select [現金],[Tim借款],[富邦活存],[國泰活存],[富邦美金],[國泰美金],[美金定存],[富邦澳幣],[澳幣定存],[富邦日幣],[富邦定存],[匯豐活存],[匯豐定存],[匯豐澳幣]
from
(
  select 帳戶, sum(結餘) as 結餘
  from
  (
    select 
    datepart(yyyy,max(日期)) as 年, datepart(mm,max(日期)) as 月, 
    帳戶, SUM(支出) as 支出, SUM(收入) as 收入, SUM(收入) - SUM(支出) as 結餘
    from dbo.AccountTransaction
    where 日期 < '2026-03-01'
    and SnapshotDate = '2026-05-20'
    group by 帳戶
  ) detail
  group by 帳戶
) balance_list
pivot (sum(結餘) for 帳戶 in ([現金],[Tim借款],[富邦活存],[國泰活存],[富邦定存],[富邦美金],[國泰美金],[美金定存],[富邦澳幣],[澳幣定存],[富邦日幣],[匯豐活存],[匯豐定存],[匯豐澳幣])
) balance

-- Expanse category
  select
    年,
    月,
    isnull(Salary,0) as Salary,
    isnull([Emp Insurance],0) as [Emp Insurance],
    isnull(Maintenance,0) as Maintenance,
    isnull(Tools,0) as Tools,
    isnull(Food,0) as Food,
    isnull(Transport,0) as Transport,
    isnull([Emp Benefit],0) as [Emp Benefit],
    isnull([Financial Service],0) as [Financial Service],
    isnull([Recoverable Cost],0) as [Recoverable Cost],
    isnull([Prayer Walk],0) as [Prayer Walk],
    isnull(Others,0) as Others,
    isnull(Tax,0) as Tax
  from
  (
    select datepart(yyyy,trn.日期) as 年, datepart(mm,trn.日期) as 月, ec.ExpenseCategoryName, SUM(支出) as 支出
    from dbo.AccountTransaction trn
    inner join dbo.ExpenseCategory ec
    on trn.[主子項目] = ec.[主子項目]
    where trn.帳戶 in ('現金','富邦活存','國泰活存','匯豐活存')
    --and trn.SourceAccountID is null
    and trn.SnapshotDate = '2026-05-20'
    group by datepart(yyyy,trn.日期), datepart(mm,trn.日期), ec.ExpenseCategoryName
  ) source
  pivot (sum(支出) for ExpenseCategoryName in ([Emp Benefit], [Emp Insurance], Food, Maintenance, Others, Salary, Tax, Tools, Transport, [Financial Service], [Recoverable Cost], [Prayer Walk])) as pv
  order by 年, 月
  
-- Check 主子項目
--select trn.主子項目, SUM(支出)
select [ExpenseCategoryName], trn.*
from dbo.AccountTransaction trn
left outer join dbo.ExpenseCategory ec
on trn.[主子項目] = ec.[主子項目]
where trn.SnapshotDate = '2025-04-22'
and trn.日期 >= '2024-11-01'
and trn.日期 < '2024-12-01'
and trn.SourceAccountID is null
order by [ExpenseCategoryName], 主子項目
--group by trn.主子項目

--update dbo.AccountTransaction
--set 主子項目 = '交通'
delete
--select count(*) 
--select *
from dbo.AccountTransaction
where SnapshotDate = '2026-05-20'
--where TransactionID in (9810, 9813, 9812)
--and 主子項目 like '%交通費%'
and 日期 > '2023-05-31' and 日期 < '2023-06-30'



    select datepart(yyyy,trn.日期) as 年, datepart(mm,trn.日期) as 月, ec.ExpenseCategoryName, SUM(支出) as 支出
    from dbo.AccountTransaction trn
    inner join dbo.ExpenseCategory ec
    on trn.[主子項目] = ec.[主子項目]
    --where trn.帳戶 in ('現金','富邦活存','國泰活存','匯豐活存')
	where trn.帳戶 in ('國泰活存')
    and trn.SourceAccountID is null
    and trn.SnapshotDate = '2026-05-20'
    group by datepart(yyyy,trn.日期), datepart(mm,trn.日期), ec.ExpenseCategoryName

    select datepart(yyyy,trn.日期) as 年, datepart(mm,trn.日期) as 月, *
    from dbo.AccountTransaction trn
	where trn.帳戶 in ('國泰活存')
	and trn.SnapshotDate = '2026-05-20'
