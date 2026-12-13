bulk
insert ExpenseCategory
from 'D:\version_control\github\misc\finance\Database\ExpenseCategory.csv'
with
(
  FIELDTERMINATOR = ',',
  ROWTERMINATOR = '\n',
  -- big5 = 950 code page
  CODEPAGE = '950'
)