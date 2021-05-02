# Data Cleaning, Data Formatting and Problem Identification in Data Breach 

## Introduction
In Data Breach Project we need a lot of data cleaning and formatting technique so that the person get notified correctly. Also it's very important to check if the data has captured correctly or not. For that we use problem identification technique. Now it's all done in SQL Server by using the query.

## Data
Please refer the link: https://github.com/SuryaSD/Data-Breach-Project-Work/blob/main/Demo_Data.xlsx

## Problem Statement

### Data Cleaning
* Removing NULL value
* Removing CHAR(160)
* Removing CHAR(10)
* Trimming
* Removing punctuation

### Data Formatting
(As per the client's requirement)
* Name formatting for individual
* Company Name formatting

### Problem Identification
* Pivot Check
* Logical Check
* Name Consistency check

Please refer the link for better understanding: https://github.com/SuryaSD/Data-Breach-Project-Work/blob/main/Data%20Breach%20with%20SQL.pptx

### Code
**Database Name:** demo | **Table Name:** load

![](https://github.com/SuryaSD/Data-Breach-Project-Work/blob/main/part1.PNG)

### Step 1: Data Cleaning

**Step 1.1: Removing the NULL values**

**Code:**

`Update load set firstName='' where firstName is null`

`Update load set middleName='' where middleName is null`

`Update load set lastName='' where lastName is null`

`Update load set CompanyName='' where CompanyName is null`

`Update load set DOB='' where DOB is null`

`Update load set SSN='' where SSN is null`

`Update load set TaxID='' where TaxID is null`

**Step 1.2: Removing CHAR(160)**

**Code:**

`Update load set firstName=replace(firstName,char(160),'')`

`Update load set middleName=replace(middleName,char(160),'')`

`Update load set lastName=replace(lastName,char(160),'')`

`Update load set CompanyName=replace(CompanyName,char(160),'')`

`Update load set DOB=replace(DOB,char(160),'')`

`Update load set SSN=replace(SSN,char(160),'')`

`Update load set TaxID=replace(TaxID,char(160),'')`

**Step 1.3: Removing CHAR(10)**

`Update load set firstName=replace(firstName,char(10),'')`

`Update load set middleName=replace(middleName,char(10),'')`

`Update load set lastName=replace(lastName,char(10),'')`

`Update load set CompanyName=replace(CompanyName,char(10),'')`

`Update load set DOB=replace(DOB,char(10),'')`

`Update load set SSN=replace(SSN,char(10),'')`

`Update load set TaxID=replace(TaxID,char(10),'')`

**Step 1.4: Trim**

`Update load set firstName=trim(firstName)`

`Update load set middleName=trim(middleName)`

`Update load set lastName=trim(lastName)`

`Update load set CompanyName=trim(CompanyName)`

`Update load set DOB=trim(DOB)`

`Update load set SSN=trim(SSN)`

`Update load set TaxID=trim(TaxID)`

**Output:**

![](https://github.com/SuryaSD/Data-Breach-Project-Work/blob/main/data_clean_output.PNG)

**Step 1.5: Removing punctuation**

**Code:**

`update load set firstName=replace(firstName,',',' ')`

`update load set firstName=replace(firstName,'.',' ')`

`update load set firstName=replace(firstName,'@',' ')`

`update load set firstName=replace(firstName,'#',' ')`


`update load set lastName=replace(lastName,',',' ')`

`update load set lastName=replace(lastName,'.',' ')`

`update load set lastName=replace(lastName,'@',' ')`

`update load set lastName=replace(lastName,'#',' ')`

**Output:**

![](https://github.com/SuryaSD/Data-Breach-Project-Work/blob/main/punc_removing.PNG)

### Step 2: Data Formatting

Formatting rules for individual:

* Proper case
* If any name start with "Mc" then the next letter should be capital like McDonald

**Code:** 

Proper case code:

`create function ProperCase(@Text as varchar(8000))`

`returns varchar(8000)`

`as`

`begin`

  `declare @Reset bit;`

  `declare @Ret varchar(8000);`

  `declare @i int;`

  `declare @c char(1);`

  `if @Text is null`
    `return null;`


  `select @Reset = 1, @i = 1, @Ret = '';`

  `while (@i <= len(@Text))`

   `select @c = substring(@Text, @i, 1),`

   `@Ret = @Ret + case when @Reset = 1 then UPPER(@c) else LOWER(@c) end,`

   `@Reset = case when @c like '[a-zA-Z]' then 0 else 1 end,`

   `@i = @i + 1`
  `return @Ret`

`end`

**Step 2.1: Proper to Individual Names**

**Code:**

`Update load set firstName=dbo.propercase(firstName)`

`Update load set lastName=dbo.propercase(lastName)`

**Step 2.2: If any name starts with "Mc"**

**Code:**

`Update load set firstName=`

`(select case`

`When left(firstName,2)='Mc' then concat('Mc',upper(substring(firstName,3,1)),right(firstName,len(firstName)-3))`

`Else firstName`

`End as firstName`

`);`

`Update load set lastName=`

`(select case`

`When left(lastName,2)='Mc' then concat('Mc',upper(substring(lastName,3,1)),right(lastName,len(lastName)-3))`

`Else lastName`

`End as lastName`

`);`

**Output**

![](https://github.com/SuryaSD/Data-Breach-Project-Work/blob/main/formatting_Indv.PNG)

**Step 2.3: Formatting rules for Company:**

* If any company contains the keyword "LLC" then the format should be ", LLC" like **Lauderdale lakes Marina, Llc** should be **Lauderdale Lakes Marina, LLC**

**Code:**

`Update load set companyname=dbo.propercase(companyname)`

`update load set companyname=replace(companyname,',',' ')`

`update load set companyname=replace(companyname,'.',' ')`

`update load set companyname=replace(companyname,'@',' ')`

`update load set companyname=replace(companyname,'#',' ')`

`update load set companyname=replace(companyname,'%',' ')`

`update load set companyname=replace(companyname,'(',' ')`

`update load set companyname=replace(companyname,')',' ')`

`update load set companyname=replace(companyname,':',' ')`

`update load set companyname=replace(companyname,';',' ')`

`update load set companyname=replace(companyname,'*',' ')`

`update load set companyname=replace(companyname,'/',' ')`

`update load set companyname=trim(companyname)`

`update load set companyname=replace(companyname,'   ',' ')`

`update load set companyname=replace(companyname,'  ',' ')`
																			  
`update load set companyname=' '+companyname+' '`

`update load set companyname=REPLACE(companyname,' Llc ',', LLC ')`

`update load set companyname=REPLACE(companyname,' Llp ',', LLP ')`

`update load set companyname=REPLACE(companyname,' Ltd ',', Ltd. ')`

`update load set companyname=REPLACE(companyname,' Lp ',', LP ')`

`update load set companyname=REPLACE(companyname,' Pvt ',', Pvt. ')`

`update load set companyname=REPLACE(companyname,' Inc ',', Inc. ')`

`update load set companyname=REPLACE(companyname,' Sa ',' SA ')`

`update load set companyname=REPLACE(companyname,' Sas ',' SAS ')`

`update load set companyname=REPLACE(companyname,' Sarl ',' SARL ')`

`update load set companyname=REPLACE(companyname,' Bvp ',' BVP ')`

`update load set companyname=REPLACE(companyname,' Corp ',', Corp. ')`

`update load set companyname=REPLACE(companyname,' Co ',', Co. ')`

`update load set companyname=REPLACE(companyname,' Of ',' of ')`

`update load set companyname=REPLACE(companyname,' Us ',' US ')`

`update load set companyname=REPLACE(companyname,' USA ',' USA ')`

`update load set companyname=REPLACE(companyname,' U S A ',' USA ')`

`update load set companyname=REPLACE(companyname,' P C ',' P.C. ')`

`update load set companyname=REPLACE(companyname,' P A ',' P.A. ')`

`update load set companyname=REPLACE(companyname,' D B ',' D/B ')`

`update load set companyname=REPLACE(companyname,' Employer ',' Employer: ')	`

`update load set companyname=REPLACE(companyname,' N A ',', N.A. ')`

`update load set companyname=REPLACE(companyname,' Ymca ',' YMCA ')`

`update load set companyname=REPLACE(companyname,' D B A ',' D/B/A ')`

`update load set companyname=REPLACE(companyname,' Ii ',' II ')`

`update load set companyname=REPLACE(companyname,' Iii ',' III ')`

`update load set companyname=REPLACE(companyname,' Iv ',' IV ')`

`update load set companyname=REPLACE(companyname,' V ',' V ')`

`update load set companyname=REPLACE(companyname,' Vi ',' VI ')`

`update load set companyname=REPLACE(companyname,' Vii ',' VII ')`

`update load set companyname=REPLACE(companyname,' Viii ',' VIII ')`

`update load set companyname=REPLACE(companyname,' Ix ',' IX ')`

`update load set companyname=REPLACE(companyname,' X ',' X ')`

`update load set companyname=REPLACE(companyname,' Xi ',' XI ')`

`update load set companyname=REPLACE(companyname,' Xii ',' XII ')`

`update load set companyname=trim(companyname)`

`update load set companyname=REPLACE(companyname,' The ',' the ') 	`

`update load set companyname=trim(companyname)`

`update load set companyname=REPLACE(companyname,' The ',' the ')`

**Output:**

![](https://github.com/SuryaSD/Data-Breach-Project-Work/blob/main/company_name_formatting.PNG)

### Step 3: Problem Identification

**Step 3.1: Pivot Check**

In US every individual has his or her unique SSN (Social Security Number). If any SSN has multiple Names then it must be a logical error which happens due to wrong capturing.

**Code:**

`Select distinct ssn,firstName,lastName from load`

`Where ssn in (select ssn from `

`(select distinct firstName,lastName, ssn from load where ssn<>'') as ss `

`Group by ssn having count(ssn)>1)`

**Output:**

![](https://github.com/SuryaSD/Data-Breach-Project-Work/blob/main/pivot_check_SSN.PNG)

Likewise 1 Tax ID can't have multiple Company Name

**Code:**

`Select distinct TaxID,CompanyName from load`

`Where TaxID in (select TaxID from `

`(select distinct CompanyName, TaxID from load where TaxID<>'') as ss `

`Group by TaxID having count(TaxID)>1)`

**Output:**

![](https://github.com/SuryaSD/Data-Breach-Project-Work/blob/main/pivot_check_Tax.PNG)


**Step 3.2: Name Inconsistency**

* Reverse Name Check:

**Code:**

`Alter table load add fnln varchar(200)`

`Alter table load add lnfn varchar(200)`

`Update load set fnln = concat(firstName,' ',lastName)`

`Update load set lnfn = concat(lastName, ' ',firstName)`

`Select distinct ss.fnln,ss.lnfn from load as ss, load as sd where ss.fnln=sd.lnfn and ss.fnln<>''`


**Output**

![](https://github.com/SuryaSD/Data-Breach-Project-Work/blob/main/ReverseName.PNG)

In our dataset both names are present

![](https://github.com/SuryaSD/Data-Breach-Project-Work/blob/main/reversename2.PNG)

* MiddleName + LastName = LastName

**Code:**

`Select distinct ss.firstName,ss.middleName,ss.lastName`

`From load as ss, load as sd`

`Where concat(ss.middleName,' ',ss.lastname)=sd.lastname`

`And `

`ss.middleName<>''`

**Output**

![](https://github.com/SuryaSD/Data-Breach-Project-Work/blob/main/Name%20Incosistency.PNG)

Both Names are present in our dataset

![](https://github.com/SuryaSD/Data-Breach-Project-Work/blob/main/middleName_problem.PNG)

**Step 3.3: Typing Mistake Check for Individual**

To find the similar type of names or typing mistake in name please follow the link given below

[Similar Type of Names](https://github.com/SuryaSD/Finding-Similar-Types-of-Names-Fuzzy-Search/wiki)

**Step 3.4: Similar type of Company Names**

To find the similar type of company names or typing mistake in Company name please follow the link given below

[CompanyName Clustering](https://github.com/SuryaSD/Clustering_of_CompanyName/blob/main/Clustering_of_Company_Name_Github_N.ipynb)

