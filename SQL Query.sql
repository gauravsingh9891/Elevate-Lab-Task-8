/*
	Stored Procedure
	================
	-> A stored procedure is a named T-SQL block that accepts some input performs some action on db and may or may not returns a value.
	-> Stored Procedures are created to perform one or more actions like insert/update/delete.
	-> If there is one time action then procedure is not required. If there is repeated action then procedure is required. 
	   In realtime maximum action is repeated action so here we required procedures.

	   Syntax :- Create OR Alter Procedure/Proc <Procedure_Name>
				 Paramteres if any
				 As
				 Begin
					--Statements
				 End

	-> To Execute the Procedure
		Syntax:- Execute <Procedure_name> [Parameters if Any]
							OR
				 Exec <Procedure_Name> [Parameters if Any]

	-> If Stored Procedure is Parameterized then while executing the procedure you can pass value to procedure 
	   using 2 ways
	   1) Positional Association (Here, parameter is mapped to position)
				Ex:- Execute SP_Emp 110, 5000
									---	 ----
									 |    |=====> Salary 
									 |==========> Empno

	   2) Named association (Here, parameter is mapped with parameters name)
			Ex:- Execute SP_Emp @Empno=110, @Sal=5000

	   Note:- "Name Association" way is widely used in industry. Because here we can passed parameter in any order. 

	  # Types of Paramters of Stored Procedures
	  ==========================================
	  1) INPUT (by default) => Input parameter always receives value
	  2) OUTPUT => Output parameter always sends the value who call the procedure.

Table Used :- Employee
*/
Select * From Employee

/* Stored Procedure without parameters*/

-- Create a procedure to increment all the employee salaries by 1000 ?
Create OR Alter Procedure SP_IncrSal
As
Begin
	Begin Transaction
	Update Employee SET SAL=ISNULL(SAL,0)+1000
	Commit
End

--Executing "SP_IncSal" stored procedure
Execute SP_IncrSal


/* Stored Procedure with parameters */

-- Create Stored procedure to increment specific employee sal by specific amount ?
Create Proc SP_IncrEmpSal
@Empno int=NULL,
@Sal Money
As
Begin
	IF (@Empno IS NOT NULL)
	Begin
		Begin Transaction
		Update Employee SET Sal=ISNULL(Sal,0)+@Sal Where Empno=@Empno
		Commit
	End
	Else IF (@Empno IS NULL AND @SAL IS NOT NULL)
	BEGIN
		Begin Transaction
		Update Employee SET Sal=ISNULL(Sal,0)+@Sal
		Commit
	End
End

/*
	Case 1:- Executing the Procedure to Update All Employee
*/
Exec SP_IncrEmpSal @Sal=2000

/*
	Case 2:- Executing the Procedure to Update Only Employee whoes Empno is 5555
*/
Execute SP_IncrEmpSal @Empno=5555,@Sal=500

/* Procedure with output parameter */

/*
	Qns. Create a procedure to increment specific employee sal by specific amount 
	     and after increment send the updated sal to calling program.
*/
Create Procedure SP_EmpNewSal
@Empno int,
@Amt Money,
@NewSal Money OUTPUT
AS
BEGIN
	BEGIN TRANSACTION
		UPDATE Employee SET SAL=ISNULL(SAL,0)+@Amt Where Empno=@Empno
		SELECT @NewSal=Sal From Employee Where Empno=@Empno
	COMMIT
END

--Executing Procedure
Declare @Salary Money
Execute SP_EmpNewSal @Empno=7369,@Amt=1000,@NewSal=@Salary OUTPUT
Print 'Your New Salary is : '+Cast(@Salary as Varchar)


/*
	Qns. Create a procedure for money withdrawl ?

	Table Used:- 
*/
Select * From Accounts
Select * From TRANSACTIONS

--Creating Sequence to auto generate account number
Create Sequence TransID
START with 1
INCREMENT By 1
MAXVALUE 99999

Create Procedure SP_Withdraw
@Acno int,
@Amt Money,
@NewBal Money OUTPUT
As
Begin
	Declare @Bal Money
	Select @Bal=Bal From Accounts Where ACCNO=@Acno
	IF (@Amt>@Bal And @Bal IS NOT NULL)
	Begin
		RAISERROR('Insufficient Balance!!',16,1)
	End
	Else
	Begin
		Begin Transaction
		Update Accounts SET BAL=BAL-@Amt Where ACCNO=@Acno
		INSERT INTO TRANSACTIONS Values(NEXT VALUE FOR TransID,'W',GETDATE(),@Amt,@Acno) 
		COMMIT
		SELECT @NewBal=Bal From Accounts Where ACCNO=@Acno
	End
End

--Case 1: Withdraw amount from account-no 100 of 45000 amount which is higher amount then available balance
Declare @balance money
Exec SP_Withdraw @Acno=100,@Amt=45000,@NewBal=@balance Output
Print 'New Balance : '+Cast(@balance as Varchar)

----Case 2: Withdraw amount from account-no 100 of 4000 amount
Declare @balance money
Exec SP_Withdraw @Acno=100,@Amt=4000,@NewBal=@balance Output
Print 'New Balance : '+Cast(@balance as Varchar)

/* 
	Stored Procedures returning records (Using Cursor)
	============================================
	-> To return records from procedure take output parameter of type cursor
*/

--Create a procedure that accepts deptno and returns employees working for that dept ?
Create OR ALTER PROCEDURE SP_GetDepEmpList
@Dno int,
@EmpCur CURSOR VARYING OUTPUT
AS
	SET @EmpCur=CURSOR FOR SELECT Empno,Ename,Sal,Deptno From Employee Where Deptno=@Dno
	OPEN @EmpCur

--Execution of Procedure
Declare @C1 Cursor
Declare @eno int,@name varchar(50),@sal money,@deptno int
Exec SP_GetDepEmpList @Dno=20,@EmpCur=@C1 OUTPUT
FETCH NEXT FROM @C1 INTO @eno,@name,@sal,@deptno
WHILE(@@FETCH_STATUS=0)
BEGIN
	PRINT Cast(@eno AS VARCHAR)+' '+@name+' '+Cast(@sal AS VARCHAR)+' '+CAST(@deptno AS VARCHAR)
	FETCH NEXT FROM @C1 INTO @eno,@name,@sal,@deptno
END
CLOSE @C1
DEALLOCATE @C1

--Command To View the List of Stored Procedures
Select * From INFORMATION_SCHEMA.ROUTINES

--Command To Remove the Procedure
Drop Procedure SP_GetEmpList

/*
	USER DEFINED FUNCTIONS 
	=======================
	-> Functions created by user are called user defined functions.
	
	-> Functions are two type
		1) Scalar Valued Functions (SVF) 
		2) Table Valued Functions (TVF)

	-> You can execute or call Function from 3 different way:
		1) In SQL Command
		2) In Another T-SQL Program
		3) Front-End application
*/

/*
	SCALAR VALUED FUNCTION
	=======================
	-> A function is also a named T-SQL block that accepts some input performs some calculation 
	   and must return a value.

	Syntax:- Create OR Alter Function <Function_Name>
		     (
				Parameters
			 )Returns <Type>
			 As
			 Begin
				Statements
				Return <Expression/Variable>
			 End

	-> Scalar Valued function should be prefixed with schema name, if not then it will throw and error 
	   and understanding the function which is created by you is built-in function.
*/

--I want to create calculator function.
Create Function Calcy
(
	@Num1 int,@Num2 int,@op Char(1)
)Returns int
As
Begin
	Declare @C int
	IF @op='+'
		SET @C=@Num1+@Num2
	ELSE IF @op='-'
		SET @C=@Num1-@Num2
	ELSE IF @op='*'
		SET @C=@Num1*@Num2
	ELSE IF @op='/'
		SET @C=@Num1/@Num2
	ELSE IF @op='%'
		SET @C=@Num1%@Num2
	Return @C
End

--Executing Scalar Function
Select dbo.Calcy(20,5,'+')
Select dbo.Calcy(10,2,'-')
Select dbo.Calcy(55,32,'*')
Select dbo.Calcy(25,5,'/')
Select dbo.Calcy(20,3,'%')

/*
	Qns. Create a function to calculate total amount of particular order ?

	Table Used:- Orders1, Products1
*/
Select * From Orders1
Select * From Products1

Create OR ALTER Function GetTotalAmt
(
  @Oid int
)Returns Money
As
Begin
	Declare C1 Cursor For Select O.Ordid,O.Prodid,O.Qty,P.Price From Orders1 as O join Products1 as P ON O.Prodid=P.Prodid Where O.Ordid=@Oid
	Declare @id int,@pid int,@qty int,@price money,@Tamt money=0
	Open C1
	Fetch Next From C1 into @id,@pid,@qty,@price
	While(@@FETCH_STATUS=0)
	Begin
		SET @Tamt=@Tamt+(@price*@qty)
		Fetch Next From C1 into @id,@pid,@qty,@price
	End
		Close C1
		Deallocate C1
		Return @Tamt
End

--Executing Function
Select 'Total Order Amount : '+Cast(dbo.GetTotalAmt(1000) as varchar)


/*
	Table Valued Function (TVF)
	============================
	-> TVF returns records
	-> Returns type must be Table
	-> Return expression must be select statement
	-> TVF allows only one statement and it must return statement

	Syntax:- Create OR Alter Function <Function_Name>
			 (
				Parameters
			 )Returns TABLE
			 AS
				Return (Select Statement)

	-> Table value function invoked from "FROM" Clause and Scalar function will execute form "SELECT" Clause.
	-> No need to use prefix schema name in TVF 
	
*/

--Create a function that accepts deptno and return employees working for the dept ?
Create OR ALTER Function GetEmpListByDept
(
	@Dno int
)Returns TABLE
AS
	RETURN (SELECT * FROM Employee Where Deptno=@Dno)

--Executing TVF
Select * From GetEmpListByDept(20)


/*
	Qns. Create a Function which give bank Statement between two given dates.
	
	Table Used:- Transactions
*/ 
Select * From TRANSACTIONS

Create OR ALTER Function GetStatement
(
	@Acno int,
	@SDate date,
	@EDate date
)Returns Table
As
  Return (Select Trid as [Transaction ID],TType as [Operation],TDate as Date,
  TAmt as Amount, Accno as [Account No] From TRANSACTIONS 
  Where Accno=@Acno And Format(TDate,'yyyy-MM-dd') Between @SDate And @EDate)

--Executing Table Valued function
Select * From GetStatement(100,'2025-08-10','2025-08-15')

--Command To View List of Functions
Select * From INFORMATION_SCHEMA.ROUTINES Where ROUTINE_TYPE='Function'

--Command to delete the Functions
Drop function dbo.calc