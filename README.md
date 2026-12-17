# PurchaseProcesses
this project is based around Dynamics GP Payables and Purchasing
There are sub projects covering
1. Purchase Order to Invoice Review
2. Reconcile Current and Historical payables to an Uploaded aging from a Vendor
3. Upload vendor invoices through a vetting process to create GP payable transactions
4. Approval process for Purchase Orders
5. Payable dashboard showing the needs for today, tomorrow and next week
--------------------------------------------------------------------------

1. Purchase Order to Invoice Review
this is directed at one Vendor (Niagara) at present but I think we should have a list of vendors that would be monitored.
The issue is that the invoice being sent in by the vendor is higher than the amount of the PO.  The end user wants a portal that would show, by vendor, the number of PO mismatch to Invoice and then click on a link to expose the Invoice and Purchase order details for that vendor.  Clicking on a PO or Invoice would then produce a page that shows the Purchase Order on the left and the Invoice on the right.  Since end user is more conerned about accounting than operations, the following information is relevant for the side by side comparison
Header
	Document Numbers ({PONumber} and {DocNumbr})
	Dates	(PO {Docdate} and Invoice {DocDate})
	DueDate (PO {PRMDATE} and Invoice {DueDate})
	Terms	(PO {PYMTRMID}   and Invoice {PymtrmID})
	SubTotal (PO {SUBTOTAL}	and Invoice {LineAmt})
	Freight  (PO {FRTAMNT} and Invoice {FrtAmt})
	Other    (PO {MSCCHAMT} + {TAXAMNT} and Invoice({OthAmt})
	Amount  (PO {SUBTOTAL} + {FRTAMNT} + {MSCCHAMT} + {TAXAMNT}  and Invoice {DocAmnt})
	OrderRef (PO {SopNumbe}  and Invoice {SopNumbe}
	Status list		Line Amt Match  -- when PO ExtdCost = Invoice {EDI_Qty} * {EDI_Cost}) Green for All, Red for None, Gold for Some Match
					Freight Match	-- 
					Other Match
					Total Amt Match
					Items Match
Details
	LineNumber (PO {LineNumber} and Invoice {LineNumber}
	ItemNo	(PO {ItemNmbr}  and invoice {EDI_ItemNmbr})
	Qty		(PO {QtyOrder}	and Invoice {EDI_Qty} )
	UofM	(PO {UofM}		and Invoice {EDI_UofM} )
	UnitCost(PO {UnitCost}  and Invoice {EDI_Cost})
	LineAmt (PO {ExtdCost}  and Invoice {EDI_Qty} * {EDI_Cost})
	
On that panel, there needs to be a button that calls Trakr_810_In_App.dbo.usp_Post_CreateCrMemo.  the button should only be available if the two Amounts from the Header section are not equal.


2. Payable Reconcile 
Vendors send us aging reports or statements of account.  The informaton provided is 
Vendor Invoice Number (aka {VndDocNo} varchar(30))
Invoice Date ({InvDate} date)
Due Date ({DueDate} date)
Amount ({InvAmt} decimal(16,2)) 
Reference ({Ref} varchar(25))
The user will create an Excel sheet with this infomration
The process would upload this data into an SQL Table and compare the entries against
	Batch   PM10000
	Open	PM20000
	History	PM30200 and PM30200 
if the VndDocNo matches the DocNumbr in one of these tables then the next match is on the amount.  If both are a mathch, the status in the SQL table should be updated to :"Matched - xxxxx" where xxxxx is Batch if the match was in PM10000, Open if PM20000 or History if in PM30200. The the VndDocNo and DocNumbr match but not the InvAmt vs DocAmnt, change the status to "Amount - xxxxx" with the same mapping fot the Batch/Open/History.  The next match is on Due Date.  If the VndDocNo = DocNumbr and InvAmt matches the DocAmnt but the DueDates do not match, the satus should be "Due Date - xxxx" with the same mapping for xxxxx.  Lastly, if there is no match, the Status is simply "No Match"

The data sould be presented in a Scriptcase grid or blank app.  

There needs to be an option for the user to take the results for the No Match and isolate them into an new table to be used later to upload the document(s).  That table is defined in the 3rd sub project.

An audit trail of what occurred should be maintained to provide a recreation of the report in the future.  Those audit records should be available for 60 days and then be removed.

3. Payable upload
The task here is to take a group of invoices from different Vendors and upload them into GP as transactions.
It would start with an Excel sheet to create the transactions.  Then the user would start a process to upload the excel rows into a table (PM_Upload_Temp).  Once there, the information would be reviewed for accuracy.  The review includes Vendor exists in GP (PM00200), and {VENDSTTS} = 0, and the Amount is a number, InvDate is a Date, DueDate is a Date and InvDate < or = DueDate.  Each failed review would increment the Error_Count by 1.  The Msgs column would contain error codes as follows 
Vendor Not Found	VU01
Vendor Not Active	VU02
Amount not found	VU11
Inv Date invalid	VU21
Due Date Invalid	VU22
Due Date too early	VU23
Sampe might look like    VU02 VU21

The results would be displayed in a scriptcase grid VendorUploadReview_grid.   The user could repair the data as desired or remove records to re-review to get the result to be 100% clean.  At that point, the user would take a Scriptcase menu option to move these records to PM_Upload_GP table.  A separate SPROC would call a SmartConnect routine to complete the upload and then present the results.

CREATE TABLE [dbo].[PM_Upload_Temp](
	[Dex_Row_ID] [int] IDENTITY(1,1) NOT NULL,
	[VendorID] [varchar](15) NULL,
	[VendName] [varchar](60) NULL,
	[VendName] [varchar](60) NULL,
	[PYMTRMID] [char](21) NOT NULL,
	[VENDSTTS] [smallint] NOT NULL,
	)

CREATE TABLE [dbo].[PM_Upload_Temp](
	[RecID] [int] IDENTITY(1,1) NOT NULL,
	[Batch] [varchar](15) NULL,
	[VendorID] [varchar](15) NULL,
	[InvoiceNo] [varchar](21) NULL,
	[InvDate] [date] NULL,
	[DueDate] [date] NULL,
	[InvAmt] [decimal](16, 2) NULL,
	[Reference] [varchar](21) NULL,
	[Error_Count] [int] NULL,
	[Msgs] [varchar](300) NULL,
	[DOE] [datetime] NULL,
	[DLU] [datetime] NULL,
	[RecStatus] [smallint] NULL,
 CONSTRAINT [PK_PM_Upload_Temp] PRIMARY KEY CLUSTERED 
(
	[RecID] ASC
)WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON, OPTIMIZE_FOR_SEQUENTIAL_KEY = OFF) ON [PRIMARY]
) ON [PRIMARY]
GO

ALTER TABLE [dbo].[PM_Upload_Temp] ADD  DEFAULT (getdate()) FOR [DOE]
GO

ALTER TABLE [dbo].[PM_Upload_Temp] ADD  DEFAULT (getdate()) FOR [DLU]
GO

ALTER TABLE [dbo].[PM_Upload_Temp] ADD  DEFAULT ((5)) FOR [RecStatus]
GO

--------------------
CREATE TABLE [dbo].[PM_Upload_GP(
	[RecID] [int] IDENTITY(1,1) NOT NULL,
	[Batch] [varPM_Upload_TempVendorID] [varchar](15) NULL,
	[InvoiceNo] [varchar](21) NULL,
	[InvDate] [date] NULL,
	[DueDate] [date] NULL,
	[InvAmt] [decimal](16, 2) NULL,
	[Reference] [varchar](21) NULL,
	[Error_Count] [int] NULL,
	[Msgs] [varchar](300) NULL,
	[DOE] [datetime] NULL,
	[DLU] [datetime] NULL,
	[RecStatus] [smallint] NULL,
 CONSTRAINT [PK_PM_Voucher_Upload] PRIMARY KEY CLUSTERED 
(
	[RecID] ASC
)WITH (PAD_INDEX = OFF, STATISTICS_NORECOMPUTE = OFF, IGNORE_DUP_KEY = OFF, ALLOW_ROW_LOCKS = ON, ALLOW_PAGE_LOCKS = ON, OPTIMIZE_FOR_SEQUENTIAL_KEY = OFF) ON [PRIMARY]
) ON [PRIMARY]
GO

ALTER TABLE [dbo].[PM_Upload_GP] ADD  DEFAULT (getdate()) FOR [DOE]
GO

ALTER TABLE [dbo].[PM_Upload_GP] ADD  DEFAULT (getdate()) FOR [DLU]
GO

ALTER TABLE [dbo].[PM_Upload_GP] ADD  DEFAULT ((5)) FOR [RecStatus]
GO

4. Approval process for Purchase Orders
we need to configure GP to start a PO approval process.  The process with use the Purchase Order Enhancements and managed by GP.  However, we want to be able to send emails to the approvers and get then to vote to approve/disapprove the purchase order.  That approval / disapproval would be recorded to release the Purchase order that was on hold or to maintain the hold.  A scriptcase grid would provide a list of POs that are still not approved.

5. Dashboard
We should be able to represent the status of the health of payables in the system
Payables over due (past DueDate), Payables due in the next 7 days and future payables due >7 days.  All of this should be predicated on the DueDate. It would be a good idea to create a ent on scorecard to measure our vendor performance over the past 12 rolling months
	
