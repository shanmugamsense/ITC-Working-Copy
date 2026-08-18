//User Credintials HASTABLE filed information
With usercontext

 .item("pmsname")
 .item("pmsver")
 
 .item("usertype")
 .item("logintype")
  
 .item("loginbycookie")
 .item("serviceaccess") 
 
 .item("coupontype")
 .item("couponcount") 
 
 .item("pmsrcode")
 .item("pmsrmessage")
  
 .item("lastlogintime")
 .item("logintime")
 .item("expirytime")
 .item("remainingtime")
 .item("accessgrant") 
 .item("oldmac")
 
 .item("billid")
 .item("grcid")
 .item("billtype")
 .item("planid")  
 .item("guestname")
 
 on 7 - Aug - 2009 (Raja. D)
 ---------------------------
 .item("websessionid") Add WEB session id
 
 CLS 3.0
 ---------
 
.item("guestnoofstay")
.item("guestcompcode")
 
 
 IDS with Discount
 ------------------
 .item("companycode")
 .item("compname")
 .item("compdiscount")
 
 Avoid Parallel login
 ---------------------
 .item("UsrIP1")
 .item("UsrIP2")
 
 Perday PlanAmount
 -----------------
 .item("perdayamount")
 .item("firstlogintime")
 
 .item("nomadixip")
 
 For Elina
 -----------
 .item("elinaid")
 .item("elinapwd")
  
 conformation for Before Mac change option
 -------------------------------------
 .item("macdelconform")
  
 Find device 
 ------------------------
 .item("device") 1=PC, 2=Mobile
 
 FreeAccessFor Room
 --------------------
 .item("roomfreeaccess")
 .item("charge")
 
 cookie based "re-login"
 ------------------------
 .item("cookiemac")
 
 IDS PMS interface has provide the Complimentary/NonComplimentary Status for every guest
 ---------------------------------------------------------------------------------------
 .item("compstatus") 'CMP = Complimentary or NCP = NonComplimentary
 
 FreeAccess Based on the MemberShipCode and PackageCode For FIAS
 ---------------------------------------------------------------
 .item("guestcfa0")
 .item("guestcfa1")
 
 
 
   
End With

PLANS Table Information
===========================
	PLANSTATUS
	---------
		ALL = 0 ; ACTIVEONLY = 1 ; DIACTIVEONLY = 2

	PLANTYPES
	---------
		ROOM = 0 ; NORMALCOUPON = 1 ; BULKCOUPON = 2 ; BULKEXTRACOUPON = 3 ; BC = 4 ; BANQUET = 5 ; FREE = 6 ; MAC-Corner = 7
		
###############################################################
		
PMS NAMES          Version
===========================
IDSPMSV200				2	
IDSPMSV200				2.1		=  MAC limitation (Room Number and Reg.Code)
IDSPMSV200				2.3		=  Device limitation (Room Number and Reg.Code)
IDSPMSV200				2.3.1	=  Device limitation (Room Number and Reg.Code) -- Upgrade Avilable
IDSPMSV200				2.4		=  Device limitation (Room Number and Reg.Code) -- Fetch the Complemantary status from IDS PMS

Features as follows,
----------------------
-- MAC limitation
-- Device limitation
-- Room Block
-- Free Access
-- Upgrade option
-- Multi language

**************************************************************
IDSPMSV220				2.2		= (Room Number and LastName)
IDSPMSV220				2.2.1   = (Room Number and LastName) (MAC limitation)
IDSPMSV220				2.2.2   = (Room Number and LastName) (Device limitation) (If Device limit Reached, Delete First login MAC and allow new MAC)

Features as follows,
---------------------

-- MAC limitation
-- Device limitation
-- Room Block
-- Free Access
-- Upgrade option
-- Multi language
-- AllowInetAfterChkOut

**************************************************************

IDSPMSV240				2.4		= (LastName and Reg.Code)
IDSPMSV240				2.4.1	= (LastName and Reg.Code) (MAC limitation)
IDSPMSV240				2.4.2	= (LastName and Reg.Code) (Device limitation)

Features as follows,
----------------------
-- MAC limitation
-- Device limitation
-- Room Block
-- Free Access
-- Multi language

**************************************************************

IDSPMSWith4IPNETV1		7   = 4IPNET Gateway with IDS PMS

IDSPMSWith4IPNETV2		7.1 = 4IPNET Gateway IDS PMS With Bandwidth capping					|
IDSPMSWith4IPNETV2		7.2 = 4IPNET Gateway IDS PMS With Bandwidth capping (Device Limit)  | Authendication
IDSPMSWith4IPNETV2		7.3 = 4IPNET Gateway IDS PMS With Bandwidth capping (MAC Limit)		|

IDSPMSBillWith4IPNETV2  7.4 = 4IPNET Gateway IDS PMS With Bandwidth capping (For Add to bill, LogDetails Tables)  (Device Limit)	|
IDSPMSBillWith4IPNETV2  7.5 = 4IPNET Gateway IDS PMS With Bandwidth capping (For Add to bill, LogDetails Tables) (MAC Limit)		| Once Success, Add to bill, LogDetails Tables
IDSPMSBillWith4IPNETV2	7.6 = 4IPNET Gateway IDS PMS With Bandwidth capping (For Add to bill, LogDetails Tables)					|


Below Version NOT in use, already achieved above versions
---------------------------------------------------------
IDSPMSV200				2.2 = Authentication is "RoomNumber" and "LastName"

IDSPMSV300				3	= Only changes in DoAuthentication(Changes in the Query)

IDSPMSV400				4	= companycode with discount and OneTime Complement Access

IDSPMSV500				5	= companycode with discount

IDSPMSV600				6	= Every day(1,2 hours free, it is configurable) Free access to the guest

###############################################################

FIDELIO
--------

FidealioPMSV232		2.3.2   = Lastname and roomnumber 

	System:	webserver <=======> PMS 
			      ||
			      ||
			       ====>Nomadix <====> Subscriber
					

FidealioPMSV232A  	2.3.2A	= [First delete the MAC after do the authroise command]

FidealioPMSV232B 	2.3.2B	= [No Authentication (No PMS, like that Coupon)]

FidealioPMSV232A 	2.3.2C	= [One bill for One mac address]

FidealioPMSV232D 	2.3.2D	= OneTime Complement Access First 2hrs(planid get from config table) free access)

FidealioPMSV232E	2.3.2E	= Per day(2PM to 2PM) complementary access, Every guest validity is different.

FidealioPMSV233		2.3.3	= with Bandwidthup and down

FidealioPMSV233		2.3.3A	= plan conformation page included

FidealioPMSV237		2.3.7	= Vlanbased [get the guestname form PMS] and perday bill restiction

FidealioPMSV238		2.3.8	= Vlanbased [get the guestname form PMS] and perday bill restiction and Renew option in Postlogin page

FidealioPMSV239		2.3.9   = Support Fidlio-SMS web interface 

FidealioPMSV239		2.3.9.1   = Support Fidlio-SMS web interface with Device Limitation

FidealioPMSV2392	2.3.9.2   = Support Fidlio-SMS web interface with One device limit

FidealioPMSV2393	2.3.9.3   = Support Fidlio-SMS web interface with MAC limit

FidealioPMSV2394	2.3.9.4	  = Every day(1,2,etc hours free, it is configurable) Free access to the guest

FidealioPMSV2395	2.3.9.5	  = Based on the Room number, Display the FREE Plans


OPERA
------
System:	webserver <====> Nomadix <====> PMS 
							 /\
							/||\
							 ||
							  ====>  Subscriber


OperaPMSP029		29   = RoomNo, GuestName, RegCode

OperaPMSP0291		29.1 = RoomNo, GuestName, RegCode With Bandwidth capping

OperaPMSP0292		29.2 = RoomNo, GuestName, RegCode With Per day 2 hrs complemantary access

OperaPMSPN029		29.3 = MAC limitation (It's configuration)

OperaPMSPN029		29.4 = Device limitation (It's configuration)

OperaPMSRP030		30	 = RoomNumber

OperaPMSRLP031		31	 = RoomNumber and Lastname

OperaPMSRLP032		32	 = RoomNumber and Lastname with Bandwidth capping

OperaPMSRLP034		33	 = RoomNumber and Lastname, only one device allow for one credential



WINHMS
---------
WINHMSV1			1.0.0

WINHMSV2			2.0.0  = Added Bandwidth capping


COUPON
----------

CouponV001			1  = Normal Coupon    
 
CouponV002			2  = Normal Coupon with [Bandwidthup and down]

CouponV003			3  = Normal Coupon with [Only one MAC for One coupon]

CouponV004			4  = Normal Coupon with [Only one MAC for One coupon].It done for IIIT Amethi
  
 
ELINA - IDS
----------

ELINAIDSPMSV100			1  = For Authendication

ELINAIDSPMSBILLV100		2  = For Add to bill, LogDetails Tables
               
                 
ELINA - COUPON
--------------

ELINACouponV001			4  = For Authendication

ELINACouponBILLV001		5  = For Add to bill, LogDetails Tables


FIAS
--------------

FIASPMSV001			1		

FIASPMSV001			1.1		Device Limitation (It's configuration)

FIASPMSV001			1.2		MAC Limitation (It's configuration)

FIASPMSV002			2		1 = STANDARD, 2 = DELUXE PLANS , 3 = PREMIUM PLANS 	with first 30 Min complementary

