DROP USER PRJ2531D CASCADE;

CREATE USER PRJ2531D IDENTIFIED BY PRJ2531D;
GRANT CONNECT, RESOURCE TO PRJ2531D;
GRANT DBA TO PRJ2531D;
CONN PRJ2531D/PRJ2531D;


CREATE TABLE CMP_MOD (
CMP_NAME     VARCHAR2(50) NOT NULL,
MODEL        VARCHAR2(50) NOT NULL,
PTYPE        VARCHAR2(50) NOT NULL
);


CREATE TABLE CUSTOMER (
    CUST_ID     VARCHAR2(14)    CONSTRAINT CUST_PK PRIMARY KEY,
    CUST_NM     VARCHAR2(100)   NOT NULL,
    GENDER      VARCHAR2(12)    CHECK(gender in ('MALE','FEMALE')),
    CUST_ADDR   VARCHAR2(100)   NOT NULL,
    PHNO        VARCHAR2(12)    NOT NULL,
    EMAIL       VARCHAR2(40)    NULL
);


CREATE TABLE SUPPLIER (
    SUPP_ID      VARCHAR2(10)    CONSTRAINT SUPP_PK PRIMARY KEY,
    SUP_NM       VARCHAR2(100)    NOT NULL,
    OWN_NM       VARCHAR2(100)    NOT NULL,
    SUP_PHNO     NUMBER(10)       NOT NULL,
    SUP_EMAL     VARCHAR2(50)     NULL,
    CMP_NM       VARCHAR2(100)    NOT NULL,
    GSTNO        VARCHAR2(15)     NOT NULL,
    CMP_ADR      VARCHAR2(100)    NOT NULL,
    CITY         VARCHAR2(20)     NULL,
    STATE        VARCHAR2(20)     NULL,
    P_CODE       NUMBER(6)        NULL,
    CMP_PHNO     NUMBER(10),
    CMP_EMAL     VARCHAR2(50)

);


CREATE TABLE EMPLOYEE (
    EMP_ID       VARCHAR2(14)    CONSTRAINT EMP_PK PRIMARY KEY,
    EMP_NM       VARCHAR2(100)   NOT NULL,
    FATR_NM      VARCHAR2(100)   NOT NULL,
    GENDER       VARCHAR2(10)    CHECK(gender in ('MALE','FEMALE')),
    PHNO         NUMBER(10)      NOT NULL,
    ADDR         VARCHAR2(40)    NOT NULL,
    D_O_B        DATE,
    ADHARNO      NUMBER(12)      NOT NULL, 
    QULFN        VARCHAR2(20)    NOT NULL,
    EXPR         VARCHAR2(20)    NULL,
    DESGN        VARCHAR2(20)    NOT NULL,
    EMAIL        VARCHAR2(40)    NOT NULL
    DOJ		 DATE,
    SAL	         NUMBER(9,2),    NOT NULL,
    PAN 	 VARCHAR2(15), 
    PHOTO           
);

CREATE TABLE NEWUSER (
	FULLNAME  VARCHAR2(50) NOT NULL,
	USERNAME  VARCHAR2(50) NOT NULL,
	PASSWORD  VARCHAR2(50) NOT NULL,
	DOB       DATE 
);

                                                                                                                                                                                                                                                                                                                                                                                     
CREATE TABLE ORDER_DETAIL (
    ORDER_NO         VARCHAR2(20)      CONSTRAINT ORDDETAIL_PK PRIMARY KEY,
    PCODE            VARCHAR2(15)      NOT NULL,
    MODEL_NAME       VARCHAR2(20)      NOT NULL,
    PRO_COMP_NAME    VARCHAR2(20)      NOT NULL,
    PTYPE            VARCHAR2(20)      NOT NULL,
    DISP_TYPE        VARCHAR2(20)      NULL,
    OS_SMART_PHNO    VARCHAR2(20)      NOT NULL,
    PRO_AMT          NUMBER(10,2)      NOT NULL,
    QTY              NUMBER(5)         NOT NULL,
    GST              NUMBER(10,2)      NOT NULL,
    AMOUNT           NUMBER(10,2)      NOT NULL,
    RAM 	     VARCHAR2(10)      NULL,
    ROM              VARCHAR2(10)      NULL,
    CMP_NM           VARCHAR2(20)      NULL,
    P_COLOUR         VARCHAR2(20)      NULL,
    RATE             NUMBER(10,2)      NOT NULL

);


CREATE TABLE PRODUCT_SPEC (
    PCODE         VARCHAR2(20)    CONSTRAINT PRD_PK PRIMARY KEY,
    PTYPE         VARCHAR2(12),    
    CMP_NM        VARCHAR2(20)    NOT NULL,
    MODEL_NM      VARCHAR2(20)    NOT NULL,
    P_COLOUR      VARCHAR2(20)    NULL,
    MFG_DATE      DATE,
    PRO_AMT       NUMBER(9,2)     NOT NULL,    
    DISP_SZ       VARCHAR2(10)    NULL,
    DISP_TY       VARCHAR2(20)    NULL,
    FRNT_CM       VARCHAR2(10)    NULL,
    BCK_CM        VARCHAR2(20)    NULL,
    SM_TY         VARCHAR2(10),
    NTW_TY        VARCHAR2(14),
    OS            VARCHAR2(30)    NOT NULL,
    BT_SPRT       VARCHAR2(20),
    WIFI          VARCHAR2(30),
    USB_CNTY      VARCHAR2(10),
    PRCSR         VARCHAR2(30)    NOT NULL,
    PRCSR_CR      VARCHAR2(20)    NOT NULL,
    GPU           VARCHAR2(16),
    RAM           VARCHAR2(10)    NOT NULL,
    ROM           VARCHAR2(10)    NOT NULL,
    BTRY          VARCHAR2(20),
    WEIGHT        VARCHAR2(12)
);



CREATE TABLE SALE_DETAILS (
    SL_ORDR_NO      VARCHAR2(20) CONSTRAINT SALEDETAILS_PK PRIMARY KEY,
     PCODE            VARCHAR2(15)      NOT NULL,
    MODEL_NAME       VARCHAR2(20)      NOT NULL,
    PRO_COMP_NAME    VARCHAR2(20)      NOT NULL,
    PTYPE            VARCHAR2(20)      NOT NULL,
    DISP_TYPE        VARCHAR2(20)      NULL,
    OS_SMART_PHNO    VARCHAR2(20)      NOT NULL,
    PRO_AMT          NUMBER(10,2)      NOT NULL,
    QTY              NUMBER(5)         NOT NULL,
    GST              NUMBER(10,2)      NOT NULL,
    AMOUNT           NUMBER(10,2)      NOT NULL,
    RAM 	     VARCHAR2(10)      NULL,
    ROM              VARCHAR2(10)      NULL,
    CMP_NM           VARCHAR2(20)      NULL,
    P_COLOUR         VARCHAR2(20)      NULL,
    RATE             NUMBER(10,2)      NOT NULL
    SL_NO           NUMBER(5)  NOT NULL
);


CREATE TABLE ORDER_MSTR (
    ORDER_NO     VARCHAR2(20)    CONSTRAINT ORDMSTR_PK PRIMARY KEY,
    SUPPID       VARCHAR2(20)    NOT NULL,
    CMP_NM       VARCHAR2(50)    NOT NULL,
    ORDER_DATE   DATE,
    PHNO         VARCHAR2(12)    NOT NULL,
    NET_AMT      NUMBER(10,2)    NOT NULL,
    ADVANCE      NUMBER(10,2)    NULL,
    DUES         NUMBER(10,2)    NULL,
    MOP          VARCHAR2(12)    NULL
);


CREATE TABLE SALE_MSTR (
 SL_ORDR_NO        VARCHAR2(20)    NOT NULL,
 CUSTID            VARCHAR2(20)    NOT NULL,
 CUST_NAME         VARCHAR2(20)    ,
 SALE_DATE         DATE,
 PHNO              VARCHAR2(12),
 NET_AMT           NUMBER(10,2)    NOT NULL,
 ADVANCE           NUMBER(10,2),     	
 DUES              NUMBER(10,2),
 MOP               VARCHAR2(12),
);

 
CREATE TABLE PRO_STOCK (
    PCODE          VARCHAR2(14)   CONSTRAINT PROSTOCK_PK PRIMARY KEY,
    COMP_NAME      VARCHAR2(20)   NULL,
    PRO_TYPE       VARCHAR2(20)   NULL,
    MODEL_NAME     VARCHAR2(20)   NULL,
    QTY            NUMBER(6)      NOT NULL,
    STOCK_DATE     DATE
);