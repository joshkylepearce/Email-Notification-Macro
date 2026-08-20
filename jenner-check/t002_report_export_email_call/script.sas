/************************************************************************************
Adapted from "Email Notification Macro.sas" (joshkylepearce/Email-Notification-Macro),
"Example 2: SASHELP.RENT" section.

Two substitutions from the source repo, both mechanical:
1. The source hardcodes the output folder as a UNC path
   (\\sasebi\SAS User Data\Josh Pearce\DATA), which only resolves on the
   author's own network share. Redirected to a relative path ("./") so the
   export target exists in the sandbox.
2. SASHELP.RENT is not present in this runner's SASHELP library, so this
   bundle exports SASHELP.CLASS instead. The report-name/report-month macro
   logic, the outfile-name construction, and the PROC EXPORT call are all
   unmodified from the source.

Same as t001, the email_notification macro's send step (filename outbox
email ...) needs a live SMTP relay that isn't available here, so this bundle
verifies the resolved recipient macro variables via %put in place of the
actual send.
************************************************************************************/

/*Define file explorer location of output*/
%let outpath=.;

/*Define the filename of the data to be exported*/
%let report_name2=CLASS;

/*Create macro for the date (format MMMYY) listed in the report output filename*/
%let report_month = %sysfunc(intnx(month,"&sysdate."d,-1),monyy7.);
%put NOTE: REPORT_MONTH=&report_month;

/*Define the file explorer name & extension*/
%let outfile2="&outpath./&report_name2._&report_month..xlsx";

/*Export dataset to file explorer as a xlsx file*/
proc export
data=sashelp.class
outfile=&outfile2.
dbms=xlsx
replace;
run;

%macro email_notification(user_email,user_name,subject, mail_text, attach);

/*Define email address used to send results to stakeholders*/
%let from_email = &user_email.;

/*Initialize email recipient macros*/
%let to_email = ;
%let cc_email = ;
%let bcc_email = ;

/*Determine whether the email recipient should be addressed to, cc'd or bcc'd*/
data _null_;
	set Distribution_List;
	EMAIL_ADDRESS=quote(trim(EMAIL_ADDRESS),"'");
	/*Determine which stakeholders should be emailed*/
	if upcase(TO_CC_BCC) = "TO" then call symput('to_email',catx(' ',symget('to_email'),EMAIL_ADDRESS));
	/*Determine which staleholders should be cc'd*/
	else if upcase(TO_CC_BCC) = 'CC' then call symput('cc_email',catx(' ',symget('cc_email'),EMAIL_ADDRESS));
	/*Determine which stakeholders should be bcc'd*/
	else if upcase(TO_CC_BCC) = 'BCC' then call symput('bcc_email',catx(' ',symget('bcc_email'),EMAIL_ADDRESS));
run;

/*Write the 'to', 'cc', 'bcc' & 'from' list to the SAS log*/
%put NOTE: RESOLVED_TO=&to_email;
%put NOTE: RESOLVED_CC=&cc_email;
%put NOTE: RESOLVED_BCC=&bcc_email;
%put NOTE: RESOLVED_FROM=&from_email.;
%put NOTE: RESOLVED_SUBJECT=&subject.;

%mend;

/*Email distribution list based on input parameters, same structure as the
  source repo's Example 2 macro call*/
%email_notification(
user_email	= "sender@example.com",
user_name	= "Test Sender",
subject		= "&report_name2. &report_month.",
mail_text	= "Please find attached the latest &report_name2. report.",
attach		= &outfile2.
);
