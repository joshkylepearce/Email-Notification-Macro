/************************************************************************************
Adapted from "Email Notification Macro.sas" (joshkylepearce/Email-Notification-Macro).

This bundle exercises the macro's recipient-resolution logic: the data _null_
step that walks Distribution_List and, unmodified from the source repo, uses
quote()/trim()/catx()/call symput() to build the to_email / cc_email /
bcc_email macro variables from the TO/CC/BCC column.

The one substitution: the source macro's final step opens a
"filename outbox email ..." fileref (SAS's EMAIL access method) and writes
the message body to it, which requires a live SMTP relay the macro's author
configured on their own SAS session. That access method has no meaning in a
sandboxed runner with no mail transport, so this bundle stops at the point
the real message would be handed to the mail system and instead prints the
resolved recipient lists via %put -- the same values the source macro's
filename statement would have consumed as its to=/cc=/bcc=/from= options.
Everything upstream of that line is the author's own macro code, unmodified.
************************************************************************************/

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

/*Call the macro exactly as documented in the source repo's usage example*/
%email_notification(
user_email	= "sender@example.com",
user_name	= "Test Sender",
subject		= "REPORT",
mail_text	= "Please find attached the latest report.",
attach		=
);
