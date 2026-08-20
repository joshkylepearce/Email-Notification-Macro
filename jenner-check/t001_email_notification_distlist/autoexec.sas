/* cap input rows for the captured run */
options obs=100;

/* Sample distribution list, shaped exactly like the format documented in
   "Email Notification Macro.sas" (TO_CC_BCC / EMAIL_ADDRESS, $3./$254.).
   Mock recipients replace the real Gmail/GitHub addresses in the source
   repo so the bundle carries no one's actual contact details. */
data distribution_list;
infile datalines delimiter=",";
format TO_CC_BCC $3. EMAIL_ADDRESS $254.;
input TO_CC_BCC $ EMAIL_ADDRESS $;
datalines;
TO, sender@example.com
TO, recipient1@example.com
TO, recipient2@example.com
CC, reviewer@example.com
BCC, archive@example.com
;
run;
