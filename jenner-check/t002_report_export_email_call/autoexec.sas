/* cap input rows for the captured run */
options obs=100;

/* Sample distribution list, same shape as t001, mock recipients */
data distribution_list;
infile datalines delimiter=",";
format TO_CC_BCC $3. EMAIL_ADDRESS $254.;
input TO_CC_BCC $ EMAIL_ADDRESS $;
datalines;
TO, sender@example.com
CC, reviewer@example.com
;
run;
