/* Adapted from Color_diaper/BM Analysis.sas: the Excel import is replaced by
   a small simulated table with the same column names; everything from the
   spot-reshaping DATA step through the R results table is the author's code (the RTF table macro and graphics are left out). */
options nofmterr ls = 180 ps=80 nodate pageno=1;

data bm;
  length bm_urine $12;
  array r(80) r1-r80; array g(80) g1-g80; array b(80) b1-b80;
  call streaminit(42);
  do panelist__ = 1 to 8;
    do c = 1 to 3;
      if c = 1 then bm_urine = 'BM';
      else if c = 2 then bm_urine = 'Urine';
      else bm_urine = 'Clean Diaper';
      do i = 1 to 80;
        r(i) = 100 + 20*(c=1) + 5*panelist__ + rand('normal',0,5);
        g(i) = 90 + 15*(c=1) + 3*panelist__ + rand('normal',0,5);
        b(i) = 80 + 10*(c=2) + 4*panelist__ + rand('normal',0,5);
      end;
      output;
    end;
  end;
  drop c i;
run;

data use;
 set bm;
 array rval(80) r1-r80;
 array gval(80) g1-g80;
 array bval(80) b1-b80;
  do spot = 1 to 4; /* 1 to 80 in the original; 4 spots keeps the sample under the 100-row cap */
    r = rval(spot);
	g = gval(spot);
	b = bval(spot);
	output;
  end;
 drop r1-r80 g1-g80 b1-b80;
run;

data use;
set use;
where r < 100000 and g < 100000 and b < 100000 and bm_urine ^= 'blank';
    bm_urine = lowcase(bm_urine);
    panelist = input(panelist__, $12.);
if panelist__ = . and bm_urine = 'clean diaper' then panelist = '111111';
drop panelist__;
run;

proc sort data= use; by spot;run;
proc mixed data = use order=data;
  by spot;
  class panelist bm_urine;
  model r = bm_urine/ ddfm=kr;
  random intercept / subject=panelist;
  lsmeans bm_urine / pdiff;
  ods output lsmeans=ls_r diffs=diffs_r tests3=tests_r;
run;

proc sort data= ls_r; by spot bm_urine;run;

*** Table of R results ***;
data diffs_r;
 set diffs_r;
 where BM_Urine = 'bm';
 run;

proc sort data = diffs_r; by spot _bm_urine; run;
data rtable;
  merge ls_r(keep=spot bm_urine estimate stderr rename = (bm_urine = _bm_urine)) 
        diffs_r(keep=spot _bm_urine estimate probt rename=(estimate=diff));
  by spot _bm_urine;
  upper=estimate+stderr;
  lower=estimate-stderr;
  if probt<0.05 and probt^=. then label=upper*1.15;
run;

data tests_r;
 set tests_r;
 if probf < 0.05 then pvalue=0.05;
  else pvalue=0.8;
  run;

proc print data=rtable; run;
proc print data=tests_r; run;
