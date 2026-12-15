/* Adapted from Color_diaper/BM Analysis.sas, "subset analysis - BM" section.
   The prepared analysis table `use` is simulated (same column names); the subset
   DATA step and the PROC MIXED for R are the author's code. */
options nofmterr ls = 180 ps=80 nodate pageno=1;

data use;
  length bm_urine panelist bm_consistency bm_size jar_nojar baby_gender diaper_size $12;
  call streaminit(7);
  do p = 1 to 10;
    panelist = put(p, 2.);
    baby_gender = ifc(mod(p,2)=0, 'F', 'M');
    diaper_size = ifc(p <= 5, '3', '4');
    do rep = 1 to 2;
      bm_urine = 'bm';
      bm_consistency = scan('soft runny pasty', 1 + mod(p+rep, 3));
      bm_size = ifc(mod(p*rep,3)=0, 'large', 'small');
      jar_nojar = ifc(rep = 1, 'jar', 'nojar');
      do spot = 1, 12, 15, 22;
        r = 120 + 8*(bm_consistency='runny') + 6*(jar_nojar='jar') + 3*p + rand('normal',0,4);
        output;
      end;
    end;
  end;
  drop p rep;
run;

data subset;
set use;
where spot in (1, 12, 15, 22, 39, 41, 43, 46, 50, 54, 60, 62, 69, 74, 78) and bm_urine = 'bm';
run;

/*R*/
proc sort data = subset; by spot;
proc mixed data = subset order=data;
  by spot;
  class panelist bm_consistency bm_size jar_nojar baby_gender  diaper_size;
  model r = bm_consistency bm_size jar_nojar baby_gender diaper_size/ ddfm=kr; 
  random intercept / subject=panelist; 
  ods output tests3=tests_r;
run;

proc print data=tests_r; where probf < 0.05; run;
