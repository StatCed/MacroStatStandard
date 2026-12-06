ODS escapechar='^';

ods graphics on / 
      width=3in
      imagefmt=jpeg
      imagemap=on
      imagename="MyBoxplot"
      border=off;

*DECLARATION DES MACRO-VARIABLES;

%let table=_22E0794;
%let nombre_decimales=2;
%let plan_experimental=Intra_individuel;	
*%let plan_experimental= Groupes_paralleles;
%let lang= ANG;  /* ang/fr */

*--------------------------------------
Liste des macro-variables à renseigner
pour les sous programmes
;

%let 	delta		= abs 	;
%let 	autresVariables = 	; 
%let	libFormat 	= 		;
%let	tableVar 	=  		;
%let 	tableSortie = all	;
%let 	tableEntree= temp._&table ; 
%let 	num_etude = &table;


/***Création d'un nouveau style "template"***/

libname temp ".";

/* sample of the Excel sheet read by the proc import below: product, subject, then PARAMETER_TIME columns */
data temp._&table;
	input Produit :$12. Sujet :$4. HYDRA_T0 HYDRA_T1 HYDRA_T2 ELAST_T0 ELAST_T1 ELAST_T2;
	datalines;
Placebo S01 41.2 44.0 47.5 0.61 0.63 0.66
Placebo S02 39.8 42.1 43.0 0.58 0.60 0.60
Placebo S03 44.5 45.0 48.2 0.65 0.64 0.69
Placebo S04 37.1 40.3 41.9 0.55 0.58 0.59
Placebo S05 42.6 43.2 46.8 0.62 0.63 0.67
Placebo S06 40.0 43.9 44.1 0.60 0.64 0.63
Placebo S07 43.3 44.8 49.0 0.64 0.66 0.70
Placebo S08 38.9 41.5 43.7 0.57 0.59 0.62
CremeA S01 41.0 52.3 58.9 0.60 0.68 0.75
CremeA S02 40.1 50.2 55.4 0.59 0.66 0.72
CremeA S03 44.0 55.1 60.3 0.66 0.74 0.79
CremeA S04 36.8 47.9 53.6 0.54 0.63 0.70
CremeA S05 42.9 51.0 59.2 0.63 0.70 0.77
CremeA S06 39.7 49.8 54.8 0.61 0.67 0.73
CremeA S07 43.8 54.6 61.0 0.65 0.73 0.80
CremeA S08 38.5 48.7 52.9 0.56 0.64 0.71
;
run;

*Suppression des lignes vides;
ods output position=_POSITION;
proc contents data=&tableEntree order=varnum;
run;

data _POSITION;
	set _POSITION;
	if Num = 1 then do; 
		call symput('colonne_produit',variable); end;
	else if Num = 2 then do;
		call symput('colonne_subject',variable); end;

%put 
colonne_produit: &colonne_produit
colonne_subject: &colonne_subject;
run;

data temp._&table;
	set temp._&table;
	if not missing(&colonne_produit);
	if not missing(&colonne_subject);
run;





*------------------------------------------------

EXTRACTION et STCOCKAGE dans des macro-variables
des information suivantes
	- variable produit
	- variable sujet
	- liste des variables à analyser
;

ods trace on;
ods output position=_POSITION;
proc contents data=&tableEntree order=varnum;
run;

proc sql;
	select variable, type
	into : product, : type_variable_produit
	from _POSITION
	where num = 1
;
	select variable
	into : subject
	from _POSITION
	where num = 2
;
	select variable
	into : varClassement separated by ' '
	from _POSITION
	where num < 3
;
	select variable
	into : varTransposees separated by ' '
	from _POSITION
	where num > 2
;	
quit;



*Ce marceau de code est obsolète pour la nouvelle version de la macro;

*------------------------------------------------
Si la variaBle produit est numérique
alors on la transforme en charactère 
en rajoutant la lettre P à chaque modalité
de la variables produit
;
/*
%macro changement_type_var_produit();

%if &type_variable_produit = Num %then %do;
	data &tableEntree;
		drop &product;
		rename prodC=&product;
		set &tableEntree;
		prodC = 'P'||strip(&product);
	run;
%end;

%mend;

%changement_type_var_produit();
*/

data _POSITION;
	set _POSITION;
	paraC=scan(variable, 1, '_');
	timeC=scan(variable, 2,'_');
	if num > 2 ;
	if length(variable)>1;	*Evite le problème d import des colonnes Excel vides;
run;

proc sort data=_POSITION out=_PARA;
	by paraC ;
run; 
	
data _PARA;
	set _PARA;
	by paraC ;
	if first.paraC;
run;

proc sort data=_PARA out=_PARA;
	by num;
run; 

data _PARA;
	set _PARA;
	paraN = _n_;
run;

proc sort data=_POSITION out=_TIME nodupkey;
	by timeC;
run; 

proc sort data=_TIME out=_TIME;
	by num;
run; 

data _TIME;
	set _TIME;
	timeN = _n_;
run;

proc sql;
	select paraC, paraN
	into : listeParaC separated by ' ', : listeParaN separated by ' '
	from _PARA
	order by paraN
;
	select paraC
	into : listeFormatPara separated by '!' 
	from _PARA
	order by paraN
;
	select timeC, timeN
	into : listeTimeC separated by ' ', : listeTimeN separated by ' '
	from _TIME
;	
quit; 

/*
data _PROD;
	set &tableEntree;
	prodC = compress(&product);
	obs=_n_;
run;

proc sort data=_PROD out=_PROD nodupkey;
	by prodC;
*/

data _PROD;
	set &tableEntree;
	obs=_n_;
run;
proc sort data=_PROD out=_PROD nodupkey;
	by &product;
proc sort data=_PROD out=_PROD;
	by obs;
run;

*
Le nom des produits est recodé pour gérer 
les noms de produits avec des charactères spéciaux
;

data _PROD;
	retain PROD_RECODE;
	set _PROD;
	PROD_RECODE=compbl(cat('P',_n_));
;
run;

proc sql;
	select PROD_RECODE
	into : listeProdC separated by ' '
	from _PROD
	order by obs
;
	select &product
	into : listeFormatProd separated by '!'
	from _PROD
	order by obs
;
quit;


proc sql; 
	create table &tableEntree as
	select a.PROD_RECODE, b.*
	from _PROD as a, &tableEntree as b
	where a.&product=B.&product
	;
quit;

data &tableEntree;
	rename PROD_RECODE=&product;
	drop &product;
	set &tableEntree;
run;


%let	variablesDeClassement= &varClassement;
%let	variablesTransposees= &varTransposees;
%let	listeParametres = &listeParaC ; 					
%let	listeFormatsParametre = &listeFormatPara ; 				
%let	listeProduits = &listeProdC ;						
%let	listeFormatsProduit = &listeFormatProd;				
%let	listeTemps = &listeTimeC ;							
%let	listeTempsNum = &listeTimeN;						
 

%put _global_;




*-----------------------------------------------
En cas de variable importer au format charactère
On s'assure que toutes les variables sont bien 
numériques
;

proc sort data=&tableEntree out=&tableEntree;
	by &varClassement;
run;
proc transpose data=&tableEntree out=&tableEntree;
	var &varTransposees;
	by  &varClassement;
run;

data &tableEntree;
	set &tableEntree;
	value=input(col1, numx32.);
run;

proc transpose data=&tableEntree out=&tableEntree;
	var value;
	id _name_;
	by &varClassement;
run;





