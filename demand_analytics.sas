/* 
   PART 1: Generating the mock data in SAS
*/

DATA WORK.FloodData;
    INPUT Zone_ID Region $ Population Risk_Level $;
    DATALINES;
1 North 15000 High
2 North 17500 High
3 South 12000 Low
4 East 25000 High
5 East 19500 High
6 West 30000 Medium
;
RUN;

/* 
   PART 2: Running the analytical model
*/

/* Calculate vehicle demand based on population and risk severity */
DATA WORK.Bicycle_Demand;
    SET WORK.FloodData;
    /* here, formula => 1 bicycle per 50 people in High-Risk zones, 1 per 100 in Medium */
    IF Risk_Level = 'High' THEN Bicycles_Needed = CEIL(Population / 50);
    ELSE IF Risk_Level = 'Medium' THEN Bicycles_Needed = CEIL(Population / 100);
    ELSE Bicycles_Needed = 0;
RUN;

/* Summarising the total demand by Region */
PROC SQL;
    CREATE TABLE WORK.Regional_Summary AS
    SELECT Region, 
           SUM(Bicycles_Needed) AS Total_Bicycles_Required,
           COUNT(Zone_ID) AS Total_Zones_Affected
    FROM WORK.Bicycle_Demand
    GROUP BY Region;
QUIT;

/* 
   PART 3: Displaying the results
*/

/* This Prints the final table directly to your screen */
PROC PRINT DATA=WORK.Regional_Summary;
    TITLE "Disaster Relief: Water Bicycle Deployment Summary";
RUN;
