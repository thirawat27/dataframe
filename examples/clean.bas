' Answers of a survey as people type them: names in all letter cases, missing ages, "n/a",
' the same person twice, several hobbies in one cell. They are put in order, counted, and
' written as a web page and as JSON.
'   qbit install dataframe
'   qb examples/clean.bas && ./examples/clean
$CONSOLE:ONLY
'$IMPORT:'dataframe_analysis'
'$IMPORT:'dataframe_files'
DEFLNG A-Z
nl$ = CHR$(10)
t$ = "name,age,town,hobbies,score" + nl$
t$ = t$ + " ann LEE ,31,bangkok,music;reading,8" + nl$
t$ = t$ + "Bob Stone,,Phuket,diving,6" + nl$
t$ = t$ + "CARA diaz,24,n/a,music;cooking;chess,9" + nl$
t$ = t$ + "Bob Stone,,Phuket,diving,6" + nl$
t$ = t$ + "dan Wu,45,Bangkok,,7" + nl$
t$ = t$ + "Eve Park,19,phuket,reading;diving,10" + nl$
t$ = t$ + "finn Ross,62,Chiang Mai,cooking,4" + nl$
raw = DF_ParseCSV(t$)
PRINT "As it came:": DF_Print raw

df = DF_Compute(raw, "name", "title(trim(name))")
df = DF_Compute(df, "town", "title(coalesce(town, 'unknown'))")
df = DF_DropDuplicates(df)
df = DF_SplitColumn(df, "name", " ", "first, last")
df = DF_FillNA(df, "median", "age")
df = DF_Cut(df, "group", "age", "0, 25, 50, 100", "young, middle, old")
PRINT nl$ + "In order:": DF_Print df

' one row for each hobby of each person
h = DF_Explode(DF_DropNA(df, "hobbies"), "hobbies", ";")
PRINT nl$ + "Hobbies:": DF_Print DF_ValueCounts(h, "hobbies")
PRINT nl$ + "Hobbies by age:": DF_Print DF_CrossTab(h, "hobbies", "group")
PRINT nl$ + "Score by group:": DF_Print DF_GroupBy(df, "group", "score:mean as score, first:count as people")

DF_Save df, "survey.html"
DF_Save df, "survey.json"
PRINT nl$ + "wrote survey.html and survey.json"
