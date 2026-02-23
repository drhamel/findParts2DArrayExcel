# findParts2DArrayExcel

Using pandas in python to find a part number from one Excel file to parse a second Excel file where the data exists in Rows and Columns.  



You could use a simple Excel document but I was dealing with an Exteremly large range that Excel would choke on.  


=IF(COUNTIF('[OrderData.xlsx]26FGUGDF_wzqh1c_260223_0621'!$G:$DF, F2) > 0, "Yes", "No")
