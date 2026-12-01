import openpyxl
def Avg_col(filename,sheet_name,column):
    try:
        wb = openpyxl.load_workbook(filename, data_only=True)
        ws = wb[sheet_name]
        if column < 1 or column > ws.max_column:
            print("Invalid column")
            return None
        values = []
        for row in range(6, ws.max_row + 1):
            value = ws.cell(row, column).value
            if value is not None:
                values.append(value)
        if not values:
            print("No values found")
            return None
        avg=sum(values)/len(values)
        return round(avg,2)
    except Exception as e:
        print(e)

def col_DCI(filename, sheet_name, column):
    try:
        wb = openpyxl.load_workbook(filename, data_only=True)
        ws = wb[sheet_name]
        if column < 1 or column > ws.max_column:
            print("Invalid column")
            return None
        total_expected =36
        count_days = 0
        for row in range(6, ws.max_row + 1):
            value = ws.cell(row, column).value
            if value is not None and str(value).strip() != "":
                count_days+=1
        if total_expected==0:
            return 0
        dci=(count_days / total_expected)*100
        return round(dci,2)
    except Exception as e:
        print(e)
        return None
        
col_tpi= Avg_col("12626455.xlsx","Daily Log",5)
col_phai= Avg_col("12626455.xlsx","Daily Log",3)
col_sri= Avg_col("12626455.xlsx","Daily Log",2)
col_abi= Avg_col("12626455.xlsx","Daily Log",10)
col_tui= Avg_col("12626455.xlsx","Daily Log",9)
col_dci= col_DCI("12626455.xlsx","Daily Log",2)
print(col_tpi,col_phai,col_sri,col_abi,col_tui,col_dci) 

def col_AAI(filename,sheet_name,column1,column2):
    try:
        wb=openpyxl.load_workbook(filename,data_only=True)
        ws=wb[sheet_name]
        values1=[]
        values2=[]
        for row in range(6,ws.max_row+1):
            value1=ws.cell(row,column1).value
            value2=ws.cell(row,column2).value
            if value1 is not None:
                values1.append(value1)
            if value2 is not None:
                values2.append(value2)
        return round((sum(values1)+sum(values2))/len(values1),2)
    except KeyError:
            print("Sheet does not exist.")
    except ValueError:
            print("Invalid column number.")
col_aai= col_AAI("12626455.xlsx","Daily Log",4,6)

def col_EI(filename, sheet_name, col1,col2,col3):
    wb = openpyxl.load_workbook(filename, data_only=True)
    ws = wb[sheet_name]
    count_days=0
    day_feeling = { 'Stressed': 1, 'Low': 2, 'Neutral': 3, 'Good': 4, 'Excellent': 5}
    energy_level = { 'Low': 1, 'Medium': 2, 'High': 3 }
    sats_level = { 'Very Unsatisfied': 1, 'Unsatisfied': 2, 'Neutral': 3, 'Satisfied': 4, 'Very Satisfied': 5}
    values1 = []
    values2 = []
    values3 = []
    for row in range(6, ws.max_row + 1):
        value1 = ws.cell(row, col1).value
        value2 = ws.cell(row, col2).value
        value3 = ws.cell(row, col3).value
        if value1 is not None and value2 is not None and value3 is not None:
            values1.append(day_feeling[value1])
            values2.append(sats_level[value2])
            values3.append(energy_level[value3])
            count_days+=1
    return round((sum(values1)+ sum(values2)+sum(values3))/(3*count_days),2)
col_ei= col_EI("12626455.xlsx","Daily Log",11,12,13)
print(col_aai,col_ei)

def col_PAI(a,b,c,d,e,f,g):
    pai_value=(0.15*a + 0.20*b + 0.15*c + 0.20*d + 0.15*e+ 0.10*f + 0.05*g)
    return round(pai_value,2)
result_PAI= col_PAI(col_tpi,col_aai,col_phai,col_sri,col_tui,col_ei,col_dci)   
print(result_PAI)
 