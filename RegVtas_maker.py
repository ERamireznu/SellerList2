#v00: 13/08/26
def regvtas_pymaker(counts_exp):
    import datetime
    import json
    import os
    data_dir = "/vtas"
    json_file = os.path.join(data_dir, "RV.json")

    fecha = f"{str(datetime.datetime.now())[:10]}"
    hora = f"{str(datetime.datetime.now())[11:19]}"

    #------------------------
    Ventas = []
    Pedidos = [[k,v[0],v[1]] for k,v in counts_exp.items()]
    for ven in Pedidos:
        ven.insert(0, hora)
        ven.insert(0, fecha)    
        Ventas.append(ven)
    #------------------------
    #read json file:
    try:
        with open(json_file, "r") as f:
            tot_ven = json.load(f)
    except:
        tot_ven = ''   #json_file doesn't exist yet

    #save to json file:
    with open(json_file, "w") as f:
        if tot_ven == '':
            json.dump(Ventas, f, indent=4)
        elif type(tot_ven)==list:
            tot_ven.extend(Ventas)
            json.dump(tot_ven, f, indent=4)
        else:
            print('error__')

def regvtas_xlsxmaker():
    import datetime
    import openpyxl
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font
    import json
    import os
    data_dir = "/vtas"
    json_file = os.path.join(data_dir, "RV.json")
    xlsx_file = os.path.join(data_dir, "RegVtas.xlsx")

    #obs: when starting, RegVtas.xlsx must be empty
    #add new data (read json file):
    try:
        with open(json_file, "r") as f:
            Ventas_all = json.load(f)           
    except:
        Ventas_all = []   #assume: RV is empty or doesn't exist

    Rows_all = []   #consider 1st line as a head
    if len(Ventas_all) > 0:
        Rows_all.extend(Ventas_all)

    if len(Rows_all) >= 1:
        #save to xlsx file:
        wbs = Workbook()
        wss = wbs.active
        for i in range(len(Rows_all)):
            A = wss['A'+str(i+2)]
            A.value = Rows_all[i][0]
            B = wss['B'+str(i+2)] 
            B.value = Rows_all[i][1]
            C = wss['C'+str(i+2)] 
            C.value = Rows_all[i][2]
            D = wss['D'+str(i+2)] 
            D.value = Rows_all[i][3]
            E = wss['E'+str(i+2)] 
            E.value = Rows_all[i][4]

        #set headline:-------------------------\/
        wss['A1'],wss['B1'],wss['C1'],wss['D1'],wss['E1'] = 'fecha','hora','item','precio','cant'
        wss['F1'],wss['G1'] = 'ing parc','ing acum'
        for col in ['A','B','C','D','E','F','G']:
            wss[col+'1'].font = Font(bold=True)  #1st line bold text
        #--------------------------------------/\
        #'ing parc' col:
        for k in range(1, len(Rows_all)+1):
            F = wss['F'+str(k+1)] 
            F.value = int(Rows_all[k-1][3])*int(Rows_all[k-1][4])

        wss['G2'] = wss['F2'].value #initialize 'ing acum'
        #'ing acum' col (start in line 3):
        if len(Rows_all) >= 2:
            for j in range(3, len(Rows_all)+2):
                G = wss['G'+str(j)]
                Gprev = wss['G'+str(j-1)].value
                Fnow = wss['F'+str(j)].value
                G.value = Fnow + int(Gprev)
        
        wss.column_dimensions['A'].width = 12  #set col width
        
        wbs.save(xlsx_file)