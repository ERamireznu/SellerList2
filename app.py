#v00: 13/08/26 from flask_seller.py (original subido a github, sin database)
    #21/08/26 file ok and saved
    #25/08/26 renamed "app" for gthb/rwy
from flask import Flask, render_template, request, redirect, url_for
from flask import jsonify
from flask import send_file
show_editor = False
app = Flask(__name__)
import items_dat_RV
import RegVtas_maker
#new-------------------------\/
import os
print("VTAS exists:", os.path.exists("/vtas"))
print("VTAS contents:", os.listdir("/vtas"))
#new-------------------------/\

Items00 = items_dat_RV.dic_Items00
counts = {itm: 0 for itm in Items00}
subtotals = {itm: 0 for itm in Items00}

def clearScreen():
    for itm in counts:
        counts[itm] = 0
    for itm in subtotals:
        subtotals[itm] = 0 

def exportData():
    co_exp = {}
    for k,v in Items00.items():
        if counts[k]>0:
            co_exp[k] = (v, counts[k])
    return co_exp
  
@app.route("/", methods=["GET", "POST"])
def index():    
    if request.method == "POST":
        global show_editor
        
        action = request.form["action"]

        if action == "edit_list":
            show_editor = True
            return redirect(url_for("index"))

        elif action == "cancel":
            show_editor = False
            return redirect(url_for("index"))

        elif action == "save_list":
            txt = request.form["items_text"]
            
            lis0 = txt.split('\n')
            lis1 = [x.strip() for x in lis0]
            Items00.clear()
            
            for nitem in lis1:
                for i in range(len(nitem)-2):
                    if nitem[i]==' ' and nitem[i+1].isnumeric() and nitem[i+2].isnumeric():
                        nombre, precio = '', ''
                        for j in range(i):
                            nombre += nitem[j]
                        for k in range(i+1, len(nitem)):
                            precio += nitem[k]                        
                        par = [nombre.strip(), precio.strip()]
                        break
                else:
                    print("error en", nitem)
                    continue
                
                if len(par) == 2 and par[1].isnumeric():
                    Items00[par[0]] = int(par[1])
                else:
                    print("error en", par)

            #save items to ext file (single user):
            with open("items_dat_RV.py", "w") as f:
                f.write(f"dic_Items00 = {Items00}\n")
                
            for itm in Items00:
                counts[itm] = 0

            show_editor = False
            return redirect(url_for("index"))

        if action == "clear_all":
            clearScreen()       #clear screen data       
            return redirect(url_for("index"))

        #new-------------------------\/
        elif action == "send_data_clear_all":
            counts_exp = exportData()   #save sale data

            RegVtas_maker.regvtas_pymaker(counts_exp)
            clearScreen()       #clear screen data          
            return redirect(url_for("index"))

        elif action == "saveto_xlsx":
            RegVtas_maker.regvtas_xlsxmaker()
            return redirect(url_for("index"))          

        #new-------------------------/\

    counts_exp = exportData()

    total_final = sum(subtotals.values())
    
    return render_template("index.html", Items00=Items00,
        counts=counts,
        subtotals=subtotals,
        total_final=total_final,
        show_editor=show_editor,
        counts_exp=counts_exp)

@app.route("/update", methods=["POST"])
def update():
    data = request.get_json()

    itm = data["itm"]
    action = data["action"]

    if action == "plus":
        counts[itm] += 1
        subtotals[itm] = counts[itm]*Items00[itm]

    elif action == "minus" and counts[itm] > 0:
        counts[itm] -= 1
        subtotals[itm] = counts[itm]*Items00[itm]

    total_final = sum(subtotals.values())

    return jsonify({"qty": counts[itm],
                    "subtotals": subtotals[itm],"total_final": total_final})

#new020926-------------------------\/
@app.route("/download-json")
def download_json():
    return send_file("/vtas/RV.json",
        as_attachment=True, download_name="RV.json")

@app.route("/download-excel")
def download_excel():
    return send_file("/vtas/RegVtas.xlsx",
        as_attachment=True, download_name="RegVtas.xlsx")
#new020926-------------------------/\

if __name__ == "__main__":
    app.run(debug=True)


