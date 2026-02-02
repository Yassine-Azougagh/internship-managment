/*
  this is a simple application that creates a sheet for student intership and save
  the data into an excel file as a local database
*/
//docxtemplater + excel needs
const PizZip = require('pizzip');
const Docxtemplater = require("docxtemplater");
const fs = require("fs");
const path = require("path");
const xlsx = require("xlsx");
const { error } = require('console');


document.getElementById('saveBtn').addEventListener("click",(() =>{
  const Form = document.getElementById('contactForm');
  var Nom = Form.nom.value;
  var Prenom = Form.prenom.value;
  var CNI = Form.cni.value;
  var Ecole = Form.ecole.value;
  var Année = Form.liste_des_années.value;
  var Specialite = Form.special.value;
  var Date_depart = Form.date1.value;
  var Date_fin = Form.date2.value;
  var Direction = Form.direction.value;
  var Entité = Form.entité.value;
  var Parrain = Form.parrain.value;
  var Besoin = Form.besoin.value;
  let Num;
  let date_record = new Date().toLocaleDateString();
  try{
    Num = export_data(date_record, Nom, Prenom, CNI, Ecole, Année, Specialite, Date_depart,
      Date_fin, Direction, Entité, Parrain, Besoin);
    document.getElementById("error__excel_msg").innerHTML = "";
  }catch(error){
    document.getElementById("error__excel_msg").innerHTML = "Fermer le fichier excel pour qu'on puisse enregistrer les données";
  }
  
  try{
    render_word(Num, date_record, Nom, Prenom, CNI, Ecole, Année, Specialite, Date_depart,
      Date_fin, Direction, Entité, Parrain, Besoin);
    document.getElementById("error__word_msg").innerHTML = "";
  }catch(err){
    document.getElementById("error__word_msg").innerHTML = "Fermer le fichier word pour qu'on puisse créer l'attestation";
  }
  
})) 

//fill in the word document with user inputs
function render_word(Num, Date, Nom, Prenom, CNI, Ecole, Année, Specialite, Date_depart,
  Date_fin, Direction, Entité, Parrain, Besoin){
  
    //load word file
    const content = fs.readFileSync(
      path.resolve(__dirname, "template.docx"),"binary"
    );

    const zip = new PizZip(content);
    const doc = new Docxtemplater(zip, {
      paragraphLoop : true,
      linebreaks: true,
    });
    //fill in between brackets with our data in word file
    doc.render({
          num: Num,
          date: Date,
          nom : Nom,
          prenom: Prenom,
          cni : CNI,
          ecole: Ecole,
          année: Année,
          specialité : Specialite,
          date_depart: makeDate(Date_depart),
          date_fin: makeDate(Date_fin),
          direction: Direction,
          entité: Entité,
          parrain: Parrain,
          besoin: Besoin
      });
      const buf = doc.getZip().generate({
          type: "nodebuffer",
          compression: "DEFLATE",
      });

      //writing data to word file
      fs.writeFileSync(path.resolve(__dirname, "C:/resultat/"+Nom+"_"+Prenom+".docx"), buf);
}

//this is used if you delete your inputs by mistake
document.getElementById('recovrBtn').addEventListener("click", (() => {
  const Form = document.getElementById('contactForm');
  try{
  let data;
  data = restor_data();
  document.getElementById("error__excel_msg").innerHTML = "";
  //filling the form with recovered data
    Form.nom.value = data[0].nom;
    Form.prenom.value = data[0].prenom;
    Form.cni.value = data[0].CNI;
    Form.ecole.value = data[0].Etablissement;
    Form.liste_des_années.value = data[0].Année_détude;
    Form.special.value = data[0].specialité;
    Form.date1.value = data[0].date_de_depart;
    Form.date2.value = data[0].date_fin_de_stage;
    Form.direction.value = data[0].Direction_daccueil;
    Form.entité.value = data[0].Entité_daccueil;
    Form.parrain.value = data[0].Parrain_de_stage;
    Form.besoin.value = data[0].Hébergement_et_restauration;
  }catch(e){
    if(e instanceof TypeError)
      document.getElementById("error__excel_msg").innerHTML = 
        "Le fichier excel est vide";
    else
      document.getElementById("error__excel_msg").innerHTML = 
        "Fermer le fichier excel pour qu'on puisse récupérer les données";
  }
  
}))
//recovering latest data from excel file
function restor_data(){
  const file = xlsx.readFile("C:/resultat/data.xlsx");

  //importing data from excel file
  let data = [];    
  let data_to_export= [];
  const temp = xlsx.utils.sheet_to_json(
    file.Sheets[file.SheetNames[0]])
  temp.forEach((res) => {
    data_to_export.push(res);
  })
  data.push(data_to_export.pop());

  
  //rewriting in xlsx file without the last item
  const ws = xlsx.utils.json_to_sheet(data_to_export);
  let book = xlsx.utils.book_new();
  xlsx.utils.book_append_sheet(book,ws,"Sheet1");
    
  xlsx.writeFile(book,'C:/resultat/data.xlsx');
  //returning the last element
  return data;
}
//saving date in proper format
function makeDate(date){
  let Date = date.slice(8,10) +'/'+
            date.slice(5,7) +'/'+
            date.slice(0,4);
  return Date;
}

//exporting data to our excel file v.2
function export_data(Date, Nom, Prenom, CNI, Ecole, Année, Specialite, Date_depart,
  Date_fin, Direction, Entité, Parrain, Besoin){
  const file = xlsx.readFile("C:/resultat/data.xlsx");

  //importing data from excel file
  let data = []
  const sheets = file.SheetNames
    
  for(let i = 0; i < sheets.length; i++)
  {
    const temp = xlsx.utils.sheet_to_json(
      file.Sheets[file.SheetNames[i]])
      temp.forEach((res) => {
        data.push(res)
      })
  }

  //updating student data if it already exists
  let indicator = 0;
    let j = data.findIndex(record => record.CNI == CNI && record.Année_détude == Année);
    if(j != -1){
      data[j].DATE = Date;
      data[j].nom = Nom;
      data[j].prenom = Prenom;
      data[j].Etablissement = Ecole;
      data[j].Année_détude = Année;
      data[j].specialité = Specialite;
      data[j].date_de_depart = Date_depart;
      data[j].date_fin_de_stage = Date_fin;
      data[j].Direction_daccueil = Direction;
      data[j].Entité_daccueil = Entité;
      data[j].Parrain_de_stage = Parrain;
      data[j].Hébergement_et_restauration = Besoin;
      indicator++;
    }
  
  
  let Num = data.length;
  //adding a new student if he is new
  if(indicator == 0){
    var dt = 
      {
            NUMERO : ++Num,
            DATE: Date,
            nom : Nom,
            prenom: Prenom,
            CNI : CNI,
            Etablissement: Ecole,
            Année_détude: Année,
            specialité : Specialite,
            date_de_depart: Date_depart,
            date_fin_de_stage: Date_fin,
            Direction_daccueil: Direction,
            Entité_daccueil: Entité,
            Parrain_de_stage: Parrain,
            Hébergement_et_restauration: Besoin
      };
    data.push(dt);
  }
  
  //writing in xlsx file
  const ws = xlsx.utils.json_to_sheet(data);
  let book = xlsx.utils.book_new();
  xlsx.utils.book_append_sheet(book,ws,"Sheet1");
    
  xlsx.writeFile(book,'C:/resultat/data.xlsx');
  //returning the number of the last student
  return Num;
}