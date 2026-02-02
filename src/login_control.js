let form = document.getElementById('form');



document.getElementById('submitBtn').addEventListener('click',(()=>{
    let nom = form.name.value;
    let pass = form.pass.value;
    
    if(nom.toString() == "admin" && pass.toString() == "ocpGroupe2022")
        location.replace("./form.html");
    else
        document.getElementById('para').innerHTML = "le nom ou le mot de passe est incorrect";
}))

