// Récupérer l'élément input du fichier
const input = document.getElementById('input');
const output = document.getElementById('output');

// Écouter l'événement 'change' lorsque l'utilisateur sélectionne un fichier
input.addEventListener('change', (e) => {
    try {
        const file = e.target.files[0];
        const reader = new FileReader();
        
        reader.onload = (event) => {
            const data = event.target.result;
            const workbook = XLSX.read(data, { type: 'binary' });
            
            // Récupérer la première feuille
            const sheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[sheetName];
            
            // Convertir en JSON
            const jsonData = XLSX.utils.sheet_to_json(worksheet);
            
            // Afficher le JSON dans la balise <pre>
            output.textContent = JSON.stringify(jsonData, null, 2);
        };
        
        reader.readAsBinaryString(file);
    } catch (error) {
        console.error("Erreur lors de la lecture du fichier Excel :", error);
        output.textContent = "Erreur lors de la conversion.";
    }
});
