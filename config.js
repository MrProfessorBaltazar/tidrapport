// De enda inställningarna i appen.
// Så länge clientId är tomt körs appen i testläge och rör ingen Excel-fil.
const CONFIG = {
  clientId: "",               // "Application (client) ID" från appregistreringen
  tenantId: "",               // "Directory (tenant) ID" från samma sida
  excelFile: "Tidrapport.xlsx" // Var filen ligger i OneDrive, t.ex. "Jobb/Tidrapport.xlsx"
};
