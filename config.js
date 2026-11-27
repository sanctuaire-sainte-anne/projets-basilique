// Réglages de la plateforme « Projets de la Basilique ».
// Ces identifiants ne sont pas des secrets : ils disent seulement à Microsoft quelle application
// demande la connexion et où se trouvent les listes. L'accès réel dépend du compte de la personne.
window.CONFIG = {
  // Inscription « Projets de la Basilique » dans Entra (locataire du Sanctuaire)
  clientId: "9286f594-183a-4cec-aee0-5170e6939dc7",
  tenantId: "564ca1ee-bdaa-4468-88c4-6201aa564c71",

  // Site SharePoint de l'équipe Teams « Comité des directions »
  site: "sanctuairesainteanne.sharepoint.com:/sites/Comitdesdirections",
  listes: {
    projets: "17550c55-fff5-456d-9798-aa23f90a847b",     // Registre des projets
    taches: "56ecdc98-ff29-4221-a78b-66560879dc0b",      // Tâches des projets
    priorites: "5107163c-c493-4205-be7c-f17c12baa4b8",   // Priorités de la semaine
    personnes: "16cda570-a015-464a-b2c2-b6e9737681fb"    // Liste cachée des personnes connues du site
  },

  maxPriorites: 3,

  // Page Entra où l'administrateur donne ou retire les accès
  lienAcces: "https://entra.microsoft.com/#view/Microsoft_AAD_IAM/ManagedAppMenuBlade/~/Users/objectId/9084f1e9-b680-46a6-a1e3-50775c43716c/appId/9286f594-183a-4cec-aee0-5170e6939dc7"
};
