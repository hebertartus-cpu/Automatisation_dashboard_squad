# Parcours utilisateur

## 1. Les données traitées

### Tableau source (avant traitement)
![Tableau avant traitement](../images/Tableau_initial_gaffé.png)

### Tableau de bord généré (après traitement)
![Tableau après traitement](../images/Tableau_final.png)

## 2. Présentation de l'application

### Page d'accueil
![Page d'accueil](../images/accueil.png)

Point d'entrée de l'application : elle permet d'accéder aux différentes fonctionnalités (création, mise à jour, gestion des tribus).

### Page de création
![Page de création](../images/Interface_creation_tableau.png)

Cette page permet de générer un nouveau tableau de bord. L'encadré situé en haut sert à gérer les squads de la tribu sélectionnée : on peut y ajouter ou supprimer des squads avant de lancer la génération.

### Page de gestion des tribus
![Page de gestion des tribus](../images/interface_gerer_tribu.png)

Elle permet d'administrer la liste des tribus disponibles dans l'application.

## 3. Déroulement du script de création

### Écran de chargement
![Écran de chargement](../images/loading.png)

Dès le lancement du script, un écran de chargement s'affiche pour indiquer que le traitement est en cours.

### Fin de la première phase
![Fin de la première phase](../images/interface_mid_step.png)

À l'issue de la première phase, cet écran invite l'utilisateur à définir le niveau de confidentialité du fichier généré, étape obligatoire avant de poursuivre.

### Définition de la confidentialité
![Définition de la confidentialité d'un fichier](../images/confidentialite.png)

Exemple d'attribution d'un niveau de confidentialité au fichier Excel.

### Écran de fin
![Écran de fin](../images/finishing_screen.png)

Une fois le script terminé, un écran de fin confirme que le tableau de bord a bien été généré.

## 4. Mise à jour d'un tableau de bord

### Page de mise à jour
![Page de mise à jour](../images/interface_update_tableau.png)

Cette page permet de mettre à jour un tableau de bord existant avec de nouvelles données. Les écrans de chargement et de fin sont identiques à ceux du script de création.