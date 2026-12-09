# Tableau de bord financier

Version statique prête à publier sur GitHub Pages. Ouvrir `index.html` via un serveur statique (GitHub Pages ou serveur local) pour utiliser l'import Excel.

## Contenu

- `index.html` : structure, métadonnées et CSP
- `assets/styles.css` : styles d'origine externalisés
- `assets/app.js` : logique d'origine externalisée
- `assets/xlsx.full.min.js` : SheetJS 0.18.5, chargé localement
- `assets/chart.umd.min.js` : Chart.js 4.4.4, chargé localement

L'import lit le fichier sélectionné avec `file.arrayBuffer()` puis analyse le classeur en mémoire dans le navigateur. Le code n'utilise ni serveur applicatif, ni API réseau, ni stockage persistant. La CSP fixe `connect-src 'none'` et les scripts/styles sont locaux. Les données restent dans le navigateur pendant la session. Cette configuration n'empêche pas un navigateur ou appareil compromis d'y accéder.

Le site GitHub Pages est public : ne publiez pas de fichier Excel confidentiel dans le dépôt. La CSP fournie dans une balise meta convient au site statique ; `frame-ancestors` est ignoré dans une CSP meta, à configurer en en-tête HTTP si une protection contre l'intégration en iframe est nécessaire.

Les colonnes métier attendues sont : NUM FACTURE, DATE FACTURE, PRESTATION, ENTITE, MONTANT TTC, MONTANT HT, TVA, CATEGORIE, ANNEE, MOIS, QUARTER, INTERVENANT. L'ancien intitulé TRIMESTRE reste accepté comme alias.
