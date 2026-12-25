![Suivi des programmes publics — Freddy Asiani](docs/banner.svg)

# Tableau de bord Excel — Suivi des programmes publics
**Freddy Asiani | Data Analytics Studio | Finance & politiques publiques**

[Profil GitHub](https://github.com/Frederic-Asiani) · [Travaux sélectionnés](https://frederic-asiani.github.io/index.html#selection) · [Étude détaillée](https://frederic-asiani.github.io/projets/11-excel-programmes-publics/)

## Étude de cas

Comment distinguer une bonne exécution financière de la réalisation effective des services, et identifier les situations qui méritent une revue ? Ce tableau de bord Excel est une **simulation originale entièrement synthétique**. Les noms de provinces sont utilisés comme catégories fictives; les chiffres n'évaluent aucune province ni administration réelle.

- **96 observations** : 6 provinces × 4 secteurs × 4 trimestres fictifs de 2026.
- **3 019 000 USD** programmés et **2 932 678 USD** dépensés : exécution de **97,14 %**, écart de **−86 322 USD**.
- **95,48 %** de réalisation physique moyenne et **36,46 %** des lignes ayant atteint ou dépassé leur cible.
- **85,84 %** de couverture des sites-trimestres : 1 285 sur 1 497.
- Deux graphiques natifs, trois listes déroulantes et matrice de six provinces.

**Lecture du cas.** Dans la simulation, le taux financier agrégé de 97,14 % ne signifie pas que tous les objectifs de service ont été atteints. La moyenne des ratios physiques s'élève à 95,48 %, tandis que 35 des 96 lignes atteignent au moins 100 % de leur cible. La couverture est également distincte de la réalisation. Le bon réflexe est de désagréger les résultats, pas de conclure automatiquement à un effet du financement.

![Aperçu du tableau de bord Excel](apercu-dashboard.png)

*Aperçu : rendu PDF réel du classeur Excel avec LibreOffice Calc, recréé à partir du fichier livré.*

## Utilisation

1. Téléchargez et ouvrez **[Dashboard-Suivi-Programmes-Publics.xlsx](Dashboard-Suivi-Programmes-Publics.xlsx)** dans Excel. Aucun macrocode/VBA, service externe ou clé API requis.
2. Dans l'onglet **Dashboard**, sélectionnez une province (B6), un secteur (H6) et un trimestre (N6). Les huit cartes se recalculent avec les trois filtres.
3. Les comparatifs maintiennent une dimension visible : graphique trimestriel = filtres province/secteur; graphique sectoriel = province/période; matrice territoriale = secteur/période. Les titres indiquent ces périmètres.
4. **Donnees** contient la table source filtrable et les formules par ligne. **Calculs** est le moteur d'agrégation; **Methode** décrit les définitions et limites. Les cellules sources sont modifiables. Le moteur couvre la ligne 1001; pour ajouter des lignes, étendez aussi les formules L–N.
5. Pour observer un coût unitaire, choisissez un seul secteur. Le coût s'affiche alors en USD par unité du secteur. Il reste volontairement N/D lorsqu'on mélange des unités.

## Définitions et garde-fous

| Indicateur | Calcul | Précaution |
| --- | --- | --- |
| Exécution financière | Somme dépenses / somme budget | Pondération par budget; pas une mesure de qualité. |
| Réalisation physique | Moyenne simple des ratios réalisé/cible | Ne pas sommer des unités de secteurs différents; chaque ligne a le même poids. |
| Objectifs atteints | Nombre de lignes où réalisation ≥ cible / nombre total de lignes | Distinct du taux physique moyen; dépassements possibles. |
| Couverture | Somme sites-trimestres servis / somme sites-trimestres ciblés | Sites/lieux non uniques; ce n'est pas une couverture de la population. |
| Coût unitaire | Somme dépenses / somme réalisation, secteur unique | Séances-élèves, consultations, raccordements ou mètres de voie; ne pas comparer directement les unités. |
| Écart financier–physique | 100 × (taux financier − taux physique) | Point de pourcentage; seuil >10 pp de revue, illustratif et non normatif. |

Le jeu synthétique n'utilise aucune donnée administrative confidentielle ni dossier individuel. Le tableau n'est pas une étude d'impact, une comparaison des provinces réelles ou un diagnostic de gaspillage.

## Jeu de données et reproductibilité

[CSV source](donnees_synthetiques.csv) · [Résultats détaillés](resultats.json) · [Générateur](build_dashboard.py) · [Vérification indépendante](verify_dashboard.py) · [Rapport QA](verification.json)

Le CSV a 11 colonnes : identifiant synthétique, province, secteur, trimestre, budget et dépenses en USD, cible et réalisé physiques, sites ciblés et servis, unité physique. Le classeur ajoute trois colonnes calculées (taux physique, cible atteinte, coût par unité). Données générées avec une graine fixe (25122026), sans dépendance à une API.

```bash
python -m pip install -r requirements.txt
python build_dashboard.py
python verify_dashboard.py
```

Pour tester les recalculs indépendants, copier le classeur dans `default.xlsx` et `filtered.xlsx`, puis modifier B6 = Kinshasa, H6 = Santé et N6 = T3 dans le deuxième fichier. Ouvrir et enregistrer les deux dans un moteur de calcul compatible Excel, avec recalcul activé (ex. LibreOffice Calc), dans un dossier distinct et exécuter :

```bash
python verify_dashboard.py --recalc-dir /chemin/vers/dossier_recalcule
```

Les calculs ne nécessitent pas de données externes. Le script de vérification lit le CSV indépendamment et contrôle tous les KPI, les agrégats, les résultats Excel en cache et les données de graphiques.

---

## English summary — Excel dashboard for public programme monitoring

How can managers distinguish financial absorption from actual service delivery? This reproducible **synthetic** case uses 96 fictional observations (six provinces, four sectors, four quarters). The dashboard displays an allocated budget of USD 3,019,000, expenditure of USD 2,932,678 (97.14% financial execution), 95.48% mean physical achievement, 36.46% of observation rows reaching their targets, and 85.84% serviced site-quarters (1,285/1,497).

The three selectors filter KPI cards by province, sector and quarter. Two native charts and a territorial matrix retain one comparison dimension as described in their headings. Physical achievement is the unweighted mean of row-level actual/target ratios; unlike physical units are never summed. Site-quarter coverage is not unique-site or population coverage. Cost per service unit is calculated only for a single sector. A financial–physical gap is a descriptive review signal, not a causal estimate of budget effectiveness.

**Files:** downloadable native Excel workbook, synthetic CSV, computed JSON, reproducible source and independent QA. No actual institutional data or assessment of any named province is presented.


---
**Freddy Asiani — Data Analytics Studio 2027** · [Portfolio](https://frederic-asiani.github.io/) · [LinkedIn](https://www.linkedin.com/in/freddy-asiani/)

## Contrôle qualité & périmètre / Quality review

Simulation assistée ; les 175 combinaisons de filtres ont été recalculées indépendamment. Les données ne permettent pas d’évaluer une administration réelle. Valider les dénominateurs, protéger les cellules calculées et étendre les plages au-delà de 1 001 lignes avant usage opérationnel.

[Contrôles réalisés, limites et améliorations](https://frederic-asiani.github.io/projets/11-excel-programmes-publics/#qualite).
