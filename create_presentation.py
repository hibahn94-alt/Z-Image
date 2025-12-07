from pptx import Presentation
from pptx.util import Inches

# Créer une nouvelle présentation
prs = Presentation()

# Slide 1: Titre
slide_layout = prs.slide_layouts[0]  # Layout de titre
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
subtitle = slide.placeholders[1]
title.text = "Communication de Crise"
subtitle.text = "Stratégies et bonnes pratiques pour gérer les situations d'urgence"

# Slide 2: Définition
slide_layout = prs.slide_layouts[1]  # Layout titre et contenu
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Qu'est-ce que la communication de crise ?"
content = slide.placeholders[1]
content.text = "La communication de crise est l'ensemble des stratégies et des actions mises en place pour informer, rassurer et guider les parties prenantes lors d'une situation d'urgence ou de crise.\n\nElle vise à minimiser les dommages à la réputation et à maintenir la confiance."

# Slide 3: Objectifs
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Objectifs de la communication de crise"
content = slide.placeholders[1]
content.text = "- Protéger la réputation de l'organisation\n- Informer rapidement et de manière transparente\n- Rassurer les parties prenantes\n- Prévenir la propagation de rumeurs\n- Faciliter la reprise des activités normales"

# Slide 4: Étapes clés
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Étapes clés de la communication de crise"
content = slide.placeholders[1]
content.text = "1. Préparation : Élaborer un plan de communication\n2. Détection : Identifier rapidement la crise\n3. Réaction : Communiquer immédiatement\n4. Gestion : Fournir des mises à jour régulières\n5. Résolution : Communiquer sur les leçons apprises\n6. Évaluation : Analyser l'efficacité de la réponse"

# Slide 5: Exemples
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Exemples de crises"
content = slide.placeholders[1]
content.text = "- Scandales environnementaux (ex: marées noires)\n- Incidents de sécurité (ex: rappels de produits)\n- Crises sanitaires (ex: pandémies)\n- Problèmes internes (ex: fuites d'informations)\n- Catastrophes naturelles affectant l'entreprise"

# Slide 6: Bonnes pratiques
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Bonnes pratiques"
content = slide.placeholders[1]
content.text = "- Désigner un porte-parole unique\n- Être transparent et honnête\n- Utiliser tous les canaux de communication\n- Adapter le message à l'audience\n- Surveiller les médias sociaux\n- Préparer des messages clés à l'avance"

# Slide 7: Conclusion
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
title.text = "Conclusion"
content = slide.placeholders[1]
content.text = "Une communication de crise efficace est essentielle pour toute organisation. Elle nécessite une préparation préalable, une réactivité rapide et une transparence continue.\n\nN'oubliez pas : la confiance se gagne en temps normal, mais se perd en temps de crise."

# Sauvegarder la présentation
prs.save('communication_crise.pptx')

print("Présentation PowerPoint créée : communication_crise.pptx")