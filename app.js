const { useState, useEffect } = React;
const NATIVE = !!(window.Capacitor && window.Capacitor.isNativePlatform && window.Capacitor.isNativePlatform());
const API_BASE = NATIVE ? (window.M365_API_BASE || "") : "";
async function nativeShare(name, data, isBase64) {
    const P = window.Capacitor.Plugins;
    const w = await P.Filesystem.writeFile({ path: name, data, directory: "CACHE", ...(isBase64 ? {} : { encoding: "utf8" }) });
    await P.Share.share({ title: name, url: w.uri, dialogTitle: name });
}
const IOS = /iphone|ipad|ipod/i.test(navigator.userAgent) || (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);
const STAGES = [
    { key: "seme", label: "Semé", color: "bg-stone-400", emoji: "🌰" },
    { key: "enracine", label: "Enraciné", color: "bg-amber-500", emoji: "🌱" },
    { key: "croissance", label: "En croissance", color: "bg-emerald-500", emoji: "🌿" },
    { key: "fruit", label: "Fruit porté", color: "bg-amber-700", emoji: "🌾" },
];
const DEFAULT_ZONES = ["Talangaï", "Mfilou", "Madibou", "Bacongo", "Poto-Poto", "Moungali", "Ouenzé"];
const ZonesCtx = React.createContext({ list: DEFAULT_ZONES, custom: [], add: () => null, remove: () => { } });
const ROLES = [
    { key: "org_admin", label: "Super administrateur", emoji: "🛡️" },
    { key: "asm_admin", label: "Administrateur d'assemblée", emoji: "⛪" },
    { key: "evangelisateur", label: "Évangélisateur", emoji: "👥" },
    { key: "discipulateur", label: "Discipulateur", emoji: "💞" },
    { key: "nouveau_converti", label: "Nouveau Converti", emoji: "🌱" },
];
const NAV = [
    { key: "dashboard", label: "Tableau de bord", emoji: "🏠", roles: ["org_admin", "asm_admin", "evangelisateur", "discipulateur", "nouveau_converti"] },
    { key: "evangelisation", label: "Évangélisation", emoji: "👥", roles: ["org_admin", "asm_admin", "evangelisateur"] },
    { key: "suivi", label: "Suivi des Âmes", emoji: "💞", roles: ["org_admin", "asm_admin", "discipulateur"] },
    { key: "discipolat", label: "Discipolat", emoji: "🌱", roles: ["org_admin", "asm_admin", "discipulateur"] },
    { key: "formation", label: "Formation Chrétienne", emoji: "🎓", roles: ["org_admin", "asm_admin", "discipulateur", "nouveau_converti", "evangelisateur"] },
    { key: "notifications", label: "Notifications", emoji: "🔔", roles: ["org_admin", "asm_admin", "evangelisateur", "discipulateur", "nouveau_converti"] },
    { key: "canaux", label: "Canaux", emoji: "📣", roles: ["org_admin", "asm_admin", "evangelisateur", "discipulateur", "nouveau_converti"] },
    { key: "bible", label: "Bible", emoji: "📖", roles: ["org_admin", "asm_admin", "evangelisateur", "discipulateur", "nouveau_converti"] },
    { key: "prieres", label: "Prières", emoji: "💬", roles: ["org_admin", "asm_admin", "discipulateur", "nouveau_converti"] },
    { key: "evenements", label: "Événements", emoji: "📅", roles: ["org_admin", "asm_admin", "evangelisateur", "discipulateur", "nouveau_converti"] },
    { key: "cartographie", label: "Cartographie", emoji: "📍", roles: ["org_admin", "asm_admin", "evangelisateur"] },
    { key: "statistiques", label: "Statistiques", emoji: "📊", roles: ["org_admin", "asm_admin"] },
    { key: "utilisateurs", label: "Utilisateurs", emoji: "🔑", roles: ["org_admin", "asm_admin"] },
    { key: "assemblees", label: "Assemblées", emoji: "🏛️", roles: ["org_admin"] },
    { key: "personnalisation", label: "Personnalisation", emoji: "🎨", roles: ["org_admin"] },
];
const uid = () => Math.random().toString(36).slice(2, 10);
const today = () => new Date().toISOString().slice(0, 10);
const addDays = (n) => new Date(Date.now() + n * 864e5).toISOString().slice(0, 10);
const T = (title, text) => ({ id: uid(), title, type: "texte", text });
const SEED_COURSES = [
    { id: uid(), title: "Fondements de la foi chrétienne", format: "Texte", modules: [
            T("Dieu, notre Père", "Dieu est le Créateur de toutes choses et un Père plein d’amour. Il veut être connu personnellement.\n\nÀ lire : Genèse 1:1 ; Matthieu 6:9.\n\nÀ retenir : Dieu m’aime et m’invite à le connaître."),
            T("L’être humain et le péché", "L’homme a été créé pour vivre en relation avec Dieu, mais le péché a créé une séparation. Tous ont besoin de pardon.\n\nÀ lire : Romains 3:23 ; Romains 6:23."),
            T("Jésus-Christ, notre Sauveur", "Jésus, Fils de Dieu, est mort sur la croix et ressuscité pour nous réconcilier avec Dieu. Il est le chemin vers le Père.\n\nÀ lire : Jean 14:6 ; 1 Corinthiens 15:3-4."),
            T("Le salut par la foi", "Le salut est un don de Dieu, reçu par la foi et non gagné par nos efforts. Il suffit de croire, de se repentir et de confesser Jésus comme Seigneur.\n\nÀ lire : Éphésiens 2:8-9 ; Romains 10:9."),
            T("Le Saint-Esprit", "Le Saint-Esprit habite le croyant, le guide, le console et lui donne la force de vivre pour Dieu.\n\nÀ lire : Jean 14:26 ; Actes 1:8."),
            T("L’Église, ma famille spirituelle", "Dieu nous place dans une famille : l’Église. Nous y grandissons par la prière, l’enseignement, le partage et le service.\n\nÀ lire : Actes 2:42-47 ; Hébreux 10:25."),
        ] },
    { id: uid(), title: "La prière et le jeûne", format: "Texte", modules: [
            T("Pourquoi prier", "La prière est un dialogue avec Dieu. Jésus priait souvent et nous a enseigné comment faire.\n\nÀ lire : Matthieu 6:5-13 ; Philippiens 4:6-7."),
            T("Comment prier", "Un plan simple : adorer, remercier, confesser, demander, intercéder. Prie avec foi, de façon simple et sincère.\n\nÀ lire : Luc 11:1-4."),
            T("Le jeûne", "Jeûner, c’est renoncer volontairement à la nourriture pour chercher Dieu plus intensément. Le but n’est pas de se montrer, mais de s’approcher de Dieu.\n\nÀ lire : Matthieu 6:16-18 ; Ésaïe 58:6.\n\nSi tu as un problème de santé, demande conseil avant de jeûner."),
            T("Persévérer et attendre", "Dieu répond toujours : parfois oui, parfois non, parfois plus tard. Continue à prier avec patience et note les réponses reçues.\n\nÀ lire : Luc 18:1-8 ; 1 Jean 5:14."),
        ] },
    { id: uid(), title: "Vivre en disciple au quotidien", format: "Texte", modules: [
            T("Suivre Jésus", "Être disciple, c’est apprendre de Jésus et lui obéir chaque jour.\n\nÀ lire : Luc 9:23 ; Matthieu 28:19-20."),
            T("La Parole chaque jour", "Lire la Bible chaque jour nourrit la foi. Commence par l’Évangile de Jean : lis un passage, prie, puis note un verset à retenir.\n\nÀ lire : Psaume 119:105 ; Josué 1:8."),
            T("Marcher dans l’intégrité", "Dans la famille, au travail, dans le quartier : un disciple vit avec honnêteté et amour.\n\nÀ lire : Colossiens 3:12-17 ; Galates 5:22-23."),
            T("Servir les autres", "Chacun a reçu des dons pour servir. Offre ton temps et tes talents dans l’Église et dans ta communauté.\n\nÀ lire : 1 Pierre 4:10 ; Marc 10:45."),
            T("Partager sa foi", "Raconte simplement ce que Dieu a fait dans ta vie. Prie pour une personne précise et invite-la à une rencontre.\n\nÀ lire : Actes 1:8 ; 1 Pierre 3:15."),
        ] },
    { id: uid(), title: "Comprendre le baptême", format: "Texte", modules: [
            T("Le sens du baptême", "Le baptême est un témoignage public : on déclare que l’on appartient à Jésus-Christ.\n\nÀ lire : Romains 6:3-4 ; Colossiens 2:12."),
            T("Qui peut être baptisé ?", "Toute personne qui a cru en Jésus et décidé de le suivre. Le baptême ne sauve pas : il exprime le salut déjà reçu.\n\nÀ lire : Actes 8:36-38 ; Actes 2:38."),
            T("Se préparer", "Prie, parle avec ton discipulateur, prépare ton témoignage et choisis la date avec l’Église.\n\nÀ lire : Matthieu 3:13-17."),
        ] },
];
const PACK_COURS = [
    {
        "id": "neh-affermissement",
        "title": "Cours d'affermissement",
        "format": "Texte",
        "modules": [
            {
                "id": "a1",
                "title": "Leçon 1 : Sept étapes pour être sauvé",
                "type": "texte",
                "text": "Étape 1 — Reconnaître que vous êtes pécheur.\n« Car tous ont péché et sont privés de la gloire de Dieu » (Romains 3:23). Quelle que soit votre bonté, vous n'êtes pas assez bon pour vous sauver vous-même.\n\nÉtape 2 — Comprendre le prix du péché.\n« Car le salaire du péché, c'est la mort ; mais le don gratuit de Dieu, c'est la vie éternelle en Jésus-Christ notre Seigneur » (Romains 6:23). Vous méritez la mort et êtes condamné.\n\nÉtape 3 — Savoir que Dieu vous aime.\n« Car Dieu a tant aimé le monde qu'il a donné son Fils unique, afin que quiconque croit en lui ne périsse point, mais qu'il ait la vie éternelle » (Jean 3:16). Dieu a fait tout ce qui était en son pouvoir pour empêcher que ses enfants périssent.\n\nÉtape 4 — Recevoir Jésus-Christ.\n« Mais à tous ceux qui l'ont reçue, à ceux qui croient en son nom, elle a donné le pouvoir de devenir enfants de Dieu » (Jean 1:12). Le chrétien né de nouveau est celui qui a personnellement reçu Jésus-Christ et a décidé de mener une vie dirigée par la parole et l'Esprit de Dieu.\n\nÉtape 5 — Croire et confesser.\n« Si tu confesses de ta bouche le Seigneur Jésus, et si tu crois dans ton cœur que Dieu l'a ressuscité des morts, tu seras sauvé » (Romains 10:9-10). Il faut croire que Jésus-Christ est le Fils de Dieu (1 Jean 5:1), puis l'inviter par la prière à entrer dans sa vie. Il n'est pas nécessaire de confesser chaque péché, mais de les confesser d'une manière générale.\n\nPrière : « Seigneur Jésus, je viens à toi comme un pécheur, perdu et condamné. Je me repens de mes péchés et je te demande de me pardonner. Je crois de tout mon cœur que tu es mort sur la croix et que tu es ressuscité pour mes péchés. Je t'ouvre mon cœur et je te reçois comme mon Seigneur et mon Sauveur personnel. Prends le contrôle de ma vie et fais de moi ce que tu veux. À partir d'aujourd'hui, je suis à toi et tu es à moi. Merci Père pour ce merveilleux don du salut. Amen. »\n\nDieu vous donne un cœur nouveau et un esprit nouveau (Ézéchiel 36:26-27).\n\nÉtape 6 — Le royaume de Dieu est spirituel.\n« Car le royaume de Dieu, ce n'est pas le manger et le boire, mais la justice, la paix et la joie, par le Saint-Esprit » (Romains 14:17). La foi est une expérience spirituelle.\n\nÉtape 7 — Sacrifier sa vie pour Christ.\n« Si quelqu'un veut venir après moi, qu'il renonce à lui-même, qu'il se charge de sa croix, et qu'il me suive » (Matthieu 16:24). Renoncer à soi, se charger de sa croix : c'est le prix du salut."
            },
            {
                "id": "a2",
                "title": "Leçon 2 : Ce que vous devez savoir maintenant que vous êtes sauvé",
                "type": "texte",
                "text": "Maintenant que vous êtes né de nouveau, comprenez pleinement votre nouvelle vie en Christ. Vous venez de recevoir ces bénédictions :\n\n1. Tous vos péchés, passés et présents, sont pardonnés grâce au sacrifice de Jésus. Vos péchés futurs seront aussi pardonnés si vous les confessez (1 Jean 1:9).\n2. Vous avez reçu la vie éternelle (Jean 5:24).\n3. Vous êtes désormais enfant de Dieu (Jean 1:12).\n4. Vous êtes une nouvelle création en Christ (2 Corinthiens 5:17).\n5. Votre nom est écrit au ciel dans le livre de l'Agneau (Apocalypse 21:27).\n6. Vous irez au ciel, à la nouvelle Jérusalem (Apocalypse 21:23-24)."
            },
            {
                "id": "a3",
                "title": "Leçon 3 : Le baptême par immersion",
                "type": "texte",
                "text": "1. Le mot « baptême » vient du grec « baptizo », qui signifie « immersion ».\n2. Le baptême par immersion est un commandement donné à quiconque naît de nouveau (Marc 16:15-16).\n3. C'est un acte d'obéissance directe à l'instruction de Christ (Marc 16:16).\n4. C'est une déclaration publique de votre nouveau statut en Christ (Galates 3:27).\n5. Nous nous identifions à la mort, à l'ensevelissement et à la résurrection de Jésus-Christ (Romains 6:4).\n6. C'est l'engagement d'une bonne conscience envers Dieu, par la résurrection de Jésus-Christ (1 Pierre 3:21)."
            },
            {
                "id": "a4",
                "title": "Leçon 4 : Le baptême du Saint-Esprit",
                "type": "texte",
                "text": "Qu'est-ce que le baptême du Saint-Esprit ? Une expérience vécue par le croyant après la nouvelle naissance. C'est une promesse de Dieu à tous ceux qui croient en Jésus-Christ. Jean-Baptiste annonçait que Christ baptiserait du Saint-Esprit et de feu (Matthieu 3:11).\n\nQue se passe-t-il ? Le premier signe évident est de parler en langues (Actes 2:1-4 ; Actes 19:6).\n\nQui peut le recevoir ? Quiconque est né de nouveau (Marc 16:17).\n\nComment le recevoir ?\n• Premièrement, naître de nouveau : c'est le critère le plus important.\n• Deuxièmement, désirer la présence du Saint-Esprit (Actes 2:38-39).\n• Troisièmement, prier et demander à Dieu de vous baptiser du Saint-Esprit (Luc 11:13).\n• Quatrièmement, mettre sa foi en œuvre en parlant en langues (Actes 2:4).\n• Cinquièmement, demander parfois l'aide d'un chrétien mature qui impose les mains et prie avec vous (Actes 19:6).\n\nUne fois commencé, continuez ! La Bible décrit le parler en langues comme un fleuve d'eau vive qui coule de votre sein (Jean 7:37-39) et comme un langage barbare (Ésaïe 28:11)."
            },
            {
                "id": "a5",
                "title": "Leçon 5 : Pourquoi tout croyant doit parler en langues",
                "type": "texte",
                "text": "1. C'est une promesse faite à tout croyant (Marc 16:16-17).\n2. Cela aide à prier selon la volonté de Dieu (Romains 8:26-27).\n3. Cela édifie et rend un chrétien solide et puissant (Jude 1:20).\n4. C'est parler à Dieu directement, dans une langue que lui seul comprend (1 Corinthiens 14:2).\n5. Cela donne à votre esprit l'opportunité de prier (1 Corinthiens 14:14).\n6. Votre esprit prie mieux au sujet des choses qui vous concernent (1 Corinthiens 2:11).\n7. Cela permet de prier longtemps, sans limite de langue ou de vocabulaire (1 Corinthiens 14:14).\n8. C'est un meilleur moyen de remercier Dieu (1 Corinthiens 14:16-17).\n9. Cela rend plus conscient de la puissance de Christ (Actes 1:8).\n10. Cela rend plus conscient de la présence du Saint-Esprit en vous (Jean 14:16-17)."
            },
            {
                "id": "a6",
                "title": "Leçon 6 : La Bible",
                "type": "texte",
                "text": "1. La Bible est la parole de Dieu à l'humanité (2 Timothée 3:16-17). Désirez la parole (1 Pierre 2:2).\n2. Elle donne des orientations pour votre vie (Psaume 119:105). Soyez décidé à la mettre en pratique (Jacques 1:22-25).\n3. Elle change votre manière de penser et vous délivre des mauvaises habitudes du passé (Psaume 119:9).\n4. Elle fait de vous un solide croyant (Actes 20:32). Ayez un temps quotidien de lecture et de méditation (Josué 1:8)."
            },
            {
                "id": "a7",
                "title": "Leçon 7 : La prière",
                "type": "texte",
                "text": "1. Passez du temps avec Dieu dans la prière chaque jour (1 Thessaloniciens 5:17).\n2. La prière édifie votre foi (Jude 1:20).\n3. Au début, tout chrétien devrait prier au moins 30 minutes par jour, puis progresser jusqu'à une heure (Matthieu 26:40).\n4. La prière aide à surmonter les tentations (Matthieu 26:41).\n5. Vous pouvez prier pour tout (Marc 11:24).\n6. Vous pouvez parfois associer le jeûne à la prière (Matthieu 6:17-18)."
            },
            {
                "id": "a8",
                "title": "Leçon 8 : La communion fraternelle",
                "type": "texte",
                "text": "1. Allez à l'église régulièrement (Hébreux 10:25).\n2. Faites-vous des amis chrétiens et fréquentez d'autres chrétiens (1 Corinthiens 15:33)."
            },
            {
                "id": "a9",
                "title": "Leçon 9 : Le témoignage et le gain d'âmes",
                "type": "texte",
                "text": "1. Dites à vos amis ce qui vous est arrivé en Christ (Jean 4:28-30, 39-42).\n2. C'est une déclaration publique qui montre que vous n'avez pas honte de Christ (Romains 1:16).\n3. Il est de la responsabilité du chrétien de dire la vérité aux autres (Matthieu 28:18-20).\n4. Vous devez porter du fruit (Jean 15:16)."
            },
            {
                "id": "a10",
                "title": "Leçon 10 : Votre rôle de membre d'église",
                "type": "texte",
                "text": "1. Être un fidèle participant : constant, régulier, fiable, dévoué et engagé (1 Corinthiens 4:2).\n2. Être un chrétien stable, planté dans une église locale et établi en elle (Psaume 92:13-14).\n3. Soutenir l'église financièrement par vos dîmes et vos offrandes (Luc 6:38 ; Proverbes 3:9-10).\n4. Mettre vos talents à la disposition de l'église (1 Pierre 4:10).\n5. Connaître vos pasteurs, les aimer, les respecter, croire en eux et prier pour eux (1 Thessaloniciens 5:12-13 ; 2 Chroniques 20:20 ; Hébreux 13:18).\n\nPuissiez-vous être enracinés et fondés en Christ jusqu'à ce qu'il revienne !"
            }
        ]
    },
    {
        "id": "neh-evangelisation",
        "title": "Évangélisation : vérités, hommes, mort et péché",
        "format": "Texte",
        "modules": [
            {
                "id": "e1",
                "title": "Les 4 vérités (lois spirituelles)",
                "type": "texte",
                "text": "1. Dieu vous aime et vous offre un plan merveilleux pour votre vie.\n• L'amour de Dieu : Jean 3:16 ; Romains 5:8 ; Éphésiens 2:4.\n• Son plan merveilleux : Jean 10:10 ; Jérémie 29:11.\n\n2. L'homme est pécheur et séparé de Dieu : il ne peut donc pas obtenir l'amour et le plan de Dieu pour sa vie.\n• L'homme est pécheur : Romains 3:23 ; Jean 8:7.\n• L'homme est séparé de Dieu : Romains 6:23 ; Éphésiens 2:1.\n\n3. Jésus-Christ est la seule solution de Dieu pour le péché de l'homme.\nJean 14:6 ; 1 Pierre 3:18 ; 1 Jean 5:11.\n\n4. Nous devons accepter Jésus-Christ comme Seigneur et Sauveur pour expérimenter l'amour et le plan de Dieu.\nJean 1:12 ; Apocalypse 3:20 ; 1 Jean 5:11-13."
            },
            {
                "id": "e2",
                "title": "Les trois types d'hommes",
                "type": "texte",
                "text": "1. L'homme naturel (la personne sans Jésus-Christ) — 1 Corinthiens 2:14 ; Éphésiens 2:1\n• Jésus-Christ est en dehors de sa vie.\n• Il vit dans le péché.\n• Il est étranger à Dieu, sans relation avec lui.\n• Il fait ce qu'il veut, comme il veut et quand il veut.\n\n2. L'homme charnel (le chrétien charnel) — 1 Corinthiens 3:1-3 ; Galates 5:19-21\n• Il a reçu Jésus-Christ uniquement comme Sauveur.\n• Jésus-Christ ne dirige pas complètement sa vie.\n• Il désobéit à la parole de Dieu et ne la met pas en pratique.\n• Il ne prie pas assez.\n• Il n'aide pas les autres à venir à Christ.\n• Cette personne est en danger : elle doit renouveler son alliance avec Dieu et se convertir sincèrement, sinon elle connaîtra les trois types de mort.\n\n3. L'homme spirituel (le chrétien spirituel) — 1 Corinthiens 2:15 ; Galates 5:22\n• Il est le témoin de Christ.\n• Il vit pour plaire à Dieu et pour le servir.\n• Il obéit à la parole de Dieu.\n• Il aide les autres à venir à Christ.\n• Il aime la prière et la compagnie des enfants de Dieu.\n• Il n'a pas honte de proclamer l'Évangile.\n\nQuestions pour réfléchir :\n1. Parmi ces trois types de personnes, laquelle représente le mieux votre vie ?\n2. Laquelle voudriez-vous être ?"
            },
            {
                "id": "e3",
                "title": "Les trois types de mort",
                "type": "texte",
                "text": "La mort est une séparation, une fin.\n\n1. La mort spirituelle : la séparation de l'homme d'avec Dieu à cause du péché (Éphésiens 2:1-2 ; Luc 15:11-14).\n\n2. La mort physique ou naturelle : la séparation de l'âme et de l'esprit d'avec le corps ; la cessation des fonctions des organes (Luc 7:12 ; Jean 11:12 ; Luc 23:46).\n\n3. La mort éternelle (l'enfer), aussi appelée la seconde mort : la séparation de l'homme d'avec Dieu à cause du rejet du salut (Jean 3:16 ; Apocalypse 20:14 ; Luc 16).\n\nÀ retenir : si tu acceptes le Seigneur Jésus-Christ et marches selon sa parole, tu ne connaîtras qu'une seule mort ; si tu rejettes le salut, tu connaîtras les trois."
            },
            {
                "id": "e4",
                "title": "Les trois types de péché",
                "type": "texte",
                "text": "Le péché est la transgression de la loi de Dieu, la désobéissance à Dieu (1 Jean 3:4). On transgresse la loi de Dieu en faisant sa propre volonté au lieu de la sienne (Éphésiens 2:3).\n\n1. Les péchés qui affectent le corps\nLe corps est la partie visible de l'homme, qui le met en contact avec son environnement. Péchés : l'impudicité (1 Cor 7:8) ; la fornication (Héb 13:4) ; l'adultère (Marc 6:17-18) ; la prostitution (Prov 6:26) ; l'inceste (Lév 18:6-18) ; la bestialité (Lév 20:15-16) ; l'homosexualité (Rom 1:27) ; la gourmandise (Luc 21:34) ; l'ivrognerie (Prov 23:20-22 ; 1 Cor 6:10) ; le viol (Juges 19:25 ; Gen 34:1-2).\nTous ces péchés détruisent le corps, habitation de Dieu. Si quelqu'un détruit le temple de Dieu, Dieu le détruira (1 Corinthiens 3:17).\n\n2. Les péchés qui affectent l'âme\nL'âme est le siège des sentiments, des émotions et de l'intelligence. Péchés : les disputes (Tite 3:9) ; les rivalités ; les animosités (Éph 4:31) ; les divisions (Rom 16:17) ; la haine (Gen 27:41) ; l'égoïsme ; l'angoisse ; les inquiétudes ; le tribalisme ; le racisme ; la calomnie ; la jalousie ; l'orgueil ; l'amertume ; la colère ; les injures ; l'avortement ; la peur ; l'hypocrisie ; la dissimulation ; l'avarice ; la cupidité ; la soif de célébrité ; la passion du luxe ; la lâcheté ; la désobéissance ; l'incrédulité ; la rancune ; la malhonnêteté ; les paroles négatives…\n« L'âme qui pèche, c'est celle qui mourra » (Ézéchiel 18:20).\n\n3. Les péchés qui affectent l'esprit\nL'esprit est l'être intérieur, siège de l'adoration et de la communion avec Dieu. Péchés : l'idolâtrie (Ex 20:3-5 ; Gen 35:2) ; l'occultisme (Deut 18:19-24) ; la superstition (2 Tim 1:3-4 ; 2 Pierre 1:16)…"
            }
        ]
    }
];
const AMBER = ["#fffbeb", "#fef3c7", "#fcd34d", "#fbbf24", "#f59e0b", "#d97706", "#b45309", "#92400e", "#78350f"];
const BRAND_THEMES = {
    mission: { label: "Mission 365 (marine & or)", p: ["#eef1fa", "#c7d0ec", "#93a3d8", "#1c2a66", "#121a44"], a: ["#fff8e6", "#fdeab8", "#fbd070", "#f7bc3a", "#f0a818", "#d98f0a", "#b2720a", "#8a560a", "#6b430a"] },
    indigo: { label: "Indigo & or", p: ["#eef2ff", "#c7d2fe", "#a5b4fc", "#312e81", "#1e1b4b"], a: AMBER },
    vert: { label: "Vert forêt & or", p: ["#ecfdf5", "#a7f3d0", "#6ee7b7", "#064e3b", "#022c22"], a: AMBER },
    marine: { label: "Bleu marine & orange", p: ["#eff6ff", "#bfdbfe", "#93c5fd", "#1e3a8a", "#172554"], a: ["#fff7ed", "#ffedd5", "#fdba74", "#fb923c", "#f97316", "#ea580c", "#c2410c", "#9a3412", "#7c2d12"] },
    bordeaux: { label: "Bordeaux & or", p: ["#fff1f2", "#fecdd3", "#fda4af", "#881337", "#4c0519"], a: AMBER },
    violet: { label: "Violet & rose", p: ["#faf5ff", "#e9d5ff", "#d8b4fe", "#581c87", "#3b0764"], a: ["#fdf2f8", "#fce7f3", "#f9a8d4", "#f472b6", "#ec4899", "#db2777", "#be185d", "#9d174d", "#831843"] },
    noir: { label: "Noir & or", p: ["#fafaf9", "#e7e5e4", "#d6d3d1", "#1c1917", "#0c0a09"], a: AMBER },
};
const DEFAULT_BRAND = { name: "Mission 365", tagline: "« Gagner, Suivre, Former : une mission chaque jour de l'année. »", emoji: "", logo: "", theme: "mission" };
const BRAND_KEY = "m365_brand";
const readBrand = () => { try {
    return { ...DEFAULT_BRAND, ...JSON.parse(localStorage.getItem(BRAND_KEY) || "{}") };
}
catch (e) {
    return { ...DEFAULT_BRAND };
} };
function applyBrand(b) {
    const t = BRAND_THEMES[b.theme] || BRAND_THEMES.indigo, st = document.documentElement.style;
    ["50", "200", "300", "900", "950"].forEach((k, i) => st.setProperty("--p" + k, t.p[i]));
    ["50", "100", "300", "400", "500", "600", "700", "800", "900"].forEach((k, i) => st.setProperty("--a" + k, t.a[i]));
    document.title = b.name || DEFAULT_BRAND.name;
    const m = document.querySelector('meta[name="theme-color"]');
    if (m)
        m.setAttribute("content", t.p[4]);
}
const saveBrand = (b) => {
    const next = JSON.stringify(b);
    try {
        if (localStorage.getItem(BRAND_KEY) !== next)
            localStorage.setItem(BRAND_KEY, next);
    }
    catch (e) { }
    applyBrand(b);
    window.dispatchEvent(new Event("m365-brand"));
};
applyBrand(readBrand());
(function () {
    const vv = window.visualViewport, root = document.getElementById("root");
    if (vv && root) {
        const upd = () => { root.style.paddingBottom = Math.max(0, Math.round(window.innerHeight - vv.height - vv.offsetTop)) + "px"; };
        vv.addEventListener("resize", upd);
        vv.addEventListener("scroll", upd);
    }
    document.addEventListener("focusin", (e) => {
        const t = e.target;
        if (t && /^(INPUT|TEXTAREA|SELECT)$/.test(t.tagName))
            setTimeout(() => { try {
                t.scrollIntoView({ block: "center", behavior: "smooth" });
            }
            catch (x) { } }, 350);
    });
})();
function useBrand() {
    const [b, setB] = useState(readBrand);
    useEffect(() => { const h = () => setB(readBrand()); window.addEventListener("m365-brand", h); return () => window.removeEventListener("m365-brand", h); }, []);
    return b;
}
function LogoMark({ size = 36, cls = "" }) {
    return (React.createElement("svg", { viewBox: "0 0 100 100", width: size, height: size, className: `shrink-0 ring-1 ring-white/15 ${cls}`, style: { borderRadius: "22%" }, role: "img", "aria-label": "Mission 365" },
        React.createElement("rect", { width: "100", height: "100", fill: "#141e4e" }),
        React.createElement("circle", { cx: "50", cy: "50", r: "40", fill: "none", stroke: "#f0a818", strokeWidth: "2.4", strokeLinecap: "round", strokeDasharray: "0.1 4.6" }),
        React.createElement("path", { d: "M50 70 C49 58 49.5 46 50 33", stroke: "#f0a818", strokeWidth: "2", fill: "none", strokeLinecap: "round" }),
        React.createElement("g", { fill: "#f0a818" },
            React.createElement("ellipse", { cx: "50", cy: "26", rx: "3.6", ry: "7.5" }),
            React.createElement("ellipse", { cx: "43", cy: "37", rx: "3.4", ry: "7", transform: "rotate(-32 43 37)" }),
            React.createElement("ellipse", { cx: "57", cy: "37", rx: "3.4", ry: "7", transform: "rotate(32 57 37)" }),
            React.createElement("ellipse", { cx: "42", cy: "48", rx: "3.4", ry: "7", transform: "rotate(-38 42 48)" }),
            React.createElement("ellipse", { cx: "58", cy: "48", rx: "3.4", ry: "7", transform: "rotate(38 58 48)" }),
            React.createElement("ellipse", { cx: "43", cy: "59", rx: "3.2", ry: "6.4", transform: "rotate(-42 43 59)" }),
            React.createElement("ellipse", { cx: "57", cy: "59", rx: "3.2", ry: "6.4", transform: "rotate(42 57 59)" })),
        React.createElement("path", { d: "M50 77 C42 71.5 33 70.5 24 73 L24 79.5 C33 77.5 42 78.5 50 84 C58 78.5 67 77.5 76 79.5 L76 73 C67 70.5 58 71.5 50 77 Z", fill: "#f7bc3a" }),
        React.createElement("path", { d: "M50 77 L50 84", stroke: "#141e4e", strokeWidth: "1.2" })));
}
function BrandMark({ brand, size = 36, cls = "" }) {
    if (!brand.logo && (!brand.emoji || brand.emoji === "🌾"))
        return React.createElement(LogoMark, { size: size, cls: cls });
    return React.createElement("div", { className: `rounded-xl bg-amber-500 flex items-center justify-center overflow-hidden shrink-0 ${cls}`, style: { width: size, height: size, fontSize: size * 0.5 } }, brand.logo ? React.createElement("img", { src: brand.logo, alt: "", style: { width: "100%", height: "100%", objectFit: "cover" } }) : brand.emoji);
}
function Personnalisation({ orgPath }) {
    const [d, setD] = useState(readBrand);
    const [msg, setMsg] = useState("");
    const [days, setDays] = useState(REMIND_DAYS);
    const [code, setCode] = useState(PHONE_CODE);
    const input = "px-3 py-2 rounded-lg border border-stone-300 text-sm w-full";
    const upd = (patch) => { const n = { ...d, ...patch }; setD(n); applyBrand(n); setMsg(""); };
    useEffect(() => () => applyBrand(readBrand()), []);
    const pickLogo = (e) => {
        const f = e.target.files && e.target.files[0];
        e.target.value = "";
        if (!f)
            return;
        if (!/^image\//.test(f.type)) {
            window.alert("Choisissez une image (PNG ou JPG).");
            return;
        }
        const img = new Image(), url = URL.createObjectURL(f);
        img.onload = () => {
            const c = document.createElement("canvas");
            c.width = c.height = 160;
            const sq = Math.min(img.width, img.height);
            c.getContext("2d").drawImage(img, (img.width - sq) / 2, (img.height - sq) / 2, sq, sq, 0, 0, 160, 160);
            URL.revokeObjectURL(url);
            upd({ logo: c.toDataURL("image/png") });
        };
        img.onerror = () => { URL.revokeObjectURL(url); window.alert("Image illisible."); };
        img.src = url;
    };
    const save = () => {
        const b = { ...d, name: d.name.trim() || DEFAULT_BRAND.name, tagline: d.tagline.trim(), emoji: d.emoji.trim() };
        setD(b);
        saveBrand(b);
        db.doc(orgPath).update({ brand: b, remindDays: Number(days), phoneCode: code.replace(/\D/g, "").slice(0, 4) }).catch((e) => window.alert("Action refusée : " + e.message));
        setMsg(navigator.onLine ? "Enregistré pour toute l’église." : "Enregistré sur cet appareil ; envoi aux autres appareils au retour d’internet.");
    };
    return (React.createElement("div", { className: "space-y-5 max-w-2xl" },
        React.createElement("div", null,
            React.createElement("h2", { className: "text-2xl text-stone-900" }, "Personnalisation"),
            React.createElement("p", { className: "text-stone-500 text-sm mt-1" }, "Nom, logo et couleurs de l\u2019application pour toute l\u2019\u00E9glise.")),
        React.createElement("div", { className: "bg-indigo-950 rounded-2xl p-5 flex items-center gap-3" },
            React.createElement(BrandMark, { brand: d, size: 52 }),
            React.createElement("div", null,
                React.createElement("p", { className: "text-xl text-amber-50 leading-tight" }, d.name || DEFAULT_BRAND.name),
                React.createElement("p", { className: "text-xs text-indigo-300 italic mt-1" }, d.tagline))),
        React.createElement(Card, { className: "p-5 space-y-4" },
            React.createElement("label", { className: "block" },
                React.createElement("span", { className: "text-sm text-stone-600" }, "Nom de l\u2019application"),
                React.createElement("input", { className: input, maxLength: 30, value: d.name, onChange: (e) => upd({ name: e.target.value }) })),
            React.createElement("label", { className: "block" },
                React.createElement("span", { className: "text-sm text-stone-600" }, "Phrase d\u2019accroche (\u00E9cran de connexion)"),
                React.createElement("input", { className: input, maxLength: 120, value: d.tagline, onChange: (e) => upd({ tagline: e.target.value }) })),
            React.createElement("div", { className: "grid grid-cols-3 gap-3 items-end" },
                React.createElement("label", { className: "block" },
                    React.createElement("span", { className: "text-sm text-stone-600" }, "Symbole"),
                    React.createElement("input", { className: input + " text-center text-xl", placeholder: "Logo par d\u00E9faut", maxLength: 8, value: d.emoji, onChange: (e) => upd({ emoji: e.target.value }) })),
                React.createElement("div", { className: "col-span-2 flex items-center gap-2 flex-wrap" },
                    React.createElement("label", { className: "px-3 py-2 rounded-lg border border-stone-300 text-sm cursor-pointer hover:bg-stone-50" },
                        "\uD83D\uDDBC\uFE0F Choisir un logo",
                        React.createElement("input", { type: "file", accept: "image/*", className: "hidden", onChange: pickLogo })),
                    d.logo && React.createElement("button", { onClick: () => upd({ logo: "" }), className: "text-sm text-stone-500 hover:text-rose-600" }, "Retirer"))),
            React.createElement("p", { className: "text-xs text-stone-400" }, "Un logo remplace le symbole. Il est recadr\u00E9 en carr\u00E9.")),
        React.createElement(Card, { className: "p-5 space-y-4" },
            React.createElement("label", { className: "block" },
                React.createElement("span", { className: "text-sm text-stone-600" }, "Rappel automatique de suivi"),
                React.createElement("select", { className: input, value: days, onChange: (e) => { setDays(Number(e.target.value)); setMsg(""); } },
                    React.createElement("option", { value: 0 }, "Aucun (seulement les dates choisies)"),
                    [3, 5, 7, 10, 14, 21, 30].map((n) => React.createElement("option", { key: n, value: n },
                        "Apr\u00E8s ",
                        n,
                        " jours sans nouvelle note")))),
            React.createElement("label", { className: "block" },
                React.createElement("span", { className: "text-sm text-stone-600" }, "Indicatif t\u00E9l\u00E9phonique du pays (pour WhatsApp)"),
                React.createElement("input", { className: input, inputMode: "numeric", maxLength: 4, placeholder: "Ex. 242", value: code, onChange: (e) => { setCode(e.target.value.replace(/\D/g, "")); setMsg(""); } })),
            React.createElement("p", { className: "text-xs text-stone-400" }, "Sans indicatif, le bouton WhatsApp ne fonctionne que pour les num\u00E9ros saisis avec \u00AB + \u00BB (ex. +242\u2026). Avec l'indicatif, un num\u00E9ro local (06\u2026) est compl\u00E9t\u00E9 automatiquement.")),
        React.createElement(Card, { className: "p-5" },
            React.createElement("p", { className: "text-sm text-stone-600 mb-3" }, "Couleurs"),
            React.createElement("div", { className: "grid grid-cols-2 gap-3" }, Object.entries(BRAND_THEMES).map(([k, t]) => (React.createElement("button", { key: k, onClick: () => upd({ theme: k }), className: `flex items-center gap-3 p-3 rounded-xl border text-left text-sm ${d.theme === k ? "border-amber-500 ring-2 ring-amber-500" : "border-stone-200"}` },
                React.createElement("span", { className: "flex" },
                    React.createElement("span", { className: "w-6 h-6 rounded-full border border-white", style: { background: t.p[4] } }),
                    React.createElement("span", { className: "w-6 h-6 rounded-full -ml-2 border border-white", style: { background: t.a[4] } })),
                React.createElement("span", { className: "text-stone-800" }, t.label)))))),
        React.createElement("div", { className: "flex gap-3 flex-wrap items-center" },
            React.createElement("button", { onClick: save, className: "bg-amber-500 text-stone-900 px-5 py-2.5 rounded-xl text-sm font-medium hover:bg-amber-600" }, "Enregistrer"),
            React.createElement("button", { onClick: () => upd({ ...DEFAULT_BRAND }), className: "text-sm text-stone-500 hover:text-stone-800" }, "R\u00E9tablir les valeurs d\u2019origine")),
        msg && React.createElement("p", { className: "text-sm text-emerald-700" }, msg)));
}
function useLocalStore(key, seed) {
    const [data, setData] = useState(() => {
        try {
            const raw = localStorage.getItem(key);
            return raw ? JSON.parse(raw) : seed;
        }
        catch (e) {
            return seed;
        }
    });
    useEffect(() => {
        try {
            localStorage.setItem(key, JSON.stringify(data));
        }
        catch (e) { }
    }, [data, key]);
    return [data, setData];
}
const ICONS = {
    home: '<path d="M3 11l9-8 9 8v9a1 1 0 0 1-1 1h-5v-6H9v6H4a1 1 0 0 1-1-1z"/>',
    users: '<circle cx="9" cy="8" r="3.5"/><path d="M2.5 20c0-3.6 2.9-6 6.5-6s6.5 2.4 6.5 6M16 4.5a3.5 3.5 0 0 1 0 7M18 14.5c2 .6 3.5 2.4 3.5 5.5"/>',
    book: '<path d="M4 5a2 2 0 0 1 2-2h13v16H6a2 2 0 0 0-2 2zM4 19V5M8 7h7"/>',
    more: '<circle cx="5" cy="12" r="1.5"/><circle cx="12" cy="12" r="1.5"/><circle cx="19" cy="12" r="1.5"/>',
    bell: '<path d="M6 16V11a6 6 0 0 1 12 0v5l2 2H4zM10 21h4"/>',
    phone: '<path d="M5 4h4l2 5-2.5 1.5a11 11 0 0 0 5 5L15 13l5 2v4a2 2 0 0 1-2 2A16 16 0 0 1 3 6a2 2 0 0 1 2-2z"/>',
    chat: '<path d="M4 5h16v11H9l-5 4z"/>',
    search: '<circle cx="11" cy="11" r="6.5"/><path d="M16 16l5 5"/>',
    check: '<path d="M4 12l5 5L20 6"/>',
    x: '<path d="M6 6l12 12M18 6L6 18"/>',
    plus: '<path d="M12 5v14M5 12h14"/>',
    trash: '<path d="M4 7h16M9 7V4h6v3M6 7l1 13h10l1-13"/>',
    pencil: '<path d="M4 20l1-4L16 5l3 3L8 19zM14 7l3 3"/>',
    calendar: '<rect x="4" y="5" width="16" height="15" rx="2"/><path d="M4 10h16M9 3v4M15 3v4"/>',
    clock: '<circle cx="12" cy="12" r="8.5"/><path d="M12 7v5l3 2"/>',
    hand: '<path d="M7 11V5a1.5 1.5 0 0 1 3 0v5m0-1V4a1.5 1.5 0 0 1 3 0v6m0-4a1.5 1.5 0 0 1 3 0v6m0-2a1.5 1.5 0 0 1 3 0v5a7 7 0 0 1-7 7h-1a6 6 0 0 1-5-3l-3-5a1.5 1.5 0 0 1 2.5-1.6L7 14"/>',
    chev: '<path d="M9 6l6 6-6 6"/>',
};
function Ico({ n, size = 22, cls = "" }) {
    return React.createElement("svg", { className: "m-ico " + cls, width: size, height: size, viewBox: "0 0 24 24", fill: "none", stroke: "currentColor", strokeWidth: "1.8", strokeLinecap: "round", strokeLinejoin: "round", "aria-hidden": "true", dangerouslySetInnerHTML: { __html: ICONS[n] || "" } });
}
const STAGE_STYLE = { seme: ["#6B6652", "#F1EEE4", "#B8B3A3"], enracine: ["#2B4FA3", "#E8EEFB", "#7A8AD0"], croissance: ["#17734F", "#E3F4EB", "#3FA57C"], fruit: ["#8A560A", "#FFF1C9", "#E8A317"] };
function StageBadge({ stage }) {
    const s = STAGES.find((x) => x.key === stage) || STAGES[0];
    const st = STAGE_STYLE[s.key] || STAGE_STYLE.seme;
    return React.createElement("span", { className: "inline-flex items-center rounded-full px-2.5 py-0.5 text-xs font-semibold", style: { color: st[0], background: st[1] } }, s.label);
}
const AVATAR_TONES = ["bg-sky-600", "bg-violet-500", "bg-emerald-600", "bg-amber-600", "bg-rose-500", "bg-indigo-700"];
function Avatar({ name, size = 44 }) {
    let h = 0;
    for (const ch of String(name || ""))
        h = (h * 31 + ch.charCodeAt(0)) % 997;
    const ini = String(name || "?").trim().split(/\s+/).slice(0, 2).map((w) => w.charAt(0).toUpperCase()).join("");
    return React.createElement("div", { className: "rounded-full font-bold flex items-center justify-center shrink-0", style: { width: size, height: size, fontSize: size * 0.36, background: "var(--p950, #14183A)", color: "var(--a400, #F7BC3A)", fontFamily: "var(--m-serif)" } }, ini);
}
function GrowthStepper({ stage, onChange, editable }) {
    const idx = STAGES.findIndex((s) => s.key === stage);
    return (React.createElement("div", { className: "flex items-center w-full" }, STAGES.map((s, i) => (React.createElement(React.Fragment, { key: s.key },
        React.createElement("button", { disabled: !editable, onClick: () => onChange && onChange(s.key), className: `flex flex-col items-center gap-1 ${editable ? "cursor-pointer" : "cursor-default"}` },
            React.createElement("div", { className: `w-9 h-9 rounded-full flex items-center justify-center text-base ${i < idx ? "bg-emerald-500 text-white" : i === idx ? s.color + " text-white ring-4 ring-amber-100" : "bg-stone-200 text-stone-400"}` }, i < idx ? "✓" : s.emoji),
            React.createElement("span", { className: `text-[11px] font-medium ${i <= idx ? "text-stone-800" : "text-stone-400"}` }, s.label)),
        i < STAGES.length - 1 && React.createElement("div", { className: `flex-1 h-0.5 mx-1 mb-4 ${i < idx ? "bg-emerald-400" : "bg-stone-200"}` }))))));
}
function Card({ children, className = "", style }) {
    return React.createElement("div", { className: `m-card ${className}`, style: style }, children);
}
function KPI({ label, value, sub, emoji, accent }) {
    const accents = { amber: "bg-amber-50", emerald: "bg-emerald-50", indigo: "bg-indigo-50", rose: "bg-rose-50" };
    return (React.createElement(Card, { className: "p-5 flex items-start justify-between" },
        React.createElement("div", null,
            React.createElement("p", { className: "text-xs uppercase tracking-wide text-stone-500 font-medium" }, label),
            React.createElement("p", { className: "text-3xl font-semibold text-stone-900 mt-1" }, value),
            sub && React.createElement("p", { className: "text-xs text-stone-500 mt-1" }, sub)),
        React.createElement("div", { className: `p-2.5 rounded-xl text-xl ${accents[accent]}` }, emoji)));
}
function DonutChart({ segments }) {
    const total = segments.reduce((a, s) => a + s.value, 0) || 1;
    let acc = 0;
    const stops = segments.map((s) => {
        const start = (acc / total) * 360;
        acc += s.value;
        const end = (acc / total) * 360;
        return `${s.color} ${start}deg ${end}deg`;
    }).join(", ");
    return (React.createElement("div", { className: "flex items-center gap-6 flex-wrap justify-center" },
        React.createElement("div", { className: "w-40 h-40 rounded-full", style: { background: total ? `conic-gradient(${stops})` : "#e7e5e4" } },
            React.createElement("div", { className: "w-24 h-24 bg-white rounded-full m-8 flex items-center justify-center text-sm text-stone-500" },
                total,
                " \u00E2mes")),
        React.createElement("div", { className: "space-y-1" }, segments.map((s) => (React.createElement("div", { key: s.name, className: "flex items-center gap-2 text-xs text-stone-600" },
            React.createElement("span", { className: "w-2.5 h-2.5 rounded-full", style: { background: s.color } }),
            " ",
            s.name,
            " (",
            s.value,
            ")"))))));
}
function BarRow({ label, value, max, color = "var(--p900)" }) {
    return (React.createElement("div", { className: "flex items-center gap-3 mb-2" },
        React.createElement("span", { className: "w-24 text-xs text-stone-600 shrink-0" }, label),
        React.createElement("div", { className: "flex-1 h-2 bg-stone-100 rounded-full overflow-hidden" },
            React.createElement("div", { className: "h-full rounded-full", style: { width: `${max ? (value / max) * 100 : 0}%`, background: color } })),
        React.createElement("span", { className: "w-6 text-xs text-stone-500 text-right" }, value)));
}
const firebaseConfig = {
    apiKey: "AIzaSyBvkWfaDs39p8bN1hVTDE4vvBzfdxOS1Og",
    authDomain: "mission365-a6f64.firebaseapp.com",
    projectId: "mission365-a6f64",
    storageBucket: "mission365-a6f64.firebasestorage.app",
    messagingSenderId: "803691251498",
    appId: "1:803691251498:web:17dcd730c3baf60c684053",
};
firebase.initializeApp(firebaseConfig);
const auth = firebase.auth();
const db = firebase.firestore();
try {
    db.settings({ cacheSizeBytes: firebase.firestore.CACHE_SIZE_UNLIMITED, merge: true });
    db.enablePersistence({ synchronizeTabs: true }).catch(() => { });
}
catch (e) { }
const stable = (v) => v && typeof v === "object"
    ? (Array.isArray(v) ? "[" + v.map(stable).join(",") + "]" : "{" + Object.keys(v).filter((k) => v[k] !== undefined).sort().map((k) => JSON.stringify(k) + ":" + stable(v[k])).join(",") + "}")
    : JSON.stringify(v);
function useCollection(name, order, w) {
    const [data, setData] = useState([]);
    const [loaded, setLoaded] = useState(false);
    const ref = React.useRef([]);
    useEffect(() => !name ? undefined : (w ? db.collection(name).where(w[0], "==", w[1]) : db.collection(name)).onSnapshot((snap) => {
        const arr = snap.docs.map((d) => ({ ...d.data(), id: d.id }));
        arr.sort((a, b) => order === "asc" ? (a._ts || 0) - (b._ts || 0) : (b._ts || 0) - (a._ts || 0));
        ref.current = arr;
        setData(arr);
        setLoaded(true);
    }, (e) => console.warn(name, e.code)), [name, w ? w[1] : null]);
    const write = (next) => {
        const prevMap = new Map(ref.current.map((x) => [x.id, x]));
        const ops = [];
        next.forEach((x, i) => {
            const old = prevMap.get(x.id);
            prevMap.delete(x.id);
            const doc = { ...x, _ts: x._ts || (old && old._ts) || Date.now() + i };
            if (!old || stable(old) !== stable(doc)) {
                const { id, ...body } = doc;
                ops.push((b) => b.set(db.collection(name).doc(x.id), JSON.parse(JSON.stringify(body))));
            }
        });
        prevMap.forEach((_, id) => ops.push((b) => b.delete(db.collection(name).doc(id))));
        const commits = [];
        for (let i = 0; i < ops.length; i += 400) {
            const b = db.batch();
            ops.slice(i, i + 400).forEach((f) => f(b));
            commits.push(b.commit());
        }
        return Promise.all(commits).then(() => ({ ok: true })).catch((e) => { window.alert("Action refusée : " + e.message); return { ok: false, error: e }; });
    };
    return [data, write, loaded];
}
function useProgress(uid) {
    const [done, setDone] = useState({});
    useEffect(() => db.collection("progress").doc(uid).onSnapshot((d) => setDone(d.exists ? d.data().done || {} : {}), () => { }), [uid]);
    const write = (next) => { setDone(next); db.collection("progress").doc(uid).set({ done: next }).catch(() => { }); };
    return [done, write];
}
const CODE_CH = "ABCDEFGHJKMNPQRSTUVWXYZ23456789";
const makeCode = () => Array.from({ length: 6 }, () => CODE_CH[Math.floor(Math.random() * CODE_CH.length)]).join("");
async function createPlatform(uid, name, email) {
    const b = db.batch();
    b.set(db.collection("meta").doc("bootstrap"), { by: uid });
    b.set(db.collection("users").doc(uid), { name, email, role: "platform_admin", _ts: Date.now() });
    try {
        await b.commit();
        return true;
    }
    catch (e) {
        return false;
    }
}
async function requestChurch(uid, name, email, church, city, phone) {
    await db.collection("users").doc(uid).set({ name, email, role: "en_attente", requestType: "church", churchName: church, city, phone: phone || "", _ts: Date.now() });
    notify({ kind: "church_request", group: "platform", title: "Nouvelle demande d’église", body: church + (city ? " · " + city : "") });
}
async function approveChurch(req) {
    const orgId = req.id + "o", asmId = req.id + "a", code = makeCode(), now = Date.now();
    const b = db.batch();
    b.set(db.collection("orgs").doc(orgId), { name: req.churchName, city: req.city || "", _ts: now });
    b.set(db.doc(`orgs/${orgId}/assemblies/${asmId}`), { name: "Assemblée principale", city: req.city || "", code, stats: { total: 0 }, _ts: now });
    b.set(db.collection("joinCodes").doc(code), { orgId, asmId });
    SEED_COURSES.forEach((c, i) => { const { id, ...body } = c; b.set(db.doc(`orgs/${orgId}/courses/${id}`), { ...body, _ts: now + i }); });
    b.update(db.collection("users").doc(req.id), { role: "org_admin", orgId, asmId });
    await b.commit();
    notify({ kind: "church_decision", to: req.id, title: "Votre église est ouverte ✅", body: "L’espace « " + req.churchName + " » est prêt. Connectez-vous pour commencer." });
}
async function createChurchWithCode(uid, name, email, church, city, phone, rawCode) {
    const code = rawCode.replace(/\s/g, "").toUpperCase(), orgId = uid + "o", asmId = uid + "a", jc = makeCode(), now = Date.now();
    const b = db.batch();
    b.update(db.collection("churchCodes").doc(code), { used: true, usedBy: uid, usedAt: now });
    b.set(db.collection("orgs").doc(orgId), { name: church, city, _ts: now });
    b.set(db.doc(`orgs/${orgId}/assemblies/${asmId}`), { name: "Assemblée principale", city, code: jc, stats: { total: 0 }, _ts: now });
    b.set(db.collection("joinCodes").doc(jc), { orgId, asmId });
    SEED_COURSES.forEach((c, i) => { const { id, ...body } = c; b.set(db.doc(`orgs/${orgId}/courses/${id}`), { ...body, _ts: now + i }); });
    b.set(db.collection("users").doc(uid), { name, email, role: "org_admin", requestType: "church", churchName: church, city, phone: phone || "", churchCode: code, orgId, asmId, _ts: now });
    await b.commit();
}
async function deleteChurch(o) {
    const token = await auth.currentUser.getIdToken();
    for (let i = 0; i < 60; i++) {
        let r;
        try {
            r = await fetch(API_BASE + "/.netlify/functions/delete-church", { method: "POST", headers: { "Content-Type": "application/json", Authorization: "Bearer " + token }, body: JSON.stringify({ orgId: o.id, confirm: "SUPPRIMER" }) });
        }
        catch (e) {
            throw new Error("Serveur injoignable : vérifiez la connexion.");
        }
        if (r.status === 404 || r.status === 501)
            throw new Error("La suppression sécurisée n’est pas activée sur le serveur (fonctions Netlify + variable FIREBASE_SERVICE_ACCOUNT : voir le guide).");
        if (r.status === 403)
            throw new Error("Réservé à l’administrateur de la plateforme.");
        if (!r.ok)
            throw new Error("Erreur du serveur (" + r.status + "). Relancez la suppression : elle reprend où elle s’est arrêtée.");
        if ((await r.json()).done)
            return;
    }
    throw new Error("Suppression interrompue : relancez-la, elle reprend où elle s’est arrêtée.");
}
const makeChurchCode = () => makeCode() + makeCode().slice(0, 2);
const rejectChurch = async (req) => {
    await db.collection("users").doc(req.id).update({ role: "bloque" });
    notify({ kind: "church_decision", to: req.id, title: "Demande d’église non acceptée", body: "Contactez l’administration de la plateforme pour plus d’informations." });
};
const removeRequest = (req) => db.collection("users").doc(req.id).delete();
async function joinProfile(uid, name, email, code) {
    const snap = await db.collection("joinCodes").doc(code).get();
    if (!snap.exists)
        throw { code: "app/bad-code" };
    const j = snap.data();
    const nb = (name || "Une personne").slice(0, 60) + " souhaite rejoindre votre assemblée.";
    notify({ kind: "join_request", group: "org:" + j.orgId, title: "Nouvelle demande d’accès", body: nb });
    notify({ kind: "join_request", group: "adm:" + j.asmId, title: "Nouvelle demande d’accès", body: nb });
}
let VAPID_PUBLIC = "";
async function vapidKey() {
    if (VAPID_PUBLIC)
        return VAPID_PUBLIC;
    try {
        const r = await fetch(API_BASE + "/.netlify/functions/push");
        if (r.ok)
            VAPID_PUBLIC = (await r.json()).key || "";
    }
    catch (e) { }
    return VAPID_PUBLIC;
}
const PUSH_OK = !NATIVE && "serviceWorker" in navigator && "PushManager" in window && "Notification" in window && location.protocol.startsWith("http");
function notify(n) {
    try {
        const me = auth.currentUser;
        if (!me || n.to === me.uid)
            return;
        const id = uid() + uid() + uid();
        const d = { kind: n.kind, title: n.title, body: n.body || "", from: me.uid, at: Date.now(), ...(n.to ? { to: n.to } : { group: n.group }) };
        db.collection("notifs").doc(id).set(d).then(async () => {
            if (NATIVE && !API_BASE)
                return;
            const token = await me.getIdToken();
            for (let i = 0; i < 20; i++) {
                const r = await fetch(API_BASE + "/.netlify/functions/push", { method: "POST", headers: { "Content-Type": "application/json", Authorization: "Bearer " + token }, body: JSON.stringify({ id }) });
                if (!r.ok || (await r.json()).done !== false)
                    break;
            }
        }).catch(() => { });
    }
    catch (e) { }
}
const b64u = (x) => { const r = atob((x + "=".repeat((4 - x.length % 4) % 4)).replace(/-/g, "+").replace(/_/g, "/")); return Uint8Array.from(r, (c) => c.charCodeAt(0)); };
async function enablePush(userId, ask) {
    if (!PUSH_OK || !(await vapidKey()))
        return "off";
    if (Notification.permission === "default" && ask)
        await Notification.requestPermission();
    if (Notification.permission !== "granted")
        return Notification.permission;
    const reg = await navigator.serviceWorker.ready;
    let sub = await reg.pushManager.getSubscription();
    if (!sub)
        sub = await reg.pushManager.subscribe({ userVisibleOnly: true, applicationServerKey: b64u(VAPID_PUBLIC) });
    await db.collection("pushSubs").doc(userId).set({ subs: firebase.firestore.FieldValue.arrayUnion(JSON.stringify(sub.toJSON())), _ts: Date.now() }, { merge: true });
    return "granted";
}
function useNotifs(u) {
    const [maps, setMaps] = useState({});
    const [seen, setSeen] = useState(() => { try {
        return Number(localStorage.getItem("m365_nseen_" + u.uid)) || 0;
    }
    catch (e) {
        return 0;
    } });
    const keys = [["to", u.uid]];
    if (u.role === "platform_admin")
        keys.push(["group", "platform"]);
    if (u.role === "org_admin" && u.orgId)
        keys.push(["group", "org:" + u.orgId]);
    if (u.role === "asm_admin" && u.asmId)
        keys.push(["group", "adm:" + u.asmId]);
    const sig = keys.map((k) => k.join("=")).join("|");
    useEffect(() => {
        const offs = keys.map(([f, v]) => db.collection("notifs").where(f, "==", v).onSnapshot((snap) => setMaps((m) => ({ ...m, [f + "=" + v]: snap.docs.map((d) => ({ ...d.data(), id: d.id })) })), () => { }));
        return () => offs.forEach((o) => o());
    }, [sig]);
    const all = Object.values(maps).flat().filter((n) => n.from !== u.uid).sort((a, b) => b.at - a.at);
    useEffect(() => { const old = Date.now() - 30 * 864e5; all.filter((n) => n.at < old).forEach((n) => db.collection("notifs").doc(n.id).delete().catch(() => { })); }, [all.length]);
    const [etat, setEtat] = useState({});
    const ref = db.collection("notifState").doc(u.uid);
    useEffect(() => ref.onSnapshot((d) => setEtat(d.data() || {}), () => { }), [u.uid]);
    const ajouter = (champ, ids) => ids.length && ref.set({ [champ]: firebase.firestore.FieldValue.arrayUnion(...ids) }, { merge: true }).catch(() => { });
    const lues = new Set(etat.lues || []), effacees = new Set(etat.effacees || []);
    const items = all.filter((x) => !effacees.has(x.id)).map((x) => ({ ...x, lue: lues.has(x.id) }));
    const nonLues = items.filter((x) => !x.lue);
    return { items, nonLues, unread: nonLues.length, lire: (ids) => ajouter("lues", ids), effacer: (ids) => ajouter("effacees", ids) };
}
const ago = (t) => { const m = Math.max(0, Math.round((Date.now() - t) / 60000)); return m < 1 ? "à l’instant" : m < 60 ? m + " min" : m < 1440 ? Math.round(m / 60) + " h" : Math.round(m / 1440) + " j"; };
function memberNotifs(u, patch, asmName, roleLabel) {
    const out = [];
    if (patch.role && patch.role !== u.role) {
        const t = u.role === "en_attente" && patch.role === "nouveau_converti" ? ["Demande acceptée ✅", "Votre accès à l’assemblée a été approuvé. Vous pouvez vous connecter."]
            : patch.role === "bloque" ? ["Accès refusé", "Votre accès n’a pas été accordé. Contactez votre responsable."]
                : patch.role === "en_attente" ? ["Compte remis en attente", "Votre accès doit être validé à nouveau par votre responsable."]
                    : ["Rôle mis à jour", "Votre rôle est maintenant : " + roleLabel(patch.role) + "."];
        out.push({ kind: "member_update", to: u.id, title: t[0], body: t[1] });
    }
    if (patch.asmId && patch.asmId !== u.asmId) {
        out.push({ kind: "member_update", to: u.id, title: "Assemblée modifiée", body: "Vous êtes maintenant dans l’assemblée « " + asmName(patch.asmId) + " »." });
        out.push({ kind: "member_moved", group: "adm:" + patch.asmId, title: "Nouveau membre dans votre assemblée", body: (u.name || "Une personne").slice(0, 60) + " a rejoint votre assemblée." });
    }
    return out;
}
function transferNotifs(oldUid, newUid) {
    const out = [];
    if (!newUid || newUid === oldUid)
        return out;
    out.push({ kind: "transfer", to: newUid, title: "Fiche de suivi confiée", body: "Un administrateur vous a confié une personne à accompagner." });
    if (oldUid)
        out.push({ kind: "transfer", to: oldUid, title: "Fiche de suivi retirée", body: "Une personne que vous accompagniez a été confiée à un autre évangélisateur." });
    return out;
}
const KIND_MENU = { join_request: "utilisateurs", member_moved: "utilisateurs", transfer: "suivi", parcours: "formation", message: "canaux", church_request: "demandes" };
const KIND_ICON = { parcours: "🌱", member_moved: "👥", church_request: "⛪", church_decision: "⛪", join_request: "🙋", member_update: "🔑", transfer: "🤝" };
function PushToggle({ userId }) {
    const [st, setSt] = useState(PUSH_OK ? Notification.permission : "off");
    const [ready, setReady] = useState(false);
    useEffect(() => { if (!PUSH_OK)
        return; vapidKey().then((k) => { setReady(!!k); if (k && st === "granted")
        enablePush(userId, false).catch(() => { }); }); }, []);
    if (NATIVE || !PUSH_OK || !ready)
        return null;
    if (IOS && !navigator.standalone)
        return React.createElement("p", { className: "text-xs text-stone-500 px-4 py-3 bg-stone-50" }, "Sur iPhone : installez d\u2019abord l\u2019application sur l\u2019\u00E9cran d\u2019accueil (Partager \u2192 Sur l\u2019\u00E9cran d\u2019accueil) pour recevoir les notifications.");
    if (st === "granted")
        return React.createElement("p", { className: "text-xs text-emerald-700 px-4 py-3 bg-stone-50" }, "\u2713 Notifications activ\u00E9es sur cet appareil");
    if (st === "denied")
        return React.createElement("p", { className: "text-xs text-stone-500 px-4 py-3 bg-stone-50" }, "Notifications bloqu\u00E9es. Autorisez-les dans les r\u00E9glages de l\u2019appareil ou du navigateur.");
    return React.createElement("button", { onClick: async () => { try {
            setSt(await enablePush(userId, true));
        }
        catch (e) {
            setSt(Notification.permission);
        } }, className: "w-full text-sm text-amber-700 font-medium px-4 py-3 bg-stone-50 text-left" }, "\uD83D\uDD14 Activer les notifications sur cet appareil");
}
function NotifLigne({ x, onOpen, onDelete }) {
    return (React.createElement("div", { className: "flex items-start" },
        React.createElement("button", { onClick: () => onOpen(x), className: "flex-1 min-w-0 text-left px-4 py-3 flex gap-3" },
            React.createElement("span", { className: "text-xl" }, KIND_ICON[x.kind] || "🔔"),
            React.createElement("span", { className: "flex-1 min-w-0" },
                React.createElement("span", { className: "block text-sm text-stone-800" + (x.lue ? "" : " font-semibold") }, x.title),
                x.body && React.createElement("span", { className: "block text-xs text-stone-500" }, x.body),
                React.createElement("span", { className: "block text-xs text-stone-400" }, ago(x.at)))),
        onDelete && React.createElement("button", { onClick: () => onDelete(x), "aria-label": "Supprimer", className: "px-3 py-3 text-stone-400" }, "\uD83D\uDDD1\uFE0F")));
}
function NotifPage({ n, onOpen }) {
    return (React.createElement("div", { className: "space-y-3" },
        React.createElement("h2", { className: "text-2xl text-stone-900" }, "Notifications"),
        n.items.length > 0 && React.createElement("div", { className: "flex gap-4 text-sm" },
            React.createElement("button", { onClick: () => n.lire(n.nonLues.map((x) => x.id)), className: "text-amber-700 font-medium" }, "Tout marquer comme lu"),
            React.createElement("button", { onClick: () => window.confirm("Supprimer toutes vos notifications ?") && n.effacer(n.items.map((x) => x.id)), className: "text-rose-600 font-medium" }, "Tout supprimer")),
        React.createElement(Card, { className: "divide-y divide-stone-100" }, n.items.length === 0 ? React.createElement("p", { className: "p-4 text-sm text-stone-400" }, "Aucune notification.") : n.items.map((x) => React.createElement(NotifLigne, { key: x.id, x: x, onOpen: onOpen, onDelete: (y) => n.effacer([y.id]) })))));
}
function NotifBell({ n, userId, pending = 0, onGo, onOpen, onAll }) {
    const [open, setOpen] = useState(false);
    const [tout, setTout] = useState(false);
    const badge = n.unread || pending;
    const ouvrir = (x) => { setOpen(false); setTout(false); onOpen(x); };
    return (React.createElement("div", { className: "relative" },
        React.createElement("button", { onClick: () => setOpen(!open), title: "Notifications", "aria-label": "Notifications", className: "m-iconbtn" },
            React.createElement(Ico, { n: "bell", size: 22 }),
            badge > 0 && React.createElement("span", { className: "m-badge" }, badge)),
        open && (React.createElement(React.Fragment, null,
            React.createElement("div", { className: "fixed inset-0 z-40", onClick: () => setOpen(false) }),
            React.createElement("div", { className: "fixed z-50 left-2 right-2 top-14 sm:left-auto sm:w-96 bg-white text-stone-800 rounded-2xl shadow-xl border border-stone-200 overflow-hidden" },
                React.createElement("div", { className: "px-4 py-3 border-b border-stone-100 flex items-center" },
                    React.createElement("p", { className: "font-medium flex-1" }, "Nouvelles notifications"),
                    React.createElement("button", { onClick: () => setOpen(false), className: "text-stone-400 px-1", "aria-label": "Fermer" }, "\u2715")),
                pending > 0 && onGo && React.createElement("button", { onClick: () => { setOpen(false); onGo("utilisateurs"); }, className: "w-full text-left px-4 py-3 text-sm bg-amber-50 text-amber-800 font-medium border-b border-amber-100" },
                    "\u23F3 ",
                    pending,
                    " demande",
                    pending > 1 ? "s" : "",
                    " \u00E0 valider \u2192"),
                React.createElement("div", { className: "max-h-[55vh] overflow-y-auto divide-y divide-stone-100" }, n.nonLues.length === 0 ? React.createElement("p", { className: "px-4 py-6 text-sm text-stone-500 text-center" }, "Rien de nouveau.") : n.nonLues.map((x) => React.createElement(NotifLigne, { key: x.id, x: x, onOpen: ouvrir }))),
                React.createElement("button", { onClick: () => { setOpen(false); onAll ? onAll() : setTout(true); }, className: "w-full py-3 text-sm text-amber-700 font-medium border-t border-stone-100" }, "Voir toutes les notifications"),
                React.createElement("div", { className: "border-t border-stone-100" },
                    React.createElement(PushToggle, { userId: userId }))))),
        tout && React.createElement("div", { className: "fixed inset-0 z-50 overflow-y-auto bg-stone-50 text-stone-800 p-4" },
            React.createElement("button", { onClick: () => setTout(false), className: "text-sm text-amber-700 mb-3" }, "\u2190 Retour"),
            React.createElement(NotifPage, { n: n, onOpen: ouvrir }))));
}
function Intro({ onDone }) {
    useEffect(() => {
        const h = (e) => { if (e.data === "mission365-intro-done")
            onDone(); };
        window.addEventListener("message", h);
        return () => window.removeEventListener("message", h);
    }, []);
    return React.createElement("iframe", { title: "Pr\u00E9sentation de Mission 365", srcDoc: window.INTRO_HTML, style: { position: "fixed", inset: 0, width: "100%", height: "100%", border: 0, zIndex: 50, background: "#1e1b4b" } });
}
function Splash() {
    const [slow, setSlow] = useState(false);
    useEffect(() => { const x = setTimeout(() => setSlow(true), 7000); return () => clearTimeout(x); }, []);
    return React.createElement("div", { className: "min-h-screen bg-indigo-950 flex flex-col items-center justify-center text-amber-50 gap-3 p-6 text-center" },
        React.createElement("p", null, "Chargement\u2026"),
        slow && React.createElement("p", { className: "text-sm text-indigo-300 max-w-xs" }, "Toujours en attente. Si vous n\u2019avez pas internet, connectez-vous au moins une fois avec une connexion pour pouvoir ensuite travailler hors-ligne."));
}
function Login({ onIntro }) {
    const brand = useBrand();
    const [mode, setMode] = useState("in");
    const [f, setF] = useState({ name: "", email: "", pwd: "", code: "", church: "", city: "", phone: "", ref: "", churchCode: "" });
    const [err, setErr] = useState("");
    const [info, setInfo] = useState("");
    const [busy, setBusy] = useState(false);
    const [showPwd, setShowPwd] = useState(false);
    const set = (k) => (e) => setF({ ...f, [k]: e.target.value });
    const t = (k) => f[k].trim();
    const msg = (e) => ({
        "auth/invalid-credential": "E-mail ou mot de passe incorrect.",
        "auth/invalid-email": "Adresse e-mail invalide.",
        "auth/email-already-in-use": "Un compte existe déjà avec cet e-mail.",
        "auth/weak-password": "Mot de passe trop court (6 caractères minimum).",
        "auth/network-request-failed": "Pas de connexion internet.",
        "auth/too-many-requests": "Trop d’essais. Réessayez plus tard.",
        "auth/unauthorized-domain": "Ce site n’est pas autorisé dans Firebase (Authentication > Paramètres > Domaines autorisés).",
        "app/bad-code": "Code d’invitation introuvable. Demandez-le à l’administrateur de votre assemblée.",
        "permission-denied": "Inscription refusée par le serveur.",
        "app/bad-church-code": "Code de création invalide ou déjà utilisé. Demandez un nouveau code à l’administrateur de la plateforme.",
        "app/church-exists": "La plateforme est déjà installée. Utilisez « Demander une église » ou « Rejoindre ».",
    }[e.code] || "Erreur : " + (e.code || e.message));
    const submit = async () => {
        setErr("");
        setInfo("");
        if (mode === "join" && (!t("name") || !t("code"))) {
            setErr("Entrez votre nom et le code d’invitation.");
            return;
        }
        if (mode === "church" && !(t("name") && t("church") && t("city"))) {
            setErr("Remplissez tous les champs.");
            return;
        }
        if (mode === "platform" && !t("name")) {
            setErr("Entrez votre nom.");
            return;
        }
        setBusy(true);
        try {
            if (mode === "in")
                await auth.signInWithEmailAndPassword(t("email"), f.pwd);
            else {
                const c = await auth.createUserWithEmailAndPassword(t("email"), f.pwd);
                const u = c.user.uid;
                try {
                    if (mode === "join")
                        await joinProfile(u, t("name"), t("email"), t("code").toUpperCase());
                    else if (mode === "platform") {
                        if (!(await createPlatform(u, t("name"), t("email"))))
                            throw { code: "app/church-exists" };
                    }
                    else if (mode === "church" && t("churchCode")) {
                        try {
                            await createChurchWithCode(u, t("name"), t("email"), t("church"), t("city"), t("phone"), t("churchCode"));
                        }
                        catch (e2) {
                            throw { code: "app/bad-church-code" };
                        }
                    }
                    else
                        await requestChurch(u, t("name"), t("email"), t("church"), t("city"), t("phone"));
                }
                catch (e) {
                    await c.user.delete().catch(() => { });
                    throw e;
                }
            }
        }
        catch (e) {
            setErr(msg(e));
        }
        setBusy(false);
    };
    const reset = async () => {
        setErr("");
        setInfo("");
        if (!t("email")) {
            setErr("Entrez d’abord votre e-mail.");
            return;
        }
        try {
            await auth.sendPasswordResetEmail(t("email"));
            setInfo("Un e-mail de réinitialisation vous a été envoyé.");
        }
        catch (e) {
            setErr(msg(e));
        }
    };
    const inp = "m-input mt-1 mb-3";
    const lab = "text-xs font-medium text-stone-500 uppercase tracking-wide";
    const field = (k, label, ph, type) => React.createElement("div", { key: k },
        React.createElement("label", { className: lab }, label),
        React.createElement("input", { type: type || "text", value: f[k], onChange: set(k), placeholder: ph, className: inp }));
    const tab = (k, l) => React.createElement("button", { key: k, onClick: () => { setMode(k); setErr(""); setInfo(""); }, className: mode === k ? "on" : "" }, l);
    return (React.createElement("div", { className: "min-h-screen", style: { background: "var(--m-bg)" } },
        React.createElement("div", { style: { background: "var(--p950)", color: "#fff", padding: "56px 24px 100px", textAlign: "center" } },
            React.createElement("div", { className: "flex justify-center mb-3" },
                React.createElement(BrandMark, { brand: brand, size: 64 })),
            React.createElement("h1", { style: { fontSize: 34, lineHeight: 1.05, color: "#fff" } }, brand.name),
            brand.tagline && React.createElement("p", { style: { opacity: .75, fontSize: 15, marginTop: 10 } }, brand.tagline)),
        React.createElement("div", { className: "w-full max-w-md mx-auto px-5 pb-10", style: { marginTop: -64 } },
            React.createElement(Card, { className: "p-6" },
                React.createElement("div", { className: "m-seg mb-4" },
                    tab("in", "Connexion"),
                    tab("join", "Rejoindre"),
                    tab("church", "Demander une église")),
                mode === "join" && React.createElement("p", { className: "text-xs text-stone-500 mb-3" }, "Entrez le code que vous a donn\u00E9 l\u2019administrateur de votre assembl\u00E9e. Votre compte sera activ\u00E9 apr\u00E8s son approbation."),
                mode === "church" && React.createElement("p", { className: "text-xs text-stone-500 mb-3" }, "Avec un code de cr\u00E9ation, votre \u00E9glise s\u2019ouvre tout de suite. Sans code, l\u2019administration de la plateforme valide votre demande, puis vous devenez Super administrateur de votre \u00E9glise."),
                mode === "platform" && React.createElement("p", { className: "text-xs text-stone-500 mb-3" }, "Premi\u00E8re installation uniquement : ce compte devient Administrateur de la plateforme et valide les \u00E9glises. Cette \u00E9tape n\u2019est possible qu\u2019une fois."),
                mode !== "in" && field("name", mode === "church" ? "Votre nom et fonction" : "Votre nom", mode === "church" ? "Ex. Pasteur Jean K." : "Ex. Aide Nkounkou"),
                mode === "join" && field("code", "Code d’invitation", "Ex. K7M2QX"),
                mode === "church" && React.createElement(React.Fragment, null,
                    field("church", "Nom de l’église ou communauté", ""),
                    field("city", "Ville", ""),
                    field("phone", "Téléphone (facultatif)", ""),
                    field("churchCode", "Code de création (facultatif)", "Ex. 7KQ2M9XA")),
                field("email", "E-mail", "vous@exemple.com", "email"),
                React.createElement("label", { className: lab }, "Mot de passe"),
                React.createElement("div", { className: "relative" },
                    React.createElement("input", { type: showPwd ? "text" : "password", value: f.pwd, onChange: set("pwd"), onKeyDown: (e) => e.key === "Enter" && submit(), className: inp + " pr-12", autoComplete: mode === "in" ? "current-password" : "new-password" }),
                    React.createElement("button", { type: "button", onPointerDown: (e) => e.preventDefault(), onClick: () => setShowPwd((v) => !v), "aria-label": showPwd ? "Masquer le mot de passe" : "Afficher le mot de passe", className: "absolute right-1 top-1 h-[46px] w-11 flex items-center justify-center text-lg" }, showPwd ? "🙈" : "👁️")),
                err && React.createElement("p", { className: "text-sm text-rose-600 mb-3" }, err),
                info && React.createElement("p", { className: "text-sm text-emerald-700 mb-3" }, info),
                React.createElement("button", { disabled: busy || !t("email") || !f.pwd, onClick: submit, className: "m-btn gold w-full" }, busy ? "Patientez…" : mode === "in" ? "Se connecter" : mode === "join" ? "Rejoindre mon assemblée" : mode === "platform" ? "Installer la plateforme" : t("churchCode") ? "Ouvrir mon église" : "Envoyer la demande"),
                mode === "in" && React.createElement("button", { onClick: reset, className: "w-full mt-3 text-sm text-stone-500" }, "Mot de passe oubli\u00E9 ?"),
                mode !== "platform" && React.createElement("button", { onClick: () => { setMode("platform"); setErr(""); setInfo(""); }, className: "w-full mt-2 text-xs text-stone-400" }, "Premi\u00E8re installation de la plateforme")),
            React.createElement("button", { onClick: onIntro, className: "w-full mt-5 text-sm text-stone-500" }, "Revoir la pr\u00E9sentation"))));
}
function Pending({ role, church, uid: userId }) {
    const txt = role === "bloque" ? ["⛔", "Accès refusé", "Votre demande n’a pas été acceptée. Contactez votre responsable."]
        : role === "gone" ? ["🗑️", "Église supprimée", "L’espace de votre église n’existe plus. Contactez l’administrateur de la plateforme."]
            : role === "norg" ? ["🔗", "Compte non rattaché", "Ce compte n’est lié à aucune église. Contactez l’administrateur de la plateforme."]
                : church ? ["⏳", "Demande d’église en cours d’examen", "L’administration de la plateforme va vérifier votre demande et vous contacter. Votre espace sera ouvert après validation."]
                    : ["⏳", "Compte en attente d’approbation", "L’administrateur de votre assemblée doit valider votre compte avant que vous puissiez accéder à l’application."];
    return (React.createElement("div", { className: "min-h-screen bg-stone-50 flex items-center justify-center p-6" },
        React.createElement(Card, { className: "p-6 w-full max-w-md space-y-3 text-center" },
            React.createElement("div", { className: "text-3xl" }, txt[0]),
            React.createElement("p", { className: "text-stone-800 font-medium" }, txt[1]),
            React.createElement("p", { className: "text-sm text-stone-500" }, txt[2]),
            role === "en_attente" && userId && React.createElement("div", { className: "rounded-xl overflow-hidden border border-stone-100" },
                React.createElement(PushToggle, { userId: userId })),
            React.createElement("button", { onClick: () => auth.signOut(), className: "w-full text-sm text-amber-700 font-medium pt-2" }, "Se d\u00E9connecter"))));
}
function Incomplete({ fbUser }) {
    const [wait, setWait] = useState(true);
    const [name, setName] = useState("");
    const [code, setCode] = useState("");
    const [err, setErr] = useState("");
    useEffect(() => { const x = setTimeout(() => setWait(false), 2500); return () => clearTimeout(x); }, []);
    if (wait)
        return React.createElement(Splash, null);
    const go = async () => { setErr(""); try {
        await joinProfile(fbUser.uid, name.trim(), fbUser.email, code.trim().toUpperCase());
    }
    catch (e) {
        setErr("Code introuvable ou refusé.");
    } };
    return (React.createElement("div", { className: "min-h-screen bg-stone-50 flex items-center justify-center p-6" },
        React.createElement(Card, { className: "p-6 w-full max-w-md space-y-3" },
            React.createElement("p", { className: "text-stone-800" }, "Votre profil n\u2019est pas termin\u00E9. Entrez votre nom et le code d\u2019invitation de votre assembl\u00E9e."),
            React.createElement("input", { value: name, onChange: (e) => setName(e.target.value), placeholder: "Votre nom", className: "w-full px-3 py-2.5 rounded-lg border border-stone-300" }),
            React.createElement("input", { value: code, onChange: (e) => setCode(e.target.value), placeholder: "Code d\u2019invitation", className: "w-full px-3 py-2.5 rounded-lg border border-stone-300" }),
            err && React.createElement("p", { className: "text-sm text-rose-600" }, err),
            React.createElement("button", { disabled: !name.trim() || !code.trim(), onClick: go, className: "w-full bg-stone-50 disabled:bg-stone-300 text-amber-50 py-3 rounded-xl font-medium" }, "Terminer"),
            React.createElement("button", { onClick: () => auth.signOut(), className: "w-full text-sm text-stone-500" }, "Se d\u00E9connecter"))));
}
function StatCard({ icon, tone, label, value, sub }) {
    return (React.createElement("div", { className: "m-card p-4 flex items-center gap-3" },
        React.createElement("div", { className: "w-11 h-11 rounded-xl flex items-center justify-center shrink-0", style: { background: tone[0], color: tone[1] } },
            React.createElement(Ico, { n: icon, size: 22 })),
        React.createElement("div", { className: "min-w-0" },
            React.createElement("p", { className: "text-xs text-stone-500" }, label),
            React.createElement("p", { className: "text-2xl font-semibold leading-tight", style: { fontFamily: "var(--m-serif)" } }, value),
            sub)));
}
function Ring({ value, goal }) {
    const r = 46, c = 2 * Math.PI * r, p = Math.min(1, value / goal);
    return (React.createElement("svg", { width: "112", height: "112", viewBox: "0 0 112 112", role: "img", "aria-label": `${value} âmes sur ${goal}`, className: "shrink-0" },
        React.createElement("circle", { cx: "56", cy: "56", r: r, fill: "none", stroke: "rgba(255,255,255,.18)", strokeWidth: "10" }),
        React.createElement("circle", { cx: "56", cy: "56", r: r, fill: "none", strokeWidth: "10", strokeLinecap: "round", strokeDasharray: `${c * p} ${c}`, transform: "rotate(-90 56 56)", style: { stroke: "var(--a400)" } }),
        React.createElement("text", { x: "56", y: "58", textAnchor: "middle", fontSize: "30", fontWeight: "700", fill: "#fff", style: { fontFamily: "var(--m-serif)" } }, value),
        React.createElement("text", { x: "56", y: "76", textAnchor: "middle", fontSize: "11", fill: "rgba(255,255,255,.7)" },
            "sur ",
            goal)));
}
function ActivityChart({ cur, prev, labels }) {
    const [sel, setSel] = useState(null);
    const W = 320, H = 150, L = 22, R = 10, T = 14, B = 24, n = cur.length;
    const top = Math.max(2, Math.ceil(Math.max(...cur, ...prev) / 2) * 2);
    const x = (i) => L + (i * (W - L - R)) / (n - 1), y = (v) => T + (1 - v / top) * (H - T - B);
    const line = (a) => a.map((v, i) => { if (!i)
        return `M${x(0)},${y(v)}`; const cx = (x(i - 1) + x(i)) / 2; return `C${cx},${y(a[i - 1])} ${cx},${y(v)} ${x(i)},${y(v)}`; }).join(" ");
    const k = sel == null ? n - 1 : sel, step = (W - L - R) / (n - 1);
    return (React.createElement("div", null,
        React.createElement("svg", { viewBox: `0 0 ${W} ${H}`, width: "100%", role: "img", "aria-label": `Nouveaux contacts par jour sur ${n} jours : ${cur.join(", ")}. Semaine précédente : ${prev.join(", ")}.` },
            [0, top / 2, top].map((t) => React.createElement("g", { key: t },
                React.createElement("line", { x1: L, x2: W - R, y1: y(t), y2: y(t), stroke: "#e7e5e4", strokeWidth: "1" }),
                React.createElement("text", { x: L - 6, y: y(t) + 4, textAnchor: "end", fontSize: "10", fill: "#a8a29e" }, t))),
            React.createElement("path", { d: line(prev), fill: "none", stroke: "#c4bfb8", strokeWidth: "1.5", strokeLinecap: "round" }),
            React.createElement("path", { d: `${line(cur)} L${x(n - 1)},${y(0)} L${x(0)},${y(0)} Z`, style: { fill: "var(--p900)" }, fillOpacity: ".1" }),
            React.createElement("path", { d: line(cur), fill: "none", strokeWidth: "2", strokeLinecap: "round", strokeLinejoin: "round", style: { stroke: "var(--p900)" } }),
            React.createElement("circle", { cx: x(k), cy: y(cur[k]), r: "5", strokeWidth: "2", stroke: "#fff", style: { fill: "var(--p900)" } }),
            labels.map((l, i) => React.createElement("text", { key: i, x: x(i), y: H - 6, textAnchor: "middle", fontSize: "10", fill: i === k ? "#44403c" : "#a8a29e" }, l)),
            cur.map((_, i) => React.createElement("rect", { key: i, x: x(i) - step / 2, y: "0", width: step, height: H, fill: "transparent", onPointerDown: () => setSel(i), onPointerEnter: () => setSel(i) }))),
        React.createElement("p", { className: "text-xs text-stone-500 mt-1", "aria-live": "polite" },
            React.createElement("b", { className: "text-stone-800" }, labels[k]),
            " : ",
            cur[k],
            " nouveau(x) contact(s) \u00B7 semaine pr\u00E9c\u00E9dente : ",
            prev[k])));
}
function Dashboard({ user, contacts, prayers, events, onGo }) {
    const { list: ZONES } = React.useContext(ZonesCtx);
    const colorMap = { seme: "#a8a29e", enracine: "#f59e0b", croissance: "#10b981", fruit: "#b45309" };
    const byStage = STAGES.map((s) => ({ name: s.label, value: contacts.filter((c) => c.stage === s.key).length, color: colorMap[s.key] }));
    const byZone = ZONES.map((z) => ({ zone: z, value: contacts.filter((c) => c.zone === z).length })).filter((z) => z.value > 0);
    const maxZone = Math.max(1, ...byZone.map((z) => z.value));
    const answered = prayers.filter((p) => p.status === "exaucé").length;
    const showContacts = user.role !== "nouveau_converti";
    const days = Array.from({ length: 14 }, (_, i) => { const d = new Date(); d.setDate(d.getDate() - (13 - i)); return d.toISOString().slice(0, 10); });
    const counts = days.map((d) => contacts.filter((c) => c.date === d).length);
    const week = counts.slice(7), maxDay = Math.max(1, ...week);
    const sumWeek = week.reduce((a, b) => a + b, 0), sumPrev = counts.slice(0, 7).reduce((a, b) => a + b, 0);
    const delta = sumPrev > 0 ? Math.round(((sumWeek - sumPrev) / sumPrev) * 100) : null;
    const upcoming = events.filter((e) => e.date >= today());
    const next = [...upcoming].sort((a, b) => a.date.localeCompare(b.date))[0];
    const fmt = (d) => new Date(d + "T12:00:00").toLocaleDateString("fr-FR", { weekday: "short", day: "numeric", month: "short" });
    const dueCount = showContacts ? contacts.filter(followDue).length : 0;
    const zs = [...byZone].sort((a, b) => b.value - a.value), restZ = zs.slice(3).reduce((a, z) => a + z.value, 0);
    const zoneRows = restZ > 0 ? [...zs.slice(0, 3), { zone: "Autres", value: restZ }] : zs.slice(0, 3);
    const maxRow = Math.max(1, ...zoneRows.map((z) => z.value));
    const wdays = days.slice(7).map((d) => new Date(d + "T12:00:00").toLocaleDateString("fr-FR", { weekday: "short" }).replace(".", ""));
    const goal = 365, pct = Math.min(100, Math.round((contacts.length / goal) * 100));
    return (React.createElement("div", { className: "space-y-5" },
        React.createElement("div", null,
            React.createElement("p", { className: "text-sm text-stone-500" },
                "Bonjour, ",
                user.name.split(" ")[0]),
            React.createElement("h2", { className: "text-[28px] leading-tight" },
                "Une mission",
                React.createElement("br", { className: "sm:hidden" }),
                " chaque jour"),
            React.createElement("p", { className: "text-xs italic text-stone-500 mt-2" }, "\u00AB Allez, faites de toutes les nations des disciples\u2026 \u00BB \u2014 Matthieu 28.19")),
        dueCount > 0 && (React.createElement("button", { onClick: () => onGo && onGo(user.role === "evangelisateur" ? "evangelisation" : "suivi"), className: "w-full flex items-center gap-3 text-left rounded-2xl border border-amber-300 bg-amber-50 px-4 py-3" },
            React.createElement("span", { className: "text-2xl", "aria-hidden": "true" }, "\u23F0"),
            React.createElement("span", { className: "flex-1" },
                React.createElement("b", { className: "block text-amber-900 text-[15px]" }, dueCount === 1 ? "1 personne à recontacter" : `${dueCount} personnes à recontacter`),
                React.createElement("span", { className: "text-xs text-amber-800" }, "Elles attendent de vos nouvelles")),
            React.createElement("span", { className: "text-amber-700 text-xl" }, "\u203A"))),
        showContacts && (React.createElement("section", { className: "m-hero" },
            React.createElement("div", { className: "flex items-center gap-4" },
                React.createElement(Ring, { value: contacts.length, goal: goal }),
                React.createElement("div", { className: "min-w-0" },
                    React.createElement("p", { className: "text-[13px] opacity-75" }, "\u00C2mes accompagn\u00E9es cette ann\u00E9e"),
                    React.createElement("p", { className: "mt-1", style: { fontFamily: "var(--m-serif)", fontWeight: 700, fontSize: 24, lineHeight: 1.1 } },
                        pct,
                        " % de l'objectif"),
                    React.createElement("p", { className: "text-xs opacity-75 mt-1.5" },
                        "+",
                        sumWeek,
                        " cette semaine"))),
            React.createElement("div", { className: "m-segbar my-4" }, STAGES.map((st) => { const n = contacts.filter((c) => c.stage === st.key).length; return n > 0 ? React.createElement("div", { key: st.key, style: { flex: n, background: STAGE_STYLE[st.key][2] } }) : null; })),
            React.createElement("div", { className: "grid grid-cols-2 gap-x-5 gap-y-2" }, STAGES.map((st) => React.createElement("div", { key: st.key, className: "flex items-center gap-2 text-xs opacity-90" },
                React.createElement("span", { className: "w-2 h-2 rounded-full", style: { background: STAGE_STYLE[st.key][2] } }),
                st.label,
                React.createElement("b", { className: "ml-auto font-semibold" }, contacts.filter((c) => c.stage === st.key).length)))))),
        showContacts && (React.createElement(Card, { className: "p-5" },
            React.createElement("div", { className: "flex items-baseline justify-between gap-2 mb-1" },
                React.createElement("h3", { className: "text-lg text-stone-900" }, "Nouveaux contacts"),
                delta !== null && React.createElement("span", { className: `text-xs font-medium ${delta >= 0 ? "text-emerald-600" : "text-rose-600"}` },
                    delta >= 0 ? "↑" : "↓",
                    " ",
                    Math.abs(delta),
                    " % vs semaine pass\u00E9e")),
            React.createElement("div", { className: "flex gap-4 text-xs text-stone-500 mb-2" },
                React.createElement("span", { className: "inline-flex items-center gap-1" },
                    React.createElement("span", { className: "w-2.5 h-2.5 rounded-sm", style: { background: "var(--p900)" } }),
                    "7 derniers jours"),
                React.createElement("span", { className: "inline-flex items-center gap-1" },
                    React.createElement("span", { className: "w-2.5 h-2.5 rounded-sm", style: { background: "#c4bfb8" } }),
                    "7 jours d'avant")),
            React.createElement(ActivityChart, { cur: week, prev: counts.slice(0, 7), labels: wdays }))),
        showContacts && zoneRows.length > 0 && (React.createElement(Card, { className: "p-5" },
            React.createElement("h3", { className: "text-lg text-stone-900 mb-4" }, "Par quartier"),
            zoneRows.map((z) => React.createElement(BarRow, { key: z.zone, label: z.zone, value: z.value, max: maxRow, color: "var(--p900)" })))),
        React.createElement("div", { className: "grid grid-cols-2 gap-3" },
            showContacts && React.createElement(StatCard, { icon: "book", tone: ["#EEF1FA", "#1C2A66"], label: "Discipolat", value: contacts.filter((c) => c.stage !== "seme").length }),
            React.createElement(StatCard, { icon: "chat", tone: ["#FDE7EC", "#9F1239"], label: "Pri\u00E8res exauc\u00E9es", value: answered, sub: React.createElement("p", { className: "text-xs text-stone-400" },
                    "sur ",
                    prayers.length) })),
        React.createElement(Card, { className: "p-5" },
            React.createElement("h3", { className: "text-lg text-stone-900 mb-3" }, "Prochaine activit\u00E9"),
            next ? (React.createElement("button", { onClick: () => onGo && onGo("evenements"), className: "w-full flex items-center gap-3 text-left" },
                React.createElement("div", { className: "w-11 h-11 rounded-xl bg-orange-100 flex items-center justify-center text-xl" }, "\uD83D\uDCC5"),
                React.createElement("div", { className: "flex-1 min-w-0" },
                    React.createElement("p", { className: "font-medium text-stone-800 truncate" }, next.title),
                    React.createElement("p", { className: "text-xs text-stone-500" },
                        fmt(next.date),
                        next.place ? " · " + next.place : "")),
                React.createElement("span", { className: "text-stone-400 text-xl" }, "\u203A"))) : React.createElement("p", { className: "text-sm text-stone-400" }, "Aucun \u00E9v\u00E9nement \u00E0 venir."))));
}
function downloadFile(name, content, type) {
    if (NATIVE) {
        nativeShare(name, type.includes("csv") ? "\ufeff" + content : content).catch(() => window.alert("Impossible d’enregistrer le fichier."));
        return;
    }
    const blob = new Blob([content], { type: type + ";charset=utf-8" });
    const file = new File([blob], name, { type });
    if (IOS && navigator.canShare && navigator.canShare({ files: [file] })) {
        navigator.share({ files: [file] }).catch(() => { });
        return;
    }
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = name;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}
function waNumber(phone) {
    const n = String(phone || "").replace(/[^\d+]/g, "");
    if (n.startsWith("+"))
        return n.slice(1);
    if (n.startsWith("00"))
        return n.slice(2);
    return PHONE_CODE ? PHONE_CODE + n.replace(/^0+/, "") : n;
}
const SEXES = { homme: "Homme", femme: "Femme" };
const FAMILY = { celibataire: "Célibataire", marie: "Marié(e)", veuf: "Veuf(ve)", separe: "Divorcé(e) / séparé(e)" };
const YN = { oui: "Oui", non: "Non" };
const COURSE = { oui: "Oui", non: "Non", plus_tard: "À proposer plus tard" };
const DETAIL_KEYS = ["birthYear", "sex", "family", "job", "baptized", "originChurch", "prayerTopic", "whatsapp", "email", "address", "wantsCourse"];
const stripDetails = (c) => { const o = { ...c }; DETAIL_KEYS.forEach((k) => delete o[k]); return o; };
function detailsError(v) {
    const y = String(v.birthYear || "").trim();
    if (y && !(/^\d{4}$/.test(y) && +y >= 1900 && +y <= new Date().getFullYear()))
        return "Année de naissance invalide (4 chiffres, ex. 1990).";
    const em = String(v.email || "").trim();
    if (em && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em))
        return "Adresse e-mail invalide.";
    return "";
}
function cleanDetails(v) {
    const o = {}, t = (k, n) => { const x = String(v[k] || "").trim().slice(0, n); if (x)
        o[k] = x; };
    if (/^\d{4}$/.test(String(v.birthYear || "").trim()))
        o.birthYear = parseInt(v.birthYear, 10);
    if (SEXES[v.sex])
        o.sex = v.sex;
    if (FAMILY[v.family])
        o.family = v.family;
    if (YN[v.baptized])
        o.baptized = v.baptized;
    if (COURSE[v.wantsCourse])
        o.wantsCourse = v.wantsCourse;
    t("job", 60);
    t("originChurch", 80);
    t("prayerTopic", 300);
    t("whatsapp", 30);
    t("email", 100);
    t("address", 120);
    return o;
}
function DetailsFields({ v, set }) {
    const inp = "px-3 py-2 rounded-lg border border-stone-300 text-sm w-full";
    const f = (k) => { var _a; return ({ value: (_a = v[k]) !== null && _a !== void 0 ? _a : "", onChange: (e) => set({ ...v, [k]: e.target.value }) }); };
    const sel = (k, map, ph) => React.createElement("select", { className: inp, ...f(k) },
        React.createElement("option", { value: "" }, ph),
        Object.entries(map).map(([a, b]) => React.createElement("option", { key: a, value: a }, b)));
    const head = (t) => React.createElement("p", { className: "sm:col-span-2 text-xs uppercase tracking-wide text-stone-500 font-medium mt-2" }, t);
    return (React.createElement("div", { className: "grid sm:grid-cols-2 gap-3" },
        head("Identité"),
        React.createElement("input", { className: inp, inputMode: "numeric", maxLength: 4, placeholder: "Ann\u00E9e de naissance (ex. 1990)", ...f("birthYear") }),
        sel("sex", SEXES, "Sexe"),
        sel("family", FAMILY, "Situation familiale"),
        React.createElement("input", { className: inp, maxLength: 60, placeholder: "Profession", ...f("job") }),
        head("Spirituel"),
        sel("baptized", YN, "Baptisé(e) ?"),
        React.createElement("input", { className: inp, maxLength: 80, placeholder: "\u00C9glise d'origine", ...f("originChurch") }),
        React.createElement("textarea", { className: `${inp} sm:col-span-2`, rows: 2, maxLength: 300, placeholder: "Sujet de pri\u00E8re (notez seulement ce que la personne accepte de partager)", ...f("prayerTopic") }),
        head("Contact"),
        React.createElement("input", { className: inp, inputMode: "tel", maxLength: 30, placeholder: "WhatsApp (si diff\u00E9rent du t\u00E9l\u00E9phone)", ...f("whatsapp") }),
        React.createElement("input", { className: inp, type: "email", maxLength: 100, placeholder: "E-mail", ...f("email") }),
        React.createElement("input", { className: `${inp} sm:col-span-2`, maxLength: 120, placeholder: "Adresse ou rep\u00E8re", ...f("address") }),
        head("Affermissement"),
        React.createElement("div", { className: "sm:col-span-2" }, sel("wantsCourse", COURSE, "Souhaite suivre les cours d'affermissement ?"))));
}
function ContactInfo({ c }) {
    const age = c.birthYear ? new Date().getFullYear() - c.birthYear : null;
    const rows = [
        ["Naissance", c.birthYear ? `${c.birthYear} (${age} ans environ)` : ""], ["Sexe", SEXES[c.sex]], ["Situation familiale", FAMILY[c.family]], ["Profession", c.job],
        ["Baptisé(e)", YN[c.baptized]], ["Église d'origine", c.originChurch], ["Sujet de prière", c.prayerTopic],
        ["WhatsApp", c.whatsapp], ["E-mail", c.email], ["Adresse", c.address], ["Cours d'affermissement", COURSE[c.wantsCourse]],
    ].filter((r) => r[1]);
    if (!rows.length)
        return null;
    return React.createElement("div", { className: "mt-3 rounded-xl bg-stone-50 p-3 text-sm space-y-1" }, rows.map(([l, x]) => React.createElement("p", { key: l },
        React.createElement("span", { className: "text-stone-500" },
            l,
            " : "),
        React.createElement("span", { className: "text-stone-800" }, x))));
}
function ContactEditor({ c, onSave, onClose }) {
    const { list: ZONES } = React.useContext(ZonesCtx);
    const [b, setB] = useState({ name: c.name || "", phone: c.phone || "", zone: c.zone || ZONES[0] });
    const [v, setV] = useState(() => Object.fromEntries(DETAIL_KEYS.map((k) => { var _a; return [k, (_a = c[k]) !== null && _a !== void 0 ? _a : ""]; })));
    const [err, setErr] = useState("");
    const inp = "px-3 py-2 rounded-lg border border-stone-300 text-sm w-full";
    const save = () => {
        if (!b.name.trim()) {
            setErr("Le nom est obligatoire.");
            return;
        }
        const e = detailsError(v);
        if (e) {
            setErr(e);
            return;
        }
        onSave({ name: b.name.trim(), phone: b.phone.trim(), zone: b.zone }, cleanDetails(v));
    };
    return (React.createElement("div", { className: "fixed inset-0 z-50 bg-black/40 flex items-end sm:items-center justify-center sm:p-4", role: "dialog", "aria-modal": "true", "aria-label": "Modifier la fiche", onClick: onClose },
        React.createElement("div", { className: "bg-white w-full sm:max-w-lg rounded-t-2xl sm:rounded-2xl max-h-[92vh] overflow-y-auto p-5 space-y-3", onClick: (e) => e.stopPropagation() },
            React.createElement("h3", { className: "text-lg text-stone-900" },
                "Fiche de ",
                c.name),
            React.createElement("input", { className: inp, placeholder: "Nom complet", value: b.name, onChange: (e) => setB({ ...b, name: e.target.value }) }),
            React.createElement("div", { className: "grid grid-cols-2 gap-3" },
                React.createElement("input", { className: inp, inputMode: "tel", placeholder: "T\u00E9l\u00E9phone", value: b.phone, onChange: (e) => setB({ ...b, phone: e.target.value }) }),
                React.createElement("select", { className: inp, value: b.zone, onChange: (e) => setB({ ...b, zone: e.target.value }) }, [...new Set([...ZONES, b.zone])].map((z) => React.createElement("option", { key: z }, z)))),
            React.createElement(DetailsFields, { v: v, set: setV }),
            err && React.createElement("p", { className: "text-sm text-rose-600", role: "alert" }, err),
            React.createElement("div", { className: "flex gap-2 pt-1" },
                React.createElement("button", { onClick: save, className: "flex-1 bg-amber-500 text-white rounded-lg py-2.5 font-medium hover:bg-amber-600" }, "Enregistrer"),
                React.createElement("button", { onClick: onClose, className: "px-4 rounded-lg border border-stone-300 text-stone-600" }, "Annuler")))));
}
function ContactActions({ phone, wa: waPhone }) {
    const n = String(phone || "").replace(/[^\d+]/g, "");
    const hasTel = n.replace("+", "").length >= 5;
    const wa = waNumber(waPhone || phone);
    if (!hasTel && wa.length < 8)
        return null;
    return (React.createElement("span", { className: "inline-flex gap-2" },
        hasTel && React.createElement("a", { href: "tel:" + n, "aria-label": "Appeler", title: "Appeler", className: "m-act call" },
            React.createElement(Ico, { n: "phone", size: 20 })),
        hasTel && React.createElement("a", { href: "sms:" + n, "aria-label": "Envoyer un SMS", title: "Envoyer un SMS", className: "m-act sms" },
            React.createElement(Ico, { n: "chat", size: 20 })),
        wa.length >= 8 && React.createElement("a", { href: "https://wa.me/" + wa, target: "_blank", rel: "noopener noreferrer", "aria-label": "\u00C9crire sur WhatsApp", title: "\u00C9crire sur WhatsApp", className: "m-act wa" },
            React.createElement("svg", { viewBox: "0 0 24 24", width: "20", height: "20", fill: "none", stroke: "currentColor", strokeWidth: "1.8", strokeLinecap: "round", strokeLinejoin: "round" },
                React.createElement("path", { d: "M3 21l1.6-4.7A9 9 0 1 1 8 19.5L3 21z" }),
                React.createElement("path", { d: "M9 9.2c.3 2.6 2.7 5 5.6 5.6l1.1-1.2-2-1-.8.7a4 4 0 0 1-2-2l.7-.8-1-2L9 9.2z" })))));
}
function Evangelisation({ contacts, setContacts, user }) {
    const { list: ZONES, add: addZone } = React.useContext(ZonesCtx);
    const [query, setQuery] = useState("");
    const [showForm, setShowForm] = useState(false);
    const lastZone = (() => { try {
        const z = localStorage.getItem("m365_last_zone");
        return z && ZONES.includes(z) ? z : ZONES[0];
    }
    catch (e) {
        return ZONES[0];
    } })();
    const [form, setForm] = useState({ name: "", phone: "", zone: lastZone });
    const mine = user.role === "evangelisateur" ? contacts.filter((c) => c.assignedTo === user.name) : contacts;
    const [stageFilter, setStageFilter] = useState("all");
    const [remindOpen, setRemindOpen] = useState(null);
    const [editing, setEditing] = useState(null);
    const [det, setDet] = useState({});
    const [showDet, setShowDet] = useState(false);
    const filtered = mine.filter((c) => (c.name.toLowerCase().includes(query.toLowerCase()) || c.zone.toLowerCase().includes(query.toLowerCase())) && (stageFilter === "all" || c.stage === stageFilter));
    const addContact = (another) => {
        if (!form.name.trim())
            return;
        const derr = detailsError(det);
        if (derr) {
            window.alert(derr);
            return;
        }
        const digits = String(form.phone || "").replace(/\D/g, "");
        const twin = digits.length >= 6 && contacts.find((c) => String(c.phone || "").replace(/\D/g, "") === digits);
        if (twin && !window.confirm(`Ce numéro est déjà enregistré pour ${twin.name}. Enregistrer quand même ?`))
            return;
        setContacts([{ id: uid(), name: form.name.trim(), phone: form.phone, zone: form.zone, stage: "seme", assignedTo: user.name, assignedUid: user.uid, createdBy: user.uid, date: new Date().toISOString().slice(0, 10), notes: [], ...cleanDetails(det) }, ...contacts]);
        try {
            localStorage.setItem("m365_last_zone", form.zone);
        }
        catch (e) { }
        setForm({ name: "", phone: "", zone: form.zone });
        setDet({});
        setShowDet(another === true && showDet);
        if (another !== true)
            setShowForm(false);
    };
    const markDone = (c) => setContacts(contacts.map((x) => { if (x.id !== c.id)
        return x; const { remindAt, ...rest } = x; return { ...rest, notes: [...(x.notes || []), { t: "Recontacté(e)", by: user.name, at: Date.now() }] }; }));
    const setRemindFor = (c, v) => setContacts(contacts.map((x) => { if (x.id !== c.id)
        return x; const { remindAt, ...rest } = x; return /^\d{4}-\d{2}-\d{2}$/.test(v) ? { ...rest, remindAt: v } : rest; }));
    const removeContact = (c) => { if (window.confirm(`Supprimer ${c.name} ?`))
        setContacts(contacts.filter((x) => x.id !== c.id)); };
    const saveEdit = (basic, details) => { setContacts(contacts.map((x) => x.id === editing.id ? { ...stripDetails(x), ...basic, ...details } : x)); setEditing(null); };
    const exportCsv = () => {
        const esc = (v) => `"${String(v !== null && v !== void 0 ? v : "").replace(/"/g, '""')}"`;
        const rows = [["Nom", "Téléphone", "Secteur", "Étape", "Responsable", "Date", "Année de naissance", "Sexe", "Situation familiale", "Profession", "Baptisé", "Église d'origine", "Sujet de prière", "WhatsApp", "E-mail", "Adresse", "Cours d'affermissement"], ...mine.map((c) => [c.name, c.phone, c.zone, (STAGES.find((x) => x.key === c.stage) || {}).label, c.assignedTo, c.date, c.birthYear, SEXES[c.sex], FAMILY[c.family], c.job, YN[c.baptized], c.originChurch, c.prayerTopic, c.whatsapp, c.email, c.address, COURSE[c.wantsCourse]])];
        if (NATIVE) {
            nativeShare("contacts-mission365.csv", "\ufeff" + rows.map((r) => r.map(esc).join(";")).join("\n")).catch(() => window.alert("Impossible d’enregistrer le fichier."));
            return;
        }
        const blob = new Blob(["\ufeff" + rows.map((r) => r.map(esc).join(";")).join("\n")], { type: "text/csv;charset=utf-8" });
        const file = new File([blob], "contacts-mission365.csv", { type: "text/csv" });
        if (IOS && navigator.canShare && navigator.canShare({ files: [file] })) {
            navigator.share({ files: [file] }).catch(() => { });
            return;
        }
        const a = document.createElement("a");
        a.href = URL.createObjectURL(blob);
        a.download = "contacts-mission365.csv";
        a.click();
        URL.revokeObjectURL(a.href);
    };
    return (React.createElement("div", { className: "space-y-5" },
        React.createElement("div", { className: "flex items-center justify-between flex-wrap gap-3" },
            React.createElement("div", null,
                React.createElement("h2", { className: "text-2xl text-stone-900" }, "\u00C9vang\u00E9lisation"),
                React.createElement("p", { className: "text-stone-500 text-sm mt-1" }, "Personnes rencontr\u00E9es sur le terrain.")),
            React.createElement("div", { className: "flex gap-2" },
                React.createElement("button", { onClick: exportCsv, className: "px-4 py-2.5 rounded-xl text-sm font-medium border border-stone-300 text-stone-700 hover:bg-stone-100" }, "Exporter CSV"),
                React.createElement("button", { onClick: () => setShowForm((v) => !v), className: "flex items-center gap-2 bg-indigo-950 text-amber-50 px-4 py-2.5 rounded-xl text-sm font-medium hover:bg-indigo-900" }, "+ Nouveau contact"))),
        showForm && (React.createElement(Card, { className: "p-5 grid sm:grid-cols-4 gap-3" },
            React.createElement("input", { autoFocus: true, placeholder: "Nom complet", value: form.name, onChange: (e) => setForm({ ...form, name: e.target.value }), className: "px-3 py-2 rounded-lg border border-stone-300 sm:col-span-2" }),
            React.createElement("input", { placeholder: "T\u00E9l\u00E9phone", value: form.phone, onChange: (e) => setForm({ ...form, phone: e.target.value }), className: "px-3 py-2 rounded-lg border border-stone-300" }),
            React.createElement("div", { className: "flex gap-2" },
                React.createElement("select", { value: form.zone, onChange: (e) => setForm({ ...form, zone: e.target.value }), className: "px-3 py-2 rounded-lg border border-stone-300 flex-1 min-w-0" }, ZONES.map((z) => React.createElement("option", { key: z }, z))),
                React.createElement("button", { type: "button", title: "Ajouter un quartier", onClick: () => { const n = window.prompt("Nom du nouveau quartier :"); if (!n)
                        return; const z = addZone(n); if (z)
                        setForm((f) => ({ ...f, zone: z })); }, className: "px-3 rounded-lg border border-stone-300 text-amber-700 text-lg leading-none" }, "\uFF0B")),
            React.createElement("button", { type: "button", onClick: () => setShowDet(!showDet), className: "sm:col-span-4 text-sm text-amber-700 font-medium text-left" }, showDet ? "− Masquer les détails" : "＋ Plus de détails (âge, baptême, contact, cours d'affermissement…)"),
            showDet && React.createElement("div", { className: "sm:col-span-4" },
                React.createElement(DetailsFields, { v: det, set: setDet })),
            React.createElement("p", { className: "sm:col-span-4 text-xs text-stone-500" }, "Enregistrez seulement les personnes qui ont accept\u00E9 de donner leurs coordonn\u00E9es."),
            React.createElement("button", { onClick: () => addContact(false), className: "sm:col-span-2 bg-amber-500 text-white rounded-lg py-2 font-medium hover:bg-amber-600" }, "Enregistrer le contact"),
            React.createElement("button", { onClick: () => addContact(true), className: "sm:col-span-2 border border-amber-500 text-amber-700 rounded-lg py-2 font-medium hover:bg-amber-50" }, "Enregistrer et en ajouter un autre"))),
        React.createElement("div", { className: "relative" },
            React.createElement("span", { className: "absolute left-3.5 top-3.5 text-stone-400" },
                React.createElement(Ico, { n: "search", size: 20 })),
            React.createElement("input", { value: query, onChange: (e) => setQuery(e.target.value), placeholder: "Rechercher un nom ou un quartier", className: "m-input", style: { paddingLeft: 44 } })),
        React.createElement("div", { className: "flex gap-2 overflow-x-auto pb-1" }, [["all", "Tous"], ...STAGES.map((st) => [st.key, st.label])].map(([k, l]) => (React.createElement("button", { key: k, onClick: () => setStageFilter(k), className: `m-pill ${stageFilter === k ? "on" : ""}` }, l)))),
        React.createElement("button", { onClick: () => { setShowForm((v) => !v); window.scrollTo({ top: 0, behavior: "smooth" }); }, "aria-label": "Nouveau contact", className: "m-fab" },
            React.createElement(Ico, { n: "plus", size: 20 }),
            " Nouveau contact"),
        React.createElement("div", { className: "space-y-2.5" },
            filtered.length === 0 && React.createElement("p", { className: "p-6 text-center text-stone-400 text-sm" }, "Aucun contact ne correspond \u00E0 cette recherche."),
            filtered.map((c) => (React.createElement("div", { key: c.id, className: "m-row p-3.5 flex items-center gap-3 flex-wrap" },
                React.createElement(Avatar, { name: c.name }),
                React.createElement("div", { className: "flex-1 min-w-0" },
                    React.createElement("p", { className: "font-semibold text-stone-900 truncate" }, c.name),
                    React.createElement("p", { className: "text-[13px] text-stone-500 mt-0.5" },
                        c.zone,
                        " \u00B7 ",
                        React.createElement(StageBadge, { stage: c.stage })),
                    React.createElement("p", { className: "text-[11px] text-stone-400 mt-1 truncate" },
                        c.phone || "—",
                        " \u00B7 ",
                        c.assignedTo,
                        " \u00B7 ",
                        c.date),
                    followDue(c) && React.createElement("p", { className: "text-[11px] font-semibold text-amber-700 mt-1" }, "\u23F0 \u00C0 recontacter"),
                    c.wantsCourse === "oui" && React.createElement("p", { className: "text-[11px] font-semibold text-indigo-700 mt-1" }, "\uD83C\uDF93 Souhaite les cours d'affermissement"),
                    React.createElement("div", { className: "mt-1.5 flex items-center gap-4 text-stone-400" },
                        c.createdBy === user.uid && React.createElement("button", { onClick: () => markDone(c), className: "inline-flex items-center gap-1 text-xs text-emerald-700 font-semibold" }, "\u2713 Recontact\u00E9"),
                        c.createdBy === user.uid && React.createElement("button", { onClick: () => setRemindOpen(remindOpen === c.id ? null : c.id), className: "inline-flex items-center gap-1 text-xs hover:text-amber-600" },
                            "\u23F0 Rappel",
                            c.remindAt ? " : " + c.remindAt.slice(8) + "/" + c.remindAt.slice(5, 7) : ""),
                        c.createdBy === user.uid && React.createElement("button", { onClick: () => setEditing(c), title: "Modifier la fiche", "aria-label": "Modifier la fiche", className: "inline-flex items-center gap-1 text-xs hover:text-amber-600" },
                            React.createElement(Ico, { n: "pencil", size: 14 }),
                            "Modifier"),
                        React.createElement("button", { onClick: () => removeContact(c), title: "Supprimer", "aria-label": "Supprimer", className: "inline-flex items-center gap-1 text-xs hover:text-rose-600" },
                            React.createElement(Ico, { n: "trash", size: 14 }),
                            "Supprimer"))),
                React.createElement(ContactActions, { phone: c.phone, wa: c.whatsapp }),
                remindOpen === c.id && c.createdBy === user.uid && React.createElement("div", { className: "basis-full flex items-center gap-2 flex-wrap text-xs text-stone-500" },
                    React.createElement("input", { type: "date", min: todayStr(), value: c.remindAt || "", onChange: (e) => setRemindFor(c, e.target.value), className: "px-3 py-2 rounded-lg border border-stone-300 text-sm" }),
                    c.remindAt && React.createElement("button", { onClick: () => setRemindFor(c, ""), className: "underline" }, "Effacer"),
                    React.createElement("span", null, "Vous serez pr\u00E9venu ce jour-l\u00E0.")))))),
        editing && React.createElement(ContactEditor, { c: editing, onSave: saveEdit, onClose: () => setEditing(null) })));
}
let REMIND_DAYS = 7;
let PHONE_CODE = "";
const todayStr = () => { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 6e4).toISOString().slice(0, 10); };
function followDue(c) {
    if (c.remindAt && c.remindAt <= todayStr())
        return true;
    if (c.stage === "fruit" || REMIND_DAYS <= 0)
        return false;
    const last = Math.max(0, Date.parse((c.date || "") + "T00:00:00Z") || 0, ...(c.notes || []).map((n) => (n && n.at) || 0));
    return last > 0 && Date.now() - last >= REMIND_DAYS * 864e5;
}
function Suivi({ contacts, setContacts, user, users, base }) {
    const [selected, setSelected] = useState(null);
    const [editing, setEditing] = useState(null);
    const [note, setNote] = useState("");
    const contact = contacts.find((c) => c.id === selected);
    const canEdit = !!contact && contact.createdBy === user.uid;
    const canFollow = !!contact && (canEdit || user.role === "discipulateur");
    const canDelete = ["org_admin", "asm_admin"].includes(user.role);
    const updateStage = (stage) => { if (canFollow)
        setContacts(contacts.map((c) => c.id === selected ? { ...c, stage } : c)); };
    const removeSelected = () => {
        if (window.confirm(`Supprimer ${contact.name} ?`)) {
            setContacts(contacts.filter((c) => c.id !== selected));
            setSelected(null);
        }
    };
    const addNote = (preset) => {
        const text = (typeof preset === "string" ? preset : note).trim();
        if (!text || !canFollow || !base)
            return;
        db.doc(`${base}/contacts/${selected}`).update({ notes: firebase.firestore.FieldValue.arrayUnion({ t: text, by: user.name, at: Date.now() }), ...(contact.remindAt ? { remindAt: firebase.firestore.FieldValue.delete() } : {}) }).catch((e) => window.alert("Action refusée : " + e.message));
        setNote("");
    };
    const setRemind = (v) => {
        if (!canFollow || !base)
            return;
        db.doc(`${base}/contacts/${selected}`).update({ remindAt: /^\d{4}-\d{2}-\d{2}$/.test(v) ? v : firebase.firestore.FieldValue.delete() }).catch((e) => window.alert("Action refusée : " + e.message));
    };
    const noteList = (c) => {
        const arr = c.notes || [];
        return [...arr.filter((n) => n && typeof n === "object").sort((a, b) => (b.at || 0) - (a.at || 0)), ...arr.filter((n) => typeof n === "string")];
    };
    const evs = (users || []).filter((u) => u.role === "evangelisateur" && u.asmId === user.asmId);
    const transfer = (to) => {
        const u = evs.find((x) => x.id === to);
        if (!u || !contact || !canDelete)
            return;
        if (!window.confirm(`Transférer ${contact.name} à ${u.name} ? Cette personne pourra alors modifier la fiche et l'ancien responsable ne la verra plus.`))
            return;
        setContacts(contacts.map((c) => c.id === selected ? { ...c, assignedUid: u.id, assignedTo: u.name, createdBy: u.id } : c));
        transferNotifs(contact.assignedUid, u.id).forEach(notify);
    };
    return (React.createElement("div", { className: "space-y-5" },
        React.createElement("div", null,
            React.createElement("h2", { className: "text-2xl text-stone-900" }, "Suivi des \u00C2mes"),
            React.createElement("p", { className: "text-stone-500 text-sm mt-1" }, "Fiche spirituelle, visites et progression.")),
        React.createElement("div", { className: "grid lg:grid-cols-3 gap-4" },
            React.createElement(Card, { className: "lg:col-span-1 divide-y divide-stone-100 max-h-[70vh] overflow-y-auto" }, contacts.map((c) => (React.createElement("button", { key: c.id, onClick: () => setSelected(c.id), className: `w-full text-left p-4 flex items-center justify-between hover:bg-stone-50 ${selected === c.id ? "bg-amber-50" : ""}` },
                React.createElement("div", { className: "flex items-center gap-3" },
                    React.createElement(Avatar, { name: c.name, size: 40 }),
                    React.createElement("div", null,
                        React.createElement("p", { className: "text-sm font-medium text-stone-800" }, c.name),
                        React.createElement("p", { className: "text-xs text-stone-500" }, c.zone),
                        followDue(c) && React.createElement("p", { className: "text-[11px] font-semibold text-amber-700" }, "\u23F0 \u00C0 recontacter"),
                        c.wantsCourse === "oui" && React.createElement("p", { className: "text-[11px] font-semibold text-indigo-700" }, "\uD83C\uDF93 Souhaite les cours d'affermissement"))),
                React.createElement(StageBadge, { stage: c.stage }))))),
            React.createElement(Card, { className: "lg:col-span-2 p-6" }, !contact ? (React.createElement("div", { className: "h-full flex items-center justify-center text-stone-400 text-sm py-16" }, "S\u00E9lectionnez une personne pour voir sa fiche.")) : (React.createElement("div", { className: "space-y-6" },
                React.createElement("div", null,
                    React.createElement("div", { className: "flex items-center gap-4 mb-1" },
                        React.createElement(Avatar, { name: contact.name, size: 60 }),
                        React.createElement("div", null,
                            React.createElement("div", { className: "flex items-center gap-2 flex-wrap" },
                                React.createElement("h3", { className: "text-xl text-stone-900" }, contact.name),
                                React.createElement(StageBadge, { stage: contact.stage })),
                            React.createElement("p", { className: "text-sm text-stone-500" },
                                contact.zone,
                                " \u00B7 depuis le ",
                                contact.date))),
                    React.createElement("div", { className: "flex gap-2 mt-2 items-center flex-wrap" },
                        React.createElement("span", { className: "text-sm" }, "\uD83D\uDCDE"),
                        canEdit
                            ? React.createElement("input", { value: contact.phone || "", onChange: (e) => setContacts(contacts.map((c) => c.id === selected ? { ...c, phone: e.target.value } : c)), placeholder: "Num\u00E9ro de t\u00E9l\u00E9phone", className: "px-3 py-1.5 rounded-lg border border-stone-300 text-sm w-52" })
                            : React.createElement("span", { className: "text-sm text-stone-700" }, contact.phone || "Pas de numéro"),
                        canDelete && React.createElement("button", { onClick: removeSelected, className: "text-xs text-rose-600 hover:text-rose-700 ml-auto" }, "Supprimer ce contact")),
                    React.createElement("div", { className: "mt-3" },
                        React.createElement(ContactActions, { phone: contact.phone, wa: contact.whatsapp })),
                    React.createElement("p", { className: "text-xs text-stone-500 mt-3" },
                        "Responsable : ",
                        contact.assignedTo),
                    React.createElement(ContactInfo, { c: contact }),
                    canEdit && React.createElement("button", { onClick: () => setEditing(contact), className: "text-sm text-amber-700 font-medium underline mt-2" }, "Compl\u00E9ter ou modifier la fiche"),
                    canDelete && evs.length > 0 && (React.createElement("select", { value: "", onChange: (e) => transfer(e.target.value), className: "mt-2 px-3 py-1.5 rounded-lg border border-stone-300 text-sm" },
                        React.createElement("option", { value: "" }, "Transf\u00E9rer \u00E0 un autre \u00E9vang\u00E9lisateur\u2026"),
                        evs.filter((u) => u.id !== contact.assignedUid).map((u) => React.createElement("option", { key: u.id, value: u.id }, u.name))))),
                React.createElement("div", null,
                    React.createElement("p", { className: "text-xs uppercase tracking-wide text-stone-500 font-medium mb-3" }, "\u00C9tape de croissance"),
                    React.createElement(GrowthStepper, { stage: contact.stage, editable: canFollow, onChange: updateStage })),
                !canFollow && React.createElement("p", { className: "text-xs text-stone-500 bg-stone-50 rounded-lg p-3" }, "Seuls le discipulateur et la personne qui a enregistr\u00E9 ce contact peuvent modifier sa fiche."),
                canFollow && React.createElement("div", null,
                    React.createElement("button", { onClick: () => addNote("Recontacté(e)"), className: "w-full mb-3 bg-emerald-600 text-white rounded-xl py-2.5 text-sm font-semibold hover:bg-emerald-700" }, "\u2713 J'ai recontact\u00E9 cette personne"),
                    React.createElement("p", { className: "text-xs uppercase tracking-wide text-stone-500 font-medium mb-2" }, "Ajouter une note de suivi"),
                    React.createElement("div", { className: "flex gap-2" },
                        React.createElement("input", { value: note, onChange: (e) => setNote(e.target.value), placeholder: "Ex. Visite \u00E0 domicile, pri\u00E8re, appel...", className: "flex-1 px-3 py-2 rounded-lg border border-stone-300 text-sm" }),
                        React.createElement("button", { onClick: addNote, className: "bg-indigo-950 text-amber-50 px-4 rounded-lg text-sm font-medium hover:bg-indigo-900" }, "Ajouter"))),
                canFollow && React.createElement("div", null,
                    React.createElement("p", { className: "text-xs uppercase tracking-wide text-stone-500 font-medium mb-2" }, "Rappel de suivi"),
                    React.createElement("div", { className: "flex gap-2 items-center flex-wrap" },
                        React.createElement("input", { type: "date", min: todayStr(), value: contact.remindAt || "", onChange: (e) => setRemind(e.target.value), className: "px-3 py-2 rounded-lg border border-stone-300 text-sm" }),
                        contact.remindAt && React.createElement("button", { onClick: () => setRemind(""), className: "text-xs text-stone-500 underline" }, "Effacer")),
                    React.createElement("p", { className: "text-xs text-stone-400 mt-1" },
                        "Le responsable est pr\u00E9venu \u00E0 cette date. ",
                        REMIND_DAYS > 0 ? `Sans date, un rappel part après ${REMIND_DAYS} jours sans nouvelle note.` : "Cette église n'utilise pas le rappel automatique.")),
                React.createElement("div", null,
                    React.createElement("p", { className: "text-xs uppercase tracking-wide text-stone-500 font-medium mb-2" }, "Historique"),
                    noteList(contact).length === 0 && React.createElement("p", { className: "text-sm text-stone-400" }, "Aucune note pour le moment."),
                    noteList(contact).map((n, i) => typeof n === "string"
                        ? React.createElement("p", { key: i, className: "text-sm text-stone-700 mb-1.5" },
                            "\u2022 ",
                            n)
                        : React.createElement("p", { key: i, className: "text-sm text-stone-700 mb-1.5" },
                            "\u2022 ",
                            n.t,
                            " ",
                            React.createElement("span", { className: "text-xs text-stone-400" },
                                "\u2014 ",
                                n.by,
                                ", ",
                                new Date(n.at).toLocaleDateString("fr-FR"))))))))),
        editing && React.createElement(ContactEditor, { c: editing, onSave: (basic, details) => { setContacts(contacts.map((x) => x.id === editing.id ? { ...stripDetails(x), ...basic, ...details } : x)); setEditing(null); }, onClose: () => setEditing(null) })));
}
function Discipolat({ contacts, setContacts, user }) {
    const canFollow = (c) => c.createdBy === user.uid || user.role === "discipulateur";
    const updateStage = (id, stage) => { const c0 = contacts.find((c) => c.id === id); if (c0 && canFollow(c0))
        setContacts(contacts.map((c) => c.id === id ? { ...c, stage } : c)); };
    return (React.createElement("div", { className: "space-y-5" },
        React.createElement("div", null,
            React.createElement("h2", { className: "text-2xl text-stone-900" }, "Discipolat"),
            React.createElement("p", { className: "text-stone-500 text-sm mt-1" }, "Parcours de croissance spirituelle.")),
        React.createElement("div", { className: "space-y-3" }, contacts.filter((c) => c.stage !== "seme").map((c) => (React.createElement(Card, { key: c.id, className: "p-5" },
            React.createElement("div", { className: "flex items-center justify-between mb-4" },
                React.createElement("div", null,
                    React.createElement("p", { className: "font-medium text-stone-800" }, c.name),
                    React.createElement("p", { className: "text-xs text-stone-500" },
                        "Responsable : ",
                        c.assignedTo),
                    React.createElement("div", { className: "mt-2" },
                        React.createElement(ContactActions, { phone: c.phone }))),
                React.createElement(StageBadge, { stage: c.stage })),
            React.createElement(GrowthStepper, { stage: c.stage, editable: canFollow(c), onChange: (s) => updateStage(c.id, s) })))))));
}
const MAX_FILE = 700 * 1024;
const fileDoc = (orgId, id) => db.doc(`orgs/${orgId}/files/${id}`);
const blobToB64 = (blob) => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(",")[1]); r.onerror = () => rej(r.error); r.readAsDataURL(blob); });
const b64ToBlob = (b64, type) => { const bin = atob(b64), a = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++)
    a[i] = bin.charCodeAt(i); return new Blob([a], { type }); };
const fileSave = async (orgId, id, blob) => { await fileDoc(orgId, id).set({ data: await blobToB64(blob), mime: blob.type || "", size: blob.size, _ts: Date.now() }); };
const fileGet = async (orgId, id) => { const d = await fileDoc(orgId, id).get(); return d.exists ? b64ToBlob(d.data().data, d.data().mime) : null; };
const fileDel = async (orgId, id) => { try {
    await fileDoc(orgId, id).delete();
}
catch (e) { } };
const ytEmbed = (u) => { const m = u.match(/(?:youtu\.be\/|v=)([\w-]{11})/); return m ? "https://www.youtube.com/embed/" + m[1] : null; };
const TYPE_ICON = { texte: "📄", lien: "🔗", fichier: "📎" };
function FileView({ m, orgId }) {
    const [url, setUrl] = useState(undefined);
    useEffect(() => {
        let u, alive = true;
        setUrl(undefined);
        fileGet(orgId, m.fileId).then((b) => { if (!alive)
            return; if (b) {
            u = URL.createObjectURL(b);
            setUrl(u);
        }
        else
            setUrl(null); }).catch(() => alive && setUrl(null));
        return () => { alive = false; if (u)
            URL.revokeObjectURL(u); };
    }, [m.fileId]);
    if (url === undefined)
        return React.createElement("p", { className: "text-sm text-stone-400" }, "Chargement\u2026");
    if (!url)
        return React.createElement("p", { className: "text-sm text-stone-500" }, "Ce fichier n\u2019est pas disponible. V\u00E9rifiez votre connexion et r\u00E9essayez.");
    const t = m.mime || "";
    return (React.createElement("div", { className: "space-y-3" },
        t.startsWith("video/") && React.createElement("video", { src: url, controls: true, className: "w-full rounded-xl" }),
        t.startsWith("audio/") && React.createElement("audio", { src: url, controls: true, className: "w-full" }),
        t.startsWith("image/") && React.createElement("img", { src: url, alt: m.title, className: "w-full rounded-xl" }),
        t === "application/pdf" && !IOS && React.createElement("iframe", { src: url, title: m.title, className: "w-full rounded-xl border border-stone-200", style: { height: "65vh" } }),
        NATIVE ? React.createElement("button", { onClick: async () => { try {
                const b = await fileGet(orgId, m.fileId);
                await nativeShare(m.fileName || "fichier", await blobToB64(b), true);
            }
            catch (e) { } }, className: "inline-block text-sm font-medium text-amber-700 hover:text-amber-800" },
            "Ouvrir ",
            m.fileName) : React.createElement("a", { href: url, ...(IOS ? { target: "_blank", rel: "noopener" } : { download: m.fileName }), className: "inline-block text-sm font-medium text-amber-700 hover:text-amber-800" },
            "Ouvrir ",
            m.fileName)));
}
const refuse = (e) => window.alert("Action refusée : " + e.message);
function Evaluation({ course, base, user, canManage, onSave }) {
    const quiz = course.quiz || [];
    const [ans, setAns] = useState({});
    const [result, setResult] = useState("");
    const [draft, setDraft] = useState(null);
    const [mes] = useCollection(base && base + "/evaluations", "desc", ["uid", user.uid]);
    const mine = mes.find((r) => r.courseId === course.id);
    const vide = () => ({ q: "", options: ["", "", "", ""], answer: 0 });
    const edit = (i, patch) => setDraft(draft.map((x, k) => (k === i ? { ...x, ...patch } : x)));
    const [liens] = useCollection(base && base + "/liens", "asc", ["memberUid", user.uid]);
    const save = () => {
        const out = [];
        for (const x of draft) {
            const opts = x.options.map((o) => o.trim());
            if (!x.q.trim() && opts.every((o) => !o))
                continue;
            if (!x.q.trim() || !opts[x.answer] || opts.filter(Boolean).length < 2)
                return window.alert("Chaque question doit avoir un texte, au moins 2 réponses et une bonne réponse cochée.");
            out.push({ q: x.q.trim(), options: opts.filter(Boolean), answer: opts.slice(0, x.answer).filter(Boolean).length });
        }
        onSave(out);
        setDraft(null);
        setAns({});
        setResult("");
    };
    const send = () => {
        const missed = quiz.filter((x, i) => ans[i] !== x.answer).map((x) => x.q);
        const score = quiz.length - missed.length, l = liens[0], msg = `Résultat : ${score}/${quiz.length}.`;
        if (!l)
            return setResult(msg + " Non transmis : saisissez d’abord votre code d’accompagnement.");
        db.collection(base + "/evaluations").doc(user.uid + "_" + course.id).set({ uid: user.uid, name: user.name, courseId: course.id, title: course.title, code: l.id, responsableUid: l.responsableUid, score, total: quiz.length, missed, statut: "en_attente", commentaire: "", _ts: Date.now() }).catch(refuse);
        prevenir({ to: l.responsableUid });
        setResult("Réponses envoyées à votre responsable.");
    };
    return (React.createElement(Card, { className: "p-5 space-y-3" },
        React.createElement("h3", { className: "text-lg text-stone-900" }, "\uD83D\uDCDD \u00C9valuation du cours"),
        quiz.length === 0 && React.createElement("p", { className: "text-sm text-stone-400" }, "Pas encore d\u2019\u00E9valuation."),
        quiz.map((x, i) => (React.createElement("div", { key: i, className: "space-y-1" },
            React.createElement("p", { className: "text-sm font-medium text-stone-800" },
                i + 1,
                ". ",
                x.q),
            x.options.map((o, j) => React.createElement("label", { key: j, className: "flex gap-2 text-sm text-stone-700" },
                React.createElement("input", { type: "radio", name: course.id + i, checked: ans[i] === j, onChange: () => setAns({ ...ans, [i]: j }) }),
                o))))),
        mine && React.createElement("p", { className: "text-sm font-medium text-stone-800" },
            mine.statut === "valide" ? `✓ Validé (${mine.score}/${mine.total})` : mine.statut === "a_revoir" ? "À revoir : reprenez le cours et répondez à nouveau." : "⏳ En attente de validation par votre responsable.",
            mine.commentaire ? " — " + mine.commentaire : ""),
        quiz.length > 0 && !(mine && mine.statut === "valide") && React.createElement("button", { onClick: send, disabled: Object.keys(ans).length < quiz.length, className: "w-full bg-amber-500 disabled:bg-stone-300 text-white rounded-lg py-2 font-medium" }, "Valider mes r\u00E9ponses"),
        result && React.createElement("p", { className: "text-sm text-stone-800" }, result),
        canManage && !draft && React.createElement("button", { onClick: () => setDraft(quiz.length ? quiz.map((x) => ({ ...x, options: [...x.options, "", "", "", ""].slice(0, Math.max(4, x.options.length)) })) : [vide()]), className: "text-sm text-amber-700 font-medium" }, "Modifier les questions"),
        draft && React.createElement("div", { className: "space-y-3" },
            draft.map((x, i) => (React.createElement("div", { key: i, className: "space-y-2 border-t border-stone-100 pt-2" },
                React.createElement("input", { className: "px-3 py-2 rounded-lg border border-stone-300 text-sm w-full", placeholder: "Question " + (i + 1), value: x.q, onChange: (e) => edit(i, { q: e.target.value }) }),
                x.options.map((o, j) => React.createElement("div", { key: j, className: "flex gap-2" },
                    React.createElement("input", { type: "radio", title: "Bonne r\u00E9ponse", checked: x.answer === j, onChange: () => edit(i, { answer: j }) }),
                    React.createElement("input", { className: "px-3 py-2 rounded-lg border border-stone-300 text-sm w-full", placeholder: "Réponse " + (j + 1), value: o, onChange: (e) => edit(i, { options: x.options.map((v, k) => (k === j ? e.target.value : v)) }) })))))),
            React.createElement("p", { className: "text-xs text-stone-400" }, "Cochez le rond de la bonne r\u00E9ponse."),
            React.createElement("button", { onClick: () => setDraft([...draft, vide()]), className: "text-sm text-amber-700 font-medium" }, "\uFF0B Ajouter une question"),
            React.createElement("button", { onClick: save, className: "w-full bg-indigo-950 text-amber-50 rounded-lg py-2 text-sm" }, "Enregistrer l\u2019\u00E9valuation"))));
}
const AVIS = "Du nouveau dans le parcours de disciple : ouvrez Formation.";
const prevenir = (dest) => notify({ kind: "parcours", title: "Mission 365", body: AVIS, ...dest });
const NIVEAUX = { discipulateur: { nom: "Discipulateur", min: 1 }, evangelisateur: { nom: "Évangélisateur", min: 2 } };
const ETAT = { propose: "demandé au responsable", confirme: "en attente du pasteur", attente: "en attente", valide: "validé ✓" };
function Niveaux({ base, user, lien }) {
    const col = base + "/niveaux";
    const pasteur = ["asm_admin", "org_admin"].includes(user.role);
    const [miens] = useCollection(col, "asc", ["uid", user.uid]);
    const [suivis] = useCollection(col, "asc", ["responsableUid", user.uid]);
    const [aValider] = useCollection(pasteur ? col : null, "asc", ["statut", "confirme"]);
    const [monBapteme] = useCollection(base + "/baptemes", "asc", ["uid", user.uid]);
    const [mesAmes] = useCollection(base + "/baptemes", "asc", ["responsableUid", user.uid]);
    const baptises = mesAmes.filter((x) => x.statut === "valide").length;
    const acquis = (n) => miens.some((x) => x.niveau === n && x.statut === "valide");
    const suivant = !acquis("discipulateur") ? "discipulateur" : !acquis("evangelisateur") ? "evangelisateur" : null;
    const pret = lien && suivant && monBapteme.some((x) => x.statut === "valide") && baptises >= NIVEAUX[suivant].min && !miens.some((x) => x.niveau === suivant);
    const demander = () => db.doc(col + "/" + user.uid + "_" + suivant).set({ uid: user.uid, name: user.name, niveau: suivant, code: lien.id, responsableUid: lien.responsableUid, statut: "propose", _ts: Date.now() }).then(() => prevenir({ to: lien.responsableUid })).catch(refuse);
    const changer = (x, statut) => db.doc(col + "/" + x.id).update({ statut }).then(() => { prevenir({ to: x.uid }); if (statut === "confirme")
        prevenir({ group: "adm:" + user.asmId }); }).catch(refuse);
    const liste = [...suivis, ...aValider.filter((x) => x.responsableUid !== user.uid && x.uid !== user.uid)].filter((x, i, a) => a.findIndex((y) => y.id === x.id) === i);
    return (React.createElement("div", { className: "space-y-2 text-sm text-stone-800" },
        miens.map((x) => React.createElement("p", { key: x.id },
            "\uD83C\uDF31 ",
            NIVEAUX[x.niveau].nom,
            " : ",
            ETAT[x.statut])),
        pret && React.createElement("button", { onClick: demander, className: "w-full bg-amber-500 text-white rounded-lg py-2" },
            "Vous pouvez demander le niveau ",
            NIVEAUX[suivant].nom),
        liste.map((x) => {
            const resp = x.responsableUid === user.uid;
            return (React.createElement("div", { key: x.id, className: "border-t border-stone-100 pt-2" },
                React.createElement("p", null,
                    "\uD83C\uDF31 ",
                    x.name,
                    " \u2192 ",
                    NIVEAUX[x.niveau].nom,
                    " : ",
                    ETAT[x.statut]),
                (resp ? ["propose", "attente"].includes(x.statut) : x.statut === "confirme") && React.createElement("p", { className: "flex gap-3 py-1" },
                    React.createElement("button", { onClick: () => changer(x, resp ? "confirme" : "valide"), className: "text-emerald-700 font-medium" },
                        "\u2713 ",
                        resp ? "Confirmer" : "Valider"),
                    React.createElement("button", { onClick: () => changer(x, "attente"), className: "text-amber-700 font-medium" }, "\u23F8 Mettre en attente"))));
        })));
}
function Arbre({ base }) {
    const [liens] = useCollection(base + "/liens", "asc");
    const relies = liens.filter((l) => l.memberUid);
    const racines = [...new Map(relies.filter((l) => !relies.some((x) => x.memberUid === l.responsableUid)).map((l) => [l.responsableUid, l.responsableName || "Responsable"]))];
    const branche = (id, nom, vus) => (React.createElement("div", { key: id, className: "pl-3 border-l border-stone-200" },
        React.createElement("p", null, nom),
        relies.filter((l) => l.responsableUid === id && !vus.includes(l.memberUid)).map((l) => branche(l.memberUid, l.contactName, [...vus, l.memberUid]))));
    if (!racines.length)
        return null;
    return React.createElement("div", { className: "border-t border-stone-100 pt-2 text-sm text-stone-800" },
        React.createElement("p", { className: "font-medium" }, "\uD83C\uDF33 Arbre de multiplication"),
        racines.map(([id, nom]) => branche(id, nom, [id])));
}
function Bapteme({ base, user, lien }) {
    const col = base + "/baptemes";
    const pasteur = ["asm_admin", "org_admin"].includes(user.role);
    const [mien] = useCollection(col, "asc", ["uid", user.uid]);
    const [suivis] = useCollection(col, "asc", ["responsableUid", user.uid]);
    const [aValider] = useCollection(pasteur ? col : null, "asc", ["statut", "confirme"]);
    const b = mien[0];
    const demander = () => window.confirm("Confirmer votre décision de vous faire baptiser ?") && db.doc(col + "/" + lien.contactId).set({ uid: user.uid, name: user.name, code: lien.id, responsableUid: lien.responsableUid, statut: "demande", commentaire: "", _ts: Date.now() }).then(() => prevenir({ to: lien.responsableUid })).catch(refuse);
    const changer = (x, statut) => {
        const c = window.prompt("Commentaire (facultatif)", "");
        if (c === null)
            return;
        const lot = db.batch();
        lot.update(db.doc(col + "/" + x.id), { statut, commentaire: c.slice(0, 300) });
        if (statut === "valide")
            lot.update(db.doc(base + "/contacts/" + x.id), { stage: "fruit" });
        lot.commit().then(() => { prevenir({ to: x.uid }); if (statut === "confirme")
            prevenir({ group: "adm:" + user.asmId }); }).catch(refuse);
    };
    const label = { demande: "Demande envoyée au responsable", attente: "En attente", confirme: "Baptême confirmé par le responsable, en attente du pasteur", valide: "Disciple baptisé ✓" };
    const liste = [...suivis, ...aValider.filter((x) => x.responsableUid !== user.uid && x.uid !== user.uid)].filter((x, i, a) => a.findIndex((y) => y.id === x.id) === i);
    return (React.createElement("div", { className: "space-y-2 text-sm text-stone-800" },
        b ? React.createElement("p", { className: "font-medium" },
            "\uD83D\uDCA7 ",
            label[b.statut],
            b.commentaire ? " — " + b.commentaire : "")
            : lien && React.createElement("button", { onClick: demander, className: "w-full bg-indigo-950 text-amber-50 rounded-lg py-2" }, "\uD83D\uDCA7 Je d\u00E9cide de me faire baptiser"),
        liste.map((x) => {
            const resp = x.responsableUid === user.uid;
            const agir = resp ? ["demande", "attente"].includes(x.statut) : x.statut === "confirme";
            return (React.createElement("div", { key: x.id, className: "border-t border-stone-100 pt-2" },
                React.createElement("p", null,
                    "\uD83D\uDCA7 ",
                    x.name,
                    " : ",
                    label[x.statut],
                    x.commentaire ? " — " + x.commentaire : ""),
                agir && React.createElement("p", { className: "flex gap-3 py-1" },
                    React.createElement("button", { onClick: () => changer(x, resp ? "confirme" : "valide"), className: "text-emerald-700 font-medium" }, resp ? "✓ Baptême célébré" : "✓ Valider"),
                    React.createElement("button", { onClick: () => changer(x, "attente"), className: "text-amber-700 font-medium" }, "\u23F8 Mettre en attente"))));
        })));
}
function Accompagnement({ base, user }) {
    const w = base && base + "/";
    const [mine] = useCollection(w && w + "liens", "asc", ["responsableUid", user.uid]);
    const [asMember] = useCollection(w && w + "liens", "asc", ["memberUid", user.uid]);
    const [results] = useCollection(w && w + "evaluations", "desc", ["responsableUid", user.uid]);
    const [contacts] = useCollection(w && w + "contacts", "asc", ["assignedUid", user.uid]);
    const [pick, setPick] = useState("");
    const [code, setCode] = useState("");
    if (!base)
        return null;
    const juger = (r, statut) => {
        const c = window.prompt("Commentaire pour la personne (facultatif)", "");
        if (c !== null)
            db.collection(w + "evaluations").doc(r.id).update({ statut, commentaire: c.slice(0, 300) }).then(() => prevenir({ to: r.uid })).catch(refuse);
    };
    const input = "px-3 py-2 rounded-lg border border-stone-300 text-sm w-full";
    const create = () => {
        const c = contacts.find((x) => x.id === pick);
        if (c)
            db.collection(w + "liens").doc(makeCode() + makeCode()).set({ contactId: c.id, contactName: c.name, responsableUid: user.uid, responsableName: user.name, memberUid: "", _ts: Date.now() }).catch(refuse);
        setPick("");
    };
    const join = () => db.collection(w + "liens").doc(code.trim().toUpperCase()).update({ memberUid: user.uid }).then(() => setCode("")).catch(() => window.alert("Code inconnu ou déjà utilisé. Vérifiez votre connexion."));
    return (React.createElement(Card, { className: "p-5 space-y-3" },
        React.createElement("h3", { className: "text-lg text-stone-900" }, "\uD83E\uDD1D Accompagnement"),
        asMember.length ? React.createElement("p", { className: "text-sm text-emerald-700" }, "Votre compte est reli\u00E9 \u00E0 un responsable. Vos r\u00E9sultats lui sont transmis.")
            : React.createElement("div", { className: "flex gap-2" },
                React.createElement("input", { className: input, placeholder: "Code re\u00E7u de mon responsable", value: code, onChange: (e) => setCode(e.target.value) }),
                React.createElement("button", { onClick: join, disabled: !code.trim(), className: "bg-indigo-950 text-amber-50 px-4 rounded-lg text-sm" }, "Relier")),
        React.createElement(Bapteme, { base: base, user: user, lien: asMember[0] }),
        React.createElement(Niveaux, { base: base, user: user, lien: asMember[0] }),
        ["asm_admin", "org_admin"].includes(user.role) && React.createElement(Arbre, { base: base }),
        contacts.some((c) => c.createdBy === user.uid) && React.createElement("div", { className: "flex gap-2" },
            React.createElement("select", { className: input, value: pick, onChange: (e) => setPick(e.target.value) },
                React.createElement("option", { value: "" }, "Cr\u00E9er un code pour\u2026"),
                contacts.filter((c) => c.createdBy === user.uid && !mine.some((l) => l.contactId === c.id)).map((c) => React.createElement("option", { key: c.id, value: c.id }, c.name))),
            React.createElement("button", { onClick: create, disabled: !pick, className: "bg-amber-500 text-white px-4 rounded-lg text-sm" }, "Cr\u00E9er")),
        mine.map((l) => (React.createElement("div", { key: l.id, className: "border-t border-stone-100 pt-2 text-sm text-stone-800" },
            React.createElement("p", { className: "font-medium" },
                l.contactName,
                " \u00B7 ",
                l.memberUid ? "compte relié ✓" : React.createElement("span", { className: "select-all" },
                    "code ",
                    l.id)),
            results.filter((r) => r.code === l.id).map((r) => React.createElement("div", { key: r.id, className: "text-xs text-stone-500" },
                React.createElement("p", null,
                    r.title,
                    " : ",
                    r.score,
                    "/",
                    r.total,
                    r.missed.length ? " — à revoir : " + r.missed.join(" ; ") : " — tout est juste"),
                r.statut === "en_attente" ? React.createElement("p", { className: "flex gap-3 py-1" },
                    React.createElement("button", { onClick: () => juger(r, "valide"), className: "text-emerald-700 font-medium" }, "\u2713 Valider"),
                    React.createElement("button", { onClick: () => juger(r, "a_revoir"), className: "text-amber-700 font-medium" }, "\u21BA \u00C0 refaire")) : React.createElement("p", null, r.statut === "valide" ? "Validé ✓" : "Renvoyé à revoir"))))))));
}
function Formation({ courses, setCourses, progress, setProgress, user, base }) {
    const [openId, setOpenId] = useState(null);
    const [selId, setSelId] = useState(null);
    const [showForm, setShowForm] = useState(false);
    const [form, setForm] = useState({ title: "", format: "Texte" });
    const [showMod, setShowMod] = useState(false);
    const [mf, setMf] = useState({ title: "", type: "texte", text: "", url: "", file: null });
    const [busy, setBusy] = useState(false);
    const canManage = ["org_admin", "asm_admin", "discipulateur"].includes(user.role);
    const course = courses.find((c) => c.id === openId);
    const doneOf = (c) => progress[c.id] || {};
    const doneCount = (c) => c.modules.filter((m) => doneOf(c)[m.id]).length;
    const updateCourse = (id, fn) => setCourses(courses.map((c) => c.id === id ? fn(c) : c));
    const input = "px-3 py-2 rounded-lg border border-stone-300 text-sm w-full";
    const addCourse = () => {
        if (!form.title.trim())
            return;
        const c = { id: uid(), title: form.title.trim(), format: form.format, modules: [] };
        setCourses([...courses, c]);
        setForm({ title: "", format: "Texte" });
        setShowForm(false);
        setOpenId(c.id);
        setSelId(null);
        setShowMod(true);
    };
    const removeCourse = (c) => {
        if (!window.confirm(`Supprimer le cours « ${c.title} » et tout son contenu ?`))
            return;
        c.modules.forEach((m) => m.fileId && fileDel(user.orgId, m.fileId));
        setCourses(courses.filter((x) => x.id !== c.id));
        const { [c.id]: _r, ...rest } = progress;
        setProgress(rest);
        if (openId === c.id)
            setOpenId(null);
    };
    const addModule = async () => {
        if (!mf.title.trim())
            return;
        const m = { id: uid(), title: mf.title.trim(), type: mf.type };
        if (mf.type === "texte") {
            if (!mf.text.trim())
                return;
            m.text = mf.text.trim();
        }
        if (mf.type === "lien") {
            if (!/^https?:\/\//i.test(mf.url.trim())) {
                window.alert("Le lien doit commencer par http:// ou https://");
                return;
            }
            m.url = mf.url.trim();
        }
        if (mf.type === "fichier") {
            const f = mf.file;
            if (!f) {
                window.alert("Choisissez un fichier.");
                return;
            }
            if (f.size > MAX_FILE) {
                window.alert("Fichier trop lourd (700 Ko maximum). Pour un gros document ou une vidéo, utilisez plutôt un lien Drive ou YouTube.");
                return;
            }
            if (!navigator.onLine) {
                window.alert("Une connexion internet est nécessaire pour partager un fichier.");
                return;
            }
            setBusy(true);
            try {
                m.fileId = uid() + uid();
                await fileSave(user.orgId, m.fileId, f);
                m.fileName = f.name;
                m.mime = f.type;
            }
            catch (e) {
                setBusy(false);
                window.alert("Impossible d’envoyer ce fichier. Vérifiez votre connexion.");
                return;
            }
            setBusy(false);
        }
        updateCourse(openId, (c) => ({ ...c, modules: [...c.modules, m] }));
        setMf({ title: "", type: "texte", text: "", url: "", file: null });
        setShowMod(false);
        setSelId(m.id);
    };
    const removeModule = (m) => {
        if (!window.confirm(`Supprimer le module « ${m.title} » ?`))
            return;
        if (m.fileId)
            fileDel(user.orgId, m.fileId);
        updateCourse(openId, (c) => ({ ...c, modules: c.modules.filter((x) => x.id !== m.id) }));
        if (selId === m.id)
            setSelId(null);
    };
    const toggleDone = (c, m) => setProgress({ ...progress, [c.id]: { ...doneOf(c), [m.id]: !doneOf(c)[m.id] } });
    const openCourse = (c) => { const next = c.modules.find((m) => !doneOf(c)[m.id]) || c.modules[0]; setOpenId(c.id); setSelId(next ? next.id : null); setShowMod(false); };
    if (course) {
        const mod = course.modules.find((m) => m.id === selId) || course.modules[0];
        const d = doneCount(course), n = course.modules.length;
        return (React.createElement("div", { className: "space-y-5" },
            React.createElement("button", { onClick: () => setOpenId(null), className: "text-sm text-amber-700 font-medium" }, "\u2190 Tous les cours"),
            React.createElement("div", null,
                React.createElement("h2", { className: "text-2xl text-stone-900" }, course.title),
                React.createElement("p", { className: "text-stone-500 text-sm mt-1" },
                    n,
                    " module",
                    n !== 1 ? "s" : "",
                    " \u00B7 ",
                    d,
                    " termin\u00E9",
                    d !== 1 ? "s" : "")),
            React.createElement("div", { className: "grid lg:grid-cols-3 gap-4" },
                React.createElement(Card, { className: "divide-y divide-stone-100 self-start" },
                    n === 0 && React.createElement("p", { className: "p-4 text-sm text-stone-400" }, "Ce cours n\u2019a pas encore de contenu."),
                    course.modules.map((m, i) => (React.createElement("div", { key: m.id, className: `flex items-center ${mod && mod.id === m.id ? "bg-amber-50" : ""}` },
                        React.createElement("button", { onClick: () => setSelId(m.id), className: "flex-1 text-left p-4 flex items-center gap-3 text-sm text-stone-800" },
                            React.createElement("span", { className: `w-6 h-6 rounded-full flex items-center justify-center text-xs shrink-0 ${doneOf(course)[m.id] ? "bg-emerald-500 text-white" : "bg-stone-100 text-stone-500"}` }, doneOf(course)[m.id] ? "✓" : i + 1),
                            React.createElement("span", null,
                                TYPE_ICON[m.type],
                                " ",
                                m.title)),
                        canManage && React.createElement("button", { onClick: () => removeModule(m), title: "Supprimer le module", className: "px-3 text-stone-400 hover:text-rose-600 text-sm" }, "\uD83D\uDDD1\uFE0F")))),
                    canManage && React.createElement("div", { className: "p-3" },
                        React.createElement("button", { onClick: () => setShowMod((v) => !v), className: "w-full bg-indigo-950 text-amber-50 py-2.5 rounded-xl text-sm font-medium hover:bg-indigo-900" }, "+ Ajouter un module"))),
                React.createElement("div", { className: "lg:col-span-2 space-y-4" },
                    showMod && (React.createElement(Card, { className: "p-5 space-y-3" },
                        React.createElement("input", { className: input, placeholder: "Titre du module", value: mf.title, onChange: (e) => setMf({ ...mf, title: e.target.value }) }),
                        React.createElement("div", { className: "flex gap-2" }, [["texte", "📄 Texte"], ["lien", "🔗 Lien"], ["fichier", "📎 Fichier"]].map(([k, l]) => (React.createElement("button", { key: k, onClick: () => setMf({ ...mf, type: k }), className: `flex-1 py-2 rounded-lg text-sm border ${mf.type === k ? "border-amber-500 bg-amber-50 font-medium" : "border-stone-200"}` }, l)))),
                        mf.type === "texte" && React.createElement("textarea", { className: input, rows: 6, placeholder: "\u00C9crivez la le\u00E7on ici\u2026", value: mf.text, onChange: (e) => setMf({ ...mf, text: e.target.value }) }),
                        mf.type === "lien" && React.createElement("input", { className: input, placeholder: "https://\u2026 (YouTube, Google Drive, site web)", value: mf.url, onChange: (e) => setMf({ ...mf, url: e.target.value }) }),
                        mf.type === "fichier" && (React.createElement("div", null,
                            React.createElement("input", { type: "file", accept: "application/pdf,audio/*,video/*,image/*,.doc,.docx,.ppt,.pptx", onChange: (e) => setMf({ ...mf, file: e.target.files[0] || null }), className: "text-sm w-full" }),
                            React.createElement("p", { className: "text-xs text-stone-400 mt-1" }, "PDF ou image l\u00E9gers (700 Ko maximum), partag\u00E9s avec tous les membres. Pour une vid\u00E9o ou un gros fichier, choisissez \uD83D\uDD17 Lien (Drive ou YouTube)."))),
                        React.createElement("button", { onClick: addModule, disabled: busy, className: "w-full bg-amber-500 disabled:bg-stone-300 text-white rounded-lg py-2 font-medium hover:bg-amber-600" }, busy ? "Enregistrement…" : "Enregistrer le module"))),
                    mod ? (React.createElement(Card, { className: "p-6 space-y-4" },
                        React.createElement("h3", { className: "text-xl text-stone-900" }, mod.title),
                        mod.type === "texte" && React.createElement("p", { className: "text-stone-700 leading-relaxed whitespace-pre-wrap" }, mod.text),
                        mod.type === "lien" && (React.createElement("div", { className: "space-y-3" },
                            ytEmbed(mod.url) && React.createElement("iframe", { src: ytEmbed(mod.url), title: mod.title, allowFullScreen: true, className: "w-full rounded-xl", style: { aspectRatio: "16 / 9" } }),
                            React.createElement("a", { href: mod.url, target: "_blank", rel: "noopener noreferrer", className: "inline-block text-sm font-medium text-amber-700 hover:text-amber-800 break-all" },
                                "Ouvrir : ",
                                mod.url))),
                        mod.type === "fichier" && React.createElement(FileView, { m: mod, orgId: user.orgId }),
                        React.createElement("button", { onClick: () => toggleDone(course, mod), className: `w-full py-2.5 rounded-xl text-sm font-medium ${doneOf(course)[mod.id] ? "bg-emerald-100 text-emerald-700" : "bg-indigo-950 text-amber-50 hover:bg-indigo-900"}` }, doneOf(course)[mod.id] ? "Terminé ✓ (annuler)" : "Marquer comme terminé"))) : !showMod && React.createElement(Card, { className: "p-6 text-sm text-stone-400" }, "Choisissez un module pour commencer."),
                    React.createElement(Evaluation, { key: course.id, course: course, base: base, user: user, canManage: canManage, onSave: (quiz) => updateCourse(course.id, (c) => ({ ...c, quiz })) })))));
    }
    return (React.createElement("div", { className: "space-y-5" },
        React.createElement("div", { className: "flex items-center justify-between flex-wrap gap-3" },
            React.createElement("div", null,
                React.createElement("h2", { className: "text-2xl text-stone-900" }, "Formation Chr\u00E9tienne"),
                React.createElement("p", { className: "text-stone-500 text-sm mt-1" }, "Biblioth\u00E8que de cours structur\u00E9s.")),
            canManage && React.createElement("div", { className: "flex gap-2 flex-wrap" },
                PACK_COURS.some((p) => !courses.some((c) => c.id === p.id)) && React.createElement("button", { onClick: () => setCourses([...courses, ...PACK_COURS.filter((p) => !courses.some((c) => c.id === p.id))]), className: "bg-amber-500 text-stone-900 px-4 py-2.5 rounded-xl text-sm font-medium hover:bg-amber-400" }, "\uD83D\uDCDA Ajouter les cours d\u2019affermissement et d\u2019\u00E9vang\u00E9lisation"),
                React.createElement("button", { onClick: () => setShowForm((v) => !v), className: "bg-indigo-950 text-amber-50 px-4 py-2.5 rounded-xl text-sm font-medium hover:bg-indigo-900" }, "+ Nouveau cours"))),
        showForm && (React.createElement(Card, { className: "p-5 grid sm:grid-cols-3 gap-3" },
            React.createElement("input", { className: `${input} sm:col-span-2`, placeholder: "Titre du cours", value: form.title, onChange: (e) => setForm({ ...form, title: e.target.value }) }),
            React.createElement("select", { className: input, value: form.format, onChange: (e) => setForm({ ...form, format: e.target.value }) }, ["Texte", "Vidéo", "Audio", "PDF", "Mixte"].map((f) => React.createElement("option", { key: f }, f))),
            React.createElement("button", { onClick: addCourse, className: "sm:col-span-3 bg-amber-500 text-white rounded-lg py-2 font-medium hover:bg-amber-600" }, "Cr\u00E9er le cours et ajouter du contenu"))),
        React.createElement(Accompagnement, { base: base, user: user }),
        React.createElement("div", { className: "grid sm:grid-cols-2 gap-4" }, courses.map((c) => {
            const d = doneCount(c), n = c.modules.length, p = n ? Math.round((d / n) * 100) : 0;
            return (React.createElement(Card, { key: c.id, className: "p-5" },
                React.createElement("div", { className: "flex items-start justify-between" },
                    React.createElement("div", { className: "p-2.5 rounded-lg bg-emerald-50 text-lg" }, "\uD83D\uDCD6"),
                    React.createElement("div", { className: "flex items-center gap-2" },
                        n > 0 && p >= 100 && React.createElement("span", { className: "text-xs bg-emerald-500 text-white px-2 py-0.5 rounded-full" }, "\u2713 Certifi\u00E9"),
                        canManage && React.createElement("button", { onClick: () => removeCourse(c), title: "Supprimer le cours", className: "text-stone-400 hover:text-rose-600 text-sm" }, "\uD83D\uDDD1\uFE0F"))),
                React.createElement("h3", { className: "text-lg text-stone-900 mt-3" }, c.title),
                React.createElement("p", { className: "text-xs text-stone-500 mt-1" },
                    n,
                    " module",
                    n !== 1 ? "s" : "",
                    " \u00B7 ",
                    c.format),
                React.createElement("div", { className: "w-full h-2 bg-stone-100 rounded-full mt-4 overflow-hidden" },
                    React.createElement("div", { className: "h-full bg-amber-500", style: { width: `${p}%` } })),
                React.createElement("div", { className: "flex items-center justify-between mt-2" },
                    React.createElement("span", { className: "text-xs text-stone-500" },
                        d,
                        "/",
                        n,
                        " modules termin\u00E9s"),
                    React.createElement("button", { onClick: () => openCourse(c), className: "text-xs font-medium text-amber-700 hover:text-amber-800" }, d === 0 ? "Commencer →" : p >= 100 ? "Revoir →" : "Continuer →"))));
        }))));
}
function Assistant() {
    const [messages, setMessages] = useState([
        { role: "assistant", text: "Paix sur toi ! Pose-moi une question sur la Bible ou la vie chrétienne." }
    ]);
    const [input, setInput] = useState("");
    const [busy, setBusy] = useState(false);
    const VERSES = [
        "Pour l'épreuve : Psaume 34:19 — le Seigneur est proche de ceux qui ont le cœur brisé.",
        "Pour la crainte : Ésaïe 41:10 — ne crains rien, car je suis avec toi.",
        "Pour la sagesse : Jacques 1:5 — demande à Dieu, qui donne à tous simplement.",
        "Pour la paix : Philippiens 4:6-7 — ne vous inquiétez de rien, priez en tout.",
    ];
    const KEYWORDS = [[/peur|crainte|angoiss|stress/i, 1], [/sagesse|décision|choix|conseil/i, 2], [/paix|inquiet|souci/i, 3], [/épreuve|souffr|malad|deuil|triste|difficile/i, 0]];
    const pickVerse = (q) => { const hit = KEYWORDS.find(([re]) => re.test(q)); return VERSES[hit ? hit[1] : Math.floor(Math.random() * VERSES.length)]; };
    const send = async () => {
        const q = input.trim();
        if (!q || busy)
            return;
        const next = [...messages, { role: "user", text: q }];
        setMessages(next);
        setInput("");
        setBusy(true);
        let reply = null;
        try {
            const token = await (auth.currentUser ? auth.currentUser.getIdToken() : Promise.reject(new Error("offline")));
            const r = await fetch(API_BASE + "/.netlify/functions/assistant", { method: "POST", headers: { "Content-Type": "application/json", Authorization: "Bearer " + token }, body: JSON.stringify({ messages: next.slice(1).slice(-10).map((m) => ({ role: m.role, content: m.text })) }) });
            if (r.ok)
                reply = (await r.json()).reply;
            else if (r.status === 429) {
                const j = await r.json().catch(() => ({}));
                const h = j.retryMin >= 60 ? Math.ceil(j.retryMin / 60) + " h" : (j.retryMin || 1) + " min";
                reply = j.error === "limit" ? `Vous avez atteint la limite de ${j.limit || 20} questions par jour. Réessayez dans environ ${h}. En attendant : ${pickVerse(q)}` : "Une autre question est en cours. Réessayez dans un instant.";
            }
        }
        catch (err) { }
        setMessages((m) => [...m, { role: "assistant", text: reply || "Je ne peux pas répondre en ligne pour le moment. Pour approfondir : " + pickVerse(q) }]);
        setBusy(false);
    };
    return (React.createElement("div", { className: "space-y-5" },
        React.createElement("div", null,
            React.createElement("h2", { className: "text-2xl text-stone-900" }, "Assistant biblique"),
            React.createElement("p", { className: "text-stone-500 text-sm mt-1" }, "R\u00E9ponses en ligne ; sans connexion, simples suggestions de versets.")),
        React.createElement(Card, { className: "flex flex-col p-0 overflow-hidden", style: { minHeight: 420 } },
            React.createElement("div", { className: "flex-1 overflow-y-auto p-5 space-y-4" }, messages.map((m, i) => (React.createElement("div", { key: i, className: `flex ${m.role === "user" ? "justify-end" : "justify-start"}` },
                React.createElement("div", { className: `max-w-[80%] rounded-2xl px-4 py-2.5 text-sm leading-relaxed ${m.role === "user" ? "bg-indigo-950 text-amber-50" : "bg-amber-50 text-stone-800"}` }, m.text))))),
            React.createElement("div", { className: "border-t border-stone-100 p-3 flex gap-2" },
                React.createElement("input", { value: input, onChange: (e) => setInput(e.target.value), onKeyDown: (e) => e.key === "Enter" && send(), placeholder: "\u00C9cris ta question...", className: "flex-1 px-3 py-2.5 rounded-xl border border-stone-300 text-sm" }),
                React.createElement("button", { onClick: send, disabled: busy, className: "bg-amber-500 hover:bg-amber-600 disabled:bg-stone-300 text-white px-4 rounded-xl text-sm" }, busy ? "…" : "Envoyer")))));
}
function Prieres({ prayers, setPrayers, user }) {
    const [subject, setSubject] = useState("");
    const [ptab, setPtab] = useState("en cours");
    const addPrayer = () => {
        if (!subject.trim())
            return;
        setPrayers([{ id: uid(), subject, requester: user.name, createdBy: user.uid, status: "en cours", date: new Date().toISOString().slice(0, 10) }, ...prayers]);
        setSubject("");
    };
    const markAnswered = (id) => setPrayers(prayers.map((p) => p.id === id ? { ...p, status: "exaucé" } : p));
    return (React.createElement("div", { className: "space-y-5" },
        React.createElement("div", null,
            React.createElement("h2", { className: "text-2xl text-stone-900" }, "Gestion des Pri\u00E8res"),
            React.createElement("p", { className: "text-stone-500 text-sm mt-1" }, "Sujets de pri\u00E8re, suivi et t\u00E9moignages.")),
        React.createElement("div", { className: "m-card p-3 flex gap-2" },
            React.createElement("input", { value: subject, onChange: (e) => setSubject(e.target.value), placeholder: "Partager un sujet de pri\u00E8re\u2026", className: "m-input flex-1" }),
            React.createElement("button", { onClick: addPrayer, className: "m-btn navy" }, "Publier")),
        React.createElement("div", { className: "m-seg" }, [["en cours", "À prier"], ["exaucé", "Exaucées"]].map(([k, l]) => React.createElement("button", { key: k, onClick: () => setPtab(k), className: ptab === k ? "on" : "" },
            l,
            " \u00B7 ",
            prayers.filter((p) => (p.status === "exaucé") === (k === "exaucé")).length))),
        React.createElement("div", { className: "m-list" },
            prayers.filter((p) => (p.status === "exaucé") === (ptab === "exaucé")).length === 0 && React.createElement("p", { className: "text-center text-sm text-stone-400 py-6" }, "Aucune pri\u00E8re dans cette liste."),
            prayers.filter((p) => (p.status === "exaucé") === (ptab === "exaucé")).map((p) => (React.createElement("article", { key: p.id, className: "m-card p-4" },
                React.createElement("p", { className: "text-xs font-semibold", style: { color: p.status === "exaucé" ? "#17734F" : "#8A560A" } }, p.status === "exaucé" ? "Témoignage" : "À prier"),
                React.createElement("h3", { className: "text-lg mt-0.5", style: { fontFamily: "var(--m-serif)" } }, p.subject),
                React.createElement("p", { className: "text-[13px] text-stone-500 mt-1" },
                    "par ",
                    p.requester,
                    " \u00B7 ",
                    p.date),
                p.testimony && React.createElement("p", { className: "text-xs text-stone-600 mt-2 italic" },
                    "\u00AB ",
                    p.testimony,
                    " \u00BB"),
                p.status !== "exaucé" && React.createElement("button", { onClick: () => markAnswered(p.id), className: "m-btn out mt-3", style: { minHeight: 44 } },
                    React.createElement(Ico, { n: "check", size: 18 }),
                    " Marquer comme exauc\u00E9")))))));
}
function Evenements({ events, setEvents, user, base }) {
    const [showForm, setShowForm] = useState(false);
    const [form, setForm] = useState({ title: "", date: "", location: "" });
    const canAdd = user.role !== "nouveau_converti";
    const register = (id) => {
        if (!base)
            return;
        db.doc(`${base}/events/${id}`).update({ ["regs." + user.uid]: true }).catch((err) => window.alert("Inscription impossible : " + err.message));
    };
    const addEvent = () => {
        if (!form.title.trim() || !form.date)
            return;
        setEvents([...events, { id: uid(), title: form.title.trim(), date: form.date, location: form.location.trim() || "À préciser", createdBy: user.uid, regs: {} }]);
        setForm({ title: "", date: "", location: "" });
        setShowForm(false);
    };
    const removeEvent = (e) => { if (window.confirm(`Supprimer « ${e.title} » ?`))
        setEvents(events.filter((x) => x.id !== e.id)); };
    const sorted = [...events].sort((a, b) => a.date.localeCompare(b.date));
    return (React.createElement("div", { className: "space-y-5" },
        React.createElement("div", { className: "flex items-center justify-between flex-wrap gap-3" },
            React.createElement("div", null,
                React.createElement("h2", { className: "text-2xl text-stone-900" }, "\u00C9v\u00E9nements"),
                React.createElement("p", { className: "text-stone-500 text-sm mt-1" }, "Campagnes, s\u00E9minaires et conf\u00E9rences.")),
            canAdd && React.createElement("button", { onClick: () => setShowForm((v) => !v), className: "bg-indigo-950 text-amber-50 px-4 py-2.5 rounded-xl text-sm font-medium hover:bg-indigo-900" }, "+ Nouvel \u00E9v\u00E9nement")),
        showForm && (React.createElement(Card, { className: "p-5 grid sm:grid-cols-3 gap-3" },
            React.createElement("input", { placeholder: "Titre", value: form.title, onChange: (e) => setForm({ ...form, title: e.target.value }), className: "px-3 py-2 rounded-lg border border-stone-300 sm:col-span-3" }),
            React.createElement("input", { type: "date", value: form.date, onChange: (e) => setForm({ ...form, date: e.target.value }), className: "px-3 py-2 rounded-lg border border-stone-300" }),
            React.createElement("input", { placeholder: "Lieu", value: form.location, onChange: (e) => setForm({ ...form, location: e.target.value }), className: "px-3 py-2 rounded-lg border border-stone-300 sm:col-span-2" }),
            React.createElement("button", { onClick: addEvent, className: "sm:col-span-3 bg-amber-500 text-white rounded-lg py-2 font-medium hover:bg-amber-600" }, "Enregistrer l'\u00E9v\u00E9nement"))),
        React.createElement("div", { className: "space-y-3" }, sorted.map((e) => {
            const past = e.date < today();
            return (React.createElement(Card, { key: e.id, className: `p-5 flex items-center justify-between flex-wrap gap-3 ${past ? "opacity-60" : ""}` },
                React.createElement("div", null,
                    React.createElement("p", { className: "font-medium text-stone-800" }, e.title),
                    React.createElement("p", { className: "text-xs text-stone-500 flex items-center gap-3 mt-1" },
                        React.createElement("span", null,
                            "\uD83D\uDCC5 ",
                            e.date),
                        React.createElement("span", null,
                            "\uD83D\uDCCD ",
                            e.location))),
                React.createElement("div", { className: "flex items-center gap-3" },
                    React.createElement("span", { className: "text-xs text-stone-500" },
                        Object.keys(e.regs || {}).length,
                        " inscrits"),
                    canAdd && React.createElement("button", { onClick: () => removeEvent(e), title: "Supprimer l'\u00E9v\u00E9nement", className: "text-stone-400 hover:text-rose-600 text-sm" }, "\uD83D\uDDD1\uFE0F"),
                    past ? React.createElement("span", { className: "text-xs text-stone-400" }, "Termin\u00E9") : (React.createElement("button", { onClick: () => register(e.id), disabled: !!(e.regs || {})[user.uid], className: "bg-amber-500 disabled:bg-emerald-500 text-white text-xs font-medium px-3 py-2 rounded-lg hover:bg-amber-600" }, (e.regs || {})[user.uid] ? "Inscrit ✓" : "S'inscrire")))));
        }))));
}
function Cartographie({ contacts, user }) {
    const { list: ZONES, custom, add: addZone, remove: removeZone } = React.useContext(ZonesCtx);
    const canDel = ["org_admin", "asm_admin"].includes(user.role);
    const max = Math.max(1, ...ZONES.map((z) => contacts.filter((c) => c.zone === z).length));
    return (React.createElement("div", { className: "space-y-5" },
        React.createElement("div", null,
            React.createElement("h2", { className: "text-2xl text-stone-900" }, "Cartographie Missionnaire"),
            React.createElement("p", { className: "text-stone-500 text-sm mt-1" }, "Zones \u00E9vang\u00E9lis\u00E9es \u00E0 Brazzaville.")),
        React.createElement("button", { onClick: () => { const n = window.prompt("Nom du nouveau quartier :"); if (n && !addZone(n))
                window.alert("Nom trop court."); }, className: "bg-amber-500 text-stone-900 px-4 py-2.5 rounded-xl text-sm font-medium hover:bg-amber-600" }, "\uFF0B Ajouter un quartier"),
        React.createElement("div", { className: "grid sm:grid-cols-2 lg:grid-cols-3 gap-4" }, ZONES.map((z) => {
            const count = contacts.filter((c) => c.zone === z).length;
            const intensity = count / max;
            return (React.createElement(Card, { key: z, className: "p-5" },
                React.createElement("div", { className: "flex items-center justify-between mb-3" },
                    React.createElement("p", { className: "font-medium text-stone-800" },
                        "\uD83D\uDCCD ",
                        z),
                    React.createElement("span", { className: "text-xs text-stone-500 flex items-center gap-2" },
                        count,
                        " contact",
                        count !== 1 ? "s" : "",
                        canDel && count === 0 && custom.some((c) => c.name === z) && React.createElement("button", { title: "Supprimer ce quartier", onClick: () => { if (window.confirm(`Supprimer le quartier « ${z} » ?`))
                                removeZone(custom.find((c) => c.name === z).id); }, className: "text-stone-400 hover:text-rose-600" }, "\uD83D\uDDD1\uFE0F"))),
                React.createElement("div", { className: "w-full h-2.5 bg-stone-100 rounded-full overflow-hidden" },
                    React.createElement("div", { className: "h-full bg-amber-600", style: { width: `${Math.max(6, intensity * 100)}%` } })),
                React.createElement("p", { className: "text-xs text-stone-400 mt-2" }, count === 0 ? "Secteur non encore atteint" : intensity > 0.6 ? "Secteur activement travaillé" : "Présence en développement")));
        }))));
}
function RapportMensuel({ contacts }) {
    const brand = useBrand();
    const [month, setMonth] = useState(() => todayStr().slice(0, 7));
    const [msg, setMsg] = useState("");
    const [y, m] = month.split("-").map(Number);
    const from = Date.UTC(y, m - 1, 1), to = Date.UTC(y, m, 1);
    const inMonth = (t) => t >= from && t < to;
    const label = new Date(from).toLocaleDateString("fr-FR", { month: "long", year: "numeric", timeZone: "UTC" });
    const fresh = contacts.filter((c) => (c.date || "").startsWith(month));
    const noteList = contacts.flatMap((c) => (c.notes || []).filter((n) => n && inMonth(n.at)).map((n) => ({ c, by: n.by || "?" })));
    const followed = new Set(noteList.map((x) => x.c.id)).size;
    const waiting = contacts.filter(followDue).length;
    const stageLine = STAGES.map((st) => `${st.label} : ${contacts.filter((c) => c.stage === st.key).length}`).join(" · ");
    const names = [...new Set([...fresh.map((c) => c.assignedTo), ...noteList.map((x) => x.by)])].filter(Boolean);
    const perPerson = names.map((n) => ({ n, nouveaux: fresh.filter((c) => c.assignedTo === n).length, notes: noteList.filter((x) => x.by === n).length }));
    const text = [`${brand.name} — Rapport de ${label}`, "", `Nouvelles personnes rencontrées : ${fresh.length}`, `Personnes suivies (au moins une note) : ${followed}`, `Notes de suivi ajoutées : ${noteList.length}`, `À recontacter aujourd'hui : ${waiting}`, `Situation actuelle (${contacts.length} personnes) : ${stageLine}`, ...(perPerson.length ? ["", "Par personne :", ...perPerson.map((p) => `- ${p.n} : ${p.nouveaux} nouveau(x), ${p.notes} note(s)`)] : [])].join("\n");
    const share = async () => {
        try {
            if (navigator.share) {
                await navigator.share({ title: `Rapport ${label}`, text });
                return;
            }
            if (navigator.clipboard) {
                await navigator.clipboard.writeText(text);
                setMsg("Rapport copié : collez-le dans WhatsApp ou un e-mail.");
                return;
            }
        }
        catch (e) {
            if (e && e.name === "AbortError")
                return;
        }
        downloadFile(`rapport-${month}.txt`, text, "text/plain");
    };
    return (React.createElement(Card, { className: "p-5" },
        React.createElement("h3", { className: "text-lg text-stone-900 mb-3" }, "\uD83D\uDCC4 Rapport du mois"),
        React.createElement("input", { type: "month", value: month, max: todayStr().slice(0, 7), onChange: (e) => { if (e.target.value) {
                setMonth(e.target.value);
                setMsg("");
            } }, className: "px-3 py-2 rounded-lg border border-stone-300 text-sm mb-4" }),
        React.createElement("div", { className: "grid grid-cols-2 gap-3 text-center" }, [[fresh.length, "Nouvelles personnes"], [followed, "Personnes suivies"], [noteList.length, "Notes de suivi"], [waiting, "À recontacter"]].map(([v, l]) => (React.createElement("div", { key: l, className: "rounded-xl bg-stone-50 p-3" },
            React.createElement("p", { className: "text-2xl text-stone-900" }, v),
            React.createElement("p", { className: "text-xs text-stone-500" }, l))))),
        perPerson.length > 0 && React.createElement("div", { className: "mt-4 space-y-1 text-sm text-stone-700" }, perPerson.map((p) => React.createElement("p", { key: p.n },
            p.n,
            " : ",
            p.nouveaux,
            " nouveau(x), ",
            p.notes,
            " note(s)"))),
        React.createElement("p", { className: "text-xs text-stone-500 mt-3" },
            "Situation actuelle : ",
            stageLine,
            ". Les passages d'une \u00E9tape \u00E0 l'autre ne sont pas enregistr\u00E9s dans l'historique ; \u00AB \u00C0 recontacter \u00BB est l'\u00E9tat d'aujourd'hui."),
        React.createElement("button", { onClick: share, className: "mt-3 bg-indigo-950 text-amber-50 px-4 py-2.5 rounded-xl text-sm font-medium hover:bg-indigo-900" }, "Partager le rapport"),
        msg && React.createElement("p", { className: "text-sm text-emerald-700 mt-2" }, msg)));
}
function Statistiques({ contacts, onBackup, onRestore }) {
    const [, bump] = useState(0);
    const [rest, setRest] = useState(null);
    const last = (() => { try {
        return Number(localStorage.getItem("m365_last_backup")) || 0;
    }
    catch (e) {
        return 0;
    } })();
    const days = last ? Math.floor((Date.now() - last) / 86400000) : null;
    const evangelists = [...new Set(contacts.map((c) => c.assignedTo))];
    const perf = evangelists.map((name) => ({ name, contacts: contacts.filter((c) => c.assignedTo === name).length }));
    const max = Math.max(1, ...perf.map((p) => p.contacts));
    return (React.createElement("div", { className: "space-y-5" },
        React.createElement("div", null,
            React.createElement("h2", { className: "text-2xl text-stone-900" }, "Statistiques et Rapports"),
            React.createElement("p", { className: "text-stone-500 text-sm mt-1" }, "Vue d'ensemble de l'impact missionnaire.")),
        React.createElement(RapportMensuel, { contacts: contacts }),
        React.createElement(Card, { className: "p-5" },
            React.createElement("h3", { className: "text-lg text-stone-900 mb-4" }, "Performance des \u00E9vang\u00E9listes"),
            perf.map((p) => React.createElement(BarRow, { key: p.name, label: p.name, value: p.contacts, max: max, color: "var(--p900)" }))),
        React.createElement(Card, { className: "p-5" },
            React.createElement("h3", { className: "text-lg text-stone-900 mb-4" }, "R\u00E9partition par \u00E9tape"),
            React.createElement(DonutChart, { segments: STAGES.map((st) => ({ name: st.label, value: contacts.filter((c) => c.stage === st.key).length, color: STAGE_STYLE[st.key][2] })) }),
            React.createElement("p", { className: "text-xs text-stone-500 mt-3" },
                contacts.length ? Math.round((contacts.filter((c) => c.stage === "fruit").length / contacts.length) * 100) : 0,
                " % des personnes suivies ont port\u00E9 du fruit.")),
        React.createElement(Card, { className: "p-5" },
            React.createElement("h3", { className: "text-lg text-stone-900 mb-2" }, "\uD83D\uDCBE Sauvegarde"),
            React.createElement("p", { className: "text-sm text-stone-600" }, "T\u00E9l\u00E9charge une copie de votre assembl\u00E9e : contacts (avec notes), pri\u00E8res, \u00E9v\u00E9nements, cours et quartiers ajout\u00E9s. Les fichiers joints aux cours ne sont pas inclus. Gardez-la en lieu s\u00FBr : elle contient des donn\u00E9es personnelles."),
            React.createElement("button", { onClick: () => { onBackup && onBackup(); bump((n) => n + 1); }, className: "mt-3 bg-indigo-950 text-amber-50 px-4 py-2.5 rounded-xl text-sm font-medium hover:bg-indigo-900" }, "T\u00E9l\u00E9charger une sauvegarde"),
            React.createElement("p", { className: `text-xs mt-3 ${days === null || days > 30 ? "text-rose-600" : "text-stone-500"}` }, days === null ? "Aucune sauvegarde faite sur cet appareil. Pensez à en faire une régulièrement." : days === 0 ? "Dernière sauvegarde : aujourd’hui." : `Dernière sauvegarde : il y a ${days} jour${days > 1 ? "s" : ""}${days > 30 ? ". Il est temps d’en refaire une." : "."}`)),
        React.createElement(Card, { className: "p-5" },
            React.createElement("h3", { className: "text-lg text-stone-900 mb-2" }, "\u267B\uFE0F Restauration"),
            React.createElement("p", { className: "text-sm text-stone-600" }, "Choisissez un fichier de sauvegarde de CETTE assembl\u00E9e. L\u2019application recr\u00E9e ce qui a disparu (contacts, pri\u00E8res, \u00E9v\u00E9nements, cours, quartiers) sans rien \u00E9craser ni supprimer : vous voyez d\u2019abord un aper\u00E7u. Une fiche modifi\u00E9e par erreur n\u2019est pas ramen\u00E9e \u00E0 son ancienne version ; les fichiers joints aux cours ne sont pas restaur\u00E9s."),
            React.createElement("input", { type: "file", accept: ".json,application/json", className: "mt-3 text-sm", onChange: async (e) => {
                    const f = e.target.files && e.target.files[0];
                    e.target.value = "";
                    if (!f)
                        return;
                    try {
                        const data = JSON.parse(await f.text());
                        setRest({ data, report: await onRestore(data, true) });
                    }
                    catch (err) {
                        setRest({ error: err.message || "Fichier illisible." });
                    }
                } }),
            rest && rest.error && React.createElement("p", { className: "text-sm text-rose-600 mt-3" }, rest.error),
            rest && rest.report && (React.createElement("div", { className: "mt-3 space-y-1 text-sm text-stone-700" },
                React.createElement("p", { className: "text-xs text-stone-500" },
                    "Sauvegarde du ",
                    rest.report.date ? new Date(rest.report.date).toLocaleString("fr-FR") : "?"),
                rest.report.parts.map((p) => React.createElement("p", { key: p.label },
                    p.label,
                    " : ",
                    p.todo,
                    " \u00E0 restaurer sur ",
                    p.total,
                    p.done ? " ✓" : "")),
                rest.report.parts.some((p) => p.todo > 0) && !rest.finished && React.createElement("button", { disabled: rest.busy, onClick: async () => {
                        setRest({ ...rest, busy: true });
                        try {
                            const rep = await onRestore(rest.data, false);
                            setRest({ finished: true, report: { ...rep, parts: rep.parts.map((p) => ({ ...p, done: true })) } });
                        }
                        catch (err) {
                            setRest({ error: err.message });
                        }
                    }, className: "mt-2 bg-amber-500 text-white px-4 py-2.5 rounded-xl text-sm font-medium hover:bg-amber-600" }, rest.busy ? "Restauration…" : "Restaurer ce qui manque"),
                rest.finished && React.createElement("p", { className: "text-emerald-700 mt-1" }, "Restauration termin\u00E9e."),
                !rest.report.parts.some((p) => p.todo > 0) && React.createElement("p", { className: "text-emerald-700 mt-1" }, "Rien \u00E0 restaurer : tout est d\u00E9j\u00E0 pr\u00E9sent."))))));
}
function Utilisateurs({ users, me, assemblies }) {
    const isOrg = me.role === "org_admin";
    const low = isOrg ? ["asm_admin", "evangelisateur", "discipulateur", "nouveau_converti"] : ["evangelisateur", "discipulateur", "nouveau_converti"];
    const label = (k) => (ROLES.find((r) => r.key === k) || {}).label || k;
    const options = [...low.map((k) => [k, label(k)]), ["en_attente", "En attente"], ["bloque", "Bloqué"]];
    const canEdit = (u) => u.id !== me.uid && !["org_admin", "platform_admin"].includes(u.role) && (isOrg || u.role !== "asm_admin");
    const asmName = (id) => (assemblies.find((a) => a.id === id) || {}).name || "";
    const upd = (u, patch) => db.collection("users").doc(u.id).update(patch).then(() => { memberNotifs(u, patch, asmName, label).forEach(notify); }).catch((e) => window.alert("Refusé : " + e.message));
    const pending = users.filter((u) => u.role === "en_attente");
    const others = users.filter((u) => u.role !== "en_attente");
    return (React.createElement("div", { className: "space-y-5" },
        React.createElement("div", null,
            React.createElement("h2", { className: "text-2xl text-stone-900" }, "Utilisateurs"),
            React.createElement("p", { className: "text-stone-500 text-sm mt-1" },
                isOrg ? "Les membres de toutes vos assemblées." : "Les membres de votre assemblée.",
                " Seules les personnes que vous approuvez ont acc\u00E8s aux donn\u00E9es.")),
        me.role === "asm_admin" && (assemblies.find((a) => a.id === me.asmId)) && (React.createElement(Card, { className: "p-4 space-y-1" },
            React.createElement("p", { className: "text-xs text-stone-500" }, "Votre assembl\u00E9e"),
            React.createElement("p", { className: "font-semibold text-stone-900" }, assemblies.find((a) => a.id === me.asmId).name),
            React.createElement(RenameAsm, { orgId: me.orgId, a: assemblies.find((a) => a.id === me.asmId) }))),
        pending.length > 0 && (React.createElement(Card, { className: "border-amber-300 divide-y divide-stone-100" },
            React.createElement("p", { className: "p-4 text-sm font-medium text-amber-800" },
                "\u23F3 ",
                pending.length,
                " demande",
                pending.length > 1 ? "s" : "",
                " \u00E0 valider"),
            pending.map((u) => (React.createElement("div", { key: u.id, className: "p-4 space-y-3" },
                React.createElement("div", { className: "flex items-center gap-3" },
                    React.createElement(Avatar, { name: u.name }),
                    React.createElement("div", { className: "min-w-0" },
                        React.createElement("p", { className: "font-semibold text-stone-900" }, u.name),
                        React.createElement("p", { className: "text-xs text-stone-500" },
                            u.email,
                            isOrg && asmName(u.asmId) ? " · " + asmName(u.asmId) : ""))),
                React.createElement("div", { className: "flex gap-2" },
                    React.createElement("button", { onClick: () => upd(u, { role: "nouveau_converti" }), className: "m-btn gold flex-1" },
                        React.createElement(Ico, { n: "check", size: 18 }),
                        " Approuver"),
                    React.createElement("button", { onClick: () => upd(u, { role: "bloque" }), className: "m-btn out flex-1" },
                        React.createElement(Ico, { n: "x", size: 18 }),
                        " Refuser"))))))),
        React.createElement(Card, { className: "divide-y divide-stone-100" }, others.map((u) => {
            const opts = options.some(([k]) => k === u.role) ? options : [[u.role, label(u.role)], ...options];
            return (React.createElement("div", { key: u.id, className: "p-4 flex items-center justify-between gap-3 flex-wrap" },
                React.createElement("div", { className: "flex items-center gap-3 min-w-0" },
                    React.createElement(Avatar, { name: u.name }),
                    React.createElement("div", { className: "min-w-0" },
                        React.createElement("p", { className: "font-semibold text-stone-900" },
                            u.name,
                            u.id === me.uid ? " (vous)" : ""),
                        React.createElement("p", { className: "text-xs text-stone-500" },
                            u.email,
                            isOrg && asmName(u.asmId) ? " · " + asmName(u.asmId) : ""))),
                React.createElement("div", { className: "flex gap-2 flex-wrap" },
                    isOrg && canEdit(u) && React.createElement("select", { value: u.asmId, onChange: (e) => upd(u, { asmId: e.target.value }), className: "px-3 py-2 rounded-lg border border-stone-300 text-sm" }, assemblies.map((a) => React.createElement("option", { key: a.id, value: a.id }, a.name))),
                    React.createElement("select", { value: u.role, disabled: !canEdit(u), onChange: (e) => upd(u, { role: e.target.value }), className: "px-3 py-2 rounded-lg border border-stone-300 text-sm disabled:bg-stone-100" }, opts.map(([k, l]) => React.createElement("option", { key: k, value: k }, l))))));
        }))));
}
function RenameAsm({ orgId, a }) {
    const [edit, setEdit] = useState(false);
    const [name, setName] = useState(a.name || "");
    const [city, setCity] = useState(a.city || "");
    const [busy, setBusy] = useState(false);
    const save = async () => {
        const n = name.trim();
        if (n.length < 2) {
            window.alert("Le nom doit avoir au moins 2 caractères.");
            return;
        }
        setBusy(true);
        try {
            await db.doc(`orgs/${orgId}/assemblies/${a.id}`).update({ name: n.slice(0, 60), city: city.trim().slice(0, 60) });
            setEdit(false);
        }
        catch (e) {
            window.alert("Modification refusée : " + e.message);
        }
        setBusy(false);
    };
    if (!edit)
        return React.createElement("button", { onClick: () => { setName(a.name || ""); setCity(a.city || ""); setEdit(true); }, className: "inline-flex items-center gap-1 text-xs text-amber-700 font-medium", style: { minHeight: 32 } },
            React.createElement(Ico, { n: "pencil", size: 14 }),
            "Modifier le nom");
    return (React.createElement("div", { className: "space-y-2 pt-1" },
        React.createElement("input", { value: name, onChange: (e) => setName(e.target.value), maxLength: 60, placeholder: "Nom de l\u2019assembl\u00E9e", className: "m-input" }),
        React.createElement("input", { value: city, onChange: (e) => setCity(e.target.value), maxLength: 60, placeholder: "Ville ou quartier", className: "m-input" }),
        React.createElement("div", { className: "flex gap-2" },
            React.createElement("button", { onClick: save, disabled: busy, className: "m-btn gold flex-1" }, "Enregistrer"),
            React.createElement("button", { onClick: () => setEdit(false), className: "m-btn out flex-1" }, "Annuler"))));
}
function Assemblees({ user, assemblies, users }) {
    const [showForm, setShowForm] = useState(false);
    const [form, setForm] = useState({ name: "", city: "" });
    const active = (u) => !["en_attente", "bloque"].includes(u.role);
    const stat = (a, k) => (a.stats && a.stats[k]) || 0;
    const add = async () => {
        if (!form.name.trim())
            return;
        const id = uid() + uid(), code = makeCode(), now = Date.now(), name = form.name.trim();
        const b = db.batch();
        b.set(db.doc(`orgs/${user.orgId}/assemblies/${id}`), { name, city: form.city.trim(), code, stats: { total: 0 }, _ts: now });
        b.set(db.collection("joinCodes").doc(code), { orgId: user.orgId, asmId: id });
        try {
            await b.commit();
            setForm({ name: "", city: "" });
            setShowForm(false);
        }
        catch (e) {
            window.alert("Échec : " + e.message);
        }
    };
    const copy = (c) => { try {
        navigator.clipboard.writeText(c);
    }
    catch (e) { } };
    const totals = [["Assemblées", assemblies.length], ["Membres", users.filter(active).length], ["Âmes suivies", assemblies.reduce((n, a) => n + stat(a, "total"), 0)], ["Fruit porté", assemblies.reduce((n, a) => n + stat(a, "fruit"), 0)]];
    return (React.createElement("div", { className: "space-y-5" },
        React.createElement("div", { className: "flex items-center justify-between flex-wrap gap-3" },
            React.createElement("div", null,
                React.createElement("h2", { className: "text-2xl text-stone-900" }, "Assembl\u00E9es"),
                React.createElement("p", { className: "text-stone-500 text-sm mt-1" }, "Vue d\u2019ensemble de votre \u00E9glise : statistiques et membres, sans les d\u00E9tails des personnes suivies.")),
            React.createElement("button", { onClick: () => setShowForm((v) => !v), className: "bg-indigo-950 text-amber-50 px-4 py-2.5 rounded-xl text-sm font-medium hover:bg-indigo-900" }, "+ Nouvelle assembl\u00E9e")),
        React.createElement("div", { className: "grid grid-cols-2 lg:grid-cols-4 gap-3" }, totals.map(([l, v]) => React.createElement(Card, { key: l, className: "p-4" },
            React.createElement("p", { className: "text-xs text-stone-500" }, l),
            React.createElement("p", { className: "text-2xl text-stone-900 mt-1" }, v)))),
        showForm && (React.createElement(Card, { className: "p-5 grid sm:grid-cols-2 gap-3" },
            React.createElement("input", { placeholder: "Nom de l\u2019assembl\u00E9e", value: form.name, onChange: (e) => setForm({ ...form, name: e.target.value }), className: "px-3 py-2 rounded-lg border border-stone-300" }),
            React.createElement("input", { placeholder: "Ville ou quartier", value: form.city, onChange: (e) => setForm({ ...form, city: e.target.value }), className: "px-3 py-2 rounded-lg border border-stone-300" }),
            React.createElement("button", { onClick: add, className: "sm:col-span-2 bg-amber-500 text-white rounded-lg py-2 font-medium hover:bg-amber-600" }, "Cr\u00E9er l\u2019assembl\u00E9e et son code"))),
        React.createElement("div", { className: "space-y-3" }, assemblies.map((a) => {
            const adm = users.find((u) => u.asmId === a.id && u.role === "asm_admin");
            return (React.createElement(Card, { key: a.id, className: "p-5 space-y-2" },
                React.createElement("div", { className: "flex items-start justify-between gap-3 flex-wrap" },
                    React.createElement("div", null,
                        React.createElement("p", { className: "font-medium text-stone-800" }, a.name),
                        React.createElement("p", { className: "text-xs text-stone-500" },
                            a.city || "—",
                            " \u00B7 ",
                            users.filter((u) => u.asmId === a.id && active(u)).length,
                            " membres")),
                    React.createElement("button", { onClick: () => copy(a.code), title: "Copier le code", className: "text-sm font-mono bg-stone-100 px-3 py-1.5 rounded-lg text-stone-700" },
                        a.code,
                        " \uD83D\uDCCB")),
                React.createElement("p", { className: "text-xs text-stone-500" },
                    "Administrateur : ",
                    adm ? adm.name : "aucun (vous gérez cette assemblée si c’est la vôtre)"),
                React.createElement("p", { className: "text-xs text-stone-500" },
                    "\u00C2mes suivies : ",
                    stat(a, "total"),
                    " \u00B7 Fruit port\u00E9 : ",
                    stat(a, "fruit")),
                React.createElement(RenameAsm, { orgId: user.orgId, a: a })));
        })),
        React.createElement(Card, { className: "p-4 text-sm text-stone-600" }, "Pour nommer l\u2019administrateur d\u2019une assembl\u00E9e : donnez-lui le code ci-dessus, il s\u2019inscrit avec \u00AB Rejoindre \u00BB, puis changez son r\u00F4le dans \u00AB Utilisateurs \u00BB.")));
}
const BOOKS = [["Gen", "Genèse"], ["Exod", "Exode"], ["Lev", "Lévitique"], ["Num", "Nombres"], ["Deut", "Deutéronome"], ["Josh", "Josué"], ["Judg", "Juges"], ["Ruth", "Ruth"], ["1Sam", "1 Samuel"], ["2Sam", "2 Samuel"], ["1Kgs", "1 Rois"], ["2Kgs", "2 Rois"], ["1Chr", "1 Chroniques"], ["2Chr", "2 Chroniques"], ["Ezra", "Esdras"], ["Neh", "Néhémie"], ["Esth", "Esther"], ["Job", "Job"], ["Ps", "Psaumes"], ["Prov", "Proverbes"], ["Eccl", "Ecclésiaste"], ["Song", "Cantique des Cantiques"], ["Isa", "Ésaïe"], ["Jer", "Jérémie"], ["Lam", "Lamentations"], ["Ezek", "Ézéchiel"], ["Dan", "Daniel"], ["Hos", "Osée"], ["Joel", "Joël"], ["Amos", "Amos"], ["Obad", "Abdias"], ["Jonah", "Jonas"], ["Mic", "Michée"], ["Nah", "Nahum"], ["Hab", "Habacuc"], ["Zeph", "Sophonie"], ["Hag", "Aggée"], ["Zech", "Zacharie"], ["Mal", "Malachie"], ["Matt", "Matthieu"], ["Mark", "Marc"], ["Luke", "Luc"], ["John", "Jean"], ["Acts", "Actes"], ["Rom", "Romains"], ["1Cor", "1 Corinthiens"], ["2Cor", "2 Corinthiens"], ["Gal", "Galates"], ["Eph", "Éphésiens"], ["Phil", "Philippiens"], ["Col", "Colossiens"], ["1Thess", "1 Thessaloniciens"], ["2Thess", "2 Thessaloniciens"], ["1Tim", "1 Timothée"], ["2Tim", "2 Timothée"], ["Titus", "Tite"], ["Phlm", "Philémon"], ["Heb", "Hébreux"], ["Jas", "Jacques"], ["1Pet", "1 Pierre"], ["2Pet", "2 Pierre"], ["1John", "1 Jean"], ["2John", "2 Jean"], ["3John", "3 Jean"], ["Jude", "Jude"], ["Rev", "Apocalypse"]];
const BIDX = Object.fromEntries(BOOKS.map((b, i) => [b[0], i]));
const CATALOG = [["lsg", "fr", "Louis Segond 1910"], ["darby-fr", "fr", "Darby (français)"], ["martin1744", "fr", "Martin 1744"], ["kjv", "en", "King James (anglais)"], ["web", "en", "World English Bible"]];
const THEMES = [
    ["Peur et inquiétude", ["Isa 41:10", "Ps 23:4", "2Tim 1:7"]], ["Épreuve et consolation", ["Ps 34:19", "Rom 8:28", "Matt 5:4"]],
    ["Sagesse et décisions", ["Jas 1:5", "Prov 3:5-6", "Prov 9:10"]], ["Paix", ["Phil 4:6-7", "John 14:27", "Isa 26:3"]],
    ["Pardon", ["1John 1:9", "Ps 103:12", "Matt 6:14"]], ["Salut", ["John 3:16", "Rom 10:9", "Eph 2:8-9"]],
    ["Prière", ["Matt 6:6", "1Thess 5:17", "Mark 11:24"]], ["Foi", ["Heb 11:1", "Rom 10:17", "Heb 11:6"]],
    ["Tentation", ["1Cor 10:13", "Jas 4:7", "Matt 26:41"]], ["Famille", ["Josh 24:15", "Prov 22:6", "Ps 127:3"]],
    ["Travail", ["Col 3:23", "Prov 16:3", "Ps 90:17"]], ["Espérance", ["Jer 29:11", "Rom 15:13", "Lam 3:22-23"]],
    ["Amour", ["1Cor 13:4-7", "1John 4:19", "John 13:34"]], ["Évangélisation", ["Matt 28:19-20", "Acts 1:8", "Rom 1:16"]],
];
const bdb = () => new Promise((res, rej) => { const r = indexedDB.open("mission365-bible", 1); r.onupgradeneeded = () => r.result.createObjectStore("v"); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); });
const bPut = async (k, v) => { const d = await bdb(); return new Promise((res, rej) => { const t = d.transaction("v", "readwrite"); t.objectStore("v").put(v, k); t.oncomplete = res; t.onerror = () => rej(t.error); }); };
const bDel = async (k) => { const d = await bdb(); return new Promise((res) => { const t = d.transaction("v", "readwrite"); t.objectStore("v").delete(k); t.oncomplete = res; }); };
const bAll = async () => { const d = await bdb(); return new Promise((res, rej) => { const q = d.transaction("v").objectStore("v").getAll(); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); }); };
const normBible = (j) => {
    const arr = Array.isArray(j) ? j : j && j.books;
    if (!arr || arr.length !== 66)
        throw new Error("format");
    return arr.map((b) => b.chapters.map((c) => (c.verses || c).map((v) => (typeof v === "string" ? v : v.text))));
};
const REF = /^(\w+) (\d+):(\d+)(?:-(\d+))?$/;
const plain = (s) => s.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
function Bible() {
    const [list, setList] = useState(null);
    const [cur, setCur] = useState(null);
    const [tab, setTab] = useState("lire");
    const [adding, setAdding] = useState(false);
    const [bk, setBk] = useState(null);
    const [ch, setCh] = useState(null);
    const [sel, setSel] = useState([]);
    const [q, setQ] = useState("");
    const [hits, setHits] = useState(null);
    const [msg, setMsg] = useState("");
    const reload = async (want) => { const all = await bAll(); setList(all); setCur((c) => want || (all.find((b) => b.abbr === c) ? c : all[0] ? all[0].abbr : null)); };
    useEffect(() => {
        (async () => {
            try {
                const all = await bAll();
                if (!all.some((b) => b.abbr === "lsg") && !localStorage.getItem("m365-lsg-removed")) {
                    const r = await fetch("bible/lsg.json");
                    const j = await r.json();
                    if (Array.isArray(j.data) && j.data.length === 66)
                        await bPut("lsg", { abbr: "lsg", name: j.name, data: j.data });
                }
            }
            catch (e) { }
            reload();
        })();
    }, []);
    if (!list)
        return React.createElement("p", { className: "text-stone-400" }, "Chargement\u2026");
    const ver = list.find((b) => b.abbr === cur);
    const open = (bi, c) => { setTab("lire"); setBk(bi); setCh(c); setSel([]); setAdding(false); };
    const save = async (key, name, j) => { await bPut(key, { abbr: key, name, data: normBible(j) }); await reload(key); setAdding(false); setMsg(""); };
    const install = async (c) => {
        if (c[0] === "lsg") {
            try {
                localStorage.removeItem("m365-lsg-removed");
            }
            catch (e) { }
        }
        setMsg("Téléchargement de " + c[2] + "… (environ 5 Mo)");
        try {
            const r = await fetch(`https://raw.githubusercontent.com/midvash/bible-data/main/versions/${c[1]}/${c[0]}/${c[0]}.json`);
            if (!r.ok)
                throw new Error("http");
            await save(c[0], c[2], await r.json());
        }
        catch (e) {
            setMsg("Échec du téléchargement. Vérifiez votre connexion ou importez un fichier.");
        }
    };
    const importFile = async (e) => {
        const f = e.target.files[0];
        if (!f)
            return;
        try {
            const j = JSON.parse(await f.text());
            await save("u-" + f.name.replace(/\W/g, "").toLowerCase(), (j && (j.name || j.title)) || f.name.replace(/\.json$/i, ""), j);
        }
        catch (err) {
            setMsg("Fichier non reconnu : il faut une Bible complète en JSON (66 livres).");
        }
    };
    const remove = async (b) => { if (window.confirm(`Supprimer « ${b.name} » de cet appareil ?`)) {
        await bDel(b.abbr);
        if (b.abbr === "lsg") {
            try {
                localStorage.setItem("m365-lsg-removed", "1");
            }
            catch (e) { }
        }
        setCur(null);
        await reload();
    } };
    const refText = (r) => { const m = r.match(REF); if (!m || !ver)
        return null; const c = ver.data[BIDX[m[1]]][m[2] - 1]; return c ? c.slice(m[3] - 1, +(m[4] || m[3])).join(" ") : null; };
    const refName = (r) => { const m = r.match(REF); return BOOKS[BIDX[m[1]]][1] + " " + m[2] + ":" + m[3] + (m[4] ? "-" + m[4] : ""); };
    const search = () => {
        const n = plain(q.trim());
        if (n.length < 3) {
            setMsg("Tapez au moins 3 lettres.");
            return;
        }
        setMsg("");
        const out = [];
        ver.data.forEach((b, bi) => b.forEach((c, ci) => c.forEach((t, vi) => { if (out.length < 60 && plain(t).includes(n))
            out.push([bi, ci, vi, t]); })));
        setHits(out);
    };
    const verses = ver && bk !== null && ch !== null ? ver.data[bk][ch] : [];
    const share = () => {
        const ns = [...sel].sort((a, b) => a - b);
        const txt = ns.map((n) => n + " " + verses[n - 1]).join("\n") + "\n— " + BOOKS[bk][1] + " " + (ch + 1) + ":" + ns.join(",") + " (" + ver.name + ")";
        if (navigator.share)
            navigator.share({ text: txt }).catch(() => { });
        else if (navigator.clipboard)
            navigator.clipboard.writeText(txt).then(() => setMsg("Copié ✓"));
    };
    const btn = "px-3 py-2 rounded-lg border border-stone-300 text-sm text-stone-700 hover:bg-stone-100";
    const picker = (React.createElement(Card, { className: "p-5 space-y-3" },
        React.createElement("p", { className: "text-stone-700 text-sm" }, "Ajouter une version (textes du domaine public). Le t\u00E9l\u00E9chargement se fait une seule fois, de pr\u00E9f\u00E9rence en Wi-Fi ; ensuite la Bible fonctionne sans internet."),
        React.createElement("div", { className: "flex flex-wrap gap-2" }, CATALOG.map((c) => React.createElement("button", { key: c[0], disabled: list.some((b) => b.abbr === c[0]), onClick: () => install(c), className: btn + " disabled:opacity-50" },
            list.some((b) => b.abbr === c[0]) ? "✓ " : "⬇️ ",
            c[2]))),
        React.createElement("label", { className: "block text-sm text-stone-600" },
            "Ou importer un fichier .json d\u00E9j\u00E0 re\u00E7u (autre version, partag\u00E9e par WhatsApp\u2026) :",
            React.createElement("input", { type: "file", accept: ".json,application/json", onChange: importFile, className: "block mt-1 text-sm" })),
        msg && React.createElement("p", { className: "text-sm text-amber-700" }, msg)));
    const tabs = [["lire", "📖 Lire"], ["chercher", "🔍 Chercher"], ["themes", "💡 Thèmes"]];
    return (React.createElement("div", { className: "space-y-4" },
        React.createElement("div", { className: "flex items-center justify-between flex-wrap gap-2" },
            React.createElement("h2", { className: "text-2xl text-stone-900" }, "Bible"),
            React.createElement("div", { className: "flex gap-2 items-center" },
                list.length > 1 && React.createElement("select", { value: cur || "", onChange: (e) => { setCur(e.target.value); setHits(null); }, className: "px-2 py-2 rounded-lg border border-stone-300 text-sm" }, list.map((b) => React.createElement("option", { key: b.abbr, value: b.abbr }, b.name))),
                React.createElement("button", { onClick: () => setAdding(!adding), className: btn }, adding ? "Fermer" : "➕ Versions"))),
        (adding || !ver) && picker,
        adding && list.length > 0 && React.createElement("div", { className: "flex flex-wrap gap-2" }, list.map((b) => React.createElement("button", { key: b.abbr, onClick: () => remove(b), className: "text-xs text-stone-500 underline" },
            "Supprimer ",
            b.name))),
        ver && !adding && (React.createElement(React.Fragment, null,
            React.createElement("div", { className: "flex gap-2" }, tabs.map(([k, l]) => React.createElement("button", { key: k, onClick: () => setTab(k), className: `px-3 py-2 rounded-lg text-sm ${tab === k ? "bg-indigo-950 text-amber-50" : "border border-stone-300 text-stone-700"}` }, l))),
            tab === "lire" && (bk === null ? (React.createElement(Card, { className: "p-4 space-y-3" }, [["Ancien Testament", 0, 39], ["Nouveau Testament", 39, 66]].map(([t, a, z]) => (React.createElement("div", { key: t },
                React.createElement("p", { className: "text-xs uppercase text-stone-400 mb-2" }, t),
                React.createElement("div", { className: "flex flex-wrap gap-2" }, BOOKS.slice(a, z).map((b, i) => React.createElement("button", { key: b[0], onClick: () => { setBk(a + i); setCh(null); }, className: btn }, b[1])))))))) : ch === null ? (React.createElement(Card, { className: "p-4 space-y-3" },
                React.createElement("button", { onClick: () => setBk(null), className: "text-sm text-amber-700" }, "\u2190 Livres"),
                React.createElement("p", { className: "text-lg text-stone-800" }, BOOKS[bk][1]),
                React.createElement("div", { className: "flex flex-wrap gap-2" }, ver.data[bk].map((_, c) => React.createElement("button", { key: c, onClick: () => { setCh(c); setSel([]); }, className: "w-11 h-11 rounded-lg border border-stone-300 text-sm hover:bg-amber-50" }, c + 1))))) : (React.createElement(Card, { className: "p-5 space-y-3" },
                React.createElement("div", { className: "flex items-center justify-between" },
                    React.createElement("button", { onClick: () => setCh(null), className: "text-sm text-amber-700" },
                        "\u2190 ",
                        BOOKS[bk][1]),
                    React.createElement("p", { className: "text-stone-800" },
                        BOOKS[bk][1],
                        " ",
                        ch + 1)),
                React.createElement("div", { className: "space-y-1 text-stone-800" }, verses.map((t, i) => React.createElement("p", { key: i, onClick: () => setSel(sel.includes(i + 1) ? sel.filter((x) => x !== i + 1) : [...sel, i + 1]), className: `leading-relaxed cursor-pointer rounded px-1 ${sel.includes(i + 1) ? "bg-amber-100" : ""}` },
                    React.createElement("sup", { className: "text-amber-600 font-semibold mr-1" }, i + 1),
                    t))),
                sel.length > 0 && React.createElement("button", { onClick: share, className: "w-full bg-amber-500 text-white rounded-lg py-2 font-medium" },
                    "Partager / copier ",
                    sel.length,
                    " verset",
                    sel.length > 1 ? "s" : ""),
                msg && React.createElement("p", { className: "text-sm text-emerald-700" }, msg),
                React.createElement("div", { className: "flex justify-between pt-2" },
                    React.createElement("button", { disabled: ch === 0, onClick: () => { setCh(ch - 1); setSel([]); }, className: btn + " disabled:opacity-30" }, "\u2190 Pr\u00E9c\u00E9dent"),
                    React.createElement("button", { disabled: ch >= ver.data[bk].length - 1, onClick: () => { setCh(ch + 1); setSel([]); }, className: btn + " disabled:opacity-30" }, "Suivant \u2192"))))),
            tab === "chercher" && (React.createElement("div", { className: "space-y-3" },
                React.createElement("div", { className: "flex gap-2" },
                    React.createElement("input", { value: q, onChange: (e) => setQ(e.target.value), onKeyDown: (e) => e.key === "Enter" && search(), placeholder: "Un mot ou une expression\u2026", className: "flex-1 px-3 py-2.5 rounded-xl border border-stone-300 text-sm" }),
                    React.createElement("button", { onClick: search, className: "bg-amber-500 text-white px-4 rounded-xl text-sm" }, "Chercher")),
                msg && React.createElement("p", { className: "text-sm text-amber-700" }, msg),
                hits && React.createElement("p", { className: "text-xs text-stone-500" }, hits.length >= 60 ? "60 premiers résultats" : hits.length + " résultat(s)"),
                hits && React.createElement(Card, { className: "divide-y divide-stone-100" }, hits.map(([bi, ci, vi, t], i) => React.createElement("button", { key: i, onClick: () => open(bi, ci), className: "block w-full text-left p-4 hover:bg-amber-50" },
                    React.createElement("p", { className: "text-xs font-semibold text-amber-700" },
                        BOOKS[bi][1],
                        " ",
                        ci + 1,
                        ":",
                        vi + 1),
                    React.createElement("p", { className: "text-sm text-stone-800" }, t)))))),
            tab === "themes" && (React.createElement("div", { className: "space-y-3" }, THEMES.map(([t, refs]) => (React.createElement(Card, { key: t, className: "p-4 space-y-2" },
                React.createElement("p", { className: "text-stone-900 font-medium" }, t),
                refs.map((r) => React.createElement("div", { key: r },
                    React.createElement("button", { onClick: () => open(BIDX[r.match(REF)[1]], r.match(REF)[2] - 1), className: "text-xs font-semibold text-amber-700" }, refName(r)),
                    React.createElement("p", { className: "text-sm text-stone-700" }, refText(r)))))))))))));
}
function Main({ user }) {
    const [view, setView] = useState("dashboard");
    const [sidebarOpen, setSidebarOpen] = useState(false);
    const [orgName, setOrgName] = useState("");
    const brand = useBrand();
    const notifs = useNotifs(user);
    const [gone, setGone] = useState(false);
    const [online, setOnline] = useState(navigator.onLine);
    useEffect(() => { const on = () => setOnline(true), off = () => setOnline(false); window.addEventListener("online", on); window.addEventListener("offline", off); return () => { window.removeEventListener("online", on); window.removeEventListener("offline", off); }; }, []);
    const orgPath = user.orgId ? `orgs/${user.orgId}` : null;
    const base = orgPath && user.asmId ? `${orgPath}/assemblies/${user.asmId}` : null;
    const isOrg = user.role === "org_admin", isAsm = user.role === "asm_admin";
    const [contacts, setContacts, contactsLoaded] = useCollection(base && base + "/contacts", "desc", user.role === "evangelisateur" ? ["assignedUid", user.uid] : null);
    const [prayers, setPrayers] = useCollection(base && base + "/prayers", "desc");
    const [events, setEvents] = useCollection(base && base + "/events", "desc");
    const [courses, setCourses] = useCollection(orgPath && orgPath + "/courses", "asc");
    const [customZones, setCustomZones] = useCollection(orgPath && orgPath + "/zones", "asc");
    const normZ = (t) => t.normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim().toLowerCase();
    const zoneList = [...DEFAULT_ZONES];
    customZones.forEach((z) => { if (z.name && !zoneList.some((x) => normZ(x) === normZ(z.name)))
        zoneList.push(z.name); });
    const zonesValue = {
        list: zoneList, custom: customZones,
        add: (raw) => {
            const name = String(raw || "").trim().replace(/\s+/g, " ").slice(0, 40);
            if (name.length < 2)
                return null;
            const ex = zoneList.find((x) => normZ(x) === normZ(name));
            if (ex)
                return ex;
            setCustomZones([...customZones, { id: uid(), name }]);
            return name;
        },
        remove: (id) => setCustomZones(customZones.filter((z) => z.id !== id)),
    };
    const [users] = useCollection(isOrg || isAsm ? "users" : null, "asc", isOrg ? ["orgId", user.orgId] : isAsm ? ["asmId", user.asmId] : null);
    const [assemblies] = useCollection(isOrg ? orgPath + "/assemblies" : null, "asc");
    const [, setCfgRev] = useState(0);
    const [ownAsm, setOwnAsm] = useState(null);
    useEffect(() => { if (user.role !== "asm_admin" || !base)
        return undefined; return db.doc(base).onSnapshot((d) => setOwnAsm(d.exists ? { ...d.data(), id: d.id } : null), () => { }); }, [user.role, base]);
    const [progress, setProgress] = useProgress(user.uid);
    useEffect(() => orgPath ? db.doc(orgPath).onSnapshot((d) => { if (d.exists) {
        const x = d.data();
        REMIND_DAYS = Number.isInteger(x.remindDays) && x.remindDays >= 0 && x.remindDays <= 60 ? x.remindDays : 7;
        PHONE_CODE = /^\d{1,4}$/.test(x.phoneCode || "") ? x.phoneCode : "";
        setCfgRev((n) => n + 1);
    } setOrgName(d.exists ? d.data().name : ""); if (d.exists && d.data().brand)
        saveBrand({ ...DEFAULT_BRAND, ...d.data().brand }); if (!d.exists && !d.metadata.fromCache)
        setGone(true); }, (e) => { if (e && e.code === "permission-denied")
        setGone(true); }) : undefined, [orgPath]);
    const lastStats = React.useRef("");
    useEffect(() => {
        if (!base || !contactsLoaded || ["nouveau_converti", "evangelisateur"].includes(user.role))
            return;
        const stats = { total: contacts.length, fruit: contacts.filter((c) => c.stage === "fruit").length };
        STAGES.forEach((st) => { stats["s_" + st.key] = contacts.filter((c) => c.stage === st.key).length; });
        const sig = stable(stats);
        if (sig === lastStats.current)
            return;
        lastStats.current = sig;
        db.doc(base).update({ stats }).catch(() => { });
    }, [contacts, contactsLoaded]);
    if (gone)
        return React.createElement(Pending, { role: "gone" });
    const navItems = NAV.filter((n) => n.roles.includes(user.role));
    const ouvrirNotif = (x) => {
        notifs.lire([x.id]);
        let v = KIND_MENU[x.kind] || "dashboard";
        if (v === "suivi" && !navItems.some((i) => i.key === v))
            v = "evangelisation";
        setView(navItems.some((i) => i.key === v) ? v : "dashboard");
    };
    const roleInfo = ROLES.find((r) => r.key === user.role);
    const restoreBackup = async (data, dry) => {
        if (!data || data.app !== "Mission 365")
            throw new Error("Ce fichier n’est pas une sauvegarde Mission 365.");
        if (data.orgId !== user.orgId || data.asmId !== user.asmId)
            throw new Error("Cette sauvegarde appartient à une autre église ou assemblée : elle ne peut pas être restaurée ici.");
        const list = (v) => (Array.isArray(v) ? v.filter((x) => x && typeof x === "object" && typeof x.id === "string" && x.id) : []);
        const parts = [
            ["contacts", "contact", contacts, setContacts, true], ["prayers", "prière", prayers, setPrayers, true], ["events", "événement", events, setEvents, true],
            ["courses", "cours", courses, setCourses, false], ["quartiers", "quartier ajouté", customZones, setCustomZones, false],
        ].map(([key, label, cur, set, mark]) => {
            const have = new Set(cur.map((x) => x.id)), all = list(data[key]);
            return { key, label, set, cur, mark, todo: all.filter((x) => !have.has(x.id)), total: all.length };
        });
        const report = { date: data.date || "", parts: parts.map((p) => ({ label: p.label, total: p.total, todo: p.todo.length })) };
        if (dry)
            return report;
        for (const p of parts) {
            if (!p.todo.length)
                continue;
            const r = await p.set([...p.cur, ...p.todo.map((x) => (p.mark ? { ...x, restored: true } : x))]);
            if (r && r.ok === false)
                throw new Error("Restauration interrompue pendant « " + p.label + " » : " + ((r.error && r.error.message) || "refusée") + ". Relancez-la : ce qui est déjà restauré ne sera pas refait.");
        }
        return report;
    };
    const renderView = () => {
        switch (view) {
            case "dashboard": return React.createElement(Dashboard, { user: user, contacts: contacts, prayers: prayers, events: events, onGo: setView });
            case "evangelisation": return React.createElement(Evangelisation, { contacts: contacts, setContacts: setContacts, user: user });
            case "suivi": return React.createElement(Suivi, { contacts: contacts, setContacts: setContacts, user: user, users: users, base: base });
            case "discipolat": return React.createElement(Discipolat, { contacts: contacts, setContacts: setContacts, user: user });
            case "canaux": return React.createElement(Canaux, { user: user, orgName: orgName });
            case "bible": return React.createElement(Bible, null);
            case "notifications": return React.createElement(NotifPage, { n: notifs, onOpen: ouvrirNotif });
            case "formation": return React.createElement(Formation, { courses: courses, setCourses: setCourses, progress: progress, setProgress: setProgress, user: user, base: base });
            case "assistant": return React.createElement(Assistant, null);
            case "prieres": return React.createElement(Prieres, { prayers: prayers, setPrayers: setPrayers, user: user });
            case "evenements": return React.createElement(Evenements, { events: events, setEvents: setEvents, user: user, base: base });
            case "cartographie": return React.createElement(Cartographie, { contacts: contacts, user: user });
            case "statistiques": return React.createElement(Statistiques, { contacts: contacts, onRestore: restoreBackup, onBackup: () => { downloadFile(`sauvegarde-mission365-${new Date().toISOString().slice(0, 10)}.json`, JSON.stringify({ app: "Mission 365", format: 2, date: new Date().toISOString(), orgId: user.orgId, asmId: user.asmId, counts: { contacts: contacts.length, prayers: prayers.length, events: events.length, courses: courses.length }, contacts, prayers, events, courses, quartiers: customZones }, null, 1), "application/json"); try {
                    localStorage.setItem("m365_last_backup", String(Date.now()));
                }
                catch (e) { } } });
            case "utilisateurs": return React.createElement(Utilisateurs, { users: users, me: user, assemblies: isOrg ? assemblies : ownAsm ? [ownAsm] : [] });
            case "assemblees": return React.createElement(Assemblees, { user: user, assemblies: assemblies, users: users });
            case "personnalisation": return React.createElement(Personnalisation, { orgPath: orgPath });
            default: return null;
        }
    };
    const pending = (users || []).filter((u) => u.role === "en_attente").length;
    const tabDefs = [
        { key: "dashboard", label: "Accueil", icon: "🏠" },
        ...(navItems.some((n) => n.key === "evangelisation") ? [{ key: "evangelisation", label: "Contacts", icon: "👥" }] : navItems.some((n) => n.key === "suivi") ? [{ key: "suivi", label: "Contacts", icon: "👥" }] : [{ key: "formation", label: "Formation", icon: "🎓" }]),
        { key: "canaux", label: "Canaux", icon: "📣" },
        { key: "bible", label: "Bible", icon: "📖" },
    ].filter((t) => navItems.some((n) => n.key === t.key));
    const bell = React.createElement(NotifBell, { n: notifs, userId: user.uid, pending: isOrg || isAsm ? pending : 0, onGo: setView, onOpen: ouvrirNotif, onAll: () => setView("notifications") });
    return (React.createElement("div", { className: "min-h-screen bg-stone-50 flex" },
        React.createElement("aside", { className: `fixed lg:static z-30 inset-y-0 left-0 w-72 bg-indigo-950 text-amber-50 flex flex-col transition-transform ${sidebarOpen ? "translate-x-0" : "-translate-x-full lg:translate-x-0"}` },
            React.createElement("div", { className: "p-5 flex items-center gap-2.5 border-b border-white/10" },
                React.createElement(BrandMark, { brand: brand, size: 36 }),
                React.createElement("div", null,
                    React.createElement("p", { className: "text-lg leading-tight" }, brand.name),
                    React.createElement("p", { className: "text-[11px] text-indigo-300" }, roleInfo === null || roleInfo === void 0 ? void 0 :
                        roleInfo.label,
                        orgName ? " · " + orgName : ""))),
            React.createElement("nav", { className: "flex-1 overflow-y-auto p-3 space-y-1" }, navItems.map((n) => (React.createElement("button", { key: n.key, onClick: () => { setView(n.key); setSidebarOpen(false); }, className: `w-full flex items-center gap-3 px-3 py-2.5 rounded-xl text-sm transition-colors ${view === n.key ? "bg-amber-500 text-indigo-950 font-medium" : "text-indigo-200 hover:bg-white/5"}` },
                React.createElement("span", null, n.emoji),
                " ",
                n.label)))),
            React.createElement("div", { className: "p-3 border-t border-white/10" },
                React.createElement("div", { className: "flex items-center gap-2.5 px-2 py-2" },
                    React.createElement("div", { className: "w-8 h-8 rounded-full bg-amber-500 text-indigo-950 flex items-center justify-center text-sm font-semibold" }, user.name.charAt(0).toUpperCase()),
                    React.createElement("div", { className: "flex-1 min-w-0" },
                        React.createElement("p", { className: "text-sm truncate" }, user.name)),
                    React.createElement("button", { onClick: () => auth.signOut(), title: "Se d\u00E9connecter", className: "p-1.5 text-indigo-300 hover:text-amber-50" }, "\uD83D\uDEAA")))),
        sidebarOpen && React.createElement("div", { className: "fixed inset-0 bg-black/40 z-20 lg:hidden", onClick: () => setSidebarOpen(false) }),
        React.createElement("main", { className: "flex-1 min-w-0" },
            !online && React.createElement("div", { className: "bg-amber-100 text-amber-900 text-sm px-4 py-2 text-center" }, "Hors-ligne : vos modifications seront envoy\u00E9es au retour d\u2019internet."),
            React.createElement("header", { className: "lg:hidden flex items-center gap-3 px-5 pt-4 pb-1", style: { paddingTop: "max(16px, env(safe-area-inset-top))" } },
                React.createElement(BrandMark, { brand: brand, size: 40 }),
                React.createElement("span", { className: "text-xl flex-1 truncate", style: { fontFamily: "var(--m-serif)", fontWeight: 700 } }, brand.name),
                bell),
            React.createElement("div", { className: "hidden lg:flex items-center justify-between px-8 py-3 border-b", style: { background: "#fff", borderColor: "var(--m-line)" } },
                React.createElement("p", { className: "text-sm text-stone-700" },
                    "\uD83C\uDFDB\uFE0F ",
                    orgName || brand.name),
                React.createElement("div", { className: "flex items-center gap-2" },
                    bell,
                    React.createElement("div", { className: "w-8 h-8 rounded-full bg-indigo-950 text-amber-50 flex items-center justify-center text-sm font-semibold" }, user.name.charAt(0).toUpperCase()))),
            React.createElement("div", { className: "p-5 pb-28 lg:p-8 max-w-6xl mx-auto" },
                React.createElement(ZonesCtx.Provider, { value: zonesValue }, renderView()))),
        React.createElement("nav", { className: "tabbar m-tabbar lg:hidden fixed bottom-0 inset-x-0 z-20 flex px-2" },
            tabDefs.map((t) => (React.createElement("button", { key: t.key, onClick: () => setView(t.key), className: `m-tab ${view === t.key ? "on" : ""}` },
                React.createElement(Ico, { n: { dashboard: "home", evangelisation: "users", suivi: "users", formation: "book", bible: "book", canaux: "chat" }[t.key] || "users" }),
                t.label,
                React.createElement("span", { className: "bar" })))),
            React.createElement("button", { onClick: () => setSidebarOpen(true), className: "m-tab" },
                React.createElement(Ico, { n: "more" }),
                "Plus",
                React.createElement("span", { className: "bar" })))));
}
const SESS_KEY = "m365_session";
const readSess = () => { try {
    const x = JSON.parse(localStorage.getItem(SESS_KEY) || "null");
    return x && x.uid && x.profile ? x : null;
}
catch (e) {
    return null;
} };
const saveSess = (uid, profile) => { try {
    localStorage.setItem(SESS_KEY, JSON.stringify({ uid, profile }));
}
catch (e) { } };
const clearSess = () => { try {
    localStorage.removeItem(SESS_KEY);
}
catch (e) { } };
const POST_KINDS = { temoignage: "Témoignage", message: "Message", predication: "Prédication" };
const KIND_STYLE = { temoignage: ["#8A560A", "#FFF1C9"], message: ["#2B4FA3", "#E8EEFB"], predication: ["#17734F", "#E3F4EB"] };
const CHAN_ICONS = ["📣", "🙏", "🔥", "📖", "🕊️", "🎙️"];
const chanVisible = (c, u) => u.role === "platform_admin" || !(c.orgIds || []).length || (c.orgIds || []).includes(u.orgId);
const canPostIn = (c, u) => u.role === "platform_admin" || (c.posters === "leaders" && ["org_admin", "asm_admin"].includes(u.role) && chanVisible(c, u));
const seenKey = (id) => "m365_chan_seen_" + id;
const chanSeen = (id) => { try {
    return +localStorage.getItem(seenKey(id)) || 0;
}
catch (e) {
    return 0;
} };
function useChannels(u) {
    const [list, setList] = useState([]);
    useEffect(() => db.collection("channels").onSnapshot((sn) => setList(sn.docs.map((d) => ({ id: d.id, ...d.data() }))), () => { }), []);
    return list.filter((c) => chanVisible(c, u)).sort((a, b) => (b.lastPostAt || b.createdAt || 0) - (a.lastPostAt || a.createdAt || 0));
}
async function pushChannel(channelId, postId) {
    try {
        if (NATIVE && !API_BASE)
            return;
        const token = await auth.currentUser.getIdToken();
        for (let i = 0; i < 20; i++) {
            const r = await fetch(API_BASE + "/.netlify/functions/channel-push", { method: "POST", headers: { "Content-Type": "application/json", Authorization: "Bearer " + token }, body: JSON.stringify({ channelId, postId }) });
            if (!r.ok || (await r.json()).done !== false)
                break;
        }
    }
    catch (e) { }
}
const fmtPostDate = (t) => new Date(t).toLocaleDateString("fr-FR", { day: "numeric", month: "short", year: "numeric" });
function ChannelFeed({ chan, user, orgName, subscribed, onToggle, onBack }) {
    const [posts, setPosts] = useState([]);
    const [form, setForm] = useState({ kind: "message", text: "", link: "" });
    const [busy, setBusy] = useState(false);
    const [err, setErr] = useState("");
    const platform = user.role === "platform_admin", canPost = canPostIn(chan, user);
    useEffect(() => db.collection(`channels/${chan.id}/posts`).orderBy("at", "desc").limit(40).onSnapshot((sn) => setPosts(sn.docs.map((d) => ({ id: d.id, ...d.data() }))), () => { }), [chan.id]);
    useEffect(() => { try {
        localStorage.setItem(seenKey(chan.id), String(Date.now()));
    }
    catch (e) { } }, [chan.id, posts.length]);
    const inp = "px-3 py-2 rounded-lg border border-stone-300 text-sm w-full";
    const publish = async () => {
        const text = form.text.trim(), link = form.link.trim();
        if (!text) {
            setErr("Écrivez votre message.");
            return;
        }
        if (link && !/^https:\/\/\S+$/.test(link)) {
            setErr("Le lien doit commencer par https://");
            return;
        }
        setBusy(true);
        setErr("");
        try {
            const at = Date.now(), ref = db.collection(`channels/${chan.id}/posts`).doc();
            await ref.set({ kind: form.kind, text: text.slice(0, 2000), ...(link ? { link: link.slice(0, 300) } : {}), authorUid: user.uid, authorName: String(user.name || "").slice(0, 80), orgName: (platform ? "Mission 365" : orgName || "").slice(0, 80), at });
            await db.doc("channels/" + chan.id).update({ lastPostAt: at });
            setForm({ ...form, text: "", link: "" });
            pushChannel(chan.id, ref.id);
        }
        catch (e) {
            setErr("Publication refusée : " + e.message);
        }
        finally {
            setBusy(false);
        }
    };
    const report = (p) => { if (!window.confirm("Signaler ce message à l'administrateur de la plateforme ?"))
        return; db.doc(`channelReports/${p.id}_${user.uid}`).set({ channelId: chan.id, postId: p.id, uid: user.uid, at: Date.now() }).then(() => window.alert("Merci, le message a été signalé.")).catch((e) => window.alert("Action refusée : " + e.message)); };
    const remove = (p) => { if (!window.confirm("Supprimer ce message ?"))
        return; db.doc(`channels/${chan.id}/posts/${p.id}`).delete().catch((e) => window.alert("Action refusée : " + e.message)); };
    return (React.createElement("div", { className: "space-y-4" },
        React.createElement("button", { onClick: onBack, className: "text-sm text-amber-700 font-medium" }, "\u2039 Tous les canaux"),
        React.createElement("div", { className: "flex items-center gap-3" },
            React.createElement("div", { className: "w-12 h-12 rounded-xl bg-amber-100 flex items-center justify-center text-2xl" }, chan.icon || "📣"),
            React.createElement("div", { className: "min-w-0" },
                React.createElement("h2", { className: "text-xl text-stone-900" }, chan.name),
                chan.description && React.createElement("p", { className: "text-xs text-stone-500" }, chan.description))),
        !platform && React.createElement("button", { onClick: onToggle, className: `w-full rounded-xl py-2.5 text-sm font-semibold ${subscribed ? "border border-stone-300 text-stone-600" : "bg-indigo-950 text-amber-50"}` }, subscribed ? "✓ Abonné aux notifications · se désabonner" : "🔔 S'abonner aux notifications de ce canal"),
        canPost && (React.createElement(Card, { className: "p-4 space-y-3" },
            React.createElement("select", { className: inp, value: form.kind, onChange: (e) => setForm({ ...form, kind: e.target.value }) }, Object.entries(POST_KINDS).map(([k, l]) => React.createElement("option", { key: k, value: k }, l))),
            React.createElement("textarea", { className: inp, rows: 4, maxLength: 2000, placeholder: "Partagez un t\u00E9moignage, un message, une pr\u00E9dication\u2026", value: form.text, onChange: (e) => setForm({ ...form, text: e.target.value }) }),
            React.createElement("input", { className: inp, maxLength: 300, placeholder: "Lien vid\u00E9o ou audio (https://\u2026) \u2014 facultatif", value: form.link, onChange: (e) => setForm({ ...form, link: e.target.value }) }),
            err && React.createElement("p", { className: "text-sm text-rose-600", role: "alert" }, err),
            React.createElement("button", { disabled: busy, onClick: publish, className: "w-full bg-amber-500 text-white rounded-lg py-2.5 font-medium hover:bg-amber-600 disabled:opacity-50" }, busy ? "Publication…" : "Publier dans ce canal"),
            React.createElement("p", { className: "text-xs text-stone-400" }, "Votre nom et votre \u00E9glise sont affich\u00E9s. Ne publiez jamais d'informations personnelles sur un contact sans son accord."))),
        posts.length === 0 && React.createElement(Card, { className: "p-5 text-sm text-stone-500" }, "Aucune publication pour le moment."),
        posts.map((p) => {
            const st = KIND_STYLE[p.kind] || KIND_STYLE.message;
            return (React.createElement(Card, { key: p.id, className: "p-4" },
                React.createElement("div", { className: "flex items-center gap-2 flex-wrap mb-2" },
                    React.createElement("span", { className: "inline-flex rounded-full px-2.5 py-0.5 text-xs font-semibold", style: { color: st[0], background: st[1] } }, POST_KINDS[p.kind] || "Message"),
                    React.createElement("span", { className: "text-xs text-stone-500" },
                        p.authorName,
                        p.orgName ? " · " + p.orgName : "",
                        " \u00B7 ",
                        fmtPostDate(p.at))),
                React.createElement("p", { className: "text-[15px] text-stone-800 whitespace-pre-wrap break-words" }, p.text),
                p.link && /^https:\/\//.test(p.link) && React.createElement("a", { href: p.link, target: "_blank", rel: "noopener noreferrer", className: "inline-block mt-2 text-sm text-indigo-700 font-medium underline break-all" }, "\u25B6 Ouvrir le lien"),
                React.createElement("div", { className: "flex gap-4 mt-3 text-xs text-stone-400" },
                    p.authorUid !== user.uid && !platform && React.createElement("button", { onClick: () => report(p), className: "hover:text-rose-600" }, "Signaler"),
                    (p.authorUid === user.uid || platform) && React.createElement("button", { onClick: () => remove(p), className: "hover:text-rose-600" }, "Supprimer"))));
        })));
}
function Canaux({ user, orgName }) {
    const chans = useChannels(user);
    const [subs, setSubs] = useState([]);
    const [open, setOpen] = useState(null);
    const platform = user.role === "platform_admin";
    useEffect(() => { if (platform)
        return undefined; return db.doc("subs/" + user.uid).onSnapshot((d) => setSubs((d.exists && d.data().ids) || []), () => { }); }, [user.uid]);
    const toggle = (id) => {
        const on = subs.includes(id), ids = on ? subs.filter((x) => x !== id) : [...subs, id];
        db.doc("subs/" + user.uid).set({ ids, orgId: user.orgId }).then(() => { if (!on)
            enablePush(user.uid, true).catch(() => { }); }).catch((e) => window.alert("Action refusée : " + e.message));
    };
    const cur = chans.find((c) => c.id === open);
    if (cur)
        return React.createElement(ChannelFeed, { chan: cur, user: user, orgName: orgName, subscribed: subs.includes(cur.id), onToggle: () => toggle(cur.id), onBack: () => setOpen(null) });
    return (React.createElement("div", { className: "space-y-4" },
        React.createElement("div", null,
            React.createElement("h2", { className: "text-2xl text-stone-900" }, "Canaux"),
            React.createElement("p", { className: "text-stone-500 text-sm mt-1" }, "T\u00E9moignages, messages et pr\u00E9dications partag\u00E9s dans le r\u00E9seau Mission 365.")),
        chans.length === 0 && React.createElement(Card, { className: "p-5 text-sm text-stone-500" }, "Aucun canal n'est ouvert pour votre \u00E9glise pour le moment."),
        chans.map((c) => {
            const unread = c.lastPostAt && c.lastPostAt > chanSeen(c.id);
            return (React.createElement("button", { key: c.id, onClick: () => setOpen(c.id), className: "m-row p-4 w-full text-left flex items-center gap-3" },
                React.createElement("div", { className: "w-11 h-11 rounded-xl bg-amber-100 flex items-center justify-center text-xl shrink-0" }, c.icon || "📣"),
                React.createElement("div", { className: "flex-1 min-w-0" },
                    React.createElement("p", { className: "font-semibold text-stone-900 truncate" }, c.name),
                    c.description && React.createElement("p", { className: "text-xs text-stone-500 truncate" }, c.description)),
                unread && React.createElement("span", { className: "w-2.5 h-2.5 rounded-full bg-amber-500 shrink-0", "aria-label": "Nouvelles publications" }),
                subs.includes(c.id) && React.createElement("span", { className: "text-[11px] text-emerald-700 font-semibold shrink-0" }, "Abonn\u00E9")));
        })));
}
function ReportRow({ r }) {
    const [post, setPost] = useState(undefined);
    useEffect(() => { db.doc(`channels/${r.channelId}/posts/${r.postId}`).get().then((d) => setPost(d.exists ? d.data() : null)).catch(() => setPost(null)); }, [r.postId]);
    const clear = () => Promise.all(r.ids.map((id) => db.doc("channelReports/" + id).delete()));
    const drop = async () => { if (!window.confirm("Retirer ce message du canal ?"))
        return; try {
        await db.doc(`channels/${r.channelId}/posts/${r.postId}`).delete();
        await clear();
    }
    catch (e) {
        window.alert("Action refusée : " + e.message);
    } };
    return (React.createElement(Card, { className: "p-4" },
        React.createElement("p", { className: "text-xs text-stone-500 mb-1" },
            r.ids.length,
            " signalement(s)"),
        React.createElement("p", { className: "text-sm text-stone-800 whitespace-pre-wrap break-words" }, post === undefined ? "…" : post ? post.text : "Message déjà supprimé."),
        post && React.createElement("p", { className: "text-xs text-stone-400 mt-1" },
            post.authorName,
            post.orgName ? " · " + post.orgName : ""),
        React.createElement("div", { className: "flex gap-2 mt-3" },
            post && React.createElement("button", { onClick: drop, className: "flex-1 bg-rose-600 text-white rounded-lg py-2 text-sm font-medium" }, "Retirer le message"),
            React.createElement("button", { onClick: () => clear().catch((e) => window.alert("Action refusée : " + e.message)), className: "px-3 border border-stone-300 rounded-lg py-2 text-sm" }, "Ignorer"))));
}
function ChannelAdmin({ orgs }) {
    const chans = useChannels({ role: "platform_admin" });
    const [reports, setReports] = useState([]);
    const [f, setF] = useState({ name: "", description: "", icon: "📣", posters: "platform", all: true, orgIds: [] });
    const [err, setErr] = useState("");
    useEffect(() => db.collection("channelReports").onSnapshot((sn) => setReports(sn.docs.map((d) => ({ id: d.id, ...d.data() }))), () => { }), []);
    const grouped = Object.values(reports.reduce((m, r) => { const k = r.channelId + "/" + r.postId; (m[k] = m[k] || { channelId: r.channelId, postId: r.postId, ids: [] }).ids.push(r.id); return m; }, {}));
    const inp = "px-3 py-2 rounded-lg border border-stone-300 text-sm w-full";
    const create = () => {
        if (f.name.trim().length < 2) {
            setErr("Donnez un nom au canal.");
            return;
        }
        if (!f.all && !f.orgIds.length) {
            setErr("Choisissez au moins une église, ou « Toutes les églises ».");
            return;
        }
        setErr("");
        db.collection("channels").add({ name: f.name.trim().slice(0, 60), description: f.description.trim().slice(0, 200), icon: f.icon, posters: f.posters, orgIds: f.all ? [] : f.orgIds, createdAt: Date.now() })
            .then(() => setF({ name: "", description: "", icon: "📣", posters: "platform", all: true, orgIds: [] })).catch((e) => setErr("Refusé : " + e.message));
    };
    const del = async (c) => {
        if (!window.confirm(`Supprimer le canal « ${c.name} » et toutes ses publications ?`))
            return;
        try {
            const sn = await db.collection(`channels/${c.id}/posts`).limit(400).get();
            const b = db.batch();
            sn.docs.forEach((d) => b.delete(d.ref));
            await b.commit();
            await db.doc("channels/" + c.id).delete();
        }
        catch (e) {
            window.alert("Action refusée : " + e.message);
        }
    };
    return (React.createElement("div", { className: "space-y-4 mt-3" },
        React.createElement(Card, { className: "p-4 space-y-3" },
            React.createElement("p", { className: "font-medium text-stone-800" }, "Nouveau canal"),
            React.createElement("input", { className: inp, maxLength: 60, placeholder: "Nom du canal (ex. T\u00E9moignages du r\u00E9seau)", value: f.name, onChange: (e) => setF({ ...f, name: e.target.value }) }),
            React.createElement("input", { className: inp, maxLength: 200, placeholder: "Description (facultatif)", value: f.description, onChange: (e) => setF({ ...f, description: e.target.value }) }),
            React.createElement("div", { className: "flex gap-2 flex-wrap" }, CHAN_ICONS.map((i) => React.createElement("button", { key: i, type: "button", onClick: () => setF({ ...f, icon: i }), className: `w-10 h-10 rounded-lg text-xl border ${f.icon === i ? "border-amber-500 bg-amber-50" : "border-stone-200"}` }, i))),
            React.createElement("select", { className: inp, value: f.posters, onChange: (e) => setF({ ...f, posters: e.target.value }) },
                React.createElement("option", { value: "platform" }, "Seul l'administrateur de la plateforme publie"),
                React.createElement("option", { value: "leaders" }, "Les responsables des \u00E9glises autoris\u00E9es publient aussi")),
            React.createElement("label", { className: "flex items-center gap-2 text-sm" },
                React.createElement("input", { type: "checkbox", checked: f.all, onChange: (e) => setF({ ...f, all: e.target.checked }) }),
                " Toutes les \u00E9glises du r\u00E9seau"),
            !f.all && React.createElement("div", { className: "space-y-1" }, orgs.map((o) => React.createElement("label", { key: o.id, className: "flex items-center gap-2 text-sm" },
                React.createElement("input", { type: "checkbox", checked: f.orgIds.includes(o.id), onChange: (e) => setF({ ...f, orgIds: e.target.checked ? [...f.orgIds, o.id] : f.orgIds.filter((x) => x !== o.id) }) }),
                " ",
                o.name))),
            err && React.createElement("p", { className: "text-sm text-rose-600", role: "alert" }, err),
            React.createElement("button", { onClick: create, className: "w-full bg-amber-500 text-white rounded-lg py-2.5 font-medium hover:bg-amber-600" }, "Cr\u00E9er le canal")),
        chans.map((c) => (React.createElement(Card, { key: c.id, className: "p-4 flex items-center gap-3" },
            React.createElement("span", { className: "text-xl" }, c.icon || "📣"),
            React.createElement("div", { className: "flex-1 min-w-0" },
                React.createElement("p", { className: "font-medium text-stone-800 truncate" }, c.name),
                React.createElement("p", { className: "text-xs text-stone-500" },
                    (c.orgIds || []).length ? (c.orgIds || []).length + " église(s)" : "Toutes les églises",
                    " \u00B7 ",
                    c.posters === "leaders" ? "responsables" : "plateforme seule")),
            React.createElement("button", { onClick: () => del(c), className: "text-xs text-rose-600" }, "Supprimer")))),
        React.createElement("p", { className: "font-medium text-stone-800 pt-2" },
            "Signalements (",
            grouped.length,
            ")"),
        grouped.length === 0 && React.createElement(Card, { className: "p-4 text-sm text-stone-500" }, "Aucun signalement."),
        grouped.map((r) => React.createElement(ReportRow, { key: r.channelId + r.postId, r: r }))));
}
function Platform({ me }) {
    const notifs = useNotifs({ uid: me.uid, role: "platform_admin" });
    const [tab, setTab] = useState("demandes");
    const [busy, setBusy] = useState("");
    const [reqs] = useCollection("users", "desc", ["requestType", "church"]);
    const [orgs] = useCollection("orgs", "desc");
    const [stats, setStats] = useState({});
    useEffect(() => { saveBrand(DEFAULT_BRAND); }, []);
    const orgKey = orgs.map((o) => o.id).join(",");
    useEffect(() => {
        const offs = orgs.map((o) => db.collection(`orgs/${o.id}/assemblies`).onSnapshot((sn) => {
            setStats((p) => ({ ...p, [o.id]: { asm: sn.size, total: sn.docs.reduce((n, d) => n + ((d.data().stats || {}).total || 0), 0) } }));
        }, () => { }));
        return () => offs.forEach((f) => f());
    }, [orgKey]);
    const pending = reqs.filter((r) => r.role === "en_attente");
    const act = async (r, fn, ok) => {
        if (!window.confirm(ok))
            return;
        setBusy(r.id);
        try {
            await fn(r);
        }
        catch (e) {
            window.alert("Action refusée : " + (e.code || e.message));
        }
        setBusy("");
    };
    const [codes] = useCollection("churchCodes", "desc");
    const [note, setNote] = useState("");
    const newCode = () => db.collection("churchCodes").doc(makeChurchCode()).set({ used: false, note: note.trim(), by: me.uid, _ts: Date.now() }).then(() => setNote("")).catch((e) => window.alert("Action refusée : " + (e.code || e.message)));
    const copy = (c) => { try {
        navigator.clipboard.writeText(c);
    }
    catch (e) { } };
    const delChurch = (o, adm) => {
        if (window.prompt("Supprimer DÉFINITIVEMENT « " + o.name + " » et tout son contenu ?\nTapez SUPPRIMER pour confirmer.") !== "SUPPRIMER")
            return;
        act({ id: o.id }, () => deleteChurch(o), "Dernière confirmation : supprimer « " + o.name + " » ?");
    };
    const tabBtn = (k, l) => React.createElement("button", { key: k, onClick: () => setTab(k), className: tab === k ? "on" : "" }, l);
    return (React.createElement("div", { className: "min-h-screen bg-stone-50" },
        React.createElement("header", { className: "bg-indigo-950 text-amber-50 p-4 flex items-center gap-3", style: { paddingTop: "max(16px, env(safe-area-inset-top))" } },
            React.createElement(LogoMark, { size: 36 }),
            React.createElement("div", { className: "flex-1" },
                React.createElement("p", { className: "text-lg leading-tight" }, "Plateforme Mission 365"),
                React.createElement("p", { className: "text-[11px] text-indigo-300" },
                    "Administrateur de la plateforme \u00B7 ",
                    me.name)),
            React.createElement(NotifBell, { n: notifs, userId: me.uid, pending: pending.length, onGo: () => setTab("demandes"), onOpen: (x) => { notifs.lire([x.id]); if (x.kind === "church_request")
                    setTab("demandes"); } }),
            React.createElement("button", { onClick: () => auth.signOut(), title: "Se d\u00E9connecter", className: "p-1.5 text-indigo-300 hover:text-amber-50" }, "\uD83D\uDEAA")),
        React.createElement("div", { className: "max-w-2xl mx-auto p-4 space-y-4" },
            React.createElement("div", { className: "m-seg" },
                tabBtn("demandes", `Demandes${pending.length ? " (" + pending.length + ")" : ""}`),
                tabBtn("eglises", `Églises (${orgs.length})`),
                tabBtn("codes", "Codes"),
                tabBtn("canaux", "Canaux")),
            tab === "demandes" && (pending.length === 0
                ? React.createElement(Card, { className: "p-4 text-sm text-stone-600" }, "Aucune demande en attente.")
                : pending.map((r) => (React.createElement(Card, { key: r.id, className: "p-4 space-y-2" },
                    React.createElement("p", { className: "font-medium text-stone-800" },
                        "\u26EA ",
                        r.churchName,
                        r.city ? " · " + r.city : ""),
                    React.createElement("p", { className: "text-xs text-stone-500" },
                        r.name,
                        " \u00B7 ",
                        r.email,
                        r.phone ? " · " + r.phone : ""),
                    React.createElement("div", { className: "flex gap-2 pt-2" },
                        React.createElement("button", { disabled: busy === r.id, onClick: () => act(r, approveChurch, "Ouvrir l’espace de « " + r.churchName + " » ?"), className: "flex-1 bg-amber-500 text-white rounded-lg py-2 text-sm font-medium hover:bg-amber-600" }, busy === r.id ? "Patientez…" : "Valider"),
                        React.createElement("button", { disabled: busy === r.id, onClick: () => act(r, rejectChurch, "Refuser la demande de « " + r.churchName + " » ?"), className: "px-3 border border-stone-300 rounded-lg py-2 text-sm text-stone-600" }, "Refuser"),
                        React.createElement("button", { disabled: busy === r.id, onClick: () => act(r, removeRequest, "Supprimer cette demande (fausse ou en double) ?"), className: "px-3 border border-stone-300 rounded-lg py-2 text-sm text-rose-600" }, "Supprimer")))))),
            tab === "canaux" && React.createElement(React.Fragment, null,
                React.createElement(Canaux, { user: { uid: me.uid, name: me.name, role: "platform_admin", orgId: "" }, orgName: "Mission 365" }),
                React.createElement("details", { className: "rounded-2xl border border-stone-200 bg-white p-4" },
                    React.createElement("summary", { className: "font-medium text-stone-800 cursor-pointer" }, "\u2699\uFE0F G\u00E9rer les canaux et les signalements"),
                    React.createElement(ChannelAdmin, { orgs: orgs }))),
            tab === "eglises" && (orgs.length === 0
                ? React.createElement(Card, { className: "p-4 text-sm text-stone-600" }, "Aucune \u00E9glise pour le moment.")
                : orgs.map((o) => {
                    const adm = reqs.find((r) => r.orgId === o.id);
                    const st = stats[o.id] || {};
                    return (React.createElement(Card, { key: o.id, className: "p-4" },
                        React.createElement("p", { className: "font-medium text-stone-800" },
                            "\u26EA ",
                            o.name,
                            o.city ? " · " + o.city : ""),
                        React.createElement("p", { className: "text-xs text-stone-500 mt-1" },
                            st.asm || 0,
                            " assembl\u00E9e(s) \u00B7 ",
                            st.total || 0,
                            " \u00E2mes suivies"),
                        adm && React.createElement("p", { className: "text-xs text-stone-500" },
                            "Super administrateur : ",
                            adm.name,
                            " \u00B7 ",
                            adm.email),
                        React.createElement("button", { disabled: busy === o.id, onClick: () => delChurch(o, adm), className: "mt-3 text-sm text-rose-600 font-medium" }, busy === o.id ? "Suppression…" : "🗑️ Supprimer cette église")));
                })),
            tab === "codes" && (React.createElement(React.Fragment, null,
                React.createElement(Card, { className: "p-4 space-y-3" },
                    React.createElement("p", { className: "text-sm text-stone-600" }, "Un code \u00E0 usage unique permet \u00E0 un responsable d\u2019ouvrir son \u00E9glise tout de suite, sans attendre votre validation (onglet \u00AB Demander une \u00E9glise \u00BB)."),
                    React.createElement("input", { value: note, onChange: (e) => setNote(e.target.value), placeholder: "Pour qui ? (facultatif)", className: "w-full px-3 py-2.5 rounded-lg border border-stone-300" }),
                    React.createElement("button", { onClick: newCode, className: "w-full bg-amber-500 text-white rounded-lg py-2 font-medium hover:bg-amber-600" }, "G\u00E9n\u00E9rer un code")),
                codes.map((c) => {
                    const u = reqs.find((r) => r.churchCode === c.id);
                    return (React.createElement(Card, { key: c.id, className: "p-4" },
                        React.createElement("div", { className: "flex items-center gap-3" },
                            React.createElement("p", { className: "text-xl font-mono text-stone-800 flex-1" }, c.id),
                            !c.used && React.createElement("button", { onClick: () => copy(c.id), className: "text-sm text-amber-700 font-medium" }, "Copier"),
                            !c.used && React.createElement("button", { onClick: () => window.confirm("Supprimer ce code ?") && db.collection("churchCodes").doc(c.id).delete(), className: "text-sm text-rose-600" }, "Supprimer")),
                        React.createElement("p", { className: "text-xs text-stone-500 mt-1" },
                            c.note ? c.note + " · " : "",
                            c.used ? "Utilisé" + (u ? " par " + u.name + " (" + u.churchName + ")" : "") : "Disponible")));
                }))),
            React.createElement("p", { className: "text-xs text-stone-400 text-center pt-2" }, "Les donn\u00E9es personnelles (contacts, pri\u00E8res) restent priv\u00E9es \u00E0 chaque \u00E9glise : la plateforme n\u2019y a pas acc\u00E8s."))));
}
function App() {
    const [fbUser, setFbUser] = useState(undefined);
    const [profile, setProfile] = useState(() => { const c = readSess(); return c ? c.profile : undefined; });
    const [authReady, setAuthReady] = useState(false);
    const [intro, setIntro] = useState(() => { try {
        return !localStorage.getItem("mission365_intro");
    }
    catch (e) {
        return false;
    } });
    const closeIntro = () => { try {
        localStorage.setItem("mission365_intro", "1");
    }
    catch (e) { } setIntro(false); };
    useEffect(() => { if (fbUser) {
        try {
            localStorage.setItem("mission365_intro", "1");
        }
        catch (e) { }
        setIntro(false);
    } }, [fbUser]);
    useEffect(() => auth.onAuthStateChanged((u) => { setAuthReady(true); setFbUser(u); if (!u) {
        setProfile(null);
        clearSess();
        saveBrand(DEFAULT_BRAND);
    } }), []);
    useEffect(() => {
        if (authReady)
            return;
        const c = readSess();
        if (!c)
            return;
        const x = setTimeout(() => setFbUser((u) => (u === undefined ? { uid: c.uid, offline: true } : u)), navigator.onLine ? 4000 : 300);
        return () => clearTimeout(x);
    }, [authReady]);
    useEffect(() => {
        const isF = (el) => !!el && /^(INPUT|TEXTAREA|SELECT)$/.test(el.tagName) && !["checkbox", "radio", "file", "button", "submit", "range"].includes(el.type);
        const vv = window.visualViewport;
        const reveal = (el) => {
            try {
                el.scrollIntoView({ block: "center", behavior: "smooth" });
                setTimeout(() => {
                    const h = vv ? vv.height : window.innerHeight, r = el.getBoundingClientRect();
                    if (r.bottom > h - 24)
                        window.scrollBy({ top: r.bottom - h + 90, behavior: "smooth" });
                }, 250);
            }
            catch (x) { }
        };
        let t;
        const on = (e) => { if (!isF(e.target))
            return; clearTimeout(t); document.body.classList.add("kb-open"); const el = e.target; setTimeout(() => reveal(el), 350); };
        const off = () => { clearTimeout(t); t = setTimeout(() => { if (!isF(document.activeElement))
            document.body.classList.remove("kb-open"); }, 300); };
        const rs = () => { if (isF(document.activeElement))
            reveal(document.activeElement); };
        document.addEventListener("focusin", on);
        document.addEventListener("focusout", off);
        if (vv)
            vv.addEventListener("resize", rs);
        return () => { document.removeEventListener("focusin", on); document.removeEventListener("focusout", off); if (vv)
            vv.removeEventListener("resize", rs); };
    }, []);
    const uidv = fbUser ? fbUser.uid : null;
    useEffect(() => {
        if (!uidv)
            return;
        const c = readSess();
        setProfile(c && c.uid === uidv ? c.profile : undefined);
        return db.collection("users").doc(uidv).onSnapshot({ includeMetadataChanges: true }, (d) => {
            if (d.metadata.hasPendingWrites)
                return;
            if (!d.exists && d.metadata.fromCache)
                return;
            const p = d.exists ? d.data() : null;
            setProfile(p);
            if (p)
                saveSess(uidv, p);
        }, () => setProfile((x) => (x === undefined ? null : x)));
    }, [uidv]);
    if (fbUser === undefined)
        return React.createElement(Splash, null);
    if (!fbUser)
        return intro ? React.createElement(Intro, { onDone: closeIntro }) : React.createElement(Login, { onIntro: () => setIntro(true) });
    if (profile === undefined)
        return React.createElement(Splash, null);
    if (!profile)
        return React.createElement(Incomplete, { fbUser: fbUser });
    if (profile.role === "en_attente" || profile.role === "bloque")
        return React.createElement(Pending, { role: profile.role, church: profile.requestType === "church", uid: fbUser.uid });
    if (profile.role === "platform_admin")
        return React.createElement(Platform, { me: { uid: fbUser.uid, name: profile.name } });
    const user = { uid: fbUser.uid, name: profile.name, email: profile.email, role: profile.role, orgId: profile.orgId, asmId: profile.asmId };
    if (!profile.orgId || !profile.asmId)
        return React.createElement(Pending, { role: "norg" });
    return React.createElement(Main, { user: user });
}
function IosHint() {
    const brand = useBrand();
    const [hide, setHide] = useState(() => { try {
        return !!localStorage.getItem("m365-ios-hint");
    }
    catch (e) {
        return false;
    } });
    if (NATIVE || !IOS || navigator.standalone || hide)
        return null;
    return (React.createElement("div", { className: "fixed bottom-0 inset-x-0 z-50 p-3", style: { paddingBottom: "max(12px, env(safe-area-inset-bottom))" } },
        React.createElement("div", { className: "max-w-md mx-auto bg-indigo-950 text-amber-50 rounded-2xl p-4 shadow-xl text-sm flex gap-3 items-start" },
            React.createElement("span", { className: "text-xl" }, "\uD83D\uDCF2"),
            React.createElement("p", { className: "flex-1" },
                "Pour installer ",
                brand.name,
                " : touchez ",
                React.createElement("b", null, "Partager"),
                " (le carr\u00E9 avec une fl\u00E8che), puis ",
                React.createElement("b", null, "\u00AB Sur l\u2019\u00E9cran d\u2019accueil \u00BB"),
                "."),
            React.createElement("button", { onClick: () => { try {
                    localStorage.setItem("m365-ios-hint", "1");
                }
                catch (e) { } setHide(true); }, "aria-label": "Fermer", className: "text-amber-300 text-lg leading-none px-1" }, "\u2715"))));
}
ReactDOM.createRoot(document.getElementById("root")).render(React.createElement(React.Fragment, null,
    React.createElement(App, null),
    React.createElement(IosHint, null)));
