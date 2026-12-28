import { LIMIT, type Color } from "./model";

/** Who sees the maps, said in one place: a map of one person would only change
 * these. */
const audience = {
  en: {
    everyone: "Everyone in your team",
    notEveryone: "Not everyone in your team",
    yours: "your team",
    yoursOf: "your team's",
  },
  fr: {
    everyone: "Toute votre équipe",
    notEveryone: "Pas toute votre équipe",
    yours: "votre équipe",
    yoursOf: "de votre équipe",
  },
};
const who = audience.en;
const qui = audience.fr;
const s = (n: number) => (n === 1 ? "" : "s");
const x = (n: number) => (n > 1 ? "s" : "");

const en = {
  loading: "Loading the maps…",
  retry: "Try again",
  failed: "It was not saved. Check your connection, then try again.",
  notRead: "Office did not answer.",
  readOnly: "You can look at the maps but not change them.",
  close: "Close",
  cancel: "Cancel",
  more: "More",
  untitled: "Untitled",

  startTitle: "Lay out what you know",
  startText: `Put ${who.yoursOf} pages and cards side by side, and draw how they connect. ${who.everyone} sees the map and can change it.`,
  about: "What is this map about?",
  aboutExample: "Pricing relaunch",
  make: "Make the map",
  importFile: "Import a .canvas file",
  maps: "Maps",
  newMap: "New map",
  allMaps: "All maps",
  size: (things: number, arrows: number) =>
    `${things} thing${s(things)}, ${arrows} arrow${s(arrows)}`,
  room: (percent: number) =>
    `The maps of ${who.yours} fill ${percent} % of what one page of Office can hold. Delete a map to make room.`,
  gone: "This map does not exist any more. Somebody may have deleted it.",
  rename: "Rename",
  name: "Name",
  save: "Save",
  exportFile: "Export as a .canvas file",
  remove: "Delete the map",
  removeTitle: (name: string) => `Delete “${name}”?`,
  removeText:
    "Its notes, groups and arrows are deleted for everyone. The pages stay in their notebooks, and the cards on the board.",
  removed: (name: string) => `“${name}” was deleted`,

  map: "Map",
  links: "Links",
  outline: "Outline",
  views: "How to look at the map",
  add: "Add",
  newPage: "New page",
  newPageHint: "Written in a notebook, shown here",
  existing: "Existing page or card",
  existingHint: "Find it, or paste its link",
  emptyTitle: "Start with a page",
  emptyText: `${who.everyone} sees what you add here.`,

  find: "Find a page or a card, or paste a link",
  kindsShown: "What to find",
  all: "All",
  pages: "Pages",
  cards: "Cards",
  findHint: "Type a part of the title.",
  finding: "Looking…",
  found: (n: number) => (n ? `${n} found` : ""),
  noneFound: `No page or card that ${who.everyone.toLowerCase()} can read has this in its title.`,
  cannotOpen: `${who.notEveryone} can open this page, or it no longer exists.`,
  cannotOpenCard: `This card is not on the board of ${who.yours}, or it no longer exists.`,
  otherLink: "This is not the link of a page or a card. A note can hold it.",
  onlyShared: `Only pages that ${who.everyone.toLowerCase()} can read are listed.`,
  addN: (n: number) => (n ? `Add ${n}` : "Add"),
  onTheMap: "On the map",
  pageIn: (notebook: string) => `Page in ${notebook}`,
  kinds: { page: "Page", card: "Card", note: "Note", group: "Group" },
  board: "Board",

  lockedPage: `A page ${who.yours} can't open any more`,
  lockedCard: `A card ${who.yours} can't open any more`,
  waiting: "…",
  open: "Open",
  openOffice: "Open in Office",
  shrink: "Make it smaller",
  ways: "Along the arrows",
  wayFrom: "From",
  wayTo: "To",
  takeOff: "Take off the map",
  stays: {
    page: "The page stays in its notebook",
    card: "The card stays on the board",
  },
  delete: "Delete",
  taken: (n: number) =>
    n === 1 ? "Taken off the map" : `${n} taken off the map`,

  tools: {
    select: "Select and move",
    note: "Add a note",
    group: "Add a group",
    arrow: "Draw an arrow",
    undo: "Undo",
    redo: "Redo",
  },
  toolsName: "Tools",
  zoomIn: "Zoom in",
  zoomOut: "Zoom out",
  zoomReset: "Back to 100 %",
  fit: "Show the whole map",
  fitPages: "Show all the pages",
  arrowFrom: "Select where the arrow starts.",
  arrowTo: "Now select where it points to.",
  arrow: "Arrow",
  dot: "Drag to link, or select to add something linked",
  dropHere: "Drop it on a thing to link it, or on an empty place to add one.",
  dropEnd: "Drop it on the thing it should point to or start from.",
  addLinked: "Add and link",
  arrowEnd: "Drag to another thing",
  reverse: "Reverse the arrow",
  deleteArrow: "Delete the arrow",
  arrowName: "What it says",
  arrowSaid: (from: string, to: string, label: string) =>
    `Arrow from ${from} to ${to}${label ? `: ${label}` : ""}`,
  sameArrow: "There is already an arrow there.",
  note: "Note",
  noteEmpty: "Write a note",
  group: "Group",
  groupName: "Name of the group",
  color: "Colour",
  colors: {
    yellow: "Yellow",
    orange: "Orange",
    pink: "Pink",
    purple: "Purple",
    blue: "Blue",
    green: "Green",
  } as Record<Color, string>,
  resize: "Resize",
  canvasHelp:
    "Tab goes from thing to thing. Arrow keys move it, Alt and arrow keys resize it, Enter opens it, Delete takes it off the map. With one open, the left and right arrow keys follow the arrows, and Escape closes it.",
  noGroup: "In no group",
  to: (label: string, title: string) => `${label || "to"}: ${title}`,
  showOnMap: "Show on the map",
  connect: "Draw an arrow to…",
  removeArrow: (title: string) => `Remove the arrow to ${title}`,
  emptyMap: "Nothing on this map yet.",
  people: "On this map now",

  tooMany: {
    maps: `A team has ${LIMIT.maps} maps at most. Delete one first.`,
    things: (n: number) =>
      `A map holds ${LIMIT.things} things, and this would make ${n}. Make a second map.`,
    arrows: (n: number) =>
      `A map holds ${LIMIT.arrows} arrows, and this would make ${n}.`,
    elements: (n: number, largest: string) =>
      `The maps of ${who.yours} hold ${LIMIT.elements.toLocaleString("en")} things and arrows, and this would make ${n.toLocaleString("en")}. The largest is “${largest}”.`,
    bytes: (largest: string) =>
      `The maps of ${who.yours} hold 2 MB, and this would pass it. The largest is “${largest}”.`,
    note: (n: number) =>
      `A note has ${LIMIT.note.toLocaleString("en")} characters at most, this one has ${n.toLocaleString("en")}. Shorten it, or make a page of it.`,
    name: (n: number) => `${LIMIT.name} characters at most, this has ${n}.`,
  },

  around: "Around a page",
  team: "Whole team",
  linksName: "Links",
  linkTo: "Link to this page",
  linksFrom: "This page links to",
  noneTo: "No page links to it yet.",
  noneFrom: "It links to no page yet.",
  howToLink: "In a page, type [[ and its title to link to it.",
  over100: "More than 100: the first 100 are here.",
  aroundHint: (map: string) =>
    `Select a page to put it in the middle. The plus adds it to ${map}.`,
  choose: "Choose a page to see what is around it",
  fromMap: "The pages of this map",
  addThis: (title: string) => `Add ${title} to the map`,
  added: (title: string) => `“${title}” is on the map`,
  linkCount: (n: number) => (n ? `${n} link${s(n)}` : "No link"),
  allNotebooks: "All notebooks",
  notebooks: (n: number) => `${n} notebook${s(n)}`,
  withoutLinks: "Pages without links",
  dotsHint: "Dark dots link to the selected page. Bigger dots have more links.",
  dotsPick: "Select a dot to see its page. Bigger dots have more links.",
  aroundThis: "Around this page",
  asList: "As a list",
  asPicture: "As a picture",
  mostFirst: "Most links first",
  noPages: `There is no page that ${who.everyone.toLowerCase()} can read yet. Choose Add, then New page, to write the first.`,
  noneLeft: "No page is left with this choice.",
  tooManyPages: "The 1,000 pages changed last are shown.",
  placing: "Placing the pages…",
  netName: (pages: number, links: number) =>
    `${pages} page${s(pages)} and ${links} link${s(links)}. “As a list” has the same pages in words.`,
  refresh: "Refresh",

  importTitle: "Import a .canvas file",
  importHint:
    "A canvas of Obsidian, or of any tool that writes JSON Canvas. 1 MB at most.",
  chooseFile: "Choose a file",
  reading: "Reading the file…",
  comes: "What will come",
  counts: {
    pages: (n: number) => `${n} page${s(n)} and card${s(n)} found in Office`,
    notes: (n: number) => `${n} note${s(n)}`,
    groups: (n: number) => `${n} group${s(n)}`,
    arrows: (n: number) => `${n} arrow${s(n)}`,
    files: (n: number) =>
      `${n} file${s(n)} that match${n === 1 ? "es" : ""} no page, or several: a note with the name`,
    backgrounds: (n: number) => `${n} picture${s(n)} behind a group: left out`,
    lost: (n: number) => `${n} thing${s(n)} that cannot be read: left out`,
  },
  importMake: "Make the map",
  making: "Making the map…",
  imported: (name: string) => `“${name}” is made`,
  fileWrong: {
    tooLarge: (size: string) =>
      `A file has 1 MB at most, this one has ${size}.`,
    notCanvas:
      "This is not a JSON Canvas file. In Obsidian, its name ends in .canvas.",
    tooManyThings: (n: number) =>
      `A map holds ${LIMIT.things} things, this file has ${n}.`,
    tooManyArrows: (n: number) =>
      `A map holds ${LIMIT.arrows} arrows, this file has ${n}.`,
    textTooLong: (n: number, text: string) =>
      `“${text}” has ${n.toLocaleString("en")} characters: too many. A note has ${LIMIT.note.toLocaleString("en")} at most, a name ${LIMIT.name}. Shorten it in the file.`,
    notRead: "This file could not be read.",
  },
  exported: "The file was saved",
  noteText: "Text of the note",
  write: "Write",
  chooseThing: (from: string) => `Draw an arrow from “${from}” to`,
  things: "Things of this map",
};

export type Words = typeof en;

const fr: Words = {
  loading: "Chargement des cartes…",
  retry: "Réessayer",
  failed: "Rien n'a été enregistré. Vérifiez votre connexion, puis réessayez.",
  notRead: "Office n'a pas répondu.",
  readOnly: "Vous pouvez regarder les cartes, pas les modifier.",
  close: "Fermer",
  cancel: "Annuler",
  more: "Plus",
  untitled: "Sans titre",

  startTitle: "Disposez ce que vous savez",
  startText: `Mettez les pages et le travail ${qui.yoursOf} côte à côte, et tracez leurs liens. ${qui.everyone} voit la carte et peut la modifier.`,
  about: "De quoi parle cette carte ?",
  aboutExample: "Nouveaux tarifs",
  make: "Créer la carte",
  importFile: "Importer un fichier .canvas",
  maps: "Cartes",
  newMap: "Nouvelle carte",
  allMaps: "Toutes les cartes",
  size: (things, arrows) =>
    `${things} élément${x(things)}, ${arrows} flèche${x(arrows)}`,
  room: (percent) =>
    `Les cartes ${qui.yoursOf} remplissent ${percent} % de ce qu'une page d'Office peut garder. Supprimez une carte pour faire de la place.`,
  gone: "Cette carte n'existe plus. Quelqu'un l'a peut-être supprimée.",
  rename: "Renommer",
  name: "Nom",
  save: "Enregistrer",
  exportFile: "Exporter en fichier .canvas",
  remove: "Supprimer la carte",
  removeTitle: (name) => `Supprimer « ${name} » ?`,
  removeText:
    "Ses notes, ses groupes et ses flèches sont supprimés pour tout le monde. Les pages restent dans leurs carnets, et les cartes du tableau sur le tableau.",
  removed: (name) => `« ${name} » a été supprimée`,

  map: "Carte",
  links: "Liens",
  outline: "Plan",
  views: "Comment regarder la carte",
  add: "Ajouter",
  newPage: "Nouvelle page",
  newPageHint: "Écrite dans un carnet, montrée ici",
  existing: "Page ou carte du tableau",
  existingHint: "Trouvez-la, ou collez son lien",
  emptyTitle: "Commencez par une page",
  emptyText: `${qui.everyone} voit ce que vous ajoutez ici.`,

  find: "Trouver une page ou une carte du tableau, ou coller un lien",
  kindsShown: "Quoi trouver",
  all: "Tout",
  pages: "Pages",
  cards: "Cartes du tableau",
  findHint: "Tapez une partie du titre.",
  finding: "Recherche…",
  found: (n) => (n ? `${n} trouvée${x(n)}` : ""),
  noneFound: `Aucune page ni carte du tableau que ${qui.everyone.toLowerCase()} peut lire n'a cela dans son titre.`,
  cannotOpen: `${qui.notEveryone} ne peut ouvrir cette page, ou elle n'existe plus.`,
  cannotOpenCard: `Cette carte n'est pas sur le tableau ${qui.yoursOf}, ou elle n'existe plus.`,
  otherLink:
    "Ce n'est pas le lien d'une page ou d'une carte du tableau. Une note peut le garder.",
  onlyShared: `Seules les pages que ${qui.everyone.toLowerCase()} peut lire sont listées.`,
  addN: (n) => (n ? `Ajouter ${n}` : "Ajouter"),
  onTheMap: "Sur la carte",
  pageIn: (notebook) => `Page dans ${notebook}`,
  kinds: {
    page: "Page",
    card: "Carte du tableau",
    note: "Note",
    group: "Groupe",
  },
  board: "Tableau",

  lockedPage: `Une page que ${qui.yours} ne peut plus ouvrir`,
  lockedCard: `Une carte du tableau que ${qui.yours} ne peut plus ouvrir`,
  waiting: "…",
  open: "Ouvrir",
  openOffice: "Ouvrir dans Office",
  shrink: "Réduire",
  ways: "En suivant les flèches",
  wayFrom: "Depuis",
  wayTo: "Vers",
  takeOff: "Retirer de la carte",
  stays: {
    page: "La page reste dans son carnet",
    card: "Elle reste sur le tableau",
  },
  delete: "Supprimer",
  taken: (n) => (n === 1 ? "Retiré de la carte" : `${n} retirés de la carte`),

  tools: {
    select: "Sélectionner et déplacer",
    note: "Ajouter une note",
    group: "Ajouter un groupe",
    arrow: "Tracer une flèche",
    undo: "Annuler",
    redo: "Refaire",
  },
  toolsName: "Outils",
  zoomIn: "Agrandir",
  zoomOut: "Réduire",
  zoomReset: "Revenir à 100 %",
  fit: "Montrer toute la carte",
  fitPages: "Montrer toutes les pages",
  arrowFrom: "Choisissez d'où part la flèche.",
  arrowTo: "Choisissez maintenant où elle mène.",
  arrow: "Flèche",
  dot: "Tirez pour relier, ou choisissez pour ajouter un élément relié",
  dropHere:
    "Lâchez sur un élément pour le relier, ou sur une place vide pour en ajouter un.",
  dropEnd: "Lâchez sur l'élément où elle doit mener, ou d'où elle doit partir.",
  addLinked: "Ajouter et relier",
  arrowEnd: "Tirez vers un autre élément",
  reverse: "Inverser la flèche",
  deleteArrow: "Supprimer la flèche",
  arrowName: "Ce qu'elle dit",
  arrowSaid: (from, to, label) =>
    `Flèche de ${from} vers ${to}${label ? ` : ${label}` : ""}`,
  sameArrow: "Il y a déjà une flèche ici.",
  note: "Note",
  noteEmpty: "Écrire une note",
  group: "Groupe",
  groupName: "Nom du groupe",
  color: "Couleur",
  colors: {
    yellow: "Jaune",
    orange: "Orange",
    pink: "Rose",
    purple: "Violet",
    blue: "Bleu",
    green: "Vert",
  },
  resize: "Redimensionner",
  canvasHelp:
    "Tab va d'un élément à l'autre. Les flèches du clavier le déplacent, Alt et les flèches le redimensionnent, Entrée l'ouvre, Suppr le retire de la carte. Un élément ouvert, les flèches gauche et droite suivent les flèches de la carte, et Échap le referme.",
  noGroup: "Dans aucun groupe",
  to: (label, title) => `${label || "vers"} : ${title}`,
  showOnMap: "Montrer sur la carte",
  connect: "Tracer une flèche vers…",
  removeArrow: (title) => `Retirer la flèche vers ${title}`,
  emptyMap: "Rien sur cette carte pour le moment.",
  people: "Sur cette carte maintenant",

  tooMany: {
    maps: `Une équipe a ${LIMIT.maps} cartes au plus. Supprimez-en une d'abord.`,
    things: (n) =>
      `Une carte a ${LIMIT.things} éléments au plus, et cela en ferait ${n}. Créez une deuxième carte.`,
    arrows: (n) =>
      `Une carte a ${LIMIT.arrows} flèches au plus, et cela en ferait ${n}.`,
    elements: (n, largest) =>
      `Les cartes ${qui.yoursOf} ont ${LIMIT.elements.toLocaleString("fr")} éléments et flèches au plus, et cela en ferait ${n.toLocaleString("fr")}. La plus grande est « ${largest} ».`,
    bytes: (largest) =>
      `Les cartes ${qui.yoursOf} ont 2 Mo au plus, et cela les dépasserait. La plus grande est « ${largest} ».`,
    note: (n) =>
      `Une note a ${LIMIT.note.toLocaleString("fr")} caractères au plus, celle-ci en a ${n.toLocaleString("fr")}. Raccourcissez-la, ou faites-en une page.`,
    name: (n) => `${LIMIT.name} caractères au plus, il y en a ${n}.`,
  },

  around: "Autour d'une page",
  team: "Toute l'équipe",
  linksName: "Liens",
  linkTo: "Mènent à cette page",
  linksFrom: "Cette page mène à",
  noneTo: "Aucune page n'y mène pour le moment.",
  noneFrom: "Elle ne mène à aucune page pour le moment.",
  howToLink: "Dans une page, tapez [[ et son titre pour faire un lien.",
  over100: "Plus de 100 : les 100 premières sont là.",
  aroundHint: (map) =>
    `Choisissez une page pour la mettre au milieu. Le plus l'ajoute à ${map}.`,
  choose: "Choisissez une page pour voir ce qu'il y a autour",
  fromMap: "Les pages de cette carte",
  addThis: (title) => `Ajouter ${title} à la carte`,
  added: (title) => `« ${title} » est sur la carte`,
  linkCount: (n) => (n ? `${n} lien${x(n)}` : "Aucun lien"),
  allNotebooks: "Tous les carnets",
  notebooks: (n) => `${n} carnet${x(n)}`,
  withoutLinks: "Pages sans lien",
  dotsHint:
    "Les points foncés sont liés à la page choisie. Les plus gros ont plus de liens.",
  dotsPick:
    "Choisissez un point pour voir sa page. Les plus gros ont plus de liens.",
  aroundThis: "Autour de cette page",
  asList: "En liste",
  asPicture: "En image",
  mostFirst: "Les plus liées d'abord",
  noPages: `Il n'y a pas encore de page que ${qui.everyone.toLowerCase()} peut lire. Choisissez Ajouter, puis Nouvelle page, pour écrire la première.`,
  noneLeft: "Il ne reste aucune page avec ce choix.",
  tooManyPages: "Les 1 000 pages modifiées en dernier sont montrées.",
  placing: "Mise en place des pages…",
  netName: (pages, links) =>
    `${pages} page${x(pages)} et ${links} lien${x(links)}. « En liste » donne les mêmes pages en mots.`,
  refresh: "Actualiser",

  importTitle: "Importer un fichier .canvas",
  importHint:
    "Un canvas d'Obsidian, ou de tout outil qui écrit du JSON Canvas. 1 Mo au plus.",
  chooseFile: "Choisir un fichier",
  reading: "Lecture du fichier…",
  comes: "Ce qui va venir",
  counts: {
    pages: (n) =>
      `${n} page${x(n)} et carte${x(n)} du tableau trouvée${x(n)} dans Office`,
    notes: (n) => `${n} note${x(n)}`,
    groups: (n) => `${n} groupe${x(n)}`,
    arrows: (n) => `${n} flèche${x(n)}`,
    files: (n) =>
      `${n} fichier${x(n)} qui ne correspond${n > 1 ? "ent" : ""} à aucune page, ou à plusieurs : une note avec le nom`,
    backgrounds: (n) =>
      `${n} image${x(n)} derrière un groupe : laissée${x(n)} de côté`,
    lost: (n) => `${n} élément${x(n)} illisible${x(n)} : laissé${x(n)} de côté`,
  },
  importMake: "Créer la carte",
  making: "Création de la carte…",
  imported: (name) => `« ${name} » est créée`,
  fileWrong: {
    tooLarge: (size) => `Un fichier a 1 Mo au plus, celui-ci a ${size}.`,
    notCanvas:
      "Ce n'est pas un fichier JSON Canvas. Dans Obsidian, son nom finit par .canvas.",
    tooManyThings: (n) =>
      `Une carte a ${LIMIT.things} éléments au plus, ce fichier en a ${n}.`,
    tooManyArrows: (n) =>
      `Une carte a ${LIMIT.arrows} flèches au plus, ce fichier en a ${n}.`,
    textTooLong: (n, text) =>
      `« ${text} » a ${n.toLocaleString("fr")} caractères : trop. Une note en a ${LIMIT.note.toLocaleString("fr")} au plus, un nom ${LIMIT.name}. Raccourcissez-le dans le fichier.`,
    notRead: "Ce fichier n'a pas pu être lu.",
  },
  exported: "Le fichier est enregistré",
  noteText: "Texte de la note",
  write: "Écrire",
  chooseThing: (from) => `Tracer une flèche de « ${from} » vers`,
  things: "Éléments de cette carte",
};

export const wordsFor = (locale: string): Words =>
  locale.toLowerCase().startsWith("fr") ? fr : en;
