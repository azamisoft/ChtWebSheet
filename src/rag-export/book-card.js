// What the index is told about a book as a whole, beside its units and its version: which project it is of, which
// book it is, and what it is called. An index that holds many books is read by them: a search can be kept to one
// project or to one book, and every passage can be told from its book's list of contents (the unit whose first line
// is the title alone). ChtCortex's knowledge base plugin does that, and draws its map of a project from the units
// themselves; nothing more than these three is written here.
//
// A card is made from the book's path and its units: there is nothing to keep by hand.

/** The fields of a card, as the index keeps them (text). */
export const CARD_FIELDS = ["project", "book", "title"];

const SEP = " ＞ ";
const headOf = (unit) => String(unit.body ?? "").split("\n", 1)[0].trim();

/** The project a book is of: the folder it lies in, by its path in the git folder; none ("") for a book at the top. */
export const projectOf = (name) => { const parts = String(name).split("/").filter(Boolean); return parts.length > 1 ? parts[0] : ""; };

/** What the book calls itself: what the first line of its units begins with ("title ＞ chapter ＞ section"). */
export function titleOf(units) {
  const titles = new Map();
  for (const unit of units) {
    const title = String(unit.doc ?? "").trim() || headOf(unit).split(SEP)[0];
    if (title) titles.set(title, (titles.get(title) ?? 0) + 1);
  }
  return [...titles].sort((a, b) => b[1] - a[1])[0]?.[0] ?? "";
}

/** The card of the book at `name` (its path in the git folder) whose units are `units`. */
export const cardOf = (name, units) => ({ project: projectOf(name), book: String(name), title: titleOf(units) });

/** Whether the card the index holds (`held`: what it says for each field, or nothing) is the card of the book at `name`; its title is not looked at when `title` is not given. */
export function sameCard(held, name, title) {
  return (held?.book || "") === String(name) && (held?.project || "") === projectOf(name) && (title === undefined ? Boolean(held?.title) : (held?.title || "") === title);
}
