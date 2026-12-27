// Threaded comments use the Excel ST_Guid spelling, including braces.
// Validate before reusing a stored id and after receiving a tab event.
export function discussionId(value) {
  const id = typeof value === "string" ? value.toUpperCase() : "";
  return /^\{[0-9A-F]{8}(?:-[0-9A-F]{4}){3}-[0-9A-F]{12}\}$/.test(id) ? id : undefined;
}
export const guid = () => {
  const b = crypto.getRandomValues(new Uint8Array(16));
  b[6] = 64 | (b[6] & 15);
  b[8] = 128 | (b[8] & 63);
  return (
    "{" +
    [...b]
      .map((v, i) => ([4, 6, 8, 10].includes(i) ? "-" : "") + v.toString(16).padStart(2, "0"))
      .join("")
      .toUpperCase() +
    "}"
  );
};
