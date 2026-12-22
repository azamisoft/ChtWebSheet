// Look at the container before ExcelJS/SheetJS tries to convert it. A
// worksheet edit grant is never proof of access to an encrypted container.
export function protectedContainer(lib, buffer) {
  const bytes = new Uint8Array(buffer);
  if (bytes[0] !== 0xd0 || bytes[1] !== 0xcf || !lib?.CFB) return;
  let cfb;
  try {
    cfb = lib.CFB.read(bytes, { type: "buffer" });
  } catch {
    return;
  }
  const paths = cfb.FullPaths.map((p) => p.toLowerCase());
  if (paths.some((path) => /drmencrypted|drmcontent|irmdataspace|msipped|rightsmanagement/.test(path)))
    return "rights";
  if (paths.some((path) => /\/(?:encryptedpackage|encryptioninfo)$/.test(path))) return "encrypted";
  const content = (lib.CFB.find(cfb, "/Workbook") || lib.CFB.find(cfb, "/Book"))?.content;
  if (!content) return;
  const view = new DataView(content.buffer, content.byteOffset, content.byteLength);
  for (let pos = 0; pos + 4 <= view.byteLength;) {
    const id = view.getUint16(pos, true);
    if (id === 0x2f) return "encrypted";
    if (id === 10) break;
    pos += 4 + view.getUint16(pos + 2, true);
  }
}
export function restrictedFileMessage(kind) {
  const lang = document.documentElement.lang;
  const phrase = (ja, en, zh) => (lang === "en" ? en : lang === "zh-CN" ? zh : ja);
  return kind === "rights"
    ? phrase(
        "このファイルには組織のアクセス許可が必要です。認可されたアカウントで Excel を使用してください。",
        "This file requires organization permissions. Open it in Excel using an authorized account.",
        "此文件受组织权限保护，请使用已获授权的账号在 Excel 中打开。",
      )
    : phrase(
        "ファイルを開くための暗号化には対応していません。シート保護の解除では開けません。Excel で開いてください。",
        "This file requires file-level decryption in Excel. Sheet permissions do not unlock it.",
        "此文件需要在 Excel 中进行文件级解密。工作表解锁不适用于打开密码。",
      );
}
