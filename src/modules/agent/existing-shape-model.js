// Shared by the host and agent bundle. Revisions bind edits to the exact
// observed object; they are stale-write guards, not authentication tokens.
function cwsShapeStyleKeys() { return new Set(['textAlign','textVAlign','textMargin','textFontSize','textFontFamily','textColor','textBold','textItalic','textUnderline','fillColor','outlineColor','outlineWidth']); }

function canonical(value) {
  if (Array.isArray(value)) return value.map(canonical);
  if (value && typeof value === 'object') return Object.fromEntries(Object.keys(value).sort().filter(key => value[key] !== undefined).map(key => [key,canonical(value[key])]));
  return value;
}

function cwsShapeRevision(image) {
  const snapshot = Object.fromEntries(['id','name','tl','br','ext','shape','cwsLayout'].map(key => [key,image[key]]));
  let hash = 0xcbf29ce484222325n;
  for (const byte of new TextEncoder().encode(JSON.stringify(canonical(snapshot)))) hash = BigInt.asUintN(64,(hash ^ BigInt(byte)) * 0x100000001b3n);
  return 'shape-v1-' + hash.toString(16).padStart(16,'0');
}

// A line attached to a box is redrawn when the box moves, and every shape below
// or beside inserted or deleted rows and columns is carried along. Nobody has
// changed such a shape itself, so the revision read before still names it: a list
// that moves the boxes and afterwards their lines, or inserts rows and then edits
// the drawing below them, is not stale.
const followedShapes = new Map(); // shape id -> { revision, earlier: revisions }

function cwsFollowShapes(readSheet, follow, which) {
  const before = new Map((readSheet()?.images || []).filter(which).map(image => [image.id,cwsShapeRevision(image)]));
  const result = follow();
  for (const image of readSheet()?.images || []) {
    const earlier = before.get(image.id);
    if (!earlier) continue;
    const revision = cwsShapeRevision(image);
    if (revision === earlier) continue;
    const known = followedShapes.get(image.id);
    followedShapes.set(image.id,{revision,earlier:new Set([...(known?.revision === earlier ? known.earlier : []),earlier])});
  }
  return result;
}

function cwsFollowAttachedLines(sheet, follow) {
  return cwsFollowShapes(() => sheet, follow, image => image.shape?.connections);
}

function cwsFollowShiftedShapes(readSheet, shift) {
  return cwsFollowShapes(readSheet, shift, image => image.shape);
}

function cwsShapeHasRevision(image, expected) {
  const revision = cwsShapeRevision(image), followed = followedShapes.get(image.id);
  return revision === expected || (followed?.revision === revision && followed.earlier.has(expected));
}

function cwsNormalizeShapeStylePatch(style) {
  if (!style || typeof style !== 'object' || Array.isArray(style) || !Object.keys(style).length) throw new Error('A nonempty sparse shape style is required.');
  const result = {};
  for (const [key,value] of Object.entries(style)) {
    if (!cwsShapeStyleKeys().has(key)) throw new Error('Unsupported shape style field: ' + key);
    if (key === 'textAlign' && !['left','center','right','justify','distributed'].includes(value)) throw new Error('Invalid text alignment.');
    if (key === 'textVAlign' && !['top','middle','bottom'].includes(value)) throw new Error('Invalid vertical alignment.');
    if (key === 'textMargin') {
      if (!value || typeof value !== 'object' || Array.isArray(value) || !Object.keys(value).length || Object.entries(value).some(([side,n]) => !['left','right','top','bottom'].includes(side) || !Number.isFinite(n) || n<0 || n>256)) throw new Error('Invalid text margins.');
      result[key]={...value};continue;
    }
    if (['textFontSize','outlineWidth'].includes(key) && (!Number.isFinite(value) || value < (key === 'textFontSize' ? 6 : 0) || value > 96)) throw new Error('Invalid shape style size.');
    if (['textBold','textItalic'].includes(key) && typeof value !== 'boolean') throw new Error('Invalid text style flag.');
    if (key === 'textUnderline' && ![true,false,'','none','underline'].includes(value)) throw new Error('Invalid underline.');
    if (['textColor','fillColor','outlineColor'].includes(key) && (typeof value !== 'string' || !/^(#[\da-f]{6}|none|transparent)$/i.test(value))) throw new Error('Invalid shape color.');
    if (key === 'textFontFamily' && (typeof value !== 'string' || !value.trim())) throw new Error('Invalid font family.');
    result[key]=value;
  }
  return result;
}

function cwsNormalizeExistingShapeEdit(op) {
  const type={removeshape:'removeShape',setshapestyle:'setShapeStyle',updateshape:'updateShape'}[String(op.type || '').toLowerCase()];
  if (!type || typeof op.shapeId !== 'string' || !op.shapeId || !/^shape-v1-[\da-f]{16}$/.test(op.expectedRevision || '')) throw new Error('Exact shape ID and observed revision are required.');
  const result={type,shapeId:op.shapeId,expectedRevision:op.expectedRevision};
  if (type==='setShapeStyle') result.style=cwsNormalizeShapeStylePatch(op.style);
  if (type==='updateShape') {
    if (op.bounds!==undefined) result.bounds=cwsNormalizeShapeBoundsPatch(op.bounds);
    if (op.style!==undefined) result.style=cwsNormalizeShapeStylePatch(op.style);
    if (op.text!==undefined) {
      if(typeof op.text!=='string') throw new Error('Shape text must be a string.');
      result.text=op.text;
    }
    if(!['bounds','style','text'].some(key=>Object.hasOwn(result,key))) throw new Error('A nonempty shape update is required.');
  }
  return result;
}

function cwsNormalizeShapeBoundsPatch(bounds) {
  if(!bounds || typeof bounds!=='object' || Array.isArray(bounds) || !Object.keys(bounds).length) throw new Error('Sparse native pixel bounds are required.');
  for(const [key,n] of Object.entries(bounds)) if(!['left','top','width','height'].includes(key) || !Number.isFinite(n) || n<(['width','height'].includes(key)?1:0)) throw new Error('Invalid shape bounds.');
  return {...bounds};
}

function cwsExistingShapeEditTarget(sheet,op) {
  const matches=(sheet?.images || []).filter(image => image.id===op.shapeId && image.shape);
  if (matches.length!==1 || !cwsShapeHasRevision(matches[0],op.expectedRevision)) throw new Error(`The shape changed since it was read (${op.shapeId}). Read the current object again.`);
  const image=matches[0];
  if (op.type==='removeShape') {
    if (image.cwsLayout?.componentId || image.cwsLayout?.componentLabelShape) throw new Error('Removing an identified component requires a coordinated catalogue edit.');
    const referenced=(sheet.images || []).some(other => other.id!==image.id && ['parentShape','componentLabelShape','fromShape','toShape'].some(key => other.cwsLayout?.[key]===image.name || other.shape?.[key]===image.name));
    if (referenced) throw new Error('A referenced shape or a container with children cannot be removed in isolation.');
  }
  return image;
}

function cwsApplyExistingShapeEdit(sheet,op,geometry) {
  op=cwsNormalizeExistingShapeEdit(op);
  const image=cwsExistingShapeEditTarget(sheet,op);
  if (op.type==='removeShape') sheet.images=sheet.images.filter(other => other.id!==image.id);
  else {
    // Prepare the entire update before mutating the observed object. Text and
    // geometry share one revision guard, so a rename cannot stale its resize.
    const candidate=structuredClone(image),style=op.style || {};
    if(style.textMargin) style.textMargin={...(image.shape.textMargin || {}),...style.textMargin};
    candidate.shape={...candidate.shape,...style};
    if(Object.hasOwn(op,'text')) {
      if(op.text!==candidate.shape.text) delete candidate.shape.textRuns;
      candidate.shape.text=op.text;
    }
    if(op.bounds) {
      if(!geometry?.readBounds || !geometry?.setBounds) throw new Error('Native shape geometry is unavailable.');
      const current=geometry.readBounds(sheet,image);
      const bounds=cwsNormalizeShapeBoundsPatch({...Object.fromEntries(['left','top','width','height'].map(key=>[key,current?.[key]])),...op.bounds});
      if(!['left','top','width','height'].every(key=>Number.isFinite(bounds[key]))) throw new Error('Complete native shape bounds are required.');
      geometry.setBounds(sheet,candidate,bounds);
      const actual=geometry.readBounds(sheet,candidate);
      if(['left','top','width','height'].some(key=>!Number.isFinite(actual?.[key]) || Math.abs(actual[key]-Math.round(bounds[key]))>.51)) throw new Error('Requested bounds cannot be represented in this worksheet.');
    }
    Object.assign(image,candidate);
  }
  return image;
}

// A line is reported with the shapes it is attached to: it follows them, so a
// reader who does not know works out boxes for it that nobody needs.
function cwsAttachedShapes(image,sheet) {
  const ends=Object.entries(image.shape?.connections || {}).filter(([,end]) => end?.imageId && (!sheet || (sheet.images || []).some(other => other.id===end.imageId)));
  // The words of the boxes tell the lines of a drawing apart: they all bear one name.
  const textOf=id=>{const text=String((sheet?.images || []).find(other => other.id===id)?.shape?.text || '').trim();return text ? {text} : {};};
  return ends.length ? {attachedTo:Object.fromEntries(ends.map(([side,end]) => [side,{shapeId:end.imageId,site:end.site,...textOf(end.imageId)}]))} : {};
}

function cwsExistingShapeEvidence(image,bounds,sheet) {
  const style=Object.fromEntries(Object.entries(image.shape || {}).filter(([key]) => cwsShapeStyleKeys().has(key) || ['textRuns','points','lineStartArrow','lineEndArrow','lineDash','rotation','flipH','flipV','fromShape','toShape'].includes(key)));
  return {shapeId:image.id,name:image.name,text:image.shape?.text || '',type:image.shape?.type,revision:cwsShapeRevision(image),style,layout:Object.fromEntries(Object.entries(image.cwsLayout || {}).filter(([,value])=>value!==null&&value!==undefined)),...cwsAttachedShapes(image,sheet),bounds};
}

export { cwsShapeRevision, cwsFollowAttachedLines, cwsFollowShiftedShapes, cwsNormalizeShapeStylePatch, cwsNormalizeShapeBoundsPatch, cwsNormalizeExistingShapeEdit, cwsExistingShapeEditTarget, cwsApplyExistingShapeEdit, cwsExistingShapeEvidence };
