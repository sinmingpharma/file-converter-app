export const blobBytes = (c, type = 'image/png', q) => new Promise((ok, no) => c.toBlob(b => b ? b.arrayBuffer().then(a => ok(new Uint8Array(a))) : no(new Error('picture')), type, q));
