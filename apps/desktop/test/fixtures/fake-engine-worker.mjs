// Stand-in for core/worker.ts in unit tests: speaks the same protocol over Node IPC.
// "abort" in the path -> prints a Rust-style panic and aborts; "hang" -> never answers.
process.on('message', (msg) => {
  if (msg.op === 'load') {
    if (msg.path.includes('abort')) {
      process.stderr.write("thread '<unnamed>' panicked at xlsx/src/import/styles.rs:309:36:\nindex out of bounds: the len is 0 but the index is 0\n");
      process.abort();
    }
    if (msg.path.includes('hang')) return;
    process.send({ id: msg.id, ok: true, result: { id: 'w1', path: msg.path, coreKind: 'fake', sheets: [{ name: 'S', index: 0, usedRange: 'A1', rowCount: 1, columnCount: 1, formulaCount: 0 }], definedNames: [] } });
  } else if (msg.method === 'vbaInventory') {
    const until = Date.now() + 700;
    while (Date.now() < until); // busy, like a long parity check: blocks later messages too
    process.send({ id: msg.id, ok: true, result: 'slow-done' });
  } else if (msg.method === 'recalc') {
    process.abort();
  } else if (msg.method === 'precedents') {
    process.send({ id: msg.id, ok: true, result: msg.args });
  } else if (msg.method === 'getCell') {
    process.send({ id: msg.id, ok: false, error: 'Unknown sheet "Nope"' });
  }
});
