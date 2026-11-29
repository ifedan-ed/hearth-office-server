/*
 * SPDX-FileCopyrightText: 2026 Hearth contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';

// Hearth: the converted document sent with "document open".
//
// When the editor opens a document, the document service answers its
// socket's auth with "documentOpen": the addresses of the converted
// document (Editor.bin) and its pictures. The editor then fetches
// Editor.bin, one more round trip before it can lay anything out (about
// 0.1 s from a person's computer on a home line; Hearth's
// docs/office-speed-capacity.md, section 8).
//
// An editor that says it can take it (its auth carries hearthBin: "gzip",
// sdkjs's getAuthCommand, sent only where the browser can decompress) gets
// Editor.bin in the same message instead, gzipped, as a binary attachment
// of the socket's message (hearthBin); it still gets every address, so the
// pictures and anything else load as before. Only a plain open of a
// converted copy qualifies, in an unencrypted session; a document too big
// to be worth it keeps the fetch, which Caddy compresses as well and the
// browser can stream: above RAW_LIMIT the read and the compression would
// hold the message back longer than the round trip saved, and above
// GZ_LIMIT the socket's one message would hold back everything after it.

const zlib = require('zlib');
const {promisify} = require('util');
const storage = require('./../../Common/sources/storage/storage-base');

const gzip = promisify(zlib.gzip);

// RAW_LIMIT: the largest Editor.bin read and compressed for the message
// (a small .docx's is about 150 KB, 13 KB gzipped).
const RAW_LIMIT = 4 * 1024 * 1024;
// GZ_LIMIT: the largest compressed copy sent in the message.
const GZ_LIMIT = 1024 * 1024;

/**
 * wants says whether an auth message asks for Editor.bin in the message.
 * @param {Object} data the client's auth command
 * @returns {boolean}
 */
function wants(data) {
  return Boolean(data) && 'gzip' === data['hearthBin'];
}

/**
 * attach adds Editor.bin, gzipped, to a documentOpen message for a
 * connection that asked for it (conn.hearthBin), when the message opens a
 * converted copy. Anything that keeps it from being attached leaves the
 * message as upstream sends it: the editor then fetches the address in it.
 * @param {operationContext.Context} ctx
 * @param {Object} conn the editor's socket
 * @param {Object} cmd the open command
 * @param {Object} outputData the message's data (OutputData)
 * @param {Object} wrap the message (OutputDataWrap)
 */
async function attach(ctx, conn, cmd, outputData, wrap) {
  if (!conn || !conn.hearthBin || conn.encrypted || 'open' !== cmd.getCommand() || 'ok' !== outputData.getStatus()) {
    return;
  }
  const urls = outputData.getData();
  if (!urls || typeof urls !== 'object' || !urls['Editor.bin']) {
    return;
  }
  const strPath = cmd.getDocId() + '/Editor.bin';
  try {
    const head = await storage.headObject(ctx, strPath);
    if (!head || !(head.ContentLength > 0) || head.ContentLength > RAW_LIMIT) {
      return;
    }
    const gz = await gzip(await storage.getObject(ctx, strPath), {level: 6});
    if (gz.length > GZ_LIMIT) {
      return;
    }
    wrap['hearthBin'] = gz;
    ctx.logger.debug('hearthBin: Editor.bin %d bytes sent as %d', head.ContentLength, gz.length);
  } catch (err) {
    // The copy went between the status and the read (a cache clean-up):
    // the address in the message answers for it as it does upstream.
    ctx.logger.warn('hearthBin: Editor.bin not attached: %s', err && err.message);
  }
}

module.exports = {wants, attach};
