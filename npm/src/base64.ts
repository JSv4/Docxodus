// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

/**
 * Encode a Uint8Array to a standard (non-url-safe) base64 string. Uses a chunked
 * binary string so large documents don't blow the call-stack limit of
 * `String.fromCharCode(...bytes)`, and works in both browser (`btoa`) and Node
 * (`Buffer`) hosts.
 */
export function bytesToBase64(bytes: Uint8Array): string {
  if (typeof btoa === "function") {
    let binary = "";
    const chunkSize = 0x8000; // 32 KB per chunk keeps the spread small
    for (let i = 0; i < bytes.length; i += chunkSize) {
      const chunk = bytes.subarray(i, i + chunkSize);
      binary += String.fromCharCode.apply(null, chunk as unknown as number[]);
    }
    return btoa(binary);
  }
  // Node fallback (e.g. unit tests outside a browser).
  return Buffer.from(bytes).toString("base64");
}
