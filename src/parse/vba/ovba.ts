/**
 * MS-OVBA compressed container decompress (MS-OVBA 2.4.1).
 * Ported from oletools.olevba decompress_stream / copytoken_help.
 */
function copyTokenHelp(
  decompressedCurrent: number,
  decompressedChunkStart: number,
): { lengthMask: number; offsetMask: number; bitCount: number } {
  const difference = decompressedCurrent - decompressedChunkStart;
  let bitCount = Math.ceil(Math.log2(Math.max(difference, 2)));
  bitCount = Math.max(bitCount, 4);
  const lengthMask = 0xffff >> bitCount;
  const offsetMask = ~lengthMask >>> 0;
  return { lengthMask, offsetMask, bitCount };
}

export function ovbaDecompress(compressedContainer: Buffer): Buffer {
  if (compressedContainer.length < 1) {
    throw new Error("OVBA compressed data empty");
  }
  if (compressedContainer[0] !== 0x01) {
    throw new Error(
      `Invalid OVBA signature byte 0x${compressedContainer[0].toString(16)} (expected 0x01)`,
    );
  }

  const out: number[] = [];
  let compressedCurrent = 1;

  while (compressedCurrent < compressedContainer.length) {
    const compressedChunkStart = compressedCurrent;
    if (compressedChunkStart + 2 > compressedContainer.length) break;

    const compressedChunkHeader = compressedContainer.readUInt16LE(compressedChunkStart);
    const chunkSize = (compressedChunkHeader & 0x0fff) + 3;
    const chunkSignature = (compressedChunkHeader >> 12) & 0x07;
    if (chunkSignature !== 0b011) {
      throw new Error("Invalid CompressedChunkSignature in VBA compressed stream");
    }
    const chunkFlag = (compressedChunkHeader >> 15) & 0x01;
    const compressedEnd = Math.min(
      compressedContainer.length,
      compressedChunkStart + chunkSize,
    );
    compressedCurrent = compressedChunkStart + 2;

    if (chunkFlag === 0) {
      for (let i = 0; i < 4096 && compressedCurrent < compressedContainer.length; i++) {
        out.push(compressedContainer[compressedCurrent++]);
      }
    } else {
      const decompressedChunkStart = out.length;
      while (compressedCurrent < compressedEnd) {
        const flagByte = compressedContainer[compressedCurrent++];
        for (let bitIndex = 0; bitIndex < 8; bitIndex++) {
          if (compressedCurrent >= compressedEnd) break;
          const flagBit = (flagByte >> bitIndex) & 1;
          if (flagBit === 0) {
            out.push(compressedContainer[compressedCurrent++]);
          } else {
            if (compressedCurrent + 2 > compressedContainer.length) break;
            const copyToken = compressedContainer.readUInt16LE(compressedCurrent);
            compressedCurrent += 2;
            const { lengthMask, offsetMask, bitCount } = copyTokenHelp(
              out.length,
              decompressedChunkStart,
            );
            const length = (copyToken & lengthMask) + 3;
            const temp1 = copyToken & offsetMask;
            const temp2 = 16 - bitCount;
            const offset = (temp1 >>> temp2) + 1;
            const copySource = out.length - offset;
            for (let index = copySource; index < copySource + length; index++) {
              out.push(out[index]);
            }
          }
        }
      }
    }
  }

  return Buffer.from(out);
}
