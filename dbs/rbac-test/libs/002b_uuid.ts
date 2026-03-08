// UUID utility class for ID generation and hashing
class UUID {
  static generate(input?: string): string {
    if (input) {
      const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, input);
      const hex = raw.map((b: number) => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
      return hex.substring(0, 8) + '-' + hex.substring(8, 12) + '-4' + hex.substring(13, 16) + '-' + hex.substring(16, 20) + '-' + hex.substring(20, 32);
    }
    return Utilities.getUuid();
  }
}

class pdUUIDStatic {
  static generate(input?: string): string {
    return UUID.generate(input);
  }
}
