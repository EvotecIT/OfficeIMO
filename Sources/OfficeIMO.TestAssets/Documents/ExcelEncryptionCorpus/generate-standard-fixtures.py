"""Opt-in ECMA-376 Standard encryption fixtures with msoffcrypto-tool 5.4.2; never used at runtime.

Usage: python generate-standard-fixtures.py <plaintext.xlsx> <output directory>

The independent engine reads Standard encryption but has no Standard writer. This script
derives each key with the engine's Standard password routine, encrypts the verifier and
package with AES-ECB from the `cryptography` package, writes the compound file with the
engine's container writer, then reopens every file through the engine's own Standard
parser, password verifier and decryptor and requires the exact plaintext back. The
password is public test data. Every run produces new random salts and verifiers.
"""

import hashlib
import io
from pathlib import Path
import secrets
import struct
import sys

from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes
import msoffcrypto
from msoffcrypto.method.container.ecma376_encrypted import ECMA376Encrypted
from msoffcrypto.method.ecma376_standard import ECMA376Standard

PASSWORD = "standard-test"
ALGORITHMS = {128: 0x660E, 192: 0x660F, 256: 0x6610}
FLAGS = 0x24  # fCryptoAPI | fAES
SHA1 = 0x8004
PROV_RSA_AES = 0x18
CSP = "Microsoft Enhanced RSA and AES Cryptographic Provider\0".encode("utf-16-le")


def ecb(key, data):
    encryptor = Cipher(algorithms.AES(key), modes.ECB()).encryptor()
    return encryptor.update(data) + encryptor.finalize()


def pad(data):
    return data + bytes(-len(data) % 16)


def encryption_info(key_bits, salt, key):
    header = struct.pack("<IIIIIIII", FLAGS, 0, ALGORITHMS[key_bits], SHA1, key_bits, PROV_RSA_AES, 0, 0) + CSP
    verifier = secrets.token_bytes(16)
    verifier_hash = pad(hashlib.sha1(verifier).digest())
    return (struct.pack("<HHII", 4, 2, FLAGS, len(header)) + header
            + struct.pack("<I", 16) + salt + ecb(key, verifier)
            + struct.pack("<I", 20) + ecb(key, verifier_hash))


def write_fixture(plaintext, output, key_bits):
    salt = secrets.token_bytes(16)
    key = ECMA376Standard.makekey_from_password(
        PASSWORD, ALGORITHMS[key_bits], SHA1, PROV_RSA_AES, key_bits, 16, salt)
    info = encryption_info(key_bits, salt, key)
    package = struct.pack("<Q", len(plaintext)) + ecb(key, pad(plaintext))
    buffer = io.BytesIO()
    ECMA376Encrypted(package, info).write_to(buffer)
    data = buffer.getvalue()

    # The independent engine parses the descriptor, verifies the password and decrypts.
    office_file = msoffcrypto.OfficeFile(io.BytesIO(data))
    assert office_file.type == "standard"
    office_file.load_key(password=PASSWORD, verify_password=True)
    recovered = io.BytesIO()
    office_file.decrypt(recovered)
    assert recovered.getvalue() == plaintext

    path = output / f"standard-aes{key_bits}.xlsx"
    path.write_bytes(data)
    print(path.name, len(data), hashlib.sha256(data).hexdigest().upper())


def main():
    plaintext = Path(sys.argv[1]).read_bytes()
    output = Path(sys.argv[2])
    for key_bits in (128, 192, 256):
        write_fixture(plaintext, output, key_bits)


if __name__ == "__main__":
    main()
