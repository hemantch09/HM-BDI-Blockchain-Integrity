"""
Cryptographic primitives for the Hybrid Merkle-Batched Blockchain Data Integrity
Framework (HM-BDI).

Implements:
  - Canonical JSON serialization and SHA-256 hashing
  - RFC 6962-style domain-separated binary Merkle trees (0x00 leaf, 0x01 node)
    to prevent second-preimage tree-forgery attacks
  - O(log2 B) Merkle inclusion proof generation and verification
  - Ed25519 asymmetric digital signatures via `cryptography`
  - AES-256-GCM per-subject authenticated encryption supporting crypto-erasure
    for DPDP Act 2023 Section 12 compliance
"""

from __future__ import annotations

import base64
import hashlib
import json
import os
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

from cryptography.exceptions import InvalidSignature
from cryptography.hazmat.primitives.asymmetric.ed25519 import (
    Ed25519PrivateKey,
    Ed25519PublicKey,
)
from cryptography.hazmat.primitives.ciphers.aead import AESGCM


def canonical_json(obj: dict) -> bytes:
    """Deterministic UTF-8 JSON encoding with sorted keys and compact separators."""
    return json.dumps(obj, sort_keys=True, separators=(",", ":"), ensure_ascii=False).encode("utf-8")


def sha256_hex(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_bytes(data: bytes) -> bytes:
    return hashlib.sha256(data).digest()


def leaf_hash(payload_digest_hex: str) -> bytes:
    """RFC 6962 domain-separated leaf hash: H(0x00 || digest)."""
    return sha256_bytes(b"\x00" + bytes.fromhex(payload_digest_hex))


def node_hash(left: bytes, right: bytes) -> bytes:
    """RFC 6962 domain-separated internal node hash: H(0x01 || left || right)."""
    return sha256_bytes(b"\x01" + left + right)


@dataclass
class MerkleProof:
    leaf_index: int
    leaf_digest_hex: str
    siblings: List[Tuple[str, bool]]  # (sibling_hex, sibling_is_right)
    root_hex: str


class MerkleTree:
    """Domain-separated binary SHA-256 Merkle tree supporting inclusion proofs."""

    def __init__(self, leaf_digests_hex: List[str]) -> None:
        if not leaf_digests_hex:
            raise ValueError("Cannot construct MerkleTree from empty leaf list")
        self.leaf_digests_hex = list(leaf_digests_hex)
        self.levels: List[List[bytes]] = []
        current = [leaf_hash(d) for d in leaf_digests_hex]
        self.levels.append(current)
        while len(current) > 1:
            next_level: List[bytes] = []
            for i in range(0, len(current), 2):
                left = current[i]
                right = current[i + 1] if i + 1 < len(current) else current[i]
                next_level.append(node_hash(left, right))
            self.levels.append(next_level)
            current = next_level

    @property
    def root_hex(self) -> str:
        return self.levels[-1][0].hex()

    def get_proof(self, index: int) -> MerkleProof:
        if index < 0 or index >= len(self.leaf_digests_hex):
            raise IndexError(f"Leaf index {index} out of range")
        siblings: List[Tuple[str, bool]] = []
        idx = index
        for level in self.levels[:-1]:
            if idx % 2 == 0:
                sib_idx = idx + 1 if idx + 1 < len(level) else idx
                siblings.append((level[sib_idx].hex(), True))
            else:
                sib_idx = idx - 1
                siblings.append((level[sib_idx].hex(), False))
            idx //= 2
        return MerkleProof(
            leaf_index=index,
            leaf_digest_hex=self.leaf_digests_hex[index],
            siblings=siblings,
            root_hex=self.root_hex,
        )

    @staticmethod
    def verify_proof(payload_digest_hex: str, proof: MerkleProof, expected_root_hex: str) -> bool:
        computed = leaf_hash(payload_digest_hex)
        for sib_hex, is_right in proof.siblings:
            sib = bytes.fromhex(sib_hex)
            computed = node_hash(computed, sib) if is_right else node_hash(sib, computed)
        return computed.hex() == expected_root_hex


class Signer:
    """Ed25519 signing/verification helper."""

    def __init__(self, node_id: str, seed: Optional[bytes] = None) -> None:
        self.node_id = node_id
        if seed is not None:
            self._priv = Ed25519PrivateKey.from_private_bytes(seed)
        else:
            self._priv = Ed25519PrivateKey.generate()
        self._pub = self._priv.public_key()

    @property
    def public_hex(self) -> str:
        return self._pub.public_bytes_raw().hex()

    def sign(self, message: bytes) -> str:
        return self._priv.sign(message).hex()

    @staticmethod
    def verify(public_hex: str, message: bytes, signature_hex: str) -> bool:
        try:
            pub = Ed25519PublicKey.from_public_bytes(bytes.fromhex(public_hex))
            pub.verify(bytes.fromhex(signature_hex), message)
            return True
        except (InvalidSignature, ValueError):
            return False


class CryptoErasureKeyVault:
    """
    Per-subject AES-256-GCM key vault enabling DPDP Act 2023 (Section 12)
    right-to-erasure compliance: destroying a subject's key renders off-chain
    ciphertext irrecoverable while keeping on-chain Merkle commitments intact.
    """

    def __init__(self) -> None:
        self._keys: Dict[str, bytes] = {}
        self.erased_tokens: Dict[str, bool] = {}

    @staticmethod
    def subject_token(subject_id: str, salt: str = "HM-BDI-DPDP-v1") -> str:
        return sha256_hex(f"{salt}:{subject_id}".encode("utf-8"))

    def get_or_create_key(self, subject_id: str) -> bytes:
        token = self.subject_token(subject_id)
        if self.erased_tokens.get(token):
            raise RuntimeError(f"Subject key for token {token[:12]}... has been crypto-erased")
        if token not in self._keys:
            self._keys[token] = AESGCM.generate_key(bit_length=256)
        return self._keys[token]

    def encrypt_record(self, subject_id: str, record: dict) -> dict:
        key = self.get_or_create_key(subject_id)
        nonce = os.urandom(12)
        aesgcm = AESGCM(key)
        plaintext = canonical_json(record)
        aad = self.subject_token(subject_id).encode("utf-8")
        ct = aesgcm.encrypt(nonce, plaintext, aad)
        return {
            "subject_token": self.subject_token(subject_id),
            "nonce_b64": base64.b64encode(nonce).decode("ascii"),
            "ciphertext_b64": base64.b64encode(ct).decode("ascii"),
        }

    def decrypt_record(self, subject_id: str, envelope: dict) -> Optional[dict]:
        token = self.subject_token(subject_id)
        key = self._keys.get(token)
        if key is None:
            return None  # Crypto-erased
        nonce = base64.b64decode(envelope["nonce_b64"])
        ct = base64.b64decode(envelope["ciphertext_b64"])
        aesgcm = AESGCM(key)
        plaintext = aesgcm.decrypt(nonce, ct, token.encode("utf-8"))
        return json.loads(plaintext.decode("utf-8"))

    def erase_subject(self, subject_id: str) -> str:
        token = self.subject_token(subject_id)
        if token in self._keys:
            # Zeroize reference before deleting
            self._keys[token] = b"\x00" * len(self._keys[token])
            del self._keys[token]
        self.erased_tokens[token] = True
        return token
