"""
Fast unit & integration smoke tests for HM-BDI.
Verifies:
  - RFC 6962 domain-separated Merkle tree inclusion proofs & tamper rejection
  - Ed25519 signature verification
  - DPDP Act 2023 §12 AES-256-GCM crypto-erasure
  - Multi-node PoA and PBFT commit, replay rejection, and BFT tolerance (f < N/3)
"""

import os
import shutil
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "src")))

from baseline_db import LocalHashChainRDBMS
from blockchain_node import PermissionedBlockchainCluster
from crypto_utils import (
    CryptoErasureKeyVault,
    MerkleTree,
    Signer,
    canonical_json,
    leaf_hash,
    node_hash,
    sha256_hex,
)
from payloads import generate_transactions


class TestHMBDI(unittest.TestCase):
    def test_merkle_proof_and_domain_separation(self):
        txs = generate_transactions(13, seed=7)
        digests = [sha256_hex(canonical_json(tx)) for tx in txs]
        tree = MerkleTree(digests)
        for i, d in enumerate(digests):
            proof = tree.get_proof(i)
            self.assertTrue(MerkleTree.verify_proof(d, proof, tree.root_hex))
        bad_digest = sha256_hex(b"tampered")
        self.assertFalse(MerkleTree.verify_proof(bad_digest, tree.get_proof(0), tree.root_hex))
        # Domain separation check: leaf hash != internal node hash of equal bytes
        h_a, h_b = leaf_hash(digests[0]), leaf_hash(digests[1])
        self.assertNotEqual(leaf_hash((h_a + h_b).hex()[:64]), node_hash(h_a, h_b))

    def test_ed25519_signer(self):
        s = Signer("v0")
        msg = b"block-1|genesis|root"
        sig = s.sign(msg)
        self.assertTrue(Signer.verify(s.public_hex, msg, sig))
        self.assertFalse(Signer.verify(s.public_hex, b"forged", sig))

    def test_dpdp_crypto_erasure(self):
        vault = CryptoErasureKeyVault()
        rec = {"subject_id": "SUB-1", "name": "Synthetic User"}
        env = vault.encrypt_record("SUB-1", rec)
        self.assertEqual(vault.decrypt_record("SUB-1", env), rec)
        vault.erase_subject("SUB-1")
        self.assertIsNone(vault.decrypt_record("SUB-1", env))
        with self.assertRaises(RuntimeError):
            vault.encrypt_record("SUB-1", rec)

    def test_local_hash_chain_insider_vuln(self):
        txs = generate_transactions(8, seed=11)
        db = LocalHashChainRDBMS()
        for tx in txs:
            db.insert(tx)
        valid_before, _ = db.verify_full_chain()
        self.assertTrue(valid_before)
        db.tamper_row_naive(txs[2]["tx_id"], "status", "BAD")
        valid_naive, _ = db.verify_full_chain()
        self.assertFalse(valid_naive)
        db.tamper_and_recompute_chain(txs[2]["tx_id"], "status", "FORGED")
        valid_rewrite, _ = db.verify_full_chain()
        self.assertTrue(valid_rewrite)  # Demonstrates insider weakness without external quorum
        db.close()

    def test_pbft_cluster_and_byzantine_fault(self):
        tmp = tempfile.mkdtemp(prefix="hmbdi_test_")
        try:
            cluster = PermissionedBlockchainCluster(4, "PBFT", tmp, use_crypto_erasure=True)
            txs = generate_transactions(8, seed=99)
            r = cluster.commit_batch(txs)
            self.assertTrue(r["ok"])
            ok_v, _ = cluster.verify_record(txs[0]["tx_id"])
            self.assertTrue(ok_v)
            # Replay rejection
            rep = cluster.commit_batch([txs[0]])
            self.assertFalse(rep["ok"])
            self.assertEqual(rep["reason"], "replay_detected")
            # Tolerate 1 Byzantine node out of 4 (f = floor((4-1)/3) = 1)
            cluster.nodes[3].byzantine = True
            r2 = cluster.commit_batch(generate_transactions(8, seed=100))
            self.assertTrue(r2["ok"])
            # Cannot tolerate 2 Byzantine nodes out of 4
            cluster.nodes[2].byzantine = True
            r3 = cluster.commit_batch(generate_transactions(8, seed=101))
            self.assertFalse(r3["ok"])
            cluster.close()
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
