// SPDX-License-Identifier: MIT
pragma solidity ^0.8.20;

/**
 * @title DataIntegrityLedger
 * @notice Companion EVM settlement contract for the Hybrid Merkle-Batched
 *         Blockchain Data Integrity Framework (DPDP Act 2023 compliant).
 * @dev Stores ONLY cryptographic Merkle roots (bytes32) and audit metadata
 *      on-chain. All personal data resides encrypted off-chain with
 *      per-subject AES-256-GCM keys to satisfy Section 12 erasure rights.
 */
contract DataIntegrityLedger {
    struct AnchorBatch {
        bytes32 merkleRoot;
        uint256 recordCount;
        uint256 timestamp;
        address submitter;
        string domain; // e.g., "LAND_REGISTRY", "EHR_AUDIT", "WELFARE_DBT"
        bool exists;
    }

    address public admin;
    mapping(address => bool) public authorizedAnchorers;
    mapping(bytes32 => AnchorBatch) public batches; // batchId => AnchorBatch
    mapping(bytes32 => bool) public erasedSubjects; // subjectToken => erased
    bytes32[] public batchHistory;

    event AnchorerUpdated(address indexed account, bool authorized);
    event BatchAnchored(
        bytes32 indexed batchId,
        bytes32 indexed merkleRoot,
        uint256 recordCount,
        string domain,
        uint256 timestamp
    );
    event SubjectCryptoErased(bytes32 indexed subjectToken, uint256 timestamp);

    modifier onlyAdmin() {
        require(msg.sender == admin, "DataIntegrityLedger: caller is not admin");
        _;
    }

    modifier onlyAnchorer() {
        require(
            authorizedAnchorers[msg.sender] || msg.sender == admin,
            "DataIntegrityLedger: caller is not authorized anchorer"
        );
        _;
    }

    constructor() {
        admin = msg.sender;
        authorizedAnchorers[msg.sender] = true;
        emit AnchorerUpdated(msg.sender, true);
    }

    function setAnchorer(address account, bool authorized) external onlyAdmin {
        authorizedAnchorers[account] = authorized;
        emit AnchorerUpdated(account, authorized);
    }

    /**
     * @notice Anchor a domain-separated SHA-256 Merkle root representing a batch
     *         of off-chain e-governance records.
     */
    function anchorBatch(
        bytes32 batchId,
        bytes32 merkleRoot,
        uint256 recordCount,
        string calldata domain
    ) external onlyAnchorer {
        require(!batches[batchId].exists, "DataIntegrityLedger: batchId already anchored");
        require(merkleRoot != bytes32(0), "DataIntegrityLedger: empty merkle root");
        require(recordCount > 0, "DataIntegrityLedger: empty batch");

        batches[batchId] = AnchorBatch({
            merkleRoot: merkleRoot,
            recordCount: recordCount,
            timestamp: block.timestamp,
            submitter: msg.sender,
            domain: domain,
            exists: true
        });
        batchHistory.push(batchId);

        emit BatchAnchored(batchId, merkleRoot, recordCount, domain, block.timestamp);
    }

    /**
     * @notice Record a non-PII erasure tombstone confirming off-chain
     *         key destruction under India's DPDP Act 2023 Section 12.
     */
    function recordErasureTombstone(bytes32 subjectToken) external onlyAnchorer {
        require(subjectToken != bytes32(0), "DataIntegrityLedger: invalid subject token");
        require(!erasedSubjects[subjectToken], "DataIntegrityLedger: already erased");
        erasedSubjects[subjectToken] = true;
        emit SubjectCryptoErased(subjectToken, block.timestamp);
    }

    /**
     * @notice Verify an RFC-6962-style domain-separated SHA-256 Merkle inclusion proof.
     * @param batchId    Identifier of the anchored batch.
     * @param leafHash   SHA-256(0x00 || canonicalRecordDigest).
     * @param proof      Sibling hashes along the path to the root.
     * @param directions True if sibling is on the right, false if on the left.
     */
    function verifyInclusion(
        bytes32 batchId,
        bytes32 leafHash,
        bytes32[] calldata proof,
        bool[] calldata directions
    ) external view returns (bool) {
        AnchorBatch memory batch = batches[batchId];
        if (!batch.exists || proof.length != directions.length) {
            return false;
        }
        bytes32 computed = leafHash;
        for (uint256 i = 0; i < proof.length; i++) {
            if (directions[i]) {
                computed = sha256(abi.encodePacked(bytes1(0x01), computed, proof[i]));
            } else {
                computed = sha256(abi.encodePacked(bytes1(0x01), proof[i], computed));
            }
        }
        return computed == batch.merkleRoot;
    }

    function getBatchCount() external view returns (uint256) {
        return batchHistory.length;
    }
}
