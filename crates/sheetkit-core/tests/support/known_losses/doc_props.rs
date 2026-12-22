use super::KnownLoss;

pub const KNOWN_LOSSES: &[KnownLoss] = &[
    (
        "property|all",
        "*",
        "docProps/custom.xml",
        "cust:Properties/cust:property[Client]/**",
    ),
    (
        "property|all",
        "*",
        "docProps/custom.xml",
        "cust:Properties/cust:property[Total]@linkTarget",
    ),
];
