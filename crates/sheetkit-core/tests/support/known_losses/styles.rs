use super::KnownLoss;

pub const KNOWN_LOSSES: &[KnownLoss] = &[
    ("*", "*", "xl/styles.xml", "styleSheet/colors/**"),
    ("*", "*", "xl/styles.xml", "styleSheet/extLst/**"),
    (
        "*",
        "*",
        "xl/styles.xml",
        "styleSheet/tableStyles/tableStyle[Report]/**",
    ),
];
