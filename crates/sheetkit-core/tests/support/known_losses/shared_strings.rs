use super::KnownLoss;

pub const KNOWN_LOSSES: &[KnownLoss] = &[
    ("*", "*", "xl/sharedStrings.xml", "sst/si[2]/phoneticPr/**"),
    ("*", "*", "xl/sharedStrings.xml", "sst/si[2]/rPh[0]/**"),
    ("*", "*", "xl/sharedStrings.xml", "sst/si[2]/rPh[1]/**"),
    (
        "*",
        "*",
        "xl/sharedStrings.xml",
        "sst/si[3]/r[1]/rPr/charset/**",
    ),
    (
        "*",
        "*",
        "xl/sharedStrings.xml",
        "sst/si[3]/r[1]/rPr/color@indexed",
    ),
    (
        "*",
        "*",
        "xl/sharedStrings.xml",
        "sst/si[3]/r[1]/rPr/outline",
    ),
    (
        "*",
        "*",
        "xl/sharedStrings.xml",
        "sst/si[3]/r[1]/rPr/shadow",
    ),
];
