use super::KnownLoss;

pub const KNOWN_LOSSES: &[KnownLoss] = &[
    (
        "*",
        "eager-aux",
        "xl/slicerCaches/slicerCache1.xml",
        "x14:slicerCacheDefinition/x14:extLst/ext[{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}]/**",
    ),
    (
        "*",
        "eager-aux",
        "xl/slicerCaches/slicerCache1.xml",
        "x14:slicerCacheDefinition@mc:Ignorable",
    ),
    (
        "*",
        "*",
        "xl/workbook.xml",
        "workbook/customWorkbookViews/**",
    ),
    ("*", "*", "xl/workbook.xml", "workbook/functionGroups/**"),
];
