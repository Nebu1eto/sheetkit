//! The order of texts, and when two texts are equal.
//!
//! Excel orders texts by the root collation of Unicode: every character has a
//! place, signs and spaces included, and accents count only where nothing else
//! differs. This module holds the places of signs and of Latin, Greek, and
//! Cyrillic letters. Other scripts follow in the order of Excel, and the
//! characters inside of each by code point.
//!
//! The order of kana, Han characters, and Hangul among each other, and of Han
//! characters among themselves, depends on the language of Excel, so they are
//! ordered by code point after all other scripts.

use std::cell::Cell;
use std::cmp::Ordering;

/// The characters with places of their own, in order. The rows of [`ACCENTED`]
/// and [`same_place`] refer to them.
const ORDER: &str = "\
    \t\n\u{b}\u{c}\r\u{85}\u{2028}\u{2029} \
    ‾_‗-‐‒–—―⁓〜〰゠・,、;⁏:!¡?¿‽.。·⁕⁖⁘⁙⁚⁛⁜⁝⁞'‹›\"«»()[]{}⁅⁆〈〉《》「」『』【】\
    〔〕〖〗〘〙〚〛‖§¶⁋@*⁎⁑/\\&⁊#%‰‱†‡•‣‧⁃⁌⁍′‵〃〽‸※‿⁔⁀⁐⁁⁂`´˜^¯˘˙¨˚˝¸˛゛゜ʹʺ\
    ˂˃˄˅ˆˇˈˉˊˋˌˍˎˏ˒˓˔˕˖˗˞˟˥˦˧˨˩˪˫ˬ˭˯˰˱˲˳˴˵˶˷˸˹˺˻˼˽˾˿°©®←→↑↓+±÷×<\
    =>¬|¦~−⁒∓∔∕⁄〄〒〓〠〷〾〿ːˑ々〻〱〳〵ゝーヽ¤¢$£¥₠₡₢₣₤₥₦₩₪₫€₭₮₯₰₱₲₳₴₵₶₷₸₹₺₻\
    ₼₽₾₿⃀⃁0123456789aɐɑɒbʙƀɓƃcȼƈɕdɖɗƌȡẟeɇǝəɛɘɚɜɝɞʚɤfƒgɡɢǥɠʛɣƣhʜƕ\
    ɦɧʻʽiıɪɨɩjȷɉʝɟʄkƙʞlʟƚɫɬɭȴɮƛʎmɱnɴɲƞɳȵŋoɶɔɵɷȣpƥɸqʠɋĸrʀɍɹɺɻɼɽɾɿ\
    ʁsʂȿẜẝʃƪʅʆtŧƫƭʈȶʇuʉɥʮʯɯɰʊvʋỽʌwʍxyʏɏƴỿȝzƶȥʐʑɀʒƹƺʓþƿƻƨƽƅʔɂˀʼˮʾ\
    ʕʿˁʡʢʖǀǁǂǃʗʘʬʭ͵϶αβγδεϝͷϛζͱηθιϳκϗλμνξοπϻϟϙρϼσͼͻͽτυφχψωϡͳϸϣϥϧϩ\
    ϫϭϯ҂аәӕбвгғӻҕӷдԁђԃҙеєжԫҗзԅԑѕӡԇиҋійјкқӄҡҟҝԟԛлӆԯԓԡљԉԕмӎнԩӊңӈԣҥ\
    њԋоөпԥҧҁрҏԗсԍҫтԏҭћуүұѹфхӽӿҳһԧѡѿѽѻцҵчԭҷӌҹҽҿџшщъыьҍѣэюяԙѥѧѫѩѭѯ\
    ѱѳѵҩԝӏ";

/// The characters of the same place as another one that sort after it where
/// nothing else differs: the combining marks that make the difference, and pairs
/// of the plain character and the one with the marks. A control character stands
/// for a difference that is no mark, such as that of a curved quotation mark.
const ACCENTED: &[(&[char], &str)] = &[
    (&['\u{300}'], "aàeèiìnǹoòuùwẁyỳеѐиѝ"),
    (
        &['\u{301}'],
        "aácćeégǵiíkḱlĺmḿnńoópṕrŕsśuúwẃyýzź¨΅αάεέηήιίοόυύυϓωώгѓкќ",
    ),
    (&['\u{302}'], "aâcĉeêgĝhĥiîjĵoôsŝuûwŵyŷzẑ"),
    (&['\u{303}'], "aãeẽiĩnñoõuũvṽyỹ"),
    (&['\u{304}'], "aāeēgḡiīoōuūyȳиӣуӯ"),
    (&['\u{306}'], "aăeĕgğiĭoŏuŭаӑеӗжӂуў"),
    (&['\u{307}'], "aȧbḃcċdḋeėfḟgġhḣiİmṁnṅoȯpṗrṙsṡtṫwẇxẋyẏzż"),
    (
        &['\u{308}'],
        "aäeëhḧiïoötẗuüwẅxẍyÿιϊυϋυϔаӓәӛеёжӝзӟиӥіїоӧөӫуӱчӵыӹэӭ",
    ),
    (&['\u{309}'], "aảeẻiỉoỏuủyỷ"),
    (&['\u{30a}'], "aåuůwẘyẙ"),
    (&['\u{30b}'], "oőuűуӳ"),
    (&['\u{30c}'], "aǎcčdďeěgǧhȟiǐjǰkǩlľnňoǒrřsštťuǔzžʒǯ"),
    (&['\u{30f}'], "aȁeȅiȉoȍrȑuȕѵѷ"),
    (&['\u{311}'], "aȃeȇiȋoȏrȓuȗ"),
    (&['\u{31b}'], "oơuư"),
    (&['\u{323}'], "aạbḅdḍeẹhḥiịkḳlḷmṃnṇoọrṛsṣtṭuụvṿwẉyỵzẓ"),
    (&['\u{324}'], "uṳ"),
    (&['\u{325}'], "aḁ"),
    (&['\u{326}'], "sștț"),
    (&['\u{327}'], "cçdḑeȩgģhḩkķlļnņrŗsştţ"),
    (&['\u{328}'], "aąeęiįoǫuų"),
    (&['\u{32d}'], "dḓeḙlḽnṋtṱuṷ"),
    (&['\u{32e}'], "hḫ"),
    (&['\u{330}'], "eḛiḭuṵ"),
    (&['\u{331}'], "bḇdḏhẖkḵlḻnṉrṟtṯzẕ"),
    (&['\u{335}'], "dđhħlł"),
    (&['\u{338}'], "oø"),
    (&['\u{3099}'], "ゝゞ"),
    (&['\u{301}', '\u{307}'], "sṥ"),
    (&['\u{302}', '\u{300}'], "aầeềoồ"),
    (&['\u{302}', '\u{301}'], "aấeếoố"),
    (&['\u{302}', '\u{303}'], "aẫeễoỗ"),
    (&['\u{302}', '\u{309}'], "aẩeểoổ"),
    (&['\u{303}', '\u{301}'], "oṍuṹ"),
    (&['\u{303}', '\u{304}'], "oȭ"),
    (&['\u{303}', '\u{308}'], "oṏ"),
    (&['\u{304}', '\u{300}'], "eḕoṑ"),
    (&['\u{304}', '\u{301}'], "eḗoṓ"),
    (&['\u{304}', '\u{308}'], "uṻ"),
    (&['\u{306}', '\u{300}'], "aằ"),
    (&['\u{306}', '\u{301}'], "aắ"),
    (&['\u{306}', '\u{303}'], "aẵ"),
    (&['\u{306}', '\u{309}'], "aẳ"),
    (&['\u{307}', '\u{304}'], "aǡoȱ"),
    (&['\u{308}', '\u{300}'], "uǜ"),
    (&['\u{308}', '\u{301}'], "iḯuǘιΐυΰ"),
    (&['\u{308}', '\u{304}'], "aǟoȫuǖ"),
    (&['\u{308}', '\u{30c}'], "uǚ"),
    (&['\u{30a}', '\u{301}'], "aǻ"),
    (&['\u{30c}', '\u{307}'], "sṧ"),
    (&['\u{31b}', '\u{300}'], "oờuừ"),
    (&['\u{31b}', '\u{301}'], "oớuứ"),
    (&['\u{31b}', '\u{303}'], "oỡuữ"),
    (&['\u{31b}', '\u{309}'], "oởuử"),
    (&['\u{31b}', '\u{323}'], "oợuự"),
    (&['\u{323}', '\u{302}'], "aậeệoộ"),
    (&['\u{323}', '\u{304}'], "lḹrṝ"),
    (&['\u{323}', '\u{306}'], "aặ"),
    (&['\u{323}', '\u{307}'], "sṩ"),
    (&['\u{327}', '\u{301}'], "cḉ"),
    (&['\u{327}', '\u{306}'], "eḝ"),
    (&['\u{328}', '\u{304}'], "oǭ"),
    (&['\u{338}', '\u{301}'], "oǿ"),
    (&['\u{1}'], "'‘\"“〱〲〳〴dðlŀгґ"),
    (&['\u{2}'], "'’\"”"),
    (&['\u{3}'], "'‚\"„"),
    (&['\u{4}'], "'‛\"‟"),
    (&['\u{5}'], "\"〝"),
    (&['\u{6}'], "\"〞"),
    (&['\u{7}'], "\"〟"),
];

/// The combining marks from U+0300 to U+0362 in their order.
const MARKS: &[u8] = &[
    0x32, 0x13, 0x14, 0x01, 0x00, 0x06, 0x02, 0x0c, 0x0a, 0x42, 0x08, 0x0b, 0x03, 0x07, 0x38, 0x27,
    0x28, 0x04, 0x0d, 0x0e, 0x12, 0x15, 0x1a, 0x3d, 0x3e, 0x3f, 0x46, 0x4a, 0x4b, 0x4c, 0x50, 0x51,
    0x52, 0x57, 0x5b, 0x5d, 0x5e, 0x16, 0x17, 0x18, 0x19, 0x1c, 0x1d, 0x1e, 0x1f, 0x20, 0x29, 0x2a,
    0x2b, 0x2c, 0x2f, 0x33, 0x3a, 0x3b, 0x3c, 0x47, 0x48, 0x49, 0x4d, 0x4e, 0x53, 0x54, 0x55, 0x56,
    0x59, 0x5a, 0x5c, 0x5f, 0x62, 0x36, 0x37, 0x35, 0x05, 0x09, 0x0f, 0x10, 0x11, 0x1b, 0x21, 0x22,
    0x23, 0x24, 0x25, 0x26, 0x2d, 0x2e, 0x30, 0x31, 0x34, 0x39, 0x45, 0x58, 0x60, 0x61,
];

/// The first and last code points of the symbols after the fraction slash, in
/// order.
const SYMBOLS: &[(u32, u32)] = &[
    (0x2216, 0x26ff),   // Mathematical operators to miscellaneous symbols
    (0x1f1e6, 0x1f1ff), // Flags
    (0x2700, 0x27ff),   // Dingbats
    (0x2900, 0x2bff),   // Arrows, mathematical symbols
    (0x2800, 0x28ff),   // Braille
    (0x1f000, 0x1f0ff), // Game tiles and cards
    (0x1fa00, 0x1fa6f), // Chess
    (0x1f300, 0x1f5ff), // Pictographs
    (0x1f900, 0x1f9ff), // Supplemental pictographs
    (0x1fa70, 0x1faff), // Pictographs, Extended-A
    (0x1f600, 0x1f8ff), // Emoticons to arrows
    (0x2ff0, 0x2fff),   // Ideographic description
];

/// The scripts after Cyrillic by their first and last code points, in order.
const SCRIPTS: &[(u32, u32)] = &[
    (0x2c00, 0x2c5f),   // Glagolitic
    (0x10a0, 0x10ff),   // Georgian
    (0x2d00, 0x2d2f),   // Georgian Supplement
    (0x0530, 0x058f),   // Armenian
    (0xfb13, 0xfb17),   // Armenian ligatures
    (0x0590, 0x05ff),   // Hebrew
    (0xfb1d, 0xfb4f),   // Hebrew presentation forms
    (0x0600, 0x06ff),   // Arabic
    (0x0750, 0x077f),   // Arabic Supplement
    (0xfb50, 0xfefe),   // Arabic presentation forms
    (0x0700, 0x074f),   // Syriac
    (0x0780, 0x07bf),   // Thaana
    (0x07c0, 0x07ff),   // NKo
    (0x2d30, 0x2d7f),   // Tifinagh
    (0x1200, 0x139f),   // Ethiopic
    (0x0900, 0x0eff),   // Devanagari to Lao
    (0x0f00, 0x0fff),   // Tibetan
    (0x1c00, 0x1c4f),   // Lepcha
    (0xa840, 0xa87f),   // Phags-pa
    (0x1900, 0x194f),   // Limbu
    (0x1700, 0x177f),   // Tagalog to Tagbanwa
    (0x1a00, 0x1a1f),   // Buginese
    (0x1000, 0x109f),   // Myanmar
    (0x1780, 0x17ff),   // Khmer
    (0x1980, 0x19df),   // New Tai Lue
    (0x1b00, 0x1b7f),   // Balinese
    (0x1800, 0x18af),   // Mongolian
    (0x13a0, 0x13ff),   // Cherokee
    (0xab70, 0xabbf),   // Cherokee Supplement
    (0x1400, 0x169f),   // Canadian Aboriginal, Ogham
    (0x16a0, 0x16ff),   // Runic
    (0xa500, 0xa63f),   // Vai
    (0x3040, 0x312f),   // Kana, Bopomofo
    (0xa000, 0xa4ff),   // Yi, Lisu
    (0x10000, 0x1efff), // Historic scripts
    (0x2e80, 0x2fdf),   // Radicals
    (0x3000, 0x9fff),   // Han
    (0xf900, 0xfaff),   // Han for compatibility
    (0x20000, 0x3ffff), // Han
];

/// A place is a slot in the upper bits and a number inside of the slot in the
/// lower ones. Smaller numbers are accents; zero is no element at all.
const SLOT_BITS: u32 = 20;
/// The first number that is a place.
const FIRST_PLACE: u32 = 1 << SLOT_BITS;
/// The accents of marks without a place in [`MARKS`], and of differences that are
/// no marks.
const OTHER_MARK: u32 = 0x7f;
const OTHER_DIFFERENCE: u32 = 0x80;
const VOICED_MARK: u32 = 0xfe;
const SEMI_VOICED_MARK: u32 = 0xff;

/// The slot of a character in [`ORDER`] from 1, or zero, and its row in
/// [`ACCENTED`] from 1, or zero.
#[derive(Clone, Copy)]
struct Entry {
    slot: u16,
    row: u8,
}

/// The number of entries of [`TABLE`].
const ENTRIES: usize = 0x530 + 0x100 + 0xd0 + 0x40 + 6 + 5 + 4 + 4;

/// The entries of all characters that [`entry_index`] covers.
static TABLE: [Entry; ENTRIES] = {
    let mut table = [Entry { slot: 0, row: 0 }; ENTRIES];
    let bytes = ORDER.as_bytes();
    let (mut at, mut slot) = (0, 0);
    while at < bytes.len() {
        let (c, next) = decode(bytes, at);
        slot += 1;
        if let Some(index) = entry_index(c) {
            table[index].slot = slot;
        }
        at = next;
    }
    let mut row = 0;
    while row < ACCENTED.len() {
        let bytes = ACCENTED[row].1.as_bytes();
        let mut at = 0;
        while at < bytes.len() {
            let (plain, next) = decode(bytes, at);
            let (accented, next) = decode(bytes, next);
            if let (Some(plain), Some(index)) = (entry_index(plain), entry_index(accented)) {
                table[index].slot = table[plain].slot;
                table[index].row = row as u8 + 1;
            }
            at = next;
        }
        row += 1;
    }
    table
};

/// The slot of an ASCII byte without regard to case, or zero for a byte that is
/// not ASCII or a control character that does not count.
static ASCII_SLOTS: [u16; 256] = {
    let mut slots = [0; 256];
    let mut byte = 0;
    while byte < 128 {
        slots[byte] = TABLE[(byte as u8).to_ascii_lowercase() as usize].slot;
        byte += 1;
    }
    slots
};

/// The accents of the marks from U+0300 to U+0362.
static MARK_ACCENTS: [u8; 0x63] = {
    let mut accents = [OTHER_MARK as u8; 0x63];
    let mut at = 0;
    while at < MARKS.len() {
        accents[MARKS[at] as usize] = at as u8 + 1;
        at += 1;
    }
    accents
};

/// The slot of the last character in [`ORDER`] that sorts before all of a group.
const fn slot_of(c: char) -> u32 {
    match entry_index(c as u32) {
        Some(index) => TABLE[index].slot as u32,
        None => 0,
    }
}

const TRADEMARK_SLOT: u32 = slot_of('®');
const LAST_ARROW_SLOT: u32 = slot_of('↓');
const FRACTION_SLOT: u32 = slot_of('\u{2044}');
const LAST_LATIN_SLOT: u32 = slot_of('ʭ');
const LAST_GREEK_SLOT: u32 = slot_of('ϯ');
const FIRST_SCRIPT_SLOT: u32 = slot_of('ӏ') + 1;

/// The slot of the script that a code point belongs to in [`SCRIPTS`].
const fn script_slot(code: u32) -> u32 {
    let mut index = 0;
    while index < SCRIPTS.len() && !(SCRIPTS[index].0 <= code && code <= SCRIPTS[index].1) {
        index += 1;
    }
    FIRST_SCRIPT_SLOT + index as u32
}

const HANGUL_SLOT: u32 = FIRST_SCRIPT_SLOT + SCRIPTS.len() as u32;
const KANA_SLOT: u32 = script_slot(0x30a2);
const HAN_SLOT: u32 = script_slot(0x4e00);

/// The code point that begins at the byte `at` of a UTF-8 text, and the start of
/// the next one.
const fn decode(text: &[u8], at: usize) -> (u32, usize) {
    let first = text[at] as u32;
    let (mut c, length) = match first {
        0..0x80 => (first, 1),
        0x80..0xe0 => (first & 0x1f, 2),
        0xe0..0xf0 => (first & 0xf, 3),
        _ => (first & 7, 4),
    };
    let mut index = 1;
    while index < length {
        c = c << 6 | (text[at + index] & 0x3f) as u32;
        index += 1;
    }
    (c, at + length)
}

/// The index in [`TABLE`] of a code point.
const fn entry_index(c: u32) -> Option<usize> {
    let index = match c {
        0..0x530 => c,
        0x1e00..0x1f00 => c - 0x1e00 + 0x530,
        0x2000..0x20d0 => c - 0x2000 + 0x630,
        0x3000..0x3040 => c - 0x3000 + 0x700,
        0x309b..0x30a1 => c - 0x309b + 0x740,
        0x30fb..0x3100 => c - 0x30fb + 0x746,
        0x2190..0x2194 => c - 0x2190 + 0x74b,
        0x2212..0x2216 => c - 0x2212 + 0x74f,
        _ => return None,
    };
    Some(index as usize)
}

/// Orders `a` and `b` as Excel does. They are equal when they hold the same
/// characters after the folding of [`fold_character`].
///
/// Allocates nothing, so that a lookup range costs no copy per cell. Equal
/// 8-byte words are skipped whole; characters are folded only from the first
/// place where the texts differ in more than ASCII case.
pub(crate) fn compare_text(a: &str, b: &str) -> Ordering {
    compare_text_counted(a, b).0
}

/// [`compare_text`] and the work that it took, in units of matching work.
#[inline]
pub(crate) fn compare_text_counted(a: &str, b: &str) -> (Ordering, u64) {
    let (difference, equal_bytes) = first_difference(a, b);
    let work = equal_bytes as u64 / BYTES_PER_UNIT;
    match difference {
        Difference::Ascii(order) => (order, work),
        Difference::Characters(start) => {
            let (order, steps) = compare_folded(&a[start..], &b[start..]);
            (order, work.saturating_add(steps))
        }
    }
}

/// Whether `a` and `b` hold the same characters after [`fold_simple`], as an
/// exact lookup of Excel needs. Unlike for [`compare_text`], one character
/// never equals two: the sharp s is not "ss".
///
/// Costs no more than [`compare_text`] and allocates nothing either. The work that it
/// took is the second value.
pub(crate) fn equal_by_character(a: &str, b: &str) -> (bool, u64) {
    let (difference, equal_bytes) = first_difference(a, b);
    let work = equal_bytes as u64 / BYTES_PER_UNIT;
    match difference {
        Difference::Ascii(order) => (order.is_eq(), work),
        Difference::Characters(start) => {
            let steps = Cell::new(0);
            let is_equal = counted(a[start..].chars(), &steps)
                .map(fold_simple)
                .eq(b[start..].chars().map(fold_simple));
            (is_equal, work.saturating_add(steps.get() * CHARACTER_WORK))
        }
    }
}

/// The bytes of ASCII text that are compared for one unit of matching work.
const BYTES_PER_UNIT: u64 = 8;
/// The matching work of folding a character and finding its place, about 50 ns.
const CHARACTER_WORK: u64 = 16;

/// `characters`, which adds each one that is taken to `count`.
fn counted<'c>(
    characters: impl Iterator<Item = char> + 'c,
    count: &'c Cell<u64>,
) -> impl Iterator<Item = char> + 'c {
    characters.inspect(|_| count.set(count.get() + 1))
}

/// Where two texts differ in more than ASCII case.
enum Difference {
    /// In an ASCII character or in length, or not at all: the order of the
    /// texts.
    Ascii(Ordering),
    /// In the character at this byte offset, which in one of the texts is not
    /// ASCII or does not count in the order.
    Characters(usize),
}

/// The first [`Difference`] of `a` and `b` and about how many bytes come before it.
#[inline(always)]
fn first_difference(a: &str, b: &str) -> (Difference, usize) {
    let (left, right) = (a.as_bytes(), b.as_bytes());
    let common = left.len().min(right.len());
    let mut at = 0;
    while at < common {
        let end = at + 8;
        if end <= common && left[at..end] == right[at..end] {
            at = end;
            continue;
        }
        let end = end.min(common);
        for index in at..end {
            let (x, y) = (left[index], right[index]);
            if x.eq_ignore_ascii_case(&y) {
                continue;
            }
            let (x, y) = (ASCII_SLOTS[usize::from(x)], ASCII_SLOTS[usize::from(y)]);
            if x != 0 && y != 0 {
                return (Difference::Ascii(x.cmp(&y)), at);
            }
            // The bytes before `index` have the same character boundaries in
            // both texts.
            let start = (0..=index).rev().find(|&at| a.is_char_boundary(at));
            return (Difference::Characters(start.unwrap_or(0)), at);
        }
        at = end;
    }
    (Difference::Ascii(left.len().cmp(&right.len())), common)
}

/// The order of [`compare_text`] for texts with characters outside ASCII: by the
/// places of the characters, then by the accents, and then by code points, so that
/// only equal texts are equal. The second value is the matching work that it took.
fn compare_folded(a: &str, b: &str) -> (Ordering, u64) {
    fn elements<'t>(text: &'t str, steps: &'t Cell<u64>) -> impl Iterator<Item = u32> + 't {
        let elements = counted(folded(text), steps).flat_map(elements_of);
        elements.filter(|&e| e != 0)
    }
    fn places<'t>(text: &'t str, steps: &'t Cell<u64>) -> impl Iterator<Item = u32> + 't {
        elements(text, steps).filter(|&e| e >= FIRST_PLACE)
    }
    fn accents<'t>(text: &'t str, steps: &'t Cell<u64>) -> impl Iterator<Item = u32> + 't {
        elements(text, steps).map(|e| if e >= FIRST_PLACE { 0 } else { e })
    }
    // Characters that are equal in every respect decide nothing.
    let mut characters = (a.chars(), b.chars());
    let mut equal = 0;
    let (a, b) = loop {
        let rest = (characters.0.as_str(), characters.1.as_str());
        match (characters.0.next(), characters.1.next()) {
            (Some(x), Some(y)) if x == y || fold_character(x) == fold_character(y) => equal += 1,
            _ => break rest,
        }
    };
    let steps = &Cell::new(equal);
    let order = places(a, steps)
        .cmp(places(b, steps))
        .then_with(|| accents(a, steps).cmp(accents(b, steps)))
        .then_with(|| counted(folded(a), steps).cmp(counted(folded(b), steps)));
    (order, steps.get().saturating_mul(CHARACTER_WORK))
}

/// The places and accents of a folded character in order; zeros do not count.
fn elements_of(c: char) -> [u32; 4] {
    // The frequent characters whose places need no search; the result is the same.
    let code = u32::from(c);
    let slot_and_number = match code {
        0x4e00..=0x9fff => Some((HAN_SLOT, code - 0x3000 + 1)),
        0xac00..=0xd7a3 => Some((HANGUL_SLOT, 2 * (code - 0xac00) + 1)),
        0x30a1..=0x30fa => Some((KANA_SLOT, code - 0x3040 + 1)),
        _ => None,
    };
    if let Some((slot, number)) = slot_and_number {
        return [(slot << SLOT_BITS) + number, 0, 0, 0];
    }
    let mut elements = [0; 4];
    if let Some(text) = same_place(c) {
        for (element, c) in elements.iter_mut().zip(text.chars()) {
            *element = if c < ' ' { accent(c) } else { first_element(c) };
        }
        return elements;
    }
    elements[0] = first_element(c);
    let entry = entry_index(u32::from(c)).and_then(|index| TABLE.get(index));
    let row = entry.map_or(0, |entry| usize::from(entry.row));
    if let Some((marks, _)) = row.checked_sub(1).and_then(|row| ACCENTED.get(row)) {
        for (element, mark) in elements.iter_mut().skip(1).zip(*marks) {
            *element = accent(*mark);
        }
    }
    elements
}

/// The place of a character without its accents, the accent of a combining mark,
/// or zero for a character that does not count.
fn first_element(c: char) -> u32 {
    let code = u32::from(c);
    if let Some(entry) = entry_index(code).and_then(|index| TABLE.get(index)) {
        if entry.slot != 0 {
            return u32::from(entry.slot) << SLOT_BITS;
        }
    }
    let after = |slot: u32, first: u32| (slot << SLOT_BITS) + (code - first) + 1;
    match code {
        0..0x20 | 0x7f..0xa0 | 0xad => 0,
        0x200b..=0x200f | 0x202a..=0x202e | 0x2060..=0x206f => 0,
        0xfe00..=0xfe0f | 0xfeff | 0xe0001..=0xe007f | 0xe0100..=0xe01ef => 0,
        0x300..=0x36f | 0x20d0..=0x20ff | 0x3099 | 0x309a => accent(c),
        0x2100..=0x218f => after(TRADEMARK_SLOT, 0x2100),
        0x2194..=0x2211 => after(LAST_ARROW_SLOT, 0x2194),
        0x1d00..=0x1dff | 0x2c60..=0x2c7f | 0xa720..=0xa7ff => after(LAST_LATIN_SLOT, 0x1d00),
        0x2c80..=0x2cff => after(LAST_GREEK_SLOT, 0x2c80),
        _ => {
            if let Some(number) = hangul_number(code) {
                return (HANGUL_SLOT << SLOT_BITS) + number;
            }
            let find = |groups: &[(u32, u32)]| {
                (0..)
                    .zip(groups)
                    .find(|(_, &(first, last))| (first..=last).contains(&code))
                    .map(|(index, &(first, _))| (index, first))
            };
            if let Some((index, first)) = find(SYMBOLS) {
                return after(FRACTION_SLOT, first) + (index << 12);
            }
            match find(SCRIPTS) {
                Some((index, first)) => after(FIRST_SCRIPT_SLOT + index, first),
                None => after(HANGUL_SLOT + 1, 0),
            }
        }
    }
}

/// The accent of a combining mark or of a control character in [`ACCENTED`].
fn accent(mark: char) -> u32 {
    match u32::from(mark) {
        difference @ 0..0x20 => OTHER_DIFFERENCE + difference,
        0x3099 => VOICED_MARK,
        0x309a => SEMI_VOICED_MARK,
        // Two spellings of the acute and the grave accent.
        0x340 => accent('\u{300}'),
        0x341 => accent('\u{301}'),
        code => code
            .checked_sub(0x300)
            .and_then(|index| MARK_ACCENTS.get(index as usize))
            .map_or(OTHER_MARK, |&accent| u32::from(accent)),
    }
}

/// The characters whose places a character has instead of one of its own, for
/// characters that Excel orders like these: spaces, digits of other scripts, and
/// characters that stand for several ones.
fn same_place(c: char) -> Option<&'static str> {
    const DIGITS: &str = "0123456789";
    const LETTERS: &str = "abcdefghijklmnopqrstuvwxyz";
    /// The zeros of the scripts that have digits of their own.
    const ZEROS: [u32; 21] = [
        0x660, 0x6f0, 0x7c0, 0x966, 0x9e6, 0xa66, 0xae6, 0xb66, 0xbe6, 0xc66, 0xce6, 0xd66, 0xe50,
        0xed0, 0xf20, 0x1040, 0x17e0, 0x1810, 0x1946, 0x2070, 0x2080,
    ];
    /// The Roman numerals from U+2170.
    const ROMAN: [&str; 16] = [
        "i", "ii", "iii", "iv", "v", "vi", "vii", "viii", "ix", "x", "xi", "xii", "l", "c", "d",
        "m",
    ];
    /// The numbers from U+2469 to U+2473.
    const CIRCLED: [&str; 11] = [
        "10", "11", "12", "13", "14", "15", "16", "17", "18", "19", "20",
    ];
    /// The fractions from U+2150.
    const FRACTIONS: [&str; 16] = [
        "1⁄7", "1⁄9", "1⁄10", "1⁄3", "2⁄3", "1⁄5", "2⁄5", "3⁄5", "4⁄5", "1⁄6", "5⁄6", "1⁄8", "3⁄8",
        "5⁄8", "7⁄8", "1⁄",
    ];
    /// Styled letters, each before the plain one.
    const STYLED: &str = "ℂcℊgℋhℌhℍhℎhℐiℑiℒlℕnℙpℚqℛrℜrℝrℤzℨzℬbℭcℯeℰeℱfℳmℴoℹiⅅdⅆdⅇeⅈiⅉj";
    let at = |text: &'static str, index: u32| text.get(index as usize..index as usize + 1);
    let code = u32::from(c);
    if code < 0x80 {
        return None;
    }
    Some(match c {
        '\u{a0}' | '\u{2000}'..='\u{200a}' | '\u{202f}' | '\u{205f}' => " ",
        'ª' => "a",
        'º' => "o",
        '¹' => "1",
        '²' => "2",
        '³' => "3",
        '¼' => "1⁄4",
        '½' => "1⁄2",
        '¾' => "3⁄4",
        'æ' => "a\u{1}e",
        'ǣ' => "a\u{1}e\u{304}",
        'ǽ' => "a\u{1}e\u{301}",
        'œ' => "o\u{1}e",
        'ĳ' => "ij",
        'ŉ' => "ʼn",
        'ƍ' => "zw",
        'ƾ' | 'ʦ' => "ts",
        'ǆ' => "dz\u{30c}",
        'ǉ' => "lj",
        'ǌ' => "nj",
        'ǳ' | 'ʣ' => "dz",
        'ȸ' => "db",
        'ȹ' => "qp",
        'ʤ' => "dʒ",
        'ʥ' => "dʑ",
        'ʧ' => "tʃ",
        'ʨ' => "tɕ",
        'ʩ' => "fŋ",
        'ʪ' => "ls",
        'ʫ' => "lz",
        'ẚ' => "aʾ",
        'ỻ' => "ll",
        'ʰ' => "h",
        'ʱ' => "ɦ",
        'ʲ' => "j",
        'ʳ' => "r",
        'ʴ' => "ɹ",
        'ʵ' => "ɻ",
        'ʶ' => "ʁ",
        'ʷ' => "w",
        'ʸ' => "y",
        'ˠ' => "ɣ",
        'ˡ' => "l",
        'ˢ' => "s",
        'ˣ' => "x",
        'ˤ' => "ʕ",
        '\u{374}' => "ʹ",
        '\u{37a}' => "ι",
        '\u{37e}' => ";",
        '\u{384}' => "´",
        '\u{387}' => "·",
        'ϒ' => "υ",
        'ϲ' => "σ",
        '\u{2011}' => "\u{2010}",
        '․' => ".",
        '‥' => "..",
        '…' => "...",
        '″' => "′′",
        '‴' => "′′′",
        '⁗' => "′′′′",
        '‶' => "‵‵",
        '‷' => "‵‵‵",
        '‼' => "!!",
        '⁇' => "??",
        '⁈' => "?!",
        '⁉' => "!?",
        '₧' => "pts",
        '₨' => "rs",
        '℃' => "°c",
        '℉' => "°f",
        'ℓ' => "l",
        '№' => "no",
        '™' => "tm",
        '↚' => "←\u{338}",
        '↛' => "→\u{338}",
        '≠' => "=\u{338}",
        '≮' => "<\u{338}",
        '≯' => ">\u{338}",
        'ゟ' => "ヨリ",
        'ヿ' => "コト",
        '〆' => "シメ",
        '〇' => "0",
        '〶' => "〒",
        '\u{2150}'..='\u{215f}' => return FRACTIONS.get(code as usize - 0x2150).copied(),
        '\u{2170}'..='\u{217f}' => return ROMAN.get(code as usize - 0x2170).copied(),
        '\u{2460}'..='\u{2468}' => return at(DIGITS, code - 0x245f),
        '\u{2469}'..='\u{2473}' => return CIRCLED.get(code as usize - 0x2469).copied(),
        '\u{24d0}'..='\u{24e9}' => return at(LETTERS, code - 0x24d0),
        '\u{2776}'..='\u{277e}' => return at(DIGITS, code - 0x2775),
        '\u{2780}'..='\u{2788}' => return at(DIGITS, code - 0x277f),
        '\u{278a}'..='\u{2792}' => return at(DIGITS, code - 0x2789),
        '\u{277f}' | '\u{2789}' | '\u{2793}' => "10",
        '\u{2102}'..='\u{2149}' => {
            let (at, styled) = STYLED.char_indices().find(|&(_, styled)| styled == c)?;
            let plain = at + styled.len_utf8();
            return STYLED.get(plain..plain + 1);
        }
        '\u{1d400}'..='\u{1d6a3}' => return at(LETTERS, (code - 0x1d400) % 26),
        '\u{1d7ce}'..='\u{1d7ff}' => return at(DIGITS, (code - 0x1d7ce) % 10),
        '\u{3021}'..='\u{3029}' => return at(DIGITS, code - 0x3020),
        '\u{660}'..='\u{2089}' => {
            let zero = ZEROS
                .iter()
                .find(|&&zero| (zero..zero + 10).contains(&code))?;
            return at(DIGITS, code - zero);
        }
        _ => return None,
    })
}

/// The number of a character of Hangul inside of its slot: a consonant sorts
/// before the syllables that begin with it, and the vowels after all syllables.
fn hangul_number(code: u32) -> Option<u32> {
    const LEADS: &str = "ㄱㄲㄴㄷㄸㄹㅁㅂㅃㅅㅆㅇㅈㅉㅊㅋㅌㅍㅎ";
    /// Twice the number of syllables that begin with the same consonant.
    const PER_LEAD: u32 = 2 * 588;
    const VOWELS: u32 = 19 * PER_LEAD;
    // The half-width letters are in the order of the full-width ones.
    let code = match code {
        0xffa1..=0xffbe => code - 0xffa1 + 0x3131,
        0xffc2..=0xffc7 => code - 0xffc2 + 0x314f,
        0xffca..=0xffcf => code - 0xffca + 0x3155,
        0xffd2..=0xffd7 => code - 0xffd2 + 0x315b,
        0xffda..=0xffdc => code - 0xffda + 0x3161,
        _ => code,
    };
    Some(match code {
        0xac00..=0xd7a3 => 2 * (code - 0xac00) + 1,
        0x1100..=0x1112 => (code - 0x1100) * PER_LEAD,
        0x3131..=0x314e => match LEADS.chars().position(|lead| u32::from(lead) == code) {
            Some(lead) => lead as u32 * PER_LEAD,
            None => VOWELS + code - 0x3000,
        },
        0x1161..=0x1175 => VOWELS + code - 0x1161,
        0x314f..=0x3163 => VOWELS + code - 0x314f,
        0x1113..=0x11ff | 0x3164..=0x318e => VOWELS + code - 0x1000,
        0xa960..=0xa97f | 0xd7b0..=0xd7ff => VOWELS + code - 0x1000,
        _ => return None,
    })
}

/// The characters of `text` after [`fold_character`].
pub(crate) fn folded(text: &str) -> impl Iterator<Item = char> + '_ {
    text.chars().flat_map(|c| {
        let (first, rest) = fold_character(c);
        std::iter::once(first).chain(rest.iter().copied())
    })
}

/// What Excel compares `c` as: the first character and the rest.
///
/// Besides the differences that [`fold_simple`] ignores, the sharp s is "ss", a
/// Latin ligature its letters, and a voiced kana its base and a combining mark,
/// as in half-width text.
fn fold_character(c: char) -> (char, &'static [char]) {
    const VOICED: &[char] = &['\u{3099}'];
    const SEMI_VOICED: &[char] = &['\u{309a}'];
    let c = fold_simple(c);
    match c {
        '\u{df}' => ('s', &['s']),
        '\u{fb00}' => ('f', &['f']),
        '\u{fb01}' => ('f', &['i']),
        '\u{fb02}' => ('f', &['l']),
        '\u{fb03}' => ('f', &['f', 'i']),
        '\u{fb04}' => ('f', &['f', 'l']),
        '\u{fb05}' | '\u{fb06}' => ('s', &['t']),
        // From カ to ヂ the voiced kana have the even code points, from ヅ to
        // ド the odd ones, and from ハ to ポ every base has two of them.
        '\u{30ac}'..='\u{30c2}' if u32::from(c).is_multiple_of(2) => (before(c, 1), VOICED),
        '\u{30c5}' | '\u{30c7}' | '\u{30c9}' => (before(c, 1), VOICED),
        '\u{30cf}'..='\u{30dd}' => match (u32::from(c) - 0x30cf) % 3 {
            1 => (before(c, 1), VOICED),
            2 => (before(c, 2), SEMI_VOICED),
            _ => (c, &[]),
        },
        '\u{30f4}' => ('ウ', VOICED),
        '\u{30f7}'..='\u{30fa}' => (before(c, 8), VOICED),
        '\u{30fe}' => (before(c, 1), VOICED),
        _ => (c, &[]),
    }
}

/// The one character that Excel compares `c` as where characters are compared
/// one by one, in exact lookups, wildcards, and SEARCH: without letter case,
/// width, the difference between hiragana and katakana, and that between small
/// and large kana.
pub(crate) fn fold_simple(c: char) -> char {
    /// The large full-width forms of U+FF61 to U+FF9F.
    const WIDE: [char; 63] = [
        '。', '「', '」', '、', '・', 'ヲ', 'ア', 'イ', 'ウ', 'エ', 'オ', 'ヤ', 'ユ', 'ヨ', 'ツ',
        'ー', 'ア', 'イ', 'ウ', 'エ', 'オ', 'カ', 'キ', 'ク', 'ケ', 'コ', 'サ', 'シ', 'ス', 'セ',
        'ソ', 'タ', 'チ', 'ツ', 'テ', 'ト', 'ナ', 'ニ', 'ヌ', 'ネ', 'ノ', 'ハ', 'ヒ', 'フ', 'ヘ',
        'ホ', 'マ', 'ミ', 'ム', 'メ', 'モ', 'ヤ', 'ユ', 'ヨ', 'ラ', 'リ', 'ル', 'レ', 'ロ', 'ワ',
        'ン', '\u{3099}', '\u{309a}',
    ];
    /// The narrow forms of U+FFE0 to U+FFE6.
    const SIGNS: [char; 7] = ['¢', '£', '¬', '¯', '¦', '¥', '₩'];
    /// The large forms of U+31F0 to U+31FF.
    const LARGE: [char; 16] = [
        'ク', 'シ', 'ス', 'ト', 'ヌ', 'ハ', 'ヒ', 'フ', 'ヘ', 'ホ', 'ム', 'ラ', 'リ', 'ル', 'レ',
        'ロ',
    ];
    let c = match c {
        '\u{3041}'..='\u{3096}' => char::from_u32(u32::from(c) + 0x60).unwrap_or(c),
        _ => c,
    };
    let from = |first: u32| (u32::from(c) - first) as usize;
    match c {
        '\u{3000}' => ' ',
        'ァ' => 'ア',
        'ィ' => 'イ',
        'ゥ' => 'ウ',
        'ェ' => 'エ',
        'ォ' => 'オ',
        'ッ' => 'ツ',
        'ャ' => 'ヤ',
        'ュ' => 'ユ',
        'ョ' => 'ヨ',
        'ヮ' => 'ワ',
        'ヵ' => 'カ',
        'ヶ' => 'ケ',
        '\u{31f0}'..='\u{31ff}' => LARGE[from(0x31f0)],
        '\u{ff01}'..='\u{ff5e}' => before(c, 0xfee0).to_ascii_lowercase(),
        '\u{ff61}'..='\u{ff9f}' => WIDE[from(0xff61)],
        '\u{ffe0}'..='\u{ffe6}' => SIGNS[from(0xffe0)],
        _ => fold_case(c),
    }
}

/// The character `offset` code points before `c`.
fn before(c: char, offset: u32) -> char {
    char::from_u32(u32::from(c) - offset).unwrap_or(c)
}

/// The Unicode simple case folding of `c`.
///
/// Lowercasing the uppercase form also joins characters that share only an
/// uppercase form, such as the two lowercase sigmas and the long s.
/// Characters whose case mapping is longer than one character fold to
/// themselves or their lowercase form, as simple folding defines.
fn fold_case(c: char) -> char {
    fn single(mut mapped: impl Iterator<Item = char>) -> Option<char> {
        let first = mapped.next()?;
        mapped.next().is_none().then_some(first)
    }
    if c.is_ascii() {
        return c.to_ascii_lowercase();
    }
    // Han characters, kana, and Hangul syllables have no case.
    if matches!(c, '\u{2e80}'..='\u{a63f}' | '\u{ac00}'..='\u{faff}') {
        return c;
    }
    // The dotless i shares its uppercase form with i but does not fold to it.
    if c == '\u{131}' {
        return c;
    }
    let upper = single(c.to_uppercase()).unwrap_or(c);
    single(upper.to_lowercase()).unwrap_or(c)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::test_random::Rng;

    /// A text of up to five characters that differ in case, accents, width, and
    /// script.
    fn random_text(rng: &mut Rng) -> String {
        let characters: Vec<char> =
            "aAbzss1 2-'’.%=éÉèøæßœďđçıİαώςяйёかガがーｶﾞｱ々가각ㄱ中文、￥½²…😀→"
                .chars()
                .chain("\t\u{1}\u{a0}\u{ad}\u{300}\u{301}\u{338}\u{3099}\u{e000}".chars())
                .collect();
        (0..rng.below(6)).map(|_| rng.pick(&characters)).collect()
    }

    #[test]
    fn the_order_is_total_and_equal_only_for_equal_folded_texts() {
        let mut rng = Rng::new(7);
        for _ in 0..20_000 {
            let [a, b, c] = [(); 3].map(|()| random_text(&mut rng));
            let order = compare_text(&a, &b);
            assert_eq!(order, compare_text(&b, &a).reverse(), "{a:?} {b:?}");
            assert_eq!(order.is_eq(), folded(&a).eq(folded(&b)), "{a:?} {b:?}");
            assert_eq!(order, compare_folded(&a, &b).0, "{a:?} {b:?}");
            if order.is_le() && compare_text(&b, &c).is_le() {
                assert!(compare_text(&a, &c).is_le(), "{a:?} {b:?} {c:?}");
            }
        }
    }

    #[test]
    fn the_characters_of_the_table_are_in_order() {
        let places: Vec<u32> = ORDER.chars().map(first_element).collect();
        assert!(places.iter().all(|&place| place >= FIRST_PLACE));
        assert!(places.windows(2).all(|pair| pair[0] < pair[1]));
        for (marks, pairs) in ACCENTED {
            let pairs: Vec<char> = pairs.chars().collect();
            for pair in pairs.chunks(2) {
                let mut expected = [first_element(pair[0]), 0, 0, 0];
                for (element, mark) in expected.iter_mut().skip(1).zip(*marks) {
                    *element = accent(*mark);
                }
                assert_eq!(elements_of(pair[1]), expected, "{pair:?}");
            }
        }
    }

    #[test]
    fn frequent_characters_have_the_places_that_the_search_finds() {
        for c in ['ア', 'ン', 'ヴ', '一', '漢', '\u{9fff}', '가', '각', '힣'] {
            assert_eq!(elements_of(c), [first_element(c), 0, 0, 0], "{c:?}");
        }
    }

    #[test]
    fn characters_without_case_fold_to_themselves() {
        for c in ('\u{2e80}'..='\u{a63f}').chain('\u{ac00}'..='\u{faff}') {
            assert!(
                c.to_uppercase().eq([c]) && c.to_lowercase().eq([c]),
                "{c:?}"
            );
        }
    }

    #[test]
    fn every_character_has_elements() {
        let longest =
            ('\0'..=char::MAX).map(|c| elements_of(c).iter().filter(|&&e| e != 0).count());
        assert_eq!(longest.max(), Some(4));
    }
}
