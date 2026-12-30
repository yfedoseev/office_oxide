//! Integration tests for legacy `.doc` list extraction.
//!
//! The document is built **in code** by a minimal synthetic `.doc` writer
//! (`tests/common/mod.rs`) — no third-party fixture blob is committed
//! (AGENTS.md rule #4). It contains an introductory paragraph, a flat
//! three-item bulleted list, and a trailing paragraph:
//!
//! ```text
//! This is a simple word document created with office_oxide.
//!   • First item in list
//!   • Second item in list
//!   • Third item in list
//! This is the last paragraph.
//! ```
//!
//! These tests assert the IR now emits a real `Element::List` keeping every
//! item, and that the list is flanked by its neighbouring paragraphs.

mod common;

use common::{
    FibTweaks, Para, Subdocs, build_doc, build_doc_from_streams, build_doc_streams, list_grpprl,
    open_doc, prose_grpprl,
};
use office_oxide::ir::{Element, InlineContent, ListItem, Paragraph};

/// Locate the first `Element::List` in the document's single section.
fn first_list(ir: &office_oxide::ir::DocumentIR) -> Option<&office_oxide::ir::List> {
    ir.sections
        .iter()
        .flat_map(|s| s.elements.iter())
        .find_map(|e| match e {
            Element::List(l) => Some(l),
            _ => None,
        })
}

/// Concatenate the `TextSpan` text inside a list item's block elements.
fn item_text(item: &ListItem) -> String {
    let mut out = String::new();
    for el in &item.content {
        if let Element::Paragraph(Paragraph { content, .. }) = el {
            for ic in content {
                if let InlineContent::Text(t) = ic {
                    out.push_str(&t.text);
                }
            }
        }
    }
    out
}

/// Build a synthetic list `.doc`.
fn synthetic_list_doc() -> Vec<u8> {
    let paras = [
        Para {
            text: "This is a simple word document created with office_oxide.",
            terminator: '\r',
            grpprl: prose_grpprl(),
        },
        Para {
            text: "First item in list",
            terminator: '\r',
            grpprl: list_grpprl(0),
        },
        Para {
            text: "Second item in list",
            terminator: '\r',
            grpprl: list_grpprl(0),
        },
        Para {
            text: "Third item in list",
            terminator: '\r',
            grpprl: list_grpprl(0),
        },
        Para {
            text: "This is the last paragraph.",
            terminator: '\r',
            grpprl: prose_grpprl(),
        },
    ];
    build_doc(&paras)
}

#[test]
fn test_doc_list_produces_a_list_element() {
    let bytes = synthetic_list_doc();
    let doc = open_doc(&bytes);
    let ir = doc.to_ir();

    let list = first_list(&ir).expect("expected an Element::List in the IR");
    assert_eq!(list.items.len(), 3, "list should have 3 items");
}

#[test]
fn test_doc_list_item_texts_match_fixture() {
    let bytes = synthetic_list_doc();
    let doc = open_doc(&bytes);
    let ir = doc.to_ir();

    let list = first_list(&ir).expect("expected a list");
    let texts: Vec<String> = list.items.iter().map(item_text).collect();
    assert_eq!(texts.len(), 3);
    assert_eq!(texts[0], "First item in list");
    assert_eq!(texts[1], "Second item in list");
    assert_eq!(texts[2], "Third item in list");
}

#[test]
fn test_doc_list_is_surrounded_by_paragraphs() {
    let bytes = synthetic_list_doc();
    let doc = open_doc(&bytes);
    let ir = doc.to_ir();
    let elements = &ir.sections[0].elements;

    // [Paragraph, List, Paragraph] — the list must not swallow its neighbours.
    assert!(
        matches!(elements.first(), Some(Element::Paragraph(p)) if p.content.iter().any(|c| matches!(c, InlineContent::Text(t) if t.text.contains("simple word document"))))
    );
    assert!(matches!(elements[1], Element::List(_)));
    assert!(
        matches!(elements.last(), Some(Element::Paragraph(p)) if p.content.iter().any(|c| matches!(c, InlineContent::Text(t) if t.text.contains("last paragraph"))))
    );
}

/// A list definition for [`doc_with_list_definitions`].
struct ListDef {
    /// `LSTF.fSimpleList`: one level instead of nine.
    simple: bool,
    /// `LVLF.nfc` of every level.
    nfc: u8,
    /// `LVLF.iStartAt` of every level.
    start_at: i32,
}

/// Build a `.doc` with one single-item list per definition, separated by
/// prose. The `PlfLst` ([MS-DOC] §2.9.147 `LSTF`, no linked styles) and the
/// `PlfLfo` are appended to the Table stream.
fn doc_with_list_definitions(defs: &[ListDef]) -> Vec<u8> {
    let mut paras = Vec::new();
    for ilfo in 1..=defs.len() as u8 {
        let mut grpprl = vec![0x0A, 0x26, 0]; // sprmPIlvl = 0
        grpprl.extend([0x0B, 0x46, ilfo, 0]); // sprmPIlfo
        paras.push(Para {
            text: "Item",
            terminator: '\r',
            grpprl,
        });
        paras.push(Para {
            text: "Prose between the lists.",
            terminator: '\r',
            grpprl: prose_grpprl(),
        });
    }
    let (mut word_doc, mut table) =
        build_doc_streams(&paras, &Subdocs::default(), FibTweaks::default());

    let fc_plf_lst = table.len() as u32;
    table.extend((defs.len() as u16).to_le_bytes()); // cLst
    for (i, def) in defs.iter().enumerate() {
        table.extend((i as u32 + 1).to_le_bytes()); // lsid
        table.extend([0; 4]); // tplc
        table.extend([0xFF, 0x0F].repeat(9)); // rgistdPara: no linked style
        table.extend([u8::from(def.simple), 0]); // fSimpleList.., grfhic
    }
    // lcbPlfLst leaves out the LVL array that follows.
    let lcb_plf_lst = table.len() as u32 - fc_plf_lst;
    for def in defs {
        for _ in 0..if def.simple { 1 } else { 9 } {
            table.extend(def.start_at.to_le_bytes());
            table.push(def.nfc);
            table.extend([0; 23]); // rest of the LVLF: empty grpprls
            table.extend([0; 2]); // empty Xst
        }
    }

    let fc_plf_lfo = table.len() as u32;
    table.extend((defs.len() as u32).to_le_bytes()); // lfoMac
    for lsid in 1..=defs.len() as u32 {
        table.extend(lsid.to_le_bytes());
        table.extend([0; 12]); // clfolvl = 0
    }
    let lcb_plf_lfo = table.len() as u32 - fc_plf_lfo;
    table.extend(vec![0xFF; 4 * defs.len()]); // rgLfoData: one cp per LFO

    for (offset, value) in [
        (0x02E2, fc_plf_lst),
        (0x02E6, lcb_plf_lst),
        (0x02EA, fc_plf_lfo),
        (0x02EE, lcb_plf_lfo),
    ] {
        word_doc[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
    }
    build_doc_from_streams(&word_doc, &table)
}

/// Bullets (`nfc` 0x17) are unordered, and every list gets its own format
/// whether the definitions before it have one level or nine.
#[test]
fn test_doc_bullet_and_numbered_lists_keep_their_own_format() {
    let bytes = doc_with_list_definitions(&[
        ListDef {
            simple: false,
            nfc: 0x17,
            start_at: 1,
        },
        ListDef {
            simple: true,
            nfc: 0x00,
            start_at: 5,
        },
        ListDef {
            simple: false,
            nfc: 0x17,
            start_at: 1,
        },
        ListDef {
            simple: false,
            nfc: 0x02,
            start_at: 3,
        },
    ]);
    let ir = open_doc(&bytes).to_ir();
    let lists: Vec<_> = ir
        .sections
        .iter()
        .flat_map(|s| &s.elements)
        .filter_map(|e| match e {
            Element::List(l) => Some((l.ordered, l.start_number)),
            _ => None,
        })
        .collect();
    assert_eq!(
        lists,
        [
            (false, None),
            (true, Some(5)),
            (false, None),
            (true, Some(3))
        ]
    );
}
