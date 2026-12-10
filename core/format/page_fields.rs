//! Materialize flow-document page fields once pagination has assigned their values.

use crate::model::{Object, Visual};

// XML 1.0 excludes these noncharacters, including in numeric character references.
// Private-use characters, in contrast, can be authored glyphs.
pub(super) const PAGE_NUMBER_SLOT: &str = "\u{FFFE}";
pub(super) const PAGE_COUNT_SLOT: &str = "\u{FFFF}";

pub(super) fn resolve_object_slot(object: &mut Object, slot: &str, replacement: &str) {
    let source = object.text.as_deref().unwrap_or_default();
    resolve_visual(&mut object.visual, source, slot, replacement);
    if let Some(text) = &mut object.text {
        replace_slot(text, slot, replacement);
    }
}

pub(super) fn replace_slot(text: &mut String, slot: &str, replacement: &str) {
    if text.contains(slot) {
        *text = text.replace(slot, replacement);
    }
}

fn resolve_visual(visual: &mut Visual, source: &str, slot: &str, replacement: &str) {
    match visual {
        Visual::RichText { runs, .. } => {
            for run in runs {
                replace_slot(&mut run.text, slot, replacement);
            }
        }
        Visual::TextLayout { layout, visual } => {
            if let Some(breaks) = &mut layout.line_breaks {
                remap_offsets(breaks, source, slot, replacement);
            }
            if let Some((offset, _)) = &mut layout.fill_character {
                remap_offsets(std::slice::from_mut(offset), source, slot, replacement);
            }
            resolve_visual(visual, source, slot, replacement);
        }
        Visual::Layer { visual, .. }
        | Visual::Effect { visual, .. }
        | Visual::AdvancedEffect { visual, .. }
        | Visual::TextEffects { visual, .. }
        | Visual::StrokeStyle { visual, .. } => resolve_visual(visual, source, slot, replacement),
        _ => {}
    }
}

// Field markers occupy one UTF-16 code unit. Offsets refer to the pre-replacement text.
fn remap_offsets(offsets: &mut [u32], source: &str, slot: &str, replacement: &str) {
    if offsets.is_empty() || !source.contains(slot) {
        return;
    }
    let length = replacement.encode_utf16().count() as u32;
    let marker = slot.encode_utf16().next().unwrap();
    let mut units = source.encode_utf16();
    let mut original = 0;
    let mut resolved = 0;
    for offset in offsets {
        for unit in units.by_ref().take((*offset - original) as usize) {
            resolved += if unit == marker { length } else { 1 };
        }
        original = *offset;
        *offset = resolved;
    }
}

#[test]
fn page_fields_keep_literal_glyphs_runs_and_utf16_line_starts() {
    use crate::model::{
        Geometry, MappingQuality, ObjectKind, Paint, Rect, SourceLocator, SourceRef, TextAlign,
        TextLayout, TextRun,
    };
    let first = format!("🖋\u{E000}{PAGE_NUMBER_SLOT}");
    let second = format!("/{PAGE_COUNT_SLOT}\u{E001}");
    let run = |text: &str, bold| TextRun {
        text: text.to_owned(),
        bold,
        color: 0xFF,
        font_family: "Times New Roman".into(),
        font_size: 12.0,
        paint: None,
        east_asian_line_breaks: false,
        italic: false,
        underline: false,
        strikethrough: false,
        highlight: 0,
        baseline_shift: 0.0,
        letter_spacing: 0.0,
        horizontal_scale: 1.0,
    };
    let mut object = Object {
        numeric_id: 0,
        parent_numeric_id: None,
        stable_id: "footer".into(),
        parent_stable_id: None,
        kind: ObjectKind::Paragraph,
        unit_index: 0,
        bounds: Rect::default(),
        z: 0,
        source: SourceRef {
            part: "footer.xml".into(),
            mapping: MappingQuality::Derived,
            locator: SourceLocator::Docx {
                kind: "paragraph",
                paragraph_id: None,
                paragraph_index: None,
                drawing_id: None,
                row: None,
                column: None,
                text_range: None,
                action: None,
            },
        },
        text: Some(format!("{first}{second}")),
        visual: Visual::TextLayout {
            layout: TextLayout {
                line_breaks: Some(vec![2, 4, 6]),
                fill_character: Some((5, '.')),
                ..TextLayout::default()
            },
            visual: Box::new(Visual::RichText {
                geometry: Geometry::Rectangle,
                fill: Paint::None,
                stroke: Paint::None,
                stroke_width: 0.0,
                align: TextAlign::Center,
                line_height: 12.0,
                runs: vec![run(&first, false), run(&second, true)],
            }),
        },
    };
    resolve_object_slot(&mut object, PAGE_NUMBER_SLOT, "xiv");
    resolve_object_slot(&mut object, PAGE_COUNT_SLOT, "31");
    assert_eq!(object.text.as_deref(), Some("🖋\u{E000}xiv/31\u{E001}"));
    let Visual::TextLayout { layout, visual } = object.visual else {
        panic!()
    };
    assert_eq!(layout.line_breaks.as_deref(), Some([2, 6, 9].as_slice()));
    assert_eq!(layout.fill_character, Some((7, '.')));
    let Visual::RichText { runs, .. } = *visual else {
        panic!()
    };
    assert_eq!(runs, [run("🖋\u{E000}xiv", false), run("/31\u{E001}", true)]);
}
