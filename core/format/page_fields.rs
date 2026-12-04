//! Materialize flow-document page fields once pagination has assigned their values.

use crate::model::{Object, Visual};

// XML 1.0 excludes these noncharacters, including in numeric character references.
// Private-use characters, in contrast, can be authored glyphs.
pub(super) const PAGE_NUMBER_SLOT: &str = "\u{FFFE}";
pub(super) const PAGE_COUNT_SLOT: &str = "\u{FFFF}";

pub(super) fn resolve_text(text: &mut String, number: &str, count: &str) {
    for (slot, replacement) in [(PAGE_NUMBER_SLOT, number), (PAGE_COUNT_SLOT, count)] {
        if text.contains(slot) {
            *text = text.replace(slot, replacement);
        }
    }
}

pub(super) fn resolve_object(object: &mut Object, number: &str, count: &str) {
    resolve_visual(
        &mut object.visual,
        object.text.as_deref().unwrap_or_default(),
        number,
        count,
    );
    if let Some(text) = &mut object.text {
        resolve_text(text, number, count);
    }
}

fn resolve_visual(visual: &mut Visual, source: &str, number: &str, count: &str) {
    match visual {
        Visual::RichText { runs, .. } => {
            for run in runs {
                resolve_text(&mut run.text, number, count);
            }
        }
        Visual::TextLayout { layout, visual } => {
            if let Some(breaks) = &mut layout.line_breaks {
                remap_offsets(breaks, source, number, count);
            }
            if let Some((offset, _)) = &mut layout.fill_character {
                remap_offsets(std::slice::from_mut(offset), source, number, count);
            }
            resolve_visual(visual, source, number, count);
        }
        Visual::Layer { visual, .. }
        | Visual::Effect { visual, .. }
        | Visual::AdvancedEffect { visual, .. }
        | Visual::TextEffects { visual, .. }
        | Visual::StrokeStyle { visual, .. } => resolve_visual(visual, source, number, count),
        _ => {}
    }
}

// Line starts and fill characters address the displayed text in UTF-16 code units.
fn remap_offsets(offsets: &mut [u32], source: &str, number: &str, count: &str) {
    if offsets.is_empty()
        || !(source.contains(PAGE_NUMBER_SLOT) || source.contains(PAGE_COUNT_SLOT))
    {
        return;
    }
    let number_len = number.encode_utf16().count() as u32;
    let count_len = count.encode_utf16().count() as u32;
    let mut units = source.encode_utf16();
    let mut original = 0;
    let mut resolved = 0u32;
    for offset in offsets {
        for unit in units.by_ref().take((*offset - original) as usize) {
            resolved += match unit {
                0xFFFE => number_len,
                0xFFFF => count_len,
                _ => 1,
            };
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
    resolve_object(&mut object, "xiv", "31");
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
