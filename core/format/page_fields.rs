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

use crate::model::{ObjectKind, PptxAction, SourceLocator};
use std::collections::HashMap;

#[derive(Clone, Debug)]
pub(super) struct TextLink {
    pub target: String,
    pub start: u32,
    pub end: u32,
}

/// Both WordprocessingML and RTF store cached results separately from HYPERLINK instructions.
#[cfg(any(feature = "native-formats", feature = "legacy-office-formats"))]
pub(super) fn hyperlink_field(instruction: &str) -> Option<String> {
    let (kind, argument) = instruction.trim().split_once(char::is_whitespace)?;
    if !kind.eq_ignore_ascii_case("HYPERLINK") {
        return None;
    }
    let argument = argument.trim_start();
    let local = argument.starts_with("\\l ") || argument.starts_with("\\L ");
    let argument = if local {
        argument[2..].trim_start()
    } else {
        argument
    };
    let target = if let Some(quoted) = argument.strip_prefix('"') {
        quoted.split_once('"')?.0
    } else {
        argument.split_whitespace().next()?
    };
    (!target.is_empty() && target.len() <= 2048).then(|| {
        if local {
            format!("#{target}")
        } else {
            target.to_owned()
        }
    })
}

/// Keep link ranges in the original paragraph's Unicode scalar coordinates. Multiple
/// ranges share the rendered paragraph; non-painting children carry only the hit data.
pub(super) fn resolve_text_links(
    objects: &mut Vec<Object>,
    bookmarks: &HashMap<String, u32>,
    links: &HashMap<u32, Vec<TextLink>>,
    limit: usize,
    paragraph: impl Fn(&Object) -> Option<u32>,
) {
    if links.is_empty() {
        return;
    }
    let mut destinations = HashMap::new();
    let mut fragments = Vec::new();
    for (index, object) in objects.iter().enumerate() {
        if object.kind != ObjectKind::Paragraph {
            continue;
        }
        if let Some(key) = paragraph(object) {
            destinations.entry(key).or_insert(index);
            if let Some(spans) = links.get(&key) {
                fragments.push((index, spans));
            }
        }
    }
    for (index, spans) in fragments {
        let (from, to) = match &objects[index].source.locator {
            SourceLocator::Docx {
                text_range: Some(range),
                ..
            }
            | SourceLocator::Flat {
                text_range: Some(range),
                ..
            }
            | SourceLocator::Legacy {
                text_range: Some(range),
                ..
            }
            | SourceLocator::Odt {
                text_range: Some(range),
                ..
            } => *range,
            _ => continue,
        };
        for link in spans {
            let start = from.max(link.start);
            let end = to.min(link.end);
            if start >= end || link.target.len() > 2048 {
                continue;
            }
            let action = if let Some(name) = link.target.strip_prefix('#') {
                let Some(&target) = bookmarks.get(name).and_then(|key| destinations.get(key))
                else {
                    continue;
                };
                PptxAction {
                    kind: "command".into(),
                    action: Some("reveal".into()),
                    target: Some(objects[target].stable_id.clone()),
                    tooltip: None,
                }
            } else {
                let Some(action) = PptxAction::web(&link.target) else {
                    continue;
                };
                action
            };
            let whole = start == from
                && (end == to
                    || matches!(objects[index].source.locator, SourceLocator::Legacy { .. })
                        && objects[index]
                            .text
                            .as_ref()
                            .is_some_and(|text| text.chars().count() == (end - start) as usize));
            let mut source = objects[index].source.clone();
            match &mut source.locator {
                SourceLocator::Docx {
                    kind,
                    action: slot,
                    text_range,
                    ..
                }
                | SourceLocator::Flat {
                    kind,
                    action: slot,
                    text_range,
                    ..
                }
                | SourceLocator::Legacy {
                    kind,
                    action: slot,
                    text_range,
                    ..
                }
                | SourceLocator::Odt {
                    kind,
                    action: slot,
                    text_range,
                    ..
                } => {
                    *slot = Some(action);
                    if !whole {
                        *kind = "hyperlink";
                        *text_range = Some((start, end));
                    }
                }
                _ => continue,
            }
            if whole {
                objects[index].source = source;
            } else {
                push_link_region(objects, index, source, limit);
            }
        }
    }
}

pub(super) fn push_link_region(
    objects: &mut Vec<Object>,
    index: usize,
    source: crate::model::SourceRef,
    limit: usize,
) {
    if objects.len() >= limit {
        return;
    }
    let parent = &objects[index];
    objects.push(Object {
        numeric_id: objects.last().map_or(0, |o| o.numeric_id.saturating_add(1)),
        parent_numeric_id: Some(parent.numeric_id),
        stable_id: format!("{}:hyperlink:{}", parent.stable_id, objects.len()),
        parent_stable_id: Some(parent.stable_id.clone()),
        kind: ObjectKind::Shape,
        unit_index: parent.unit_index,
        bounds: parent.bounds,
        z: parent.z.saturating_add(1),
        text: None,
        source,
        visual: Visual::None,
    });
}

/// DrawingML and ODF accumulate UTF-8 byte offsets as text is parsed. Convert only
/// once, after layout, to the scalar offsets used by the scene's source locators.
#[cfg(any(
    feature = "native-formats",
    feature = "odf-formats",
    feature = "legacy-office-formats"
))]
pub(super) fn attach_run_links(
    objects: &mut Vec<Object>,
    index: usize,
    links: Vec<(usize, usize, PptxAction)>,
    limit: usize,
) {
    if links.is_empty() {
        return;
    }
    let Some(text) = objects.get(index).and_then(|object| object.text.clone()) else {
        return;
    };
    let mut offset = 0;
    let mut chars = 0;
    for (start, end, link) in links {
        let (Some(gap), Some(label)) = (text.get(offset..start), text.get(start..end)) else {
            continue;
        };
        if label.is_empty() {
            continue;
        }
        chars += gap.chars().count() as u32;
        let from = chars;
        chars += label.chars().count() as u32;
        offset = end;
        let mut source = objects[index].source.clone();
        let range = Some((from, chars));
        match &mut source.locator {
            SourceLocator::OdpElement {
                action, text_range, ..
            } => {
                *action = Some(link);
                *text_range = range;
            }
            SourceLocator::PptxShape {
                metadata,
                text_range,
                ..
            } => {
                metadata.click_action = Some(link);
                *text_range = range;
            }
            _ => continue,
        }
        if start == 0 && end == text.len() {
            objects[index].source = source;
        } else {
            push_link_region(objects, index, source, limit);
        }
    }
}
