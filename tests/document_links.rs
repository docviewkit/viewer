#[cfg(any(
    feature = "pdf-formats",
    feature = "native-formats",
    feature = "odf-formats",
    feature = "ofd-formats",
    feature = "xps-formats"
))]
use office_viewer_core::{format::detect_and_parse, limits::Limits, model::SourceLocator};

#[cfg(any(
    feature = "native-formats",
    feature = "odf-formats",
    feature = "ofd-formats",
    feature = "xps-formats"
))]
fn links(extension: &str) {
    let bytes = std::fs::read(format!("tests/fixtures/document-links.{extension}")).unwrap();
    let document = detect_and_parse(&bytes, Limits::default())
        .unwrap()
        .unwrap();
    let actions: Vec<_> = document
        .objects
        .iter()
        .filter(|o| o.unit_index == 0)
        .filter_map(|o| match &o.source.locator {
            SourceLocator::PptxShape { metadata, .. } => metadata.click_action.as_ref(),
            SourceLocator::OdpElement { action, .. }
            | SourceLocator::Xps { action, .. }
            | SourceLocator::Ofd { action, .. } => action.as_ref(),
            _ => None,
        })
        .collect();
    assert!(
        actions
            .iter()
            .any(|a| a.target.as_deref() == Some("https://example.com/docs")),
        "{actions:?}"
    );
    assert!(
        actions.iter().any(|a| matches!(
            a.target.as_deref(),
            Some("1" | "#Last" | "ppt/slides/slide2.xml")
        )),
        "{actions:?}"
    );
}
#[cfg(feature = "native-formats")]
#[test]
fn pptx_links() {
    links("pptx");
}
#[cfg(feature = "odf-formats")]
#[test]
fn odp_links() {
    links("odp");
}
#[cfg(feature = "xps-formats")]
#[test]
fn xps_links() {
    links("xps");
}
#[cfg(feature = "ofd-formats")]
#[test]
fn ofd_links() {
    links("ofd");
}

#[cfg(feature = "native-formats")]
#[test]
fn table_link_is_limited_to_the_first_run() {
    let document = detect_and_parse(
        include_bytes!("fixtures/table-links.pptx"),
        Limits::default(),
    )
    .unwrap()
    .unwrap();
    assert!(document.objects.iter().any(|object| matches!(&object.source.locator,
        SourceLocator::PptxShape { row: Some(0), column: Some(0), text_range: Some((0, 4)), metadata, .. }
        if metadata.click_action.as_ref().and_then(|link| link.target.as_deref()) == Some("https://example.com/docs")
    )));
}

#[cfg(feature = "pdf-formats")]
#[test]
fn quartz_links_use_indirect_strings_and_destinations() {
    let document = detect_and_parse(
        include_bytes!("fixtures/document-links.pdf"),
        Limits::default(),
    )
    .unwrap()
    .unwrap();
    for target in ["https://example.com/docs", "1"] {
        assert!(document.objects.iter().any(|object| matches!(&object.source.locator,
            SourceLocator::Pdf { action: Some(link), .. } if link.target.as_deref() == Some(target)
        )), "missing {target}");
    }
}
