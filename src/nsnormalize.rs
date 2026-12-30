//! Normalize non-standard namespace prefixes (WPS / LibreOffice / Google
//! Docs / Pandoc exports) to the canonical prefixes the engine matches
//! literally. Applied at package load: only parts whose declarations use a
//! non-standard prefix (or a default namespace) for a known Word namespace
//! are rewritten; standard documents are returned untouched.

use crate::xmldom::{Document, Element, Node};
use std::collections::HashMap;

/// (uri, canonical prefix) for namespaces the engine matches literally.
const NS: &[(&str, &str)] = &[
    ("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "w"),
    ("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "r"),
    ("http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing", "wp"),
    ("http://schemas.openxmlformats.org/drawingml/2006/main", "a"),
    ("http://schemas.openxmlformats.org/drawingml/2006/picture", "pic"),
    ("http://schemas.openxmlformats.org/package/2006/metadata/core-properties", "cp"),
    ("http://purl.org/dc/elements/1.1/", "dc"),
    ("http://purl.org/dc/terms/", "dcterms"),
    ("http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes", "vt"),
    ("http://schemas.openxmlformats.org/markup-compatibility/2006", "mc"),
    ("urn:schemas-microsoft-com:vml", "v"),
    ("urn:schemas-microsoft-com:office:office", "o"),
    ("http://schemas.microsoft.com/office/word/2010/wordml", "w14"),
    ("http://schemas.microsoft.com/office/word/2012/wordml", "w15"),
];

const W_NS: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

fn canonical_for(uri: &str) -> Option<&'static str> {
    NS.iter().find(|(u, _)| *u == uri).map(|(_, p)| *p)
}

/// Fast gate over xmlns declarations: a known Word namespace declared with a
/// non-standard prefix or as the default namespace.
fn needs_normalization(xml: &str) -> bool {
    let mut rest = xml;
    while let Some(pos) = rest.find("xmlns") {
        let s = &rest[pos..];
        let Some(eq) = s.find('=') else { return false };
        let decl = &s[..eq];
        let prefix = decl.strip_prefix("xmlns:").unwrap_or("");
        let tail = &s[eq + 1..];
        let Some(quote) = tail.chars().next() else { return false };
        if quote != '"' && quote != '\'' {
            return false;
        }
        let Some(end) = tail[1..].find(quote) else { return false };
        let uri = &tail[1..1 + end];
        if let Some(canon) = canonical_for(uri) {
            if prefix != canon || prefix.is_empty() {
                return true;
            }
        }
        rest = &tail[end + 2..];
    }
    false
}

/// Normalize one XML part. Returns Some(rewritten xml) only when something
/// actually changed; None means the input is already canonical (or cannot be
/// parsed and is left to the caller's recovery paths).
pub fn normalize(xml: &str) -> Option<String> {
    if !xml.contains("xmlns") || !needs_normalization(xml) {
        return None;
    }
    let mut dom = Document::parse(xml).ok()?;
    // prefix -> canonical prefix, from the root declarations (descendant
    // re-declarations are virtually nonexistent in real documents)
    let mut map: HashMap<String, &'static str> = HashMap::new();
    for (k, v) in &dom.root.attrs {
        if let Some(prefix) = k.as_str().strip_prefix("xmlns:") {
            if let Some(canon) = canonical_for(v) {
                map.insert(prefix.to_string(), canon);
            }
        }
    }
    let default_w = dom
        .root
        .attrs
        .iter()
        .any(|(k, v)| k.as_str() == "xmlns" && v == W_NS);
    let mut changed = false;
    normalize_element(&mut dom.root, &map, default_w, &mut changed);
    if changed {
        Some(dom.serialize())
    } else {
        None
    }
}

fn normalize_element(
    el: &mut Element,
    map: &HashMap<String, &'static str>,
    default_w: bool,
    changed: &mut bool,
) {
    let default_w = default_w || el.attrs.iter().any(|(k, v)| k.as_str() == "xmlns" && v == W_NS);
    // element name
    let name = el.name.as_str().to_string();
    if let Some((prefix, local)) = name.split_once(':') {
        if let Some(canon) = map.get(prefix) {
            if *canon != prefix {
                el.name = format!("{}:{}", canon, local).into();
                *changed = true;
            }
        }
    } else if default_w {
        el.name = format!("w:{}", name).into();
        *changed = true;
    }
    // attributes (including the xmlns declarations themselves)
    let mut new_attrs = Vec::with_capacity(el.attrs.len());
    for (k, v) in el.attrs.drain(..) {
        let kname = k.as_str().to_string();
        if kname == "xmlns" {
            if v == W_NS {
                // default wordprocessingml namespace -> prefixed form
                new_attrs.push(("xmlns:w".into(), v));
                *changed = true;
            } else {
                new_attrs.push((k, v));
            }
        } else if let Some((prefix, local)) = kname.split_once(':') {
            if prefix == "xmlns" {
                if let Some(canon) = canonical_for(&v) {
                    let new_name = format!("xmlns:{}", canon);
                    if new_name != kname {
                        *changed = true;
                    }
                    new_attrs.push((new_name.into(), v));
                } else {
                    new_attrs.push((k, v));
                }
            } else if let Some(canon) = map.get(prefix) {
                if *canon != prefix {
                    *changed = true;
                }
                new_attrs.push((format!("{}:{}", canon, local).into(), v));
            } else {
                new_attrs.push((k, v));
            }
        } else if default_w {
            // Word writes unprefixed attributes in the w: namespace when the
            // document uses a default namespace
            new_attrs.push((format!("w:{}", kname).into(), v));
            *changed = true;
        } else {
            new_attrs.push((k, v));
        }
    }
    el.attrs = new_attrs;
    for c in el.children.iter_mut() {
        if let Node::Elem(e) = c {
            normalize_element(e, map, default_w, changed);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    #[test]
    fn standard_doc_untouched() {
        let xml = format!(r#"<w:document xmlns:w="{}"><w:body><w:p/></w:body></w:document>"#, W);
        assert!(normalize(&xml).is_none());
    }

    #[test]
    fn ns0_prefixes_rewritten() {
        let xml = format!(
            r#"<ns0:document xmlns:ns0="{}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><ns0:body><ns0:p ns0:val="x"><ns0:r><ns0:t>hi</ns0:t></ns0:r></ns0:p></ns0:body></ns0:document>"#,
            W
        );
        let out = normalize(&xml).unwrap();
        assert!(out.contains("<w:p w:val=\"x\">"), "{}", out);
        assert!(out.contains("<w:t>hi</w:t>"));
        assert!(out.contains("xmlns:w="));
        assert!(!out.contains("ns0:"));
    }

    #[test]
    fn default_namespace_rewritten() {
        let xml = format!(
            r#"<document xmlns="{}"><body><p val="x"><r><t>hi</t></r></p></body></document>"#,
            W
        );
        let out = normalize(&xml).unwrap();
        assert!(out.contains("<w:p w:val=\"x\">"), "{}", out);
        assert!(out.contains("<w:t>hi</w:t>"));
        assert!(out.contains("xmlns:w="));
    }

    #[test]
    fn unknown_namespaces_preserved() {
        let xml = format!(
            r#"<x:document xmlns:x="urn:custom" xmlns:w="{}"><x:body><w:p/></x:body></x:document>"#,
            W
        );
        // w: is already canonical, x: is unknown -> nothing to do
        assert!(normalize(&xml).is_none());
    }

    #[test]
    fn unparsed_input_left_alone() {
        assert!(normalize("<w:p").is_none());
    }
}
