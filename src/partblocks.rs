//! Block content (paragraphs/runs/tables) in non-body parts: headers,
//! footers and comments. Handles are addressed by the element-child path
//! from the scope root, so the same code serves w:hdr/w:ftr roots and
//! individual w:comment elements.

use crate::doc;
use crate::template::TplCore;
use crate::xmldom::{Element, Node};

/// A non-body content scope: a part, optionally narrowed to one w:comment.
#[derive(Debug, Clone)]
pub struct Scope {
    pub part: String,
    pub comment_id: Option<i64>,
}

fn find_comment<'a>(root: &'a Element, id: i64) -> Option<&'a Element> {
    let mut comments = Vec::new();
    root.iter_descendants("w:comment", &mut comments);
    comments
        .into_iter()
        .find(|c| c.get_attr("w:id").and_then(|v| v.parse::<i64>().ok()) == Some(id))
}

fn find_comment_mut<'a>(root: &'a mut Element, id: i64) -> Option<&'a mut Element> {
    for c in root.children.iter_mut() {
        if let Node::Elem(e) = c {
            if e.name == "w:comment"
                && e.get_attr("w:id").and_then(|v| v.parse::<i64>().ok()) == Some(id)
            {
                return Some(e);
            }
        }
    }
    None
}

impl Scope {
    pub fn read<R>(&self, core: &mut TplCore, f: impl FnOnce(&Element) -> R) -> Option<R> {
        let dom = core.part_dom(&self.part).ok()?;
        match self.comment_id {
            None => Some(f(&dom.root)),
            Some(id) => find_comment(&dom.root, id).map(f),
        }
    }

    pub fn edit<R>(&self, core: &mut TplCore, f: impl FnOnce(&mut Element) -> R) -> Result<R, String> {
        let r = {
            let dom = core.part_dom(&self.part)?;
            match self.comment_id {
                None => f(&mut dom.root),
                Some(id) => {
                    let c = find_comment_mut(&mut dom.root, id).ok_or("comment not found")?;
                    f(c)
                }
            }
        };
        core.mark_part_dirty(&self.part);
        Ok(r)
    }
}

pub fn elem_at_path<'a>(root: &'a Element, path: &[usize]) -> Option<&'a Element> {
    let mut cur = root;
    for &i in path {
        cur = match cur.children.get(i) {
            Some(Node::Elem(e)) => e,
            _ => return None,
        };
    }
    Some(cur)
}

pub fn elem_at_path_mut<'a>(root: &'a mut Element, path: &[usize]) -> Option<&'a mut Element> {
    let mut cur = root;
    for &i in path {
        cur = match cur.children.get_mut(i) {
            Some(Node::Elem(e)) => e,
            _ => return None,
        };
    }
    Some(cur)
}

/// Paths of the direct element children named `tag`.
fn child_paths(root: &Element, tag: &str) -> Vec<Vec<usize>> {
    let mut out = Vec::new();
    for (i, c) in root.children.iter().enumerate() {
        if matches!(c, Node::Elem(e) if e.name == tag) {
            out.push(vec![i]);
        }
    }
    out
}

// ---------------------------------------------------------------- handles

/// A paragraph inside a non-body part.
#[derive(Debug, Clone)]
pub struct PartPara {
    pub scope: Scope,
    pub path: Vec<usize>,
}

impl PartPara {
    pub fn read<R>(&self, core: &mut TplCore, f: impl FnOnce(&Element) -> R) -> Option<R> {
        self.scope
            .read(core, |root| elem_at_path(root, &self.path).map(f))
            .flatten()
    }

    pub fn edit<R>(&self, core: &mut TplCore, f: impl FnOnce(&mut Element) -> R) -> Result<R, String> {
        self.scope.edit(core, |root| {
            elem_at_path_mut(root, &self.path)
                .map(f)
                .ok_or_else(|| "paragraph not found".to_string())
        })?
    }

    pub fn text(&self, core: &mut TplCore) -> String {
        self.read(core, doc::element_text).unwrap_or_default()
    }

    pub fn set_text(&self, core: &mut TplCore, v: &str) -> Result<(), String> {
        self.edit(core, |p| {
            p.children
                .retain(|c| !matches!(c, Node::Elem(e) if e.name == "w:r" || e.name == "w:hyperlink"));
            let mut r = Element::new("w:r");
            let mut t = Element::new("w:t");
            t.set_attr("xml:space", "preserve");
            t.children.push(Node::Text(v.to_string()));
            r.children.push(Node::Elem(t));
            p.children.push(Node::Elem(r));
        })
    }

    pub fn style(&self, core: &mut TplCore) -> Option<String> {
        self.read(core, |p| {
            p.find("w:pPr")
                .and_then(|ppr| ppr.find("w:pStyle"))
                .and_then(|ps| ps.get_attr("w:val").map(|s| s.to_string()))
        })
        .flatten()
    }

    pub fn set_style(&self, core: &mut TplCore, v: &str) -> Result<(), String> {
        let sid = crate::subdocbuilder::resolve_style_id(core, v);
        self.edit(core, |p| {
            let ppr = doc::ensure_ppr(p);
            if let Some(ps) = ppr.find_mut("w:pStyle") {
                ps.set_attr("w:val", &sid);
            } else {
                let mut ps = Element::new("w:pStyle");
                ps.set_attr("w:val", &sid);
                ppr.children.insert(0, Node::Elem(ps));
            }
        })
    }

    /// Alignment as a WD_ALIGN_PARAGRAPH int.
    pub fn alignment(&self, core: &mut TplCore) -> Option<i64> {
        self.read(core, |p| {
            p.find("w:pPr")
                .and_then(|ppr| ppr.find("w:jc"))
                .and_then(|jc| jc.get_attr("w:val"))
                .and_then(|v| doc::ALIGN.iter().find(|(_, n)| *n == v).map(|(i, _)| *i))
        })
        .flatten()
    }

    pub fn set_alignment(&self, core: &mut TplCore, v: Option<i64>) -> Result<(), String> {
        let name = match v {
            None => None,
            Some(i) => Some(
                doc::ALIGN
                    .iter()
                    .find(|(n, _)| *n == i)
                    .map(|(_, s)| *s)
                    .ok_or_else(|| format!("invalid alignment {}", i))?,
            ),
        };
        self.edit(core, |p| {
            let ppr = doc::ensure_ppr(p);
            ppr.children.retain(|c| !matches!(c, Node::Elem(e) if e.name == "w:jc"));
            if let Some(n) = name {
                let mut jc = Element::new("w:jc");
                jc.set_attr("w:val", n);
                ppr.children.push(Node::Elem(jc));
            }
        })
    }

    pub fn runs(&self, core: &mut TplCore) -> Vec<PartRun> {
        self.read(core, |p| {
            p.children
                .iter()
                .enumerate()
                .filter(|(_, c)| matches!(c, Node::Elem(e) if e.name == "w:r"))
                .map(|(i, _)| {
                    let mut path = self.path.clone();
                    path.push(i);
                    PartRun {
                        scope: self.scope.clone(),
                        path,
                    }
                })
                .collect::<Vec<_>>()
        })
        .unwrap_or_default()
    }

    pub fn add_run(&self, core: &mut TplCore, text: &str) -> Result<PartRun, String> {
        let path = self.edit(core, |p| {
            let mut r = Element::new("w:r");
            doc::run_append_text(&mut r, text);
            p.children.push(Node::Elem(r));
            let mut path = self.path.clone();
            path.push(p.children.len() - 1);
            path
        })?;
        Ok(PartRun {
            scope: self.scope.clone(),
            path,
        })
    }

    /// Remove all content, keeping paragraph properties (python-docx clear).
    pub fn clear(&self, core: &mut TplCore) -> Result<(), String> {
        self.edit(core, |p| {
            p.children
                .retain(|c| matches!(c, Node::Elem(e) if e.name == "w:pPr"));
        })
    }
}

/// A run inside a non-body paragraph.
#[derive(Debug, Clone)]
pub struct PartRun {
    pub scope: Scope,
    pub path: Vec<usize>,
}

impl PartRun {
    pub fn read<R>(&self, core: &mut TplCore, f: impl FnOnce(&Element) -> R) -> Option<R> {
        self.scope
            .read(core, |root| elem_at_path(root, &self.path).map(f))
            .flatten()
    }

    pub fn edit<R>(&self, core: &mut TplCore, f: impl FnOnce(&mut Element) -> R) -> Result<R, String> {
        self.scope.edit(core, |root| {
            elem_at_path_mut(root, &self.path)
                .map(f)
                .ok_or_else(|| "run not found".to_string())
        })?
    }

    pub fn text(&self, core: &mut TplCore) -> String {
        self.read(core, doc::element_text).unwrap_or_default()
    }

    pub fn set_text(&self, core: &mut TplCore, v: &str) -> Result<(), String> {
        self.edit(core, |r| {
            r.children
                .retain(|c| !matches!(c, Node::Elem(e) if e.name == "w:t" || e.name == "w:tab" || e.name == "w:br" || e.name == "w:cr"));
            doc::run_append_text(r, v);
        })
    }

    pub fn tri_flag(&self, core: &mut TplCore, tag: &str) -> Option<bool> {
        self.read(core, |r| r.find("w:rPr").and_then(|rpr| doc::tri_get(rpr, tag)))
            .flatten()
    }

    pub fn set_tri_flag(&self, core: &mut TplCore, tag: &str, v: Option<bool>) -> Result<(), String> {
        self.edit(core, |r| {
            let rpr = doc::ensure_rpr(r);
            doc::tri_set(rpr, tag, v);
        })
    }

    pub fn font_target(&self) -> doc::FontTarget {
        doc::FontTarget::PartRun {
            part: self.scope.part.clone(),
            comment_id: self.scope.comment_id,
            path: self.path.clone(),
        }
    }
}

/// A table inside a non-body part.
#[derive(Debug, Clone)]
pub struct PartTable {
    pub scope: Scope,
    pub path: Vec<usize>,
}

impl PartTable {
    pub fn read<R>(&self, core: &mut TplCore, f: impl FnOnce(&Element) -> R) -> Option<R> {
        self.scope
            .read(core, |root| elem_at_path(root, &self.path).map(f))
            .flatten()
    }

    pub fn edit<R>(&self, core: &mut TplCore, f: impl FnOnce(&mut Element) -> R) -> Result<R, String> {
        self.scope.edit(core, |root| {
            elem_at_path_mut(root, &self.path)
                .map(f)
                .ok_or_else(|| "table not found".to_string())
        })?
    }

    pub fn rows(&self, core: &mut TplCore) -> Vec<PartRow> {
        self.read(core, |t| {
            t.children
                .iter()
                .enumerate()
                .filter(|(_, c)| matches!(c, Node::Elem(e) if e.name == "w:tr"))
                .map(|(i, _)| {
                    let mut path = self.path.clone();
                    path.push(i);
                    PartRow {
                        scope: self.scope.clone(),
                        path,
                    }
                })
                .collect::<Vec<_>>()
        })
        .unwrap_or_default()
    }

    pub fn cell(&self, core: &mut TplCore, row: usize, col: usize) -> Option<PartCell> {
        let rows = self.rows(core);
        let r = rows.get(row)?;
        r.cells(core).get(col).cloned()
    }

    /// Append a row with one empty cell per table-grid column (or per cell
    /// of the previous last row).
    pub fn add_row(&self, core: &mut TplCore) -> Result<PartRow, String> {
        let path = self.edit(core, |t| {
            let cols = t
                .find("w:tblGrid")
                .map(|g| {
                    g.children
                        .iter()
                        .filter(|c| matches!(c, Node::Elem(e) if e.name == "w:gridCol"))
                        .count()
                })
                .filter(|n| *n > 0)
                .or_else(|| {
                    t.children.iter().rev().find_map(|c| match c {
                        Node::Elem(e) if e.name == "w:tr" => Some(
                            e.children
                                .iter()
                                .filter(|c| matches!(c, Node::Elem(e) if e.name == "w:tc"))
                                .count(),
                        ),
                        _ => None,
                    })
                })
                .unwrap_or(1);
            let mut tr = Element::new("w:tr");
            for _ in 0..cols {
                let mut tc = Element::new("w:tc");
                tc.children.push(Node::Elem(Element::new("w:p")));
                tr.children.push(Node::Elem(tc));
            }
            t.children.push(Node::Elem(tr));
            let mut path = self.path.clone();
            path.push(t.children.len() - 1);
            path
        })?;
        Ok(PartRow {
            scope: self.scope.clone(),
            path,
        })
    }
}

/// A table row inside a non-body part.
#[derive(Debug, Clone)]
pub struct PartRow {
    pub scope: Scope,
    pub path: Vec<usize>,
}

impl PartRow {
    pub fn read<R>(&self, core: &mut TplCore, f: impl FnOnce(&Element) -> R) -> Option<R> {
        self.scope
            .read(core, |root| elem_at_path(root, &self.path).map(f))
            .flatten()
    }

    pub fn cells(&self, core: &mut TplCore) -> Vec<PartCell> {
        self.read(core, |tr| {
            tr.children
                .iter()
                .enumerate()
                .filter(|(_, c)| matches!(c, Node::Elem(e) if e.name == "w:tc"))
                .map(|(i, _)| {
                    let mut path = self.path.clone();
                    path.push(i);
                    PartCell {
                        scope: self.scope.clone(),
                        path,
                    }
                })
                .collect::<Vec<_>>()
        })
        .unwrap_or_default()
    }
}

/// A table cell inside a non-body part.
#[derive(Debug, Clone)]
pub struct PartCell {
    pub scope: Scope,
    pub path: Vec<usize>,
}

impl PartCell {
    pub fn read<R>(&self, core: &mut TplCore, f: impl FnOnce(&Element) -> R) -> Option<R> {
        self.scope
            .read(core, |root| elem_at_path(root, &self.path).map(f))
            .flatten()
    }

    pub fn edit<R>(&self, core: &mut TplCore, f: impl FnOnce(&mut Element) -> R) -> Result<R, String> {
        self.scope.edit(core, |root| {
            elem_at_path_mut(root, &self.path)
                .map(f)
                .ok_or_else(|| "cell not found".to_string())
        })?
    }

    pub fn text(&self, core: &mut TplCore) -> String {
        self.read(core, doc::element_text).unwrap_or_default()
    }

    pub fn set_text(&self, core: &mut TplCore, v: &str) -> Result<(), String> {
        self.edit(core, |tc| {
            tc.children.retain(|c| matches!(c, Node::Elem(e) if e.name == "w:tcPr"));
            let mut p = Element::new("w:p");
            let mut r = Element::new("w:r");
            doc::run_append_text(&mut r, v);
            p.children.push(Node::Elem(r));
            tc.children.push(Node::Elem(p));
        })
    }

    pub fn paragraphs(&self, core: &mut TplCore) -> Vec<PartPara> {
        self.read(core, |tc| {
            child_paths(tc, "w:p")
                .into_iter()
                .map(|rel| {
                    let mut path = self.path.clone();
                    path.extend(rel);
                    PartPara {
                        scope: self.scope.clone(),
                        path,
                    }
                })
                .collect::<Vec<_>>()
        })
        .unwrap_or_default()
    }

    pub fn add_paragraph(&self, core: &mut TplCore, text: &str) -> Result<PartPara, String> {
        let path = self.edit(core, |tc| {
            let mut p = Element::new("w:p");
            if !text.is_empty() {
                let mut r = Element::new("w:r");
                doc::run_append_text(&mut r, text);
                p.children.push(Node::Elem(r));
            }
            tc.children.push(Node::Elem(p));
            let mut path = self.path.clone();
            path.push(tc.children.len() - 1);
            path
        })?;
        Ok(PartPara {
            scope: self.scope.clone(),
            path,
        })
    }
}

// ---------------------------------------------------------------- scope-level operations

/// One direct block of a scope, in document order.
pub enum PartBlock {
    Para(PartPara),
    Table(PartTable),
}

pub fn scope_blocks(core: &mut TplCore, scope: &Scope) -> Vec<PartBlock> {
    scope
        .read(core, |root| {
            let mut out = Vec::new();
            for (i, c) in root.children.iter().enumerate() {
                let Node::Elem(e) = c else { continue };
                match e.name.as_str() {
                    "w:p" => out.push(PartBlock::Para(PartPara {
                        scope: scope.clone(),
                        path: vec![i],
                    })),
                    "w:tbl" => out.push(PartBlock::Table(PartTable {
                        scope: scope.clone(),
                        path: vec![i],
                    })),
                    _ => {}
                }
            }
            out
        })
        .unwrap_or_default()
}

pub fn scope_paragraphs(core: &mut TplCore, scope: &Scope) -> Vec<PartPara> {
    scope
        .read(core, |root| {
            child_paths(root, "w:p")
                .into_iter()
                .map(|path| PartPara {
                    scope: scope.clone(),
                    path,
                })
                .collect::<Vec<_>>()
        })
        .unwrap_or_default()
}

pub fn scope_tables(core: &mut TplCore, scope: &Scope) -> Vec<PartTable> {
    scope
        .read(core, |root| {
            child_paths(root, "w:tbl")
                .into_iter()
                .map(|path| PartTable {
                    scope: scope.clone(),
                    path,
                })
                .collect::<Vec<_>>()
        })
        .unwrap_or_default()
}

pub fn scope_add_paragraph(
    core: &mut TplCore,
    scope: &Scope,
    text: &str,
    style: Option<&str>,
) -> Result<PartPara, String> {
    let style_id = style.map(|s| crate::subdocbuilder::resolve_style_id(core, s));
    let path = scope.edit(core, |root| {
        let mut p = Element::new("w:p");
        if let Some(sid) = &style_id {
            let mut ppr = Element::new("w:pPr");
            let mut ps = Element::new("w:pStyle");
            ps.set_attr("w:val", sid);
            ppr.children.push(Node::Elem(ps));
            p.children.push(Node::Elem(ppr));
        }
        if !text.is_empty() {
            let mut r = Element::new("w:r");
            doc::run_append_text(&mut r, text);
            p.children.push(Node::Elem(r));
        }
        root.children.push(Node::Elem(p));
        vec![root.children.len() - 1]
    })?;
    Ok(PartPara {
        scope: scope.clone(),
        path,
    })
}

pub fn scope_add_table(
    core: &mut TplCore,
    scope: &Scope,
    rows: usize,
    cols: usize,
    width_emu: i64,
) -> Result<PartTable, String> {
    if rows == 0 || cols == 0 {
        return Err("rows and cols must be positive".to_string());
    }
    // EMU -> twips (1 twip = 635 EMU)
    let total_twips = (width_emu / 635).max(cols as i64);
    let col_twips = total_twips / cols as i64;
    let path = scope.edit(core, |root| {
        let mut tbl = Element::new("w:tbl");
        let mut grid = Element::new("w:tblGrid");
        for _ in 0..cols {
            let mut gc = Element::new("w:gridCol");
            gc.set_attr("w:w", &col_twips.to_string());
            grid.children.push(Node::Elem(gc));
        }
        tbl.children.push(Node::Elem(grid));
        for _ in 0..rows {
            let mut tr = Element::new("w:tr");
            for _ in 0..cols {
                let mut tc = Element::new("w:tc");
                let mut tcpr = Element::new("w:tcPr");
                let mut tcw = Element::new("w:tcW");
                tcw.set_attr("w:w", &col_twips.to_string());
                tcw.set_attr("w:type", "dxa");
                tcpr.children.push(Node::Elem(tcw));
                tc.children.push(Node::Elem(tcpr));
                tc.children.push(Node::Elem(Element::new("w:p")));
                tr.children.push(Node::Elem(tc));
            }
            tbl.children.push(Node::Elem(tr));
        }
        root.children.push(Node::Elem(tbl));
        vec![root.children.len() - 1]
    })?;
    Ok(PartTable {
        scope: scope.clone(),
        path,
    })
}

// ---------------------------------------------------------------- PyO3 wrappers

#[cfg(feature = "python")]
pub mod py {
    use super::*;
    use crate::docmodel::with_core;
    use crate::pyclasses::PyDocxTemplate;
    use pyo3::exceptions::{PyRuntimeError, PyValueError};
    use pyo3::prelude::*;

    fn py_err(e: String) -> PyErr {
        PyRuntimeError::new_err(e)
    }

#[pyclass(name = "PartParagraph", unsendable)]
pub struct PyPartParagraph {
    pub tpl: Py<PyDocxTemplate>,
    pub scope: Scope,
    pub path: Vec<usize>,
}

impl PyPartParagraph {
    fn handle(&self) -> PartPara {
        PartPara {
            scope: self.scope.clone(),
            path: self.path.clone(),
        }
    }
}

#[pymethods]
impl PyPartParagraph {
    #[getter]
    fn text(&self, py: Python<'_>) -> String {
        with_core(&self.tpl, py, |core| self.handle().text(core))
    }

    #[setter]
    fn set_text(&self, py: Python<'_>, v: String) -> PyResult<()> {
        with_core(&self.tpl, py, |core| self.handle().set_text(core, &v)).map_err(py_err)
    }

    #[getter]
    fn style(&self, py: Python<'_>) -> Option<String> {
        with_core(&self.tpl, py, |core| self.handle().style(core))
    }

    #[setter]
    fn set_style(&self, py: Python<'_>, v: String) -> PyResult<()> {
        with_core(&self.tpl, py, |core| self.handle().set_style(core, &v)).map_err(py_err)
    }

    #[getter]
    fn alignment(&self, py: Python<'_>) -> Option<i64> {
        with_core(&self.tpl, py, |core| self.handle().alignment(core))
    }

    #[setter]
    fn set_alignment(&self, py: Python<'_>, v: Option<i64>) -> PyResult<()> {
        with_core(&self.tpl, py, |core| self.handle().set_alignment(core, v))
            .map_err(PyValueError::new_err)
    }

    #[getter]
    fn runs(&self, py: Python<'_>) -> Vec<PyPartRun> {
        with_core(&self.tpl, py, |core| self.handle().runs(core))
            .into_iter()
            .map(|r| PyPartRun {
                tpl: self.tpl.clone_ref(py),
                scope: r.scope,
                path: r.path,
            })
            .collect()
    }

    #[pyo3(signature = (text=""))]
    fn add_run(&self, py: Python<'_>, text: &str) -> PyResult<PyPartRun> {
        let r = with_core(&self.tpl, py, |core| self.handle().add_run(core, text))
            .map_err(py_err)?;
        Ok(PyPartRun {
            tpl: self.tpl.clone_ref(py),
            scope: r.scope,
            path: r.path,
        })
    }

    fn clear(&self, py: Python<'_>) -> PyResult<()> {
        with_core(&self.tpl, py, |core| self.handle().clear(core)).map_err(py_err)
    }
}

#[pyclass(name = "PartRun", unsendable)]
pub struct PyPartRun {
    pub tpl: Py<PyDocxTemplate>,
    pub scope: Scope,
    pub path: Vec<usize>,
}

impl PyPartRun {
    fn handle(&self) -> PartRun {
        PartRun {
            scope: self.scope.clone(),
            path: self.path.clone(),
        }
    }
}

#[pymethods]
impl PyPartRun {
    #[getter]
    fn text(&self, py: Python<'_>) -> String {
        with_core(&self.tpl, py, |core| self.handle().text(core))
    }

    #[setter]
    fn set_text(&self, py: Python<'_>, v: String) -> PyResult<()> {
        with_core(&self.tpl, py, |core| self.handle().set_text(core, &v)).map_err(py_err)
    }

    #[getter]
    fn bold(&self, py: Python<'_>) -> Option<bool> {
        with_core(&self.tpl, py, |core| self.handle().tri_flag(core, "w:b"))
    }

    #[setter]
    fn set_bold(&self, py: Python<'_>, v: Option<bool>) -> PyResult<()> {
        with_core(&self.tpl, py, |core| self.handle().set_tri_flag(core, "w:b", v)).map_err(py_err)
    }

    #[getter]
    fn italic(&self, py: Python<'_>) -> Option<bool> {
        with_core(&self.tpl, py, |core| self.handle().tri_flag(core, "w:i"))
    }

    #[setter]
    fn set_italic(&self, py: Python<'_>, v: Option<bool>) -> PyResult<()> {
        with_core(&self.tpl, py, |core| self.handle().set_tri_flag(core, "w:i", v)).map_err(py_err)
    }

    #[getter]
    fn underline(&self, py: Python<'_>) -> Option<bool> {
        with_core(&self.tpl, py, |core| self.handle().tri_flag(core, "w:u"))
    }

    #[setter]
    fn set_underline(&self, py: Python<'_>, v: Option<bool>) -> PyResult<()> {
        with_core(&self.tpl, py, |core| self.handle().set_tri_flag(core, "w:u", v)).map_err(py_err)
    }

    /// Full python-docx Font facade over this run's w:rPr.
    #[getter]
    fn font(&self, py: Python<'_>) -> crate::docmodel_fmt::PyFont {
        crate::docmodel_fmt::PyFont {
            tpl: self.tpl.clone_ref(py),
            target: crate::docmodel_fmt::FontTarget::PartRun {
                part: self.scope.part.clone(),
                comment_id: self.scope.comment_id,
                path: self.path.clone(),
            },
        }
    }
}

#[pyclass(name = "PartTable", unsendable)]
pub struct PyPartTable {
    pub tpl: Py<PyDocxTemplate>,
    pub scope: Scope,
    pub path: Vec<usize>,
}

impl PyPartTable {
    fn handle(&self) -> PartTable {
        PartTable {
            scope: self.scope.clone(),
            path: self.path.clone(),
        }
    }
}

#[pymethods]
impl PyPartTable {
    #[getter]
    fn rows(&self, py: Python<'_>) -> Vec<PyPartRow> {
        with_core(&self.tpl, py, |core| self.handle().rows(core))
            .into_iter()
            .map(|r| PyPartRow {
                tpl: self.tpl.clone_ref(py),
                scope: r.scope,
                path: r.path,
            })
            .collect()
    }

    fn cell(&self, py: Python<'_>, row: usize, col: usize) -> PyResult<PyPartCell> {
        let c = with_core(&self.tpl, py, |core| self.handle().cell(core, row, col))
            .ok_or_else(|| PyValueError::new_err("cell out of range"))?;
        Ok(PyPartCell {
            tpl: self.tpl.clone_ref(py),
            scope: c.scope,
            path: c.path,
        })
    }

    fn add_row(&self, py: Python<'_>) -> PyResult<PyPartRow> {
        let r = with_core(&self.tpl, py, |core| self.handle().add_row(core))
            .map_err(py_err)?;
        Ok(PyPartRow {
            tpl: self.tpl.clone_ref(py),
            scope: r.scope,
            path: r.path,
        })
    }
}

#[pyclass(name = "PartRow", unsendable)]
pub struct PyPartRow {
    pub tpl: Py<PyDocxTemplate>,
    pub scope: Scope,
    pub path: Vec<usize>,
}

#[pymethods]
impl PyPartRow {
    #[getter]
    fn cells(&self, py: Python<'_>) -> Vec<PyPartCell> {
        let scope = self.scope.clone();
        with_core(&self.tpl, py, |core| {
            let row = PartRow {
                scope: scope.clone(),
                path: self.path.clone(),
            };
            row.cells(core)
        })
        .into_iter()
        .map(|c| PyPartCell {
            tpl: self.tpl.clone_ref(py),
            scope: c.scope,
            path: c.path,
        })
        .collect()
    }
}

#[pyclass(name = "PartCell", unsendable)]
pub struct PyPartCell {
    pub tpl: Py<PyDocxTemplate>,
    pub scope: Scope,
    pub path: Vec<usize>,
}

impl PyPartCell {
    fn handle(&self) -> PartCell {
        PartCell {
            scope: self.scope.clone(),
            path: self.path.clone(),
        }
    }
}

#[pymethods]
impl PyPartCell {
    #[getter]
    fn text(&self, py: Python<'_>) -> String {
        with_core(&self.tpl, py, |core| self.handle().text(core))
    }

    #[setter]
    fn set_text(&self, py: Python<'_>, v: String) -> PyResult<()> {
        with_core(&self.tpl, py, |core| self.handle().set_text(core, &v)).map_err(py_err)
    }

    #[getter]
    fn paragraphs(&self, py: Python<'_>) -> Vec<PyPartParagraph> {
        with_core(&self.tpl, py, |core| self.handle().paragraphs(core))
            .into_iter()
            .map(|p| PyPartParagraph {
                tpl: self.tpl.clone_ref(py),
                scope: p.scope,
                path: p.path,
            })
            .collect()
    }

    #[pyo3(signature = (text=""))]
    fn add_paragraph(&self, py: Python<'_>, text: &str) -> PyResult<PyPartParagraph> {
        let p = with_core(&self.tpl, py, |core| self.handle().add_paragraph(core, text))
            .map_err(py_err)?;
        Ok(PyPartParagraph {
            tpl: self.tpl.clone_ref(py),
            scope: p.scope,
            path: p.path,
        })
    }
}

/// Convert a scope block to its Python proxy (for iter_inner_content).
pub fn block_to_py(py: Python<'_>, tpl: &Py<PyDocxTemplate>, block: PartBlock) -> PyResult<Py<PyAny>> {
    match block {
        PartBlock::Para(p) => Py::new(
            py,
            PyPartParagraph {
                tpl: tpl.clone_ref(py),
                scope: p.scope,
                path: p.path,
            },
        )
        .map(|o| o.into_any()),
        PartBlock::Table(t) => Py::new(
            py,
            PyPartTable {
                tpl: tpl.clone_ref(py),
                scope: t.scope,
                path: t.path,
            },
        )
        .map(|o| o.into_any()),
    }
}

}
