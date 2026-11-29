//! Opaque native header/footer picture resources. Canvas interpretation is a
//! separate adapter; retaining these resources must not depend on rendering.
use serde::{Deserialize, Serialize};
use std::collections::BTreeSet;
use super::{invalid, budget, MAX_NATIVE_BYTES, REL_NAMESPACE, STRICT_REL_NAMESPACE};
use crate::{conditional_format_xml::Element, document_custom_xml as opc};

pub const VML_CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.vmlDrawing";
pub const DRAWING_CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.drawing+xml";
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct HeaderFooterImage {
    pub relationship_id: String, pub extension: String, pub content_type: String,
    pub data_base64: String, pub fingerprint: String,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub external_target: Option<String>,
}
impl HeaderFooterImage {
    pub fn bytes(&self) -> Result<Vec<u8>,String> {
        if self.external_target.is_some() { return Err(invalid("external header picture has no owned bytes")); }
        let bytes = opc::decode_resource(&self.data_base64)?;
        if crate::sheet_watermark::media_fingerprint(&bytes) != self.fingerprint { return Err(invalid("native header picture bytes changed")); } Ok(bytes)
    }
    fn validate(&self) -> Result<(),String> {
        if self.relationship_id.is_empty() || self.relationship_id.len() > 1024 || self.extension.is_empty() || self.extension.len() > 16 || !self.extension.bytes().all(|b| b.is_ascii_alphanumeric()) { return Err(invalid("invalid native header picture identity")); }
        if let Some(target) = &self.external_target {
            if target.is_empty() || target.len() > 16384 || target.chars().any(char::is_control) || !self.data_base64.is_empty() || !self.content_type.is_empty()
                || crate::sheet_watermark::media_fingerprint(target.as_bytes()) != self.fingerprint { return Err(invalid("invalid external header picture")); }
        } else {
            if !self.content_type.starts_with("image/") || self.content_type.len() > 256 || self.content_type.chars().any(char::is_control) { return Err(invalid("invalid native header picture MIME type")); }
            self.bytes()?;
        } Ok(())
    }
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct HeaderFooterDrawing { pub relationship_id: String, pub drawing_xml: String, pub images: Vec<HeaderFooterImage> }
impl HeaderFooterDrawing {
    pub fn is_drawingml(&self) -> Result<bool,String> {
        let tree = crate::chart_xml::parse(&self.drawing_xml)?;
        if tree.name == "xml" && tree.namespace.as_deref().is_none_or(str::is_empty) { Ok(false) }
        else if tree.name == "wsDr" && tree.namespace.as_deref() == Some(crate::sheet_watermark::DRAWING_NS) { Ok(true) }
        else { Err(invalid("invalid native header/footer drawing root")) }
    }
    pub fn validate(&self) -> Result<(),String> {
        budget(self,MAX_NATIVE_BYTES)?;
        if self.relationship_id.is_empty() || self.relationship_id.len() > 1024 || self.images.len() > 1024 { return Err(invalid("invalid native header drawing")); }
        self.is_drawingml()?;
        let tree = crate::chart_xml::parse(&self.drawing_xml)?;
        let mut ids = BTreeSet::new();
        for image in &self.images { image.validate()?; if !ids.insert(image.relationship_id.as_str()) { return Err(invalid("duplicate native header image relationship")); } }
        fn references(node: &crate::chart_xml::Node,ids: &BTreeSet<&str>) -> Result<(),String> {
            if let Some(source) = node.attribute_ns("","src") {
                let relationship = [REL_NAMESPACE,STRICT_REL_NAMESPACE].iter().any(|ns| ["id","embed","link"].iter().any(|key| node.attribute_ns(ns,key).is_some()))
                    || node.attribute_ns("urn:schemas-microsoft-com:office:office","relid").is_some();
                if !relationship && !source.is_empty() && !source.contains(":") && !source.starts_with('#') { return Err(invalid("relative VML image src requires a complete resource relationship adapter")); }
            }
            for namespace in [REL_NAMESPACE,STRICT_REL_NAMESPACE,"urn:schemas-microsoft-com:office:office"] {
                for name in if namespace == "urn:schemas-microsoft-com:office:office" {&["relid"][..]} else {&["id","embed","link"][..]} {
                    if node.attribute_ns(namespace,name).is_some_and(|id| !ids.contains(id)) { return Err(invalid("native header drawing has an unresolved image relationship")); }
                }
            }
            for child in &node.children { references(child,ids)?; } Ok(())
        }
        references(&tree,&ids)
    }
    pub fn fingerprint_node(&self) -> Result<Element,String> {
        self.validate()?;
        let mut node = Element::new(super::NAMESPACE,"headerFooterDrawing"); node.set_attr("relationshipId",&self.relationship_id);
        node.set_attr("drawing",crate::chart_xml::signature(&crate::chart_xml::parse(&self.drawing_xml)?));
        let mut images = self.images.iter().collect::<Vec<_>>(); images.sort_by(|a,b| a.relationship_id.cmp(&b.relationship_id));
        for image in images { let mut child = Element::new(super::NAMESPACE,"image"); child.set_attr("id",&image.relationship_id); child.set_attr("mime",&image.content_type); child.set_attr("fingerprint",&image.fingerprint); node.push(child); }
        Ok(node)
    }
}
