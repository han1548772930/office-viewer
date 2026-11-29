use super::{WorkbookInput, SheetInput, dimensions};
use crate::{ExportError, opc::Package};
use office_io_common::{conditional_format_xml, sheet_watermark::{self as contract, Watermark, WatermarkSource, WatermarkTile, WatermarkProjection}};

pub(super) struct PreparedWatermark { author: Watermark, tile: WatermarkTile, png_width: u32, png_height: u32, media_fingerprint: String, bytes: Option<Vec<u8>> }
pub(super) fn prepare(workbook: &mut WorkbookInput) -> Result<Option<PreparedWatermark>, ExportError> {
    let Some(author) = workbook.watermark.take() else {
        if workbook.office_sheet_watermark_tile.is_some() { return Err(ExportError::invalid("SHEET_WATERMARK_INVALID: orphan raster tile")); }
        return Ok(None);
    };
    author.validate().map_err(ExportError::invalid)?;
    let mut tile = workbook.office_sheet_watermark_tile.take().ok_or_else(|| ExportError::invalid("SHEET_WATERMARK_PREPARATION_REQUIRED: prepare the current Canvas watermark before XLSX export"))?;
    if tile.author_fingerprint != contract::author_fingerprint(&author).map_err(ExportError::invalid)? { return Err(ExportError::invalid("SHEET_WATERMARK_STALE_TILE: raster no longer belongs to the current author configuration")); }
    let png = tile.png().map_err(ExportError::invalid)?;
    let media_fingerprint = contract::media_fingerprint(&png.bytes);
    // Move the decoded bytes into the package once. The base64 scratch and
    // author model are never cloned for every worksheet projection.
    tile.source = String::new();
    Ok(Some(PreparedWatermark { author, tile, png_width: png.width, png_height: png.height, media_fingerprint, bytes: Some(png.bytes) }))
}
fn coordinate(pixels: f64) -> Result<i64, ExportError> {
    let value = pixels * 9525.0;
    if !value.is_finite() || value.abs() > 27_273_042_316_900.0 { return Err(ExportError::invalid("SHEET_WATERMARK_LIMIT: native drawing coordinate exceeds Office bounds")); }
    Ok(value.round() as i64)
}
impl PreparedWatermark {
    pub(super) fn write_media(&mut self, package: &mut Package) -> Result<(), ExportError> {
        let bytes = self.bytes.take().ok_or_else(|| ExportError::invalid("SHEET_WATERMARK_INVALID: raster media already consumed"))?;
        package.add_binary("xl/media/officeWatermark.png", "image/png", bytes)
    }
    pub(super) fn applies_to(&self, sheet: &SheetInput) -> bool {
        !sheet.metadata.as_ref().and_then(|metadata| metadata.get("formulaCalendarHelper")).is_some_and(|value| value.get("version").and_then(serde_json::Value::as_u64) == Some(1))
    }
    pub(super) fn anchor(&self, sheet: &SheetInput, office_sheet_id: u32, shape_id: u32) -> Result<(String, WatermarkProjection), ExportError> {
        let (x, y, width, height) = if self.tile.repeat {
            let mut rows = sheet.row_count.unwrap_or(1000).max(1); let mut columns = sheet.column_count.unwrap_or(20).max(1);
            for (key, cell) in &sheet.cells { let cell = super::cell_from_entry(key, cell).ok_or_else(|| ExportError::invalid("SHEET_WATERMARK_INVALID: cell has invalid extent"))?;
                rows = rows.max(cell.row.unwrap_or(0) + 1); columns = columns.max(cell.col.unwrap_or(0) + 1); }
            let (width, height) = dimensions::prepare(sheet)?.pixel_extent(sheet, rows, columns)?;
            (0.0, 0.0, width.max(1.0), height.max(1.0))
        } else { (self.tile.offset_x, self.tile.offset_y, self.tile.width, self.tile.height) };
        let (x, y, width, height) = (coordinate(x)?, coordinate(y)?, coordinate(width)?, coordinate(height)?);
        let fill = if self.tile.repeat {
            let sx = (self.tile.width / f64::from(self.png_width) * 100_000.0).round(); let sy = (self.tile.height / f64::from(self.png_height) * 100_000.0).round();
            if sx < 1.0 || sy < 1.0 || sx > 2_147_483_647.0 || sy > 2_147_483_647.0 { return Err(ExportError::invalid("SHEET_WATERMARK_LIMIT: raster scale exceeds DrawingML precision")); }
            format!("<a:tile tx=\"{}\" ty=\"{}\" sx=\"{}\" sy=\"{}\" flip=\"none\" algn=\"tl\"/>", coordinate(self.tile.offset_x)?, coordinate(self.tile.offset_y)?, sx as i64, sy as i64)
        } else { "<a:stretch><a:fillRect/></a:stretch>".into() };
        let anchor = format!("<xdr:absoluteAnchor xmlns:xdr=\"{}\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><xdr:pos x=\"{x}\" y=\"{y}\"/><xdr:ext cx=\"{width}\" cy=\"{height}\"/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"{shape_id}\" name=\"{}\"/><xdr:cNvSpPr><a:spLocks noSelect=\"1\" noMove=\"1\" noResize=\"1\"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{width}\" cy=\"{height}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:blipFill dpi=\"96\" rotWithShape=\"0\"><a:blip r:embed=\"rIdWatermarkTile\"/>{fill}</a:blipFill><a:ln><a:noFill/></a:ln></xdr:spPr></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>", contract::DRAWING_NS, contract::SHAPE_NAME);
        let node = conditional_format_xml::parse(&anchor).map_err(ExportError::invalid)?;
        Ok((anchor, WatermarkProjection { office_sheet_id, shape_id, fingerprint: node.fingerprint(), media_fingerprint: self.media_fingerprint.clone() }))
    }
    pub(super) fn finish(self, package: &mut Package, projections: Vec<WatermarkProjection>) -> Result<(), ExportError> {
        let source = WatermarkSource { version: 1, watermark: self.author, projections };
        package.add_xml(contract::PART_NAME, "application/xml", source.to_xml().map_err(ExportError::invalid)?)?;
        package.add_relationship(Some("xl/workbook.xml"), "rIdOfficeWatermark", contract::RELATIONSHIP, &format!("../{}", contract::PART_NAME), false)
    }
}
