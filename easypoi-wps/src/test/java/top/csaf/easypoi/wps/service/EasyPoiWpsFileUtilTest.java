package top.csaf.easypoi.wps.service;

import org.junit.jupiter.api.Test;

import static org.junit.jupiter.api.Assertions.assertEquals;

class EasyPoiWpsFileUtilTest {

    @Test
    void extractsFileTypeFromCommonPaths() {
        assertEquals("docx", EasyPoiWpsFileUtil.getFileTypeByName("report.docx"));
        assertEquals("xlsx", EasyPoiWpsFileUtil.getFileTypeByName("archive.final.xlsx"));
        assertEquals("PDF", EasyPoiWpsFileUtil.getFileTypeByPath("/tmp/report.PDF"));
        assertEquals("docx", EasyPoiWpsFileUtil.getFileTypeByPath("C:\\docs\\report.docx"));
        assertEquals("docx", EasyPoiWpsFileUtil.getFileTypeByPath("/tmp/report.docx?token=abc"));
        assertEquals("docx", EasyPoiWpsFileUtil.getFileTypeByPath("/tmp/report.docx#section"));
    }

    @Test
    void returnsEmptyTypeForNamesWithoutExtension() {
        assertEquals("", EasyPoiWpsFileUtil.getFileTypeByName("README"));
        assertEquals("", EasyPoiWpsFileUtil.getFileTypeByName("report."));
        assertEquals("", EasyPoiWpsFileUtil.getFileTypeByName(".gitignore"));
        assertEquals("", EasyPoiWpsFileUtil.getFileTypeByPath("/tmp/.env"));
        assertEquals("", EasyPoiWpsFileUtil.getFileTypeByPath(null));
    }
}
