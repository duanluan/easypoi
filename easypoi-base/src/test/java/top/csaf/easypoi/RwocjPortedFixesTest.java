package top.csaf.easypoi;

import top.csaf.easypoi.entity.BaseTypeConstants;
import top.csaf.easypoi.excel.ExcelExportUtil;
import top.csaf.easypoi.excel.ExcelImportUtil;
import top.csaf.easypoi.excel.annotation.Excel;
import top.csaf.easypoi.excel.entity.ExportParams;
import top.csaf.easypoi.excel.entity.ImportParams;
import top.csaf.easypoi.excel.entity.enmus.ExcelType;
import top.csaf.easypoi.excel.entity.params.ExcelExportEntity;
import org.apache.poi.ss.usermodel.ClientAnchor;
import org.apache.poi.ss.usermodel.Drawing;
import org.apache.poi.ss.usermodel.Picture;
import org.apache.poi.ss.usermodel.Shape;
import org.apache.poi.ss.usermodel.Workbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNotNull;
import static org.junit.jupiter.api.Assertions.assertTrue;

class RwocjPortedFixesTest {

    private static final byte[] ONE_PIXEL_PNG = {
            (byte) 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A,
            0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
            0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
            0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, (byte) 0xC4,
            (byte) 0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41,
            0x54, 0x78, (byte) 0x9C, 0x63, 0x00, 0x01, 0x00, 0x00,
            0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, (byte) 0xB4, 0x00,
            0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, (byte) 0xAE,
            0x42, 0x60, (byte) 0x82
    };

    @Test
    void imageExportAnchorsPictureToWholeCell() throws Exception {
        ExcelExportEntity name = new ExcelExportEntity("名称", "name");
        ExcelExportEntity image = new ExcelExportEntity("图片", "image");
        image.setType(BaseTypeConstants.IMAGE_TYPE);
        image.setExportImageType(2);

        ExportParams params = new ExportParams("图片", "sheet", ExcelType.XSSF);
        params.setCreateHeadRows(false);
        Workbook workbook = ExcelExportUtil.exportExcel(
                params,
                List.of(name, image),
                new ArrayList<>(List.of(Map.of("name", "logo", "image", ONE_PIXEL_PNG)))
        );

        Drawing<?> drawing = workbook.getSheetAt(0).getDrawingPatriarch();
        List<Picture> pictures = new ArrayList<>();
        for (Shape shape : drawing) {
            if (shape instanceof Picture) {
                pictures.add((Picture) shape);
            }
        }

        assertEquals(1, pictures.size());
        ClientAnchor anchor = pictures.get(0).getClientAnchor();
        assertEquals(1, anchor.getCol1());
        assertEquals(2, anchor.getCol2());
        assertEquals(0, anchor.getRow1());
        assertEquals(1, anchor.getRow2());
        workbook.close();
    }

    @Test
    void bigExcelExportServerAcceptsWildcardLists() throws Exception {
        ExportParams params = new ExportParams("字符串", "sheet", ExcelType.XSSF);
        Workbook workbook = ExcelExportUtil.exportBigExcel(
                params,
                List.of(new ExcelExportEntity("值", "value")),
                (queryParams, page) -> page == 1 ? List.of(Map.of("value", "ok")) : List.of(),
                null
        );

        assertEquals("ok", workbook.getSheetAt(0).getRow(2).getCell(0).toString());
        workbook.close();
    }

    @Test
    void normalImportStillReturnsRowsAfterInternalWorkbookCleanup() throws Exception {
        Workbook workbook = ExcelExportUtil.exportExcel(
                new ExportParams("人员", "sheet", ExcelType.XSSF),
                PersonRow.class,
                new ArrayList<>(List.of(new PersonRow("Alice")))
        );
        byte[] bytes = workbookBytes(workbook);

        ImportParams params = new ImportParams();
        params.setTitleRows(1);
        params.setHeadRows(1);
        List<PersonRow> rows = ExcelImportUtil.importExcel(new ByteArrayInputStream(bytes), PersonRow.class, params);

        assertEquals(1, rows.size());
        assertEquals("Alice", rows.get(0).getName());
    }

    @Test
    void detailedImportKeepsReturnedWorkbookUsable() throws Exception {
        Workbook workbook = ExcelExportUtil.exportExcel(
                new ExportParams("人员", "sheet", ExcelType.XSSF),
                PersonRow.class,
                new ArrayList<>(List.of(new PersonRow("Alice")))
        );
        byte[] bytes = workbookBytes(workbook);

        ImportParams params = new ImportParams();
        params.setTitleRows(1);
        params.setHeadRows(1);

        top.csaf.easypoi.excel.entity.result.ExcelImportResult<PersonRow> result =
                ExcelImportUtil.importExcelMore(new ByteArrayInputStream(bytes), PersonRow.class, params);

        assertEquals(1, result.getList().size());
        assertNotNull(result.getWorkbook());
        assertEquals(1, result.getWorkbook().getNumberOfSheets());
        result.getWorkbook().close();
    }

    private static byte[] workbookBytes(Workbook workbook) throws Exception {
        try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
            workbook.write(outputStream);
            workbook.close();
            return outputStream.toByteArray();
        }
    }

    public static class PersonRow {
        @Excel(name = "姓名")
        private String name;

        public PersonRow() {
        }

        public PersonRow(String rowName) {
            name = rowName;
        }

        public String getName() {
            return name;
        }

        public void setName(String rowName) {
            name = rowName;
        }
    }
}
