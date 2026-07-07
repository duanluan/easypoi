package top.csaf.easypoi;

import top.csaf.easypoi.entity.BaseTypeConstants;
import top.csaf.easypoi.csv.CsvImportUtil;
import top.csaf.easypoi.csv.entity.CsvImportParams;
import top.csaf.easypoi.excel.ExcelExportUtil;
import top.csaf.easypoi.excel.ExcelImportUtil;
import top.csaf.easypoi.excel.annotation.Excel;
import top.csaf.easypoi.excel.entity.ExportParams;
import top.csaf.easypoi.excel.entity.ImportParams;
import top.csaf.easypoi.excel.entity.enmus.ExcelType;
import top.csaf.easypoi.excel.entity.params.ExcelExportEntity;
import top.csaf.easypoi.handler.inter.IExcelDataHandler;
import top.csaf.easypoi.handler.inter.IReadHandler;
import top.csaf.easypoi.handler.inter.IPoiFileHandler;
import org.apache.poi.ss.usermodel.ClientAnchor;
import org.apache.poi.ss.usermodel.CreationHelper;
import org.apache.poi.ss.usermodel.Drawing;
import org.apache.poi.ss.usermodel.Hyperlink;
import org.apache.poi.ss.usermodel.Picture;
import org.apache.poi.ss.usermodel.Shape;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.Date;
import java.util.List;
import java.util.Map;
import java.util.concurrent.atomic.AtomicReference;

import static org.junit.jupiter.api.Assertions.assertArrayEquals;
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

    @Test
    void importSkipsConfiguredStartRowsBeforeReadingData() throws Exception {
        Workbook workbook = this.createCaseWorkbookWithStartRows(3);
        byte[] bytes = this.workbookBytes(workbook);

        ImportParams params = new ImportParams();
        params.setTitleRows(0);
        params.setHeadRows(1);
        params.setStartRows(3);

        List<CaseRow> rows = ExcelImportUtil.importExcel(new ByteArrayInputStream(bytes), CaseRow.class, params);

        assertEquals(1, rows.size());
        assertEquals("ICBAHV", rows.get(0).getIssueId());
        assertEquals("已修复", rows.get(0).getStatus());
    }

    @Test
    void importReturnsEmptyWhenConfiguredStartRowsExceedAvailableRows() throws Exception {
        Workbook workbook = this.createCaseWorkbookWithStartRows(1);
        byte[] bytes = this.workbookBytes(workbook);

        ImportParams params = new ImportParams();
        params.setTitleRows(0);
        params.setHeadRows(1);
        params.setStartRows(10);

        List<CaseRow> rows = ExcelImportUtil.importExcel(new ByteArrayInputStream(bytes), CaseRow.class, params);

        assertEquals(0, rows.size());
    }

    @Test
    void importExcelAnnotatedListFieldAsPlainCellValue() throws Exception {
        Workbook workbook = this.createTaggedCaseWorkbook();
        byte[] bytes = this.workbookBytes(workbook);

        ImportParams params = new ImportParams();
        params.setTitleRows(0);
        params.setHeadRows(1);

        List<TaggedCaseRow> rows = ExcelImportUtil.importExcel(new ByteArrayInputStream(bytes), TaggedCaseRow.class, params);

        assertEquals(1, rows.size());
        assertEquals(List.of("接口", "回归"), rows.get(0).getTags());
    }

    @Test
    void importExcelAnnotatedListFieldBySax() throws Exception {
        Workbook workbook = this.createTaggedCaseWorkbook();
        byte[] bytes = this.workbookBytes(workbook);

        ImportParams params = new ImportParams();
        params.setTitleRows(0);
        params.setHeadRows(1);
        List<TaggedCaseRow> rows = new ArrayList<>();

        ExcelImportUtil.importExcelBySax(new ByteArrayInputStream(bytes), TaggedCaseRow.class, params,
                new IReadHandler<TaggedCaseRow>() {
                    @Override
                    public void handler(TaggedCaseRow row) {
                        rows.add(row);
                    }

                    @Override
                    public void doAfterAll() {
                    }
                });

        assertEquals(1, rows.size());
        assertEquals(List.of("接口", "回归"), rows.get(0).getTags());
    }

    @Test
    void importExcelAnnotatedIntegerListField() throws Exception {
        Workbook workbook = this.createNumberedCaseWorkbook();
        byte[] bytes = this.workbookBytes(workbook);

        ImportParams params = new ImportParams();
        params.setTitleRows(0);
        params.setHeadRows(1);

        List<NumberedCaseRow> rows = ExcelImportUtil.importExcel(new ByteArrayInputStream(bytes), NumberedCaseRow.class, params);

        assertEquals(1, rows.size());
        assertEquals(List.of(1, 2, 3), rows.get(0).getNumbers());
    }

    @Test
    void importExcelAnnotatedObjectListFieldAsStringValues() throws Exception {
        Workbook workbook = this.createObjectListCaseWorkbook();
        byte[] bytes = this.workbookBytes(workbook);

        ImportParams params = new ImportParams();
        params.setTitleRows(0);
        params.setHeadRows(1);

        List<ObjectListCaseRow> rows = ExcelImportUtil.importExcel(new ByteArrayInputStream(bytes), ObjectListCaseRow.class, params);

        assertEquals(1, rows.size());
        assertEquals(List.of("接口", "回归"), rows.get(0).getTags());
    }

    @Test
    void importExcelAnnotatedDateListField() throws Exception {
        Workbook workbook = this.createDateListCaseWorkbook();
        byte[] bytes = this.workbookBytes(workbook);

        ImportParams params = new ImportParams();
        params.setTitleRows(0);
        params.setHeadRows(1);

        List<DateListCaseRow> rows = ExcelImportUtil.importExcel(new ByteArrayInputStream(bytes), DateListCaseRow.class, params);

        assertEquals(1, rows.size());
        assertEquals(2, rows.get(0).getDates().size());
    }

    @Test
    void importXlsxPictureFromImageCell() throws Exception {
        Workbook workbook = this.createImageImportWorkbook(false);
        byte[] bytes = this.workbookBytes(workbook);

        ImportParams params = new ImportParams();
        params.setTitleRows(0);
        params.setHeadRows(1);
        AtomicReference<byte[]> importedImage = new AtomicReference<>();
        params.setPoiFileHandler(new IPoiFileHandler() {
            @Override
            public String saveImgFile(String fileName, byte[] data, Object object) {
                importedImage.set(data);
                return fileName;
            }
        });

        List<ImageImportRow> rows = ExcelImportUtil.importExcel(
                new ByteArrayInputStream(bytes), ImageImportRow.class, params);

        assertEquals(1, rows.size());
        assertArrayEquals(ONE_PIXEL_PNG, importedImage.get());
        assertNotNull(rows.get(0).getImage());
    }

    @Test
    void importXlsxPictureFromConfiguredSecondSheet() throws Exception {
        Workbook workbook = this.createImageImportWorkbook(true);
        byte[] bytes = this.workbookBytes(workbook);

        ImportParams params = new ImportParams();
        params.setTitleRows(0);
        params.setHeadRows(1);
        params.setStartSheetIndex(1);
        AtomicReference<byte[]> importedImage = new AtomicReference<>();
        params.setPoiFileHandler(new IPoiFileHandler() {
            @Override
            public String saveImgFile(String fileName, byte[] data, Object object) {
                importedImage.set(data);
                return fileName;
            }
        });

        List<ImageImportRow> rows = ExcelImportUtil.importExcel(
                new ByteArrayInputStream(bytes), ImageImportRow.class, params);

        assertEquals(1, rows.size());
        assertArrayEquals(ONE_PIXEL_PNG, importedImage.get());
        assertNotNull(rows.get(0).getImage());
    }

    @Test
    void importExcelAnnotatedListFieldKeepsDataHandlerListValue() throws Exception {
        Workbook workbook = this.createTaggedCaseWorkbook();
        byte[] bytes = this.workbookBytes(workbook);

        ImportParams params = new ImportParams();
        params.setTitleRows(0);
        params.setHeadRows(1);
        params.setDataHandler(new TagListImportHandler());

        List<TaggedCaseRow> rows = ExcelImportUtil.importExcel(new ByteArrayInputStream(bytes), TaggedCaseRow.class, params);

        assertEquals(1, rows.size());
        assertEquals(List.of("handler", "value"), rows.get(0).getTags());
    }

    @Test
    void importCsvAnnotatedListFieldAsPlainCellValue() {
        String csv = "标签\n\"接口,回归\"\n";
        CsvImportParams params = new CsvImportParams();

        List<TaggedCaseRow> rows = CsvImportUtil.importCsv(new ByteArrayInputStream(csv.getBytes(StandardCharsets.UTF_8)), TaggedCaseRow.class, params);

        assertEquals(1, rows.size());
        assertEquals(List.of("接口", "回归"), rows.get(0).getTags());
    }

    private static Workbook createCaseWorkbookWithStartRows(int startRows) {
        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("sheet");
        sheet.createRow(0).createCell(0).setCellValue("问题编号");
        sheet.getRow(0).createCell(1).setCellValue("处理结果");
        for (int i = 0; i < startRows; i++) {
            sheet.createRow(i + 1).createCell(0).setCellValue("跳过行-" + i);
        }
        int dataRowIndex = startRows + 1;
        sheet.createRow(dataRowIndex).createCell(0).setCellValue("ICBAHV");
        sheet.getRow(dataRowIndex).createCell(1).setCellValue("已修复");
        return workbook;
    }

    private static Workbook createTaggedCaseWorkbook() {
        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("sheet");
        sheet.createRow(0).createCell(0).setCellValue("标签");
        sheet.createRow(1).createCell(0).setCellValue("接口,回归");
        return workbook;
    }

    private static Workbook createNumberedCaseWorkbook() {
        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("sheet");
        sheet.createRow(0).createCell(0).setCellValue("编号");
        sheet.createRow(1).createCell(0).setCellValue("1,2,3");
        return workbook;
    }

    private static Workbook createObjectListCaseWorkbook() {
        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("sheet");
        sheet.createRow(0).createCell(0).setCellValue("标签");
        sheet.createRow(1).createCell(0).setCellValue("接口,回归");
        return workbook;
    }

    private static Workbook createDateListCaseWorkbook() {
        Workbook workbook = new XSSFWorkbook();
        Sheet sheet = workbook.createSheet("sheet");
        sheet.createRow(0).createCell(0).setCellValue("日期");
        sheet.createRow(1).createCell(0).setCellValue("2026-07-01,2026-07-02");
        return workbook;
    }

    private static Workbook createImageImportWorkbook(boolean createLeadingSheet) {
        Workbook workbook = new XSSFWorkbook();
        if (createLeadingSheet) {
            workbook.createSheet("empty");
        }
        Sheet sheet = workbook.createSheet("sheet");
        sheet.createRow(0).createCell(0).setCellValue("名称");
        sheet.getRow(0).createCell(1).setCellValue("图片");
        sheet.createRow(1).createCell(0).setCellValue("测试图片");

        int pictureIndex = workbook.addPicture(ONE_PIXEL_PNG, Workbook.PICTURE_TYPE_PNG);
        CreationHelper helper = workbook.getCreationHelper();
        ClientAnchor anchor = helper.createClientAnchor();
        anchor.setRow1(1);
        anchor.setCol1(1);
        anchor.setRow2(2);
        anchor.setCol2(2);
        Drawing<?> drawing = sheet.createDrawingPatriarch();
        drawing.createPicture(anchor, pictureIndex);
        return workbook;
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

    public static class CaseRow {
        @Excel(name = "问题编号")
        private String issueId;

        @Excel(name = "处理结果")
        private String status;

        public CaseRow() {
        }

        public CaseRow(String rowIssueId, String rowStatus) {
            issueId = rowIssueId;
            status = rowStatus;
        }

        public String getIssueId() {
            return issueId;
        }

        public void setIssueId(String rowIssueId) {
            issueId = rowIssueId;
        }

        public String getStatus() {
            return status;
        }

        public void setStatus(String rowStatus) {
            status = rowStatus;
        }
    }

    public static class TaggedCaseRow {
        @Excel(name = "标签", needMerge = true)
        private List<String> tags = new ArrayList<>();

        public List<String> getTags() {
            return tags;
        }

        public void setTags(List<String> tagValues) {
            tags = tagValues;
        }
    }

    public static class NumberedCaseRow {
        @Excel(name = "编号", needMerge = true)
        private List<Integer> numbers = new ArrayList<>();

        public List<Integer> getNumbers() {
            return numbers;
        }

        public void setNumbers(List<Integer> numberValues) {
            numbers = numberValues;
        }
    }

    public static class ObjectListCaseRow {
        @Excel(name = "标签", needMerge = true)
        private List<Object> tags = new ArrayList<>();

        public List<Object> getTags() {
            return tags;
        }

        public void setTags(List<Object> tagValues) {
            tags = tagValues;
        }
    }

    public static class DateListCaseRow {
        @Excel(name = "日期", format = "yyyy-MM-dd", needMerge = true)
        private List<Date> dates = new ArrayList<>();

        public List<Date> getDates() {
            return dates;
        }

        public void setDates(List<Date> dateValues) {
            dates = dateValues;
        }
    }

    public static class ImageImportRow {
        @Excel(name = "名称")
        private String name;

        @Excel(name = "图片", type = 2)
        private String image;

        public String getName() {
            return name;
        }

        public void setName(String rowName) {
            name = rowName;
        }

        public String getImage() {
            return image;
        }

        public void setImage(String rowImage) {
            image = rowImage;
        }
    }

    public static class TagListImportHandler implements IExcelDataHandler<TaggedCaseRow> {

        @Override
        public String[] getNeedHandlerFields() {
            return new String[]{"标签"};
        }

        @Override
        public Object exportHandler(TaggedCaseRow obj, String name, Object value) {
            return value;
        }

        @Override
        public Object importHandler(TaggedCaseRow obj, String name, Object value) {
            return List.of("handler", "value");
        }

        @Override
        public void setNeedHandlerFields(String[] fields) {
        }

        @Override
        public void setMapValue(Map<String, Object> map, String originKey, Object value) {
            map.put(originKey, value);
        }

        @Override
        public Hyperlink getHyperlink(CreationHelper creationHelper, TaggedCaseRow obj, String name, Object value) {
            return null;
        }
    }
}
