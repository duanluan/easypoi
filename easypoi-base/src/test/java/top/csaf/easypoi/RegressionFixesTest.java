package top.csaf.easypoi;

import top.csaf.easypoi.cache.manager.POICacheManager;
import top.csaf.easypoi.csv.CsvImportUtil;
import top.csaf.easypoi.csv.entity.CsvImportParams;
import top.csaf.easypoi.entity.ImageEntity;
import top.csaf.easypoi.excel.ExcelExportUtil;
import top.csaf.easypoi.excel.ExcelImportUtil;
import top.csaf.easypoi.excel.ExcelXorHtmlUtil;
import top.csaf.easypoi.excel.annotation.Excel;
import top.csaf.easypoi.excel.entity.ExportParams;
import top.csaf.easypoi.excel.entity.ImportParams;
import top.csaf.easypoi.excel.entity.enmus.ExcelType;
import top.csaf.easypoi.excel.imports.ExcelImportService;
import top.csaf.easypoi.handler.inter.IExcelVerifyHandler;
import top.csaf.easypoi.excel.entity.result.ExcelVerifyHandlerResult;
import top.csaf.easypoi.util.PoiCssUtils;
import top.csaf.easypoi.util.PoiPublicUtil;
import top.csaf.easypoi.word.WordExportUtil;
import top.csaf.easypoi.word.entity.MyXWPFDocument;
import top.csaf.easypoi.word.entity.params.ExcelListEntity;
import top.csaf.easypoi.word.parse.excel.ExcelEntityParse;
import top.csaf.easypoi.word.parse.excel.ExcelMapParse;
import org.apache.poi.hssf.usermodel.HSSFPatriarch;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.CreationHelper;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.xwpf.model.XWPFHeaderFooterPolicy;
import org.apache.poi.xwpf.usermodel.XWPFHeader;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableCell;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.nio.charset.StandardCharsets;
import java.time.LocalDate;
import java.time.OffsetDateTime;
import java.time.ZoneOffset;
import java.time.ZonedDateTime;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;

import static org.junit.jupiter.api.Assertions.*;

class RegressionFixesTest {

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
    void excelToHtmlDoesNotMutateNumericCellsAndKeepsSingleRowColumns() throws Exception {
        Workbook workbook = new XSSFWorkbook();
        Row row = workbook.createSheet("sheet").createRow(0);
        Cell cell = row.createCell(0);
        cell.setCellValue(12.5D);

        String html = ExcelXorHtmlUtil.toTableHtml(workbook);

        assertEquals(CellType.NUMERIC, cell.getCellType());
        assertTrue(html.contains("12.5"));
        assertTrue(html.contains("<col"));
        workbook.close();
    }

    @Test
    void excelToHtmlHandlesDefaultXssfColors() throws Exception {
        Workbook workbook = new XSSFWorkbook();
        workbook.createSheet("sheet").createRow(0).createCell(0).setCellValue("ok");

        assertDoesNotThrow(() -> ExcelXorHtmlUtil.toTableHtml(workbook));
        workbook.close();
    }

    @Test
    void htmlInputStreamUsesUtf8() throws Exception {
        String html = "<table sheetName='中文'><tr><td>你好</td></tr></table>";
        Workbook workbook = ExcelXorHtmlUtil.htmlToExcel(
                new ByteArrayInputStream(html.getBytes(StandardCharsets.UTF_8)), ExcelType.XSSF);

        assertEquals("中文", workbook.getSheetAt(0).getSheetName());
        assertEquals("你好", workbook.getSheetAt(0).getRow(0).getCell(0).getStringCellValue());
        workbook.close();
    }

    @Test
    void cssColorParsingHandlesLongHexAndInvalidColors() {
        assertEquals("#ff0000", PoiCssUtils.processColor("#ff0000"));
        assertEquals("#abcdef", PoiCssUtils.processColor("#ABCDEF"));
        assertEquals("#aabbcc", PoiCssUtils.processColor("#ABC"));
        assertNull(PoiCssUtils.parseColor("transparent"));
    }

    @Test
    void exportParamsHeaderHeightUsesHeaderHeight() throws Exception {
        ExportParams params = new ExportParams("标题", "sheet", ExcelType.XSSF);
        params.setTitleHeight((short) 10);
        params.setHeaderHeight(20D);
        Workbook workbook = ExcelExportUtil.exportExcel(params, HeaderHeightRow.class,
                new ArrayList<>(List.of(new HeaderHeightRow("Alice"))));

        assertEquals(500, workbook.getSheetAt(0).getRow(0).getHeight());
        assertEquals(1000, workbook.getSheetAt(0).getRow(1).getHeight());
        workbook.close();
    }

    @Test
    void importsJavaTimeAndNumericFormattedDates() throws Exception {
        Workbook workbook = new XSSFWorkbook();
        org.apache.poi.ss.usermodel.Sheet sheet = workbook.createSheet("sheet");
        Row header = sheet.createRow(0);
        header.createCell(0).setCellValue("日期");
        header.createCell(1).setCellValue("偏移");
        header.createCell(2).setCellValue("时区");
        Row data = sheet.createRow(1);
        data.createCell(0).setCellValue(20240628);
        CreationHelper creationHelper = workbook.getCreationHelper();
        org.apache.poi.ss.usermodel.CellStyle dateStyle = workbook.createCellStyle();
        dateStyle.setDataFormat(creationHelper.createDataFormat().getFormat("yyyy-MM-dd HH:mm:ss"));
        Cell offset = data.createCell(1);
        offset.setCellValue(java.util.Date.from(java.time.Instant.parse("2024-06-28T10:15:30Z")));
        offset.setCellStyle(dateStyle);
        Cell zoned = data.createCell(2);
        zoned.setCellValue(java.util.Date.from(java.time.Instant.parse("2024-06-28T11:15:30Z")));
        zoned.setCellStyle(dateStyle);

        ImportParams params = new ImportParams();
        params.setHeadRows(1);
        List<JavaTimeRow> rows = ExcelImportUtil.importExcel(new ByteArrayInputStream(workbookBytes(workbook)), JavaTimeRow.class, params);

        assertEquals(LocalDate.of(2024, 6, 28), rows.get(0).getDate());
        assertEquals(ZoneOffset.UTC, rows.get(0).getOffset().getOffset());
        assertEquals("UTC", rows.get(0).getZoned().getZone().getId());
    }

    @Test
    void hssfPicturesReturnEmptyWhenSheetHasNoDrawing() {
        HSSFWorkbook workbook = new HSSFWorkbook();
        org.apache.poi.hssf.usermodel.HSSFSheet emptySheet = workbook.createSheet("empty");
        org.apache.poi.hssf.usermodel.HSSFSheet imageSheet = workbook.createSheet("image");
        int pictureIndex = workbook.addPicture(ONE_PIXEL_PNG, Workbook.PICTURE_TYPE_PNG);
        HSSFPatriarch patriarch = imageSheet.createDrawingPatriarch();
        patriarch.createPicture(workbook.getCreationHelper().createClientAnchor(), pictureIndex);

        assertTrue(PoiPublicUtil.getSheetPictrues03(emptySheet, workbook).isEmpty());
    }

    @Test
    void csvImportHandlesQuotedCommaEscapedQuoteAndTrailingEmptyColumn() {
        String csv = "姓名,描述,备注\n\"Alice\",\"hello,world\",\"a\"\"b\"\nBob,,\n";
        CsvImportParams params = new CsvImportParams();
        List<CsvRow> rows = CsvImportUtil.importCsv(new ByteArrayInputStream(csv.getBytes(StandardCharsets.UTF_8)), CsvRow.class, params);

        assertEquals(2, rows.size());
        assertEquals("hello,world", rows.get(0).getDesc());
        assertEquals("a\"b", rows.get(0).getRemark());
        assertNull(rows.get(1).getRemark());
    }

    @Test
    void csvImportSupportsEscapedSeparatorMark() {
        String csv = "姓名|描述|备注\nAlice|pipe|ok\n";
        CsvImportParams params = new CsvImportParams();
        params.setSpiltMark("\\|");

        List<CsvRow> rows = CsvImportUtil.importCsv(new ByteArrayInputStream(csv.getBytes(StandardCharsets.UTF_8)), CsvRow.class, params);

        assertEquals(1, rows.size());
        assertEquals("pipe", rows.get(0).getDesc());
        assertEquals("ok", rows.get(0).getRemark());
    }

    @Test
    void shortImageDataHasClearError() {
        IllegalArgumentException exception = assertThrows(IllegalArgumentException.class,
                () -> PoiPublicUtil.getFileExtendName(new byte[]{1, 2, 3}));
        assertTrue(exception.getMessage().contains("图片数据"));
    }

    @Test
    void wordEntityTableAllowsNullNestedCollection() throws Exception {
        MyXWPFDocument document = new MyXWPFDocument();
        XWPFTable table = document.createTable(2, 2);
        table.getRow(0).getCell(0).setText("姓名");
        table.getRow(0).getCell(1).setText("子项_值");
        XWPFTableRow templateRow = table.getRow(1);
        templateRow.getCell(0).removeParagraph(0);
        templateRow.getCell(0).addParagraph().createRun().setText("{{$fe: list t.name t.children_value}}");
        templateRow.getCell(1).removeParagraph(0);
        templateRow.getCell(1).addParagraph().createRun().setText("{{t.children_value}}");

        assertDoesNotThrow(() -> new ExcelEntityParse().parseNextRowAndAddRow(table, 1,
                new ExcelListEntity(List.of(new WordParent("parent", null)), WordParent.class)));
    }

    @Test
    void wordInlineIfKeepsContentWhenConditionIsTrue() throws Exception {
        MyXWPFDocument document = new MyXWPFDocument();
        document.createParagraph().createRun().setText("状态：{{!if:(show)}}已显示{{/if}}。");

        WordExportUtil.exportWord07(document, Map.of("show", true));

        assertEquals("状态：已显示。", document.getParagraphArray(0).getText());
    }

    @Test
    void wordInlineIfRemovesContentWhenConditionIsFalse() throws Exception {
        MyXWPFDocument document = new MyXWPFDocument();
        XWPFParagraph paragraph = document.createParagraph();
        paragraph.createRun().setText("状态：{{!if:(show)}}");
        paragraph.createRun().setText("已显示");
        paragraph.createRun().setText("{{/if}}。");

        WordExportUtil.exportWord07(document, Map.of("show", false));

        assertEquals("状态：。", document.getParagraphArray(0).getText());
    }

    @Test
    void wordInlineIfKeepsNestedPlaceholderReplacement() throws Exception {
        MyXWPFDocument document = new MyXWPFDocument();
        document.createParagraph().createRun().setText("姓名：{{!if:(show)}}{{name}}{{/if}}");

        WordExportUtil.exportWord07(document, Map.of("show", true, "name", "Alice"));

        assertEquals("姓名：Alice", document.getParagraphArray(0).getText());
    }

    @Test
    void wordInlineIfWorksInHeader() throws Exception {
        MyXWPFDocument document = new MyXWPFDocument();
        XWPFHeader header = document.createHeaderFooterPolicy().createHeader(XWPFHeaderFooterPolicy.DEFAULT);
        header.createParagraph().createRun().setText("页眉{{!if:(show)}}显示{{/if}}");

        WordExportUtil.exportWord07(document, Map.of("show", false));

        assertEquals("页眉", header.getParagraphArray(0).getText());
    }

    @Test
    void wordInlineIfPreservesUnrelatedRunStyles() throws Exception {
        MyXWPFDocument document = new MyXWPFDocument();
        XWPFParagraph paragraph = document.createParagraph();
        XWPFRun prefix = paragraph.createRun();
        prefix.setBold(true);
        prefix.setText("前");
        paragraph.createRun().setText("{{!if:(show)}}隐藏{{/if}}");
        XWPFRun suffix = paragraph.createRun();
        suffix.setItalic(true);
        suffix.setText("后");

        WordExportUtil.exportWord07(document, Map.of("show", false));

        assertEquals("前后", paragraph.getText());
        assertTrue(prefix.isBold());
        assertTrue(suffix.isItalic());
        assertEquals("后", suffix.getText(0));
    }

    @Test
    void wordInlineIfPreservesVisibleContentRunStyles() throws Exception {
        MyXWPFDocument document = new MyXWPFDocument();
        XWPFParagraph paragraph = document.createParagraph();
        paragraph.createRun().setText("{{!if:(show)}}");
        XWPFRun visible = paragraph.createRun();
        visible.setBold(true);
        visible.setText("显示");
        paragraph.createRun().setText("{{/if}}");

        WordExportUtil.exportWord07(document, Map.of("show", true));

        assertEquals("显示", paragraph.getText());
        assertTrue(visible.isBold());
        assertEquals("显示", visible.getText(0));
    }

    @Test
    void concurrentImportWithVerifyFallsBackToIteratorPath() throws Exception {
        Workbook workbook = new XSSFWorkbook();
        org.apache.poi.ss.usermodel.Sheet sheet = workbook.createSheet("sheet");
        sheet.createRow(0).createCell(0).setCellValue("姓名");
        for (int i = 1; i <= 5; i++) {
            sheet.createRow(i).createCell(0).setCellValue("name" + i);
        }
        ImportParams params = new ImportParams();
        params.setHeadRows(1);
        params.setConcurrentTask(true);
        params.setNeedVerify(true);
        params.setVerifyHandler((IExcelVerifyHandler<HeaderHeightRow>) obj -> new ExcelVerifyHandlerResult(false, "fail"));

        ExcelImportService service = new ExcelImportService();
        top.csaf.easypoi.excel.entity.result.ExcelImportResult<HeaderHeightRow> result = service.importExcelByIs(
                new ByteArrayInputStream(workbookBytes(workbook)), HeaderHeightRow.class, params, true);

        assertTrue(result.isVerifyFail());
        assertEquals(5, result.getFailList().size());
    }

    @Test
    void missingCachedFileThrowsClearException() {
        assertThrows(RuntimeException.class, () -> POICacheManager.getFile("/path/not-exists-easypoi-test.png"));
    }

    @Test
    void wordEntityTableDoesNotCreateExtraCells() throws Exception {
        MyXWPFDocument document = new MyXWPFDocument();
        XWPFTable table = document.createTable(2, 2);
        table.getRow(0).getCell(0).setText("姓名");
        table.getRow(0).getCell(1).setText("年龄");
        XWPFTableRow templateRow = table.getRow(1);
        templateRow.getCell(0).removeParagraph(0);
        templateRow.getCell(0).addParagraph().createRun().setText("{{$fe: list t.name t.age}}");
        templateRow.getCell(1).removeParagraph(0);
        templateRow.getCell(1).addParagraph().createRun().setText("{{t.age}}");

        new ExcelEntityParse().parseNextRowAndAddRow(table, 1,
                new ExcelListEntity(List.of(new WordPerson("Alice", 18)), WordPerson.class));

        XWPFTableRow dataRow = document.getTables().get(0).getRow(1);
        assertEquals(2, dataRow.getTableCells().size());
        assertEquals("Alice", dataRow.getCell(0).getText());
        assertEquals("18", dataRow.getCell(1).getText());
    }

    @Test
    void wordMapImageIsAddedToGeneratedCell() throws Exception {
        MyXWPFDocument document = new MyXWPFDocument();
        XWPFTable table = document.createTable(1, 2);
        XWPFTableRow templateRow = table.getRow(0);
        templateRow.getCell(0).removeParagraph(0);
        templateRow.getCell(0).addParagraph().createRun().setText("{{$fe: list t.name t.image}}");
        templateRow.getCell(1).removeParagraph(0);
        templateRow.getCell(1).addParagraph().createRun().setText("{{t.image}}");

        ExcelMapParse.parseNextRowAndAddRow(table, 0, List.of(Map.of(
                "name", "logo",
                "image", new ImageEntity(ONE_PIXEL_PNG, 10, 10)
        )));

        XWPFTableCell imageCell = document.getTables().get(0).getRow(0).getCell(1);
        assertTrue(imageCell.getParagraphs().stream()
                .flatMap(paragraph -> paragraph.getRuns().stream())
                .anyMatch(run -> run.getCTR().sizeOfDrawingArray() > 0));
    }

    private static byte[] workbookBytes(Workbook workbook) throws Exception {
        try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
            workbook.write(outputStream);
            workbook.close();
            return outputStream.toByteArray();
        }
    }

    public static class HeaderHeightRow {
        @Excel(name = "姓名")
        private String name;

        public HeaderHeightRow() {
        }

        public HeaderHeightRow(String name) {
            this.name = name;
        }

        public String getName() {
            return name;
        }

        public void setName(String name) {
            this.name = name;
        }
    }

    public static class JavaTimeRow {
        @Excel(name = "日期", importFormat = "yyyyMMdd", timezone = "UTC")
        private LocalDate date;
        @Excel(name = "偏移", importFormat = "yyyy-MM-dd HH:mm:ss", timezone = "UTC")
        private OffsetDateTime offset;
        @Excel(name = "时区", importFormat = "yyyy-MM-dd HH:mm:ss", timezone = "UTC")
        private ZonedDateTime zoned;

        public LocalDate getDate() {
            return date;
        }

        public void setDate(LocalDate date) {
            this.date = date;
        }

        public OffsetDateTime getOffset() {
            return offset;
        }

        public void setOffset(OffsetDateTime offset) {
            this.offset = offset;
        }

        public ZonedDateTime getZoned() {
            return zoned;
        }

        public void setZoned(ZonedDateTime zoned) {
            this.zoned = zoned;
        }
    }

    public static class CsvRow {
        @Excel(name = "姓名")
        private String name;
        @Excel(name = "描述")
        private String desc;
        @Excel(name = "备注")
        private String remark;

        public String getName() {
            return name;
        }

        public void setName(String name) {
            this.name = name;
        }

        public String getDesc() {
            return desc;
        }

        public void setDesc(String desc) {
            this.desc = desc;
        }

        public String getRemark() {
            return remark;
        }

        public void setRemark(String remark) {
            this.remark = remark;
        }
    }

    public static class WordChild {
        @Excel(name = "值")
        private String value;

        public String getValue() {
            return value;
        }
    }

    public static class WordParent {
        @Excel(name = "姓名")
        private String name;
        @Excel(name = "子项")
        private List<WordChild> children;

        public WordParent() {
        }

        public WordParent(String name, List<WordChild> children) {
            this.name = name;
            this.children = children;
        }

        public String getName() {
            return name;
        }

        public List<WordChild> getChildren() {
            return children;
        }
    }

    public static class WordPerson {
        @Excel(name = "姓名")
        private String name;
        @Excel(name = "年龄")
        private Integer age;

        public WordPerson() {
        }

        public WordPerson(String name, Integer age) {
            this.name = name;
            this.age = age;
        }

        public String getName() {
            return name;
        }

        public Integer getAge() {
            return age;
        }
    }
}
