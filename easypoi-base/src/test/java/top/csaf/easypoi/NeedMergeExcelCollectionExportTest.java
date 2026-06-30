package top.csaf.easypoi;

import top.csaf.easypoi.excel.ExcelExportUtil;
import top.csaf.easypoi.excel.annotation.Excel;
import top.csaf.easypoi.excel.annotation.ExcelCollection;
import top.csaf.easypoi.excel.annotation.ExcelTarget;
import top.csaf.easypoi.excel.entity.ExportParams;
import top.csaf.easypoi.excel.entity.enmus.ExcelType;
import top.csaf.easypoi.util.PoiMergeCellUtil;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.util.ArrayList;
import java.util.List;

import static org.junit.jupiter.api.Assertions.assertEquals;

class NeedMergeExcelCollectionExportTest {

    @Test
    void exportWithNeedMergeAndCollectionCreatesAllMergedRowsForBothWorkbookTypes() throws Exception {
        for (ExcelType excelType : new ExcelType[] {ExcelType.XSSF, ExcelType.HSSF}) {
            try (Workbook workbook = ExcelExportUtil.exportExcel(
                    new ExportParams("课程信息", "sheet", excelType),
                    CourseEntity.class,
                    this.createCourses(20, 3))) {
                this.assertCourseWorkbook(workbook, 20, 3);
                this.assertCourseWorkbookAfterRoundTrip(workbook, 20, 3);
            }
        }
    }

    @Test
    void addMergedRegionUnsafeSkipsSingleCellAndRoundTripsForBothWorkbookTypes() throws Exception {
        for (ExcelType excelType : new ExcelType[] {ExcelType.XSSF, ExcelType.HSSF}) {
            try (Workbook workbook = this.createWorkbook(excelType)) {
                Sheet sheet = workbook.createSheet("sheet");
                sheet.createRow(0).createCell(0).setCellValue("标题");
                sheet.createRow(1).createCell(0).setCellValue("内容");

                PoiMergeCellUtil.addMergedRegionUnsafe(sheet, 0, 0, 0, 0);
                assertEquals(0, sheet.getNumMergedRegions());

                PoiMergeCellUtil.addMergedRegionUnsafe(sheet, 0, 1, 0, 0);
                assertEquals(1, sheet.getNumMergedRegions());
                assertEquals(new CellRangeAddress(0, 1, 0, 0), sheet.getMergedRegion(0));

                this.assertMergedRegionRoundTrip(workbook);
            }
        }
    }

    private void assertCourseWorkbook(Workbook workbook, int courseCount, int studentCount) {
        Sheet sheet = workbook.getSheetAt(0);
        List<CellRangeAddress> courseMergeRegions = this.findCourseMergeRegions(sheet);

        assertEquals(courseCount + 3L, sheet.getNumMergedRegions());
        assertEquals(courseCount, courseMergeRegions.size());
        assertEquals(studentCount, this.rowSpan(courseMergeRegions.get(0)));
        assertEquals(studentCount, this.rowSpan(courseMergeRegions.get(courseMergeRegions.size() - 1)));

        CellRangeAddress firstRegion = courseMergeRegions.get(0);
        CellRangeAddress lastRegion = courseMergeRegions.get(courseMergeRegions.size() - 1);

        assertEquals("课程-0", this.cellText(sheet, firstRegion.getFirstRow(), 0));
        assertEquals("学生-0-0", this.cellText(sheet, firstRegion.getFirstRow(), 1));
        assertEquals("80", this.cellText(sheet, firstRegion.getFirstRow(), 2));
        assertEquals("课程-" + (courseCount - 1), this.cellText(sheet, lastRegion.getFirstRow(), 0));
        assertEquals("学生-" + (courseCount - 1) + "-0", this.cellText(sheet, lastRegion.getFirstRow(), 1));
    }

    private void assertCourseWorkbookAfterRoundTrip(Workbook workbook, int courseCount, int studentCount) throws Exception {
        byte[] bytes = this.toBytes(workbook);
        try (Workbook reopened = WorkbookFactory.create(new ByteArrayInputStream(bytes))) {
            this.assertCourseWorkbook(reopened, courseCount, studentCount);
        }
    }

    private void assertMergedRegionRoundTrip(Workbook workbook) throws Exception {
        byte[] bytes = this.toBytes(workbook);
        try (Workbook reopened = WorkbookFactory.create(new ByteArrayInputStream(bytes))) {
            Sheet reopenedSheet = reopened.getSheetAt(0);
            assertEquals(1, reopenedSheet.getNumMergedRegions());
            assertEquals(new CellRangeAddress(0, 1, 0, 0), reopenedSheet.getMergedRegion(0));
            assertEquals("标题", this.cellText(reopenedSheet, 0, 0));
        }
    }

    private List<CellRangeAddress> findCourseMergeRegions(Sheet sheet) {
        List<CellRangeAddress> regions = new ArrayList<>();
        for (CellRangeAddress region : sheet.getMergedRegions()) {
            if (region.getFirstColumn() == 0
                    && region.getLastColumn() == 0
                    && region.getLastRow() > region.getFirstRow()
                    && region.getFirstRow() >= 3) {
                regions.add(region);
            }
        }
        regions.sort((left, right) -> Integer.compare(left.getFirstRow(), right.getFirstRow()));
        return regions;
    }

    private int rowSpan(CellRangeAddress region) {
        return region.getLastRow() - region.getFirstRow() + 1;
    }

    private String cellText(Sheet sheet, int rowIndex, int columnIndex) {
        return sheet.getRow(rowIndex).getCell(columnIndex).getStringCellValue();
    }

    private List<CourseEntity> createCourses(int courseCount, int studentCount) {
        List<CourseEntity> courses = new ArrayList<>();
        for (int i = 0; i < courseCount; i++) {
            List<StudentEntity> students = new ArrayList<>();
            for (int j = 0; j < studentCount; j++) {
                students.add(new StudentEntity("学生-" + i + "-" + j, 80 + j));
            }
            courses.add(new CourseEntity("课程-" + i, students));
        }
        return courses;
    }

    private byte[] toBytes(Workbook workbook) throws Exception {
        try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
            workbook.write(outputStream);
            return outputStream.toByteArray();
        }
    }

    private Workbook createWorkbook(ExcelType excelType) {
        if (excelType == ExcelType.HSSF) {
            return new HSSFWorkbook();
        }
        return new XSSFWorkbook();
    }

    @ExcelTarget("courseEntity")
    public static class CourseEntity {

        @Excel(name = "课程名称", orderNum = "1", needMerge = true)
        private String name;

        @ExcelCollection(name = "选课学生", orderNum = "2")
        private List<StudentEntity> students;

        public CourseEntity() {
        }

        public CourseEntity(String name, List<StudentEntity> students) {
            this.name = name;
            this.students = students;
        }

        public String getName() {
            return name;
        }

        public void setName(String name) {
            this.name = name;
        }

        public List<StudentEntity> getStudents() {
            return students;
        }

        public void setStudents(List<StudentEntity> students) {
            this.students = students;
        }
    }

    public static class StudentEntity {

        @Excel(name = "学生姓名", orderNum = "1")
        private String name;

        @Excel(name = "成绩", orderNum = "2")
        private Integer score;

        public StudentEntity() {
        }

        public StudentEntity(String name, Integer score) {
            this.name = name;
            this.score = score;
        }

        public String getName() {
            return name;
        }

        public void setName(String name) {
            this.name = name;
        }

        public Integer getScore() {
            return score;
        }

        public void setScore(Integer score) {
            this.score = score;
        }
    }
}
