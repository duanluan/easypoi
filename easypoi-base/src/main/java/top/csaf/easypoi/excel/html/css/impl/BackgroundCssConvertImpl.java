package top.csaf.easypoi.excel.html.css.impl;

import org.apache.commons.lang3.StringUtils;
import org.apache.poi.hssf.usermodel.HSSFCell;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.hssf.util.HSSFColor;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.FillPatternType;
import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFCellStyle;
import org.apache.poi.xssf.usermodel.XSSFColor;

import top.csaf.easypoi.excel.html.css.ICssConvertToExcel;
import top.csaf.easypoi.excel.html.css.ICssConvertToHtml;
import top.csaf.easypoi.excel.html.entity.style.CellStyleEntity;
import top.csaf.easypoi.util.PoiCssUtils;

public class BackgroundCssConvertImpl implements ICssConvertToExcel, ICssConvertToHtml {

    @Override
    public String convertToHtml(Cell cell, CellStyle cellStyle, CellStyleEntity style) {

        return null;
    }

    @Override
    public void convertToExcel(Cell cell, CellStyle cellStyle, CellStyleEntity style) {
        if (StringUtils.isEmpty(style.getBackground())) {
            return;
        }
        cellStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND); // 填充图案
        if (cell instanceof XSSFCell) {
            XSSFColor color = PoiCssUtils.parseColor(style.getBackground());
            if (color == null) {
                return;
            }
            ((XSSFCellStyle) cellStyle).setFillForegroundColor(color);
        } else if (cell instanceof HSSFCell) {
            HSSFColor color = PoiCssUtils.parseColor((HSSFWorkbook) cell.getRow().getSheet().getWorkbook(),
                    style.getBackground());
            if (color == null) {
                return;
            }
            cellStyle.setFillForegroundColor(color.getIndex());
        }
    }

}
