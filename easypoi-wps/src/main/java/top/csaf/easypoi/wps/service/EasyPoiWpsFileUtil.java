package top.csaf.easypoi.wps.service;

/**
 * @author jueyue on 20-5-8.
 */
public class EasyPoiWpsFileUtil {

    private static String[] OFFICE = {"word", "excel", "ppt"};

    private static String[] EXCEL_EXTS = {"et", "xls", "xlt", "xlsx", "xlsm", "xltx", "xltm", "csv"};

    private static String[] WORD_EXTS = {"doc", "docx", "txt", "dot", "wps", "wpt", "dotx", "docm", "dotm"};

    private static String[] PPT_EXTS = {"ppt", "pptx", "pptm", "pptm", "ppsm", "pps", "potx", "potm", "dpt", "dps"};

    private static String[] PDF_EXTS = {"pdf"};

    public static String getFileTypeCode(String fileType) {
        for (String et : EXCEL_EXTS) {
            if (et.equalsIgnoreCase(fileType)) {
                return "s";
            }
        }
        for (String et : WORD_EXTS) {
            if (et.equalsIgnoreCase(fileType)) {
                return "w";
            }
        }
        for (String et : PPT_EXTS) {
            if (et.equalsIgnoreCase(fileType)) {
                return "p";
            }
        }
        for (String et : PDF_EXTS) {
            if (et.equalsIgnoreCase(fileType)) {
                return "f";
            }
        }
        return null;
    }

    public static boolean checkCode(String fileType) {
        for (String et : OFFICE) {
            if (et.equalsIgnoreCase(fileType)) {
                return true;
            }
        }
        return false;
    }

    public static String getTypeCode(String fileType) {
        if ("word".equalsIgnoreCase(fileType)) {
            return "w";
        }
        if ("excel".equalsIgnoreCase(fileType)) {
            return "s";
        }
        if ("ppt".equalsIgnoreCase(fileType)) {
            return "p";
        }
        return null;
    }

    public static String getFileName(String filePath) {
        if (filePath == null) {
            return "";
        }
        int queryIndex = filePath.indexOf('?');
        if (queryIndex >= 0) {
            filePath = filePath.substring(0, queryIndex);
        }
        int fragmentIndex = filePath.indexOf('#');
        if (fragmentIndex >= 0) {
            filePath = filePath.substring(0, fragmentIndex);
        }
        int slashIndex = Math.max(filePath.lastIndexOf('/'), filePath.lastIndexOf('\\'));
        return slashIndex >= 0 ? filePath.substring(slashIndex + 1) : filePath;
    }

    public static String getFileTypeByPath(String filePath) {
        return getFileTypeByName(getFileName(filePath));
    }

    public static String getFileTypeByName(String fileName) {
        if (fileName == null || fileName.isEmpty()) {
            return "";
        }
        int dotIndex = fileName.lastIndexOf('.');
        if (dotIndex <= 0 || dotIndex == fileName.length() - 1) {
            return "";
        }
        return fileName.substring(dotIndex + 1);
    }
}
