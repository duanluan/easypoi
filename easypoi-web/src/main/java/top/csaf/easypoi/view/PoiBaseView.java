/**
 * Copyright 2013-2015 JueYue (qrb.jueyue@gmail.com)
 *   
 *  Licensed under the Apache License, Version 2.0 (the "License");
 *  you may not use this file except in compliance with the License.
 *  You may obtain a copy of the License at
 *
 *     http://www.apache.org/licenses/LICENSE-2.0
 *
 *  Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */
package top.csaf.easypoi.view;

import java.util.Locale;
import java.util.Map;

import javax.servlet.http.HttpServletRequest;
import javax.servlet.http.HttpServletResponse;

import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.web.servlet.view.AbstractView;

import top.csaf.easypoi.entity.vo.BigExcelConstants;
import top.csaf.easypoi.entity.vo.MapExcelConstants;
import top.csaf.easypoi.entity.vo.MapExcelGraphConstants;
import top.csaf.easypoi.entity.vo.NormalExcelConstants;
import top.csaf.easypoi.entity.vo.TemplateExcelConstants;
import top.csaf.easypoi.entity.vo.TemplateWordConstants;

/**
 *  提供一些通用结构
 */
public abstract class PoiBaseView extends AbstractView {

    private static final Logger LOGGER = LoggerFactory.getLogger(PoiBaseView.class);

    protected static boolean isIE(HttpServletRequest request) {
        String userAgent = request.getHeader("USER-AGENT");
        if (userAgent == null) {
            return false;
        }
        String lowerUserAgent = userAgent.toLowerCase(Locale.ROOT);
        return lowerUserAgent.contains("msie")
                || lowerUserAgent.contains("rv:11.0")
                || lowerUserAgent.contains("edge");
    }

    public static void render(Map<String, Object> model, HttpServletRequest request,
                              HttpServletResponse response, String viewName) {
        PoiBaseView view = null;
        if (BigExcelConstants.EASYPOI_BIG_EXCEL_VIEW.equals(viewName)) {
            view = new EasypoiBigExcelExportView();
        } else if (MapExcelConstants.EASYPOI_MAP_EXCEL_VIEW.equals(viewName)) {
            view = new EasypoiMapExcelView();
        } else if (NormalExcelConstants.EASYPOI_EXCEL_VIEW.equals(viewName)) {
            view = new EasypoiSingleExcelView();
        } else if (TemplateExcelConstants.EASYPOI_TEMPLATE_EXCEL_VIEW.equals(viewName)) {
            view = new EasypoiTemplateExcelView();
        } else if (MapExcelGraphConstants.MAP_GRAPH_EXCEL_VIEW.equals(viewName)) {
            view = new MapGraphExcelView();
        } else if (TemplateWordConstants.EASYPOI_TEMPLATE_WORD_VIEW.equals(viewName)) {
            view = new EasypoiTemplateWordView();
        }
        if (view == null) {
            return;
        }
        try {
            view.renderMergedOutputModel(model, request, response);
        } catch (Exception e) {
            LOGGER.error(e.getMessage(), e);
        }
    }

}
