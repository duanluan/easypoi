package top.csaf.easypoi.wps.controller;

import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.web.bind.annotation.*;

import top.csaf.easypoi.wps.service.IEasyPoiWpsConvertService;
/**
 * @author JueYue
 * @date 2021-06-21-6-1
 * @since 1.0
 */
@RestController
@RequestMapping("easypoi/wps/v1/file/convert")
public class EasyPoiConvertController {

    private static final Logger LOGGER = LoggerFactory.getLogger(EasyPoiConvertController.class);

    @Autowired(required = false)
    private IEasyPoiWpsConvertService convertService;

    @GetMapping("version/{version}")
    public byte[] fileVersion(@PathVariable("version") String version,
                              @RequestParam String taskId,
                              @RequestParam String srcUri,
                              @RequestParam String fileName,
                              @RequestParam String exportType) throws Exception {
        LOGGER.info("convert file version:{}, taskId:{}", version, taskId);
        IEasyPoiWpsConvertService service = getConvertService();
        boolean isOk = service.fileConvert(taskId,srcUri,fileName,exportType,null);
        int timeout = 0;
        byte[] bytes = null;
        while (isOk) {
            try {
                Thread.sleep(1000);
                bytes = service.getConvertFile(taskId);
            } catch (InterruptedException e) {
                Thread.currentThread().interrupt();
                throw e;
            } catch (Exception e) {
                LOGGER.warn("query converted file failed, taskId:{}", taskId, e);
            }
            if (bytes != null || timeout > 120) {
                isOk = false;
            }
            timeout ++;
        }
        return bytes;
    }

    private IEasyPoiWpsConvertService getConvertService() {
        if (convertService == null) {
            throw new IllegalStateException("IEasyPoiWpsConvertService bean is required for WPS convert endpoints");
        }
        return convertService;
    }
}
