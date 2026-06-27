package top.csaf.easypoi.wps.controller;

import top.csaf.easypoi.wps.entity.WpsUserEntity;
import top.csaf.easypoi.wps.entity.resreq.WpsUserRequest;
import top.csaf.easypoi.wps.entity.resreq.WpsUserResponse;
import top.csaf.easypoi.wps.service.IEasyPoiWpsUserService;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestBody;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RestController;

import java.util.List;

/**
 * @author jueyue on 20-5-8.
 */
@RestController
@RequestMapping("easypoi/wps/v1/3rd/file")
public class EasyPoiUserController {

    private static final Logger LOGGER = LoggerFactory.getLogger(EasyPoiUserController.class);

    @Autowired(required = false)
    private IEasyPoiWpsUserService userService;

    /**
     * 获取用户信息
     */
    @PostMapping("info")
    public WpsUserResponse userInfo(@RequestBody WpsUserRequest list) {
        LOGGER.info("获取用户信息param:{}", list);
        WpsUserResponse response = new WpsUserResponse();
        if (list == null || list.getIds() == null) {
            return response;
        }
        List<String> ids = list.getIds();
        for (int i = 0; i < ids.size(); i++) {
            if (userService != null) {
                response.getUsers().add(userService.getUser(ids.get(i)));
            } else {
                response.getUsers().add(new WpsUserEntity());
            }
        }
        return response;
    }
}
