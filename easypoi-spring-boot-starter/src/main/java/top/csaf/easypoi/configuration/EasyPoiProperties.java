package top.csaf.easypoi.configuration;

import lombok.Data;
import org.springframework.boot.context.properties.ConfigurationProperties;

/**
 * EasyPoi Spring Boot properties.
 *
 * @author xfworld
 */
@Data
@ConfigurationProperties(prefix = "easy.poi.base")
public class EasyPoiProperties {

    /**
     * Whether to enable EasyPoi auto configuration.
     */
    private boolean enable = true;

    /**
     * Development mode does not cache template files.
     */
    private boolean dev;
}
