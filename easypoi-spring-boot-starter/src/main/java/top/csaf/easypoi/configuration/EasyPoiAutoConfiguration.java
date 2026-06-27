package top.csaf.easypoi.configuration;

import org.springframework.boot.autoconfigure.condition.ConditionalOnMissingBean;
import org.springframework.boot.autoconfigure.condition.ConditionalOnProperty;
import org.springframework.boot.context.properties.EnableConfigurationProperties;
import org.springframework.context.annotation.Bean;
import org.springframework.context.annotation.ComponentScan;
import org.springframework.context.annotation.Configuration;
import org.springframework.web.servlet.view.BeanNameViewResolver;

/**
 * EasyPoi Spring Boot auto configuration.
 *
 * @author xfworld
 */
@Configuration
@EnableConfigurationProperties(EasyPoiProperties.class)
@ConditionalOnProperty(prefix = "easy.poi.base", name = "enable", matchIfMissing = true)
@ComponentScan(basePackages = {
        "top.csaf.easypoi.view",
        "top.csaf.easypoi.wps.controller"
})
public class EasyPoiAutoConfiguration {

    /**
     * Defines the view resolver priority. Lower order values have higher priority.
     *
     * @return bean name view resolver
     */
    @Bean
    @ConditionalOnMissingBean
    public BeanNameViewResolver beanNameViewResolver() {
        BeanNameViewResolver resolver = new BeanNameViewResolver();
        resolver.setOrder(10);
        return resolver;
    }
}
