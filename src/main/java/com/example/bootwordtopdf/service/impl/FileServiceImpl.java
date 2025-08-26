package com.example.bootwordtopdf.service.impl;

import com.example.bootwordtopdf.service.FileService;
import jakarta.servlet.http.HttpServletResponse;
import org.docx4j.Docx4J;
import org.docx4j.fonts.IdentityPlusMapper;
import org.docx4j.fonts.Mapper;
import org.docx4j.fonts.PhysicalFont;
import org.docx4j.fonts.PhysicalFonts;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.openpackaging.parts.WordprocessingML.MainDocumentPart;
import org.springframework.core.io.ClassPathResource;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.stereotype.Service;

import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

@Service
public class FileServiceImpl implements FileService {

    private final static String WORD_PATH = "/template/ad_hoc_approval_letter_v0.2.docx";


    @Override
    public void downloadPdf(HttpServletResponse response) {
        Map<String, String> dataMap = this.prepareData();

        try {
            // 读取类路径下的模板
            ClassPathResource resource = new ClassPathResource(WORD_PATH);
            WordprocessingMLPackage wordMLPackage = WordprocessingMLPackage.load(resource.getFile());
            MainDocumentPart mainDocumentPart = wordMLPackage.getMainDocumentPart();

            // 替换占位符 ${xxx}
            mainDocumentPart.variableReplace(dataMap);

            // 设置字体映射（关键：解决中文和缺失字形问题）
            wordMLPackage.setFontMapper(this.getFontMapper());

            // 配置响应
            response.setCharacterEncoding(StandardCharsets.UTF_8.toString());
            response.setContentType(MediaType.APPLICATION_OCTET_STREAM_VALUE);
            response.setHeader(HttpHeaders.CONTENT_DISPOSITION,
                    "attachment; filename=" + new String("demo.pdf".getBytes(StandardCharsets.UTF_8), "ISO8859-1"));

            try (var outputStream = response.getOutputStream()) {
                Docx4J.toPDF(wordMLPackage, outputStream);
            }
        } catch (Exception e) {
            throw new RuntimeException("生成PDF失败", e);
        }

    }

    private Mapper getFontMapper() {
        IdentityPlusMapper fontMapper = new IdentityPlusMapper();
        // 1. 定义完整的字体映射表：覆盖西文字体+中文字体+粗体场景
        // key：docx模板中使用的字体名（含变体）；value：系统中存在的物理字体名
        Map<String, String> fontMappings = new HashMap<>();

        // -------------------------- 关键：处理TimesNewRoman全家族 --------------------------
        fontMappings.put("TimesNewRomanPSMT", "SimSun");          // 常规体
        fontMappings.put("TimesNewRomanPS-BoldMT", "SimHei");     // 粗体→用黑体（SimHei是天然粗体，解决700字重问题）
        fontMappings.put("TimesNewRomanPS-ItalicMT", "SimSun");   // 斜体
        fontMappings.put("TimesNewRomanPS-BoldItalicMT", "SimHei");// 粗斜体→用黑体
        fontMappings.put("Times New Roman", "SimSun");            // 兼容模板中可能的“空格”写法

        // -------------------------- 处理特殊符号字体 --------------------------
        fontMappings.put("Symbol", "SimSun");                     // Symbol符号字体→用宋体替代
        fontMappings.put("ZapfDingbats", "SimSun");               // 特殊符号字体→用宋体替代

        // -------------------------- 原有中文字体映射（保留并补充） --------------------------
        fontMappings.put("隶书", "LiSu");
        fontMappings.put("宋体", "SimSun");
        fontMappings.put("微软雅黑", "Microsoft Yahei");
        fontMappings.put("黑体", "SimHei");
        fontMappings.put("楷体", "KaiTi");
        fontMappings.put("新宋体", "NSimSun");
        fontMappings.put("仿宋_GB2312", "FangSong_GB2312");
        fontMappings.put("宋体扩展", "simsun-extB");

        // -------------------------- 执行映射+容错处理 --------------------------
        fontMappings.forEach((docxFont, physicalFontName) -> {
            try {
                // 优先获取指定字体
                PhysicalFont physicalFont = PhysicalFonts.get(physicalFontName);
                if (physicalFont == null) {
                    //  fallback1：若指定字体不存在，用黑体（SimHei）替代（粗体兼容更好）
                    physicalFont = PhysicalFonts.get("SimHei");
                    System.err.println("警告：字体" + physicalFontName + "不存在，用SimHei替代");
                }
                // 关键：绑定字体+字重（解决700粗体问题）
                fontMapper.put(docxFont, physicalFont);
                // 额外处理字重映射：将“字体名+字重”也绑定（覆盖FOP的字重检测）
                fontMapper.put(docxFont + ",normal,700", physicalFont); // 粗体字重700
                fontMapper.put(docxFont + ",normal,400", physicalFont); // 常规字重400
            } catch (Exception e) {
                System.err.println("字体映射失败：" + docxFont + "→" + physicalFontName + "，原因：" + e.getMessage());
            }
        });

        // -------------------------- 特殊处理：修复宋体集合字体 --------------------------
        // SimSun通常是.ttc集合文件（含SimSun和NSimSun），强制指定集合中的字体
        PhysicalFont simSunCollection = PhysicalFonts.get("SimSun");
        if (simSunCollection != null) {
            PhysicalFonts.put("SimSun,normal,700", simSunCollection); // 强制SimSun粗体映射到集合中的字体
            PhysicalFonts.put("PMingLiU", simSunCollection);
            PhysicalFonts.put("新細明體", simSunCollection);
        }

        return fontMapper;
    }

    private Map<String, String> prepareData() {
        Map<String, String> map = new HashMap<>();
        // 模拟数据（保持不变）
        map.put("quotaResNo", "QR-2024-0056");
        map.put("applicantNameCH", "陈明亮");
        map.put("applicantNameEN", "Chen Mingliang");
        map.put("appRef", "APP-2024-1001");
        map.put("registrationMark", "HK-1234");
        map.put("permitStartDateUS", "2024-05-01");
        map.put("permitEndDateUS", "2024-05-10");
        map.put("permitStartDateCH", "2024年5月1日");
        map.put("permitEndDateCH", "2024年5月10日");
        map.put("downloadDateCH", "2024年4月20日");
        map.put("downloadDateUS", "2024-04-20");
        map.put("qrCode", "https://example.gov.hk/qrcode/APP1001");

        // 处理列表类型字段
        List<String> driverNameCH = new ArrayList<>();
        driverNameCH.add("刘建国");
        driverNameCH.add("黄志强");
        map.put("driverNameCH", String.join(",", driverNameCH));

        List<String> driverNameEN = new ArrayList<>();
        driverNameEN.add("Liu Jianguo");
        driverNameEN.add("Huang Zhiqiang");
        map.put("driverNameEN", String.join(",", driverNameEN));
        return map;
    }
}
