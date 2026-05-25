package com.snpsu.MCA_Trainer_Feedback.controller;

import com.snpsu.MCA_Trainer_Feedback.dao.FeedbackDao;
import com.snpsu.MCA_Trainer_Feedback.model.Feedback;

import jakarta.servlet.http.HttpServletResponse;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.stereotype.Controller;
import org.springframework.ui.Model;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.ModelAttribute;
import org.springframework.web.bind.annotation.PostMapping;

import java.util.List;

@Controller
public class FeedbackController {

    @Autowired
    private FeedbackDao feedbackDao;

    @GetMapping("/")
    public String home() {
        return "index";
    }

    @GetMapping("/feedback-form")
    public String showFeedbackForm(Model model) {

        model.addAttribute("feedback", new Feedback());

        return "feedback-form";
    }

    @PostMapping("/submit-feedback")
    public String submitFeedback(
            @ModelAttribute Feedback feedback,
            Model model) {

        feedbackDao.saveFeedback(feedback);
        model.addAttribute("feedback", feedback);
        return "feedback-result";
    }

    @GetMapping("/all-feedback")
    public String showAllFeedback(Model model) {
        model.addAttribute("feedbackList",
                feedbackDao.getAllFeedback());
        return "all-feedback.html";
    }

    @GetMapping("/download-excel")
    public void downloadExcel(HttpServletResponse response) throws Exception {
        response.setContentType("apllication/octet-stream"); //UTF-8
        response.setHeader("Content-Disposition",
                "filename=feedback.xlsx");
        Workbook workbook=new XSSFWorkbook();
        Sheet sheet=workbook.createSheet("Feedback");
        Row  header=sheet.createRow(0);
        header.createCell(0).setCellValue("Trainer");
        header.createCell(1).setCellValue("Submitted By");
        header.createCell(2).setCellValue("Topics");
        header.createCell(3).setCellValue("Concepts");
        header.createCell(4).setCellValue("Interaction");
        header.createCell(5).setCellValue("Delivery");
        header.createCell(6).setCellValue("Overall Rating");
        List<Feedback> list=feedbackDao.getAllFeedback();
        int rowNum=1;
        for (Feedback f:list){
            Row row=sheet.createRow(rowNum++);
            row.createCell(0).setCellValue(f.getTrainerName());
            row.createCell(1).setCellValue(f.getSubmittedBy());
            row.createCell(2).setCellValue(f.getTopics());
            row.createCell(3).setCellValue(f.getConcepts());
            row.createCell(4).setCellValue(f.getInteraction());
            row.createCell(5).setCellValue(f.getDelivery());
            row.createCell(6).setCellValue(f.getOverallRating());
        }
        workbook.write(response.getOutputStream());
        workbook.close();
    }
}