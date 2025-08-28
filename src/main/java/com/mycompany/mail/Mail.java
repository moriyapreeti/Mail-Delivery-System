package com.mycompany.mail;

import java.io.*;
import java.util.*;
import javax.mail.*;
import javax.mail.internet.*;
import javax.activation.*;

import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

public class Mail {

    // Email Credentials
    static final String FROM = "moriyapreeti0@gmail.com";
    static final String PASSWORD = "nhkd ltxi hgow rpos";  // Gmail App Password

    // Mail Content
    static final String SUBJECT = "Seeking Assistance for Suitable Job Opportunity & Referral";
    static final String MESSAGE_TEXT = "Dear HR Manager,\n\n"
            + "My name is Preeti, and I am writing to express my interest in any potential job opportunities at your company. I am fresher and "
            + "I have good background in software engineering and I am eager to contribute skills and enthusiam to a dynamic and innovative company like your. \n\n"
            + "I would be grateful if you could let me know of any current or upcoming openings that match my profile.I have attached my resume for your reference. \n\n"
            + "Thank you for your time and consideration. I look forward to the possibility of being a part of yours team. \n\n"
            + "Warm regards,\nPreeti\n9896169231\nmoriyapreeti0@gmail.com";

    public static void main(String[] args) {
        String excelPath = "C:/Users/moriy/Downloads/ADDRESS.xlsx"; // <-- Path to your Excel file
        String resumePath = "C:/Users/moriy/Downloads/Preeti_SoftwareDeveloper_resume.pdf"; // <-- Path to your resume

        List<String> emailList = readEmailsFromExcel(excelPath);

        for (String to : emailList) {
            sendEmailWithAttachment(to, SUBJECT, MESSAGE_TEXT, resumePath);
            try {
                Thread.sleep(2000); // wait 2 sec between mails to avoid Gmail block
            } catch (InterruptedException e) {
                e.printStackTrace();
            }
        }
    }

    // Read email addresses from Excel file
    public static List<String> readEmailsFromExcel(String filePath) {
        List<String> emails = new ArrayList<>();
        try (FileInputStream fis = new FileInputStream(filePath);
             Workbook workbook = new XSSFWorkbook(fis)) {

            Sheet sheet = workbook.getSheetAt(0);

            for (Row row : sheet) {
                Cell cell = row.getCell(0); // Column A (emails only)
                if (cell != null && cell.getCellType() == CellType.STRING) {
                    String email = cell.getStringCellValue().trim();
                    if (email.contains("@")) {  // Only valid emails
                        emails.add(email);
                    }
                }
            }

        } catch (Exception e) {
            e.printStackTrace();
        }
        return emails;
    }

    // Send email with attachment
    public static void sendEmailWithAttachment(String to, String subject, String text, String filePath) {
        Properties props = new Properties();
        props.put("mail.smtp.host", "smtp.gmail.com"); 
        props.put("mail.smtp.port", "587"); 
        props.put("mail.smtp.auth", "true"); 
        props.put("mail.smtp.starttls.enable", "true");

        Session session = Session.getInstance(props, new Authenticator() {
            protected PasswordAuthentication getPasswordAuthentication() {
                return new PasswordAuthentication(FROM, PASSWORD);
            }
        });

        try {
            Message message = new MimeMessage(session);
            message.setFrom(new InternetAddress(FROM));
            message.setRecipients(Message.RecipientType.TO, InternetAddress.parse(to));
            message.setSubject(subject);

            // Email body
            MimeBodyPart textPart = new MimeBodyPart();
            textPart.setText(text);

            // Attachment
            MimeBodyPart attachmentPart = new MimeBodyPart();
            attachmentPart.attachFile(new File(filePath));

            // Combine parts
            Multipart multipart = new MimeMultipart();
            multipart.addBodyPart(textPart);
            multipart.addBodyPart(attachmentPart);

            message.setContent(multipart);

            // Send email
            Transport.send(message);
            System.out.println(" Email sent to: " + to);

        } catch (Exception e) {
            System.out.println(" Failed to send email to: " + to);
            e.printStackTrace();
        }
    }
}


