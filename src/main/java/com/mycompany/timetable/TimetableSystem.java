
package com.mycompany.timetable;
import com.lowagie.text.Document;
import com.lowagie.text.Element;
import com.lowagie.text.Font;
import com.lowagie.text.PageSize;
import com.lowagie.text.Paragraph;
import com.lowagie.text.Phrase;
import com.lowagie.text.pdf.PdfPCell;
import com.lowagie.text.pdf.PdfPTable;
import com.lowagie.text.pdf.PdfWriter;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import javax.swing.*;
import javax.swing.table.DefaultTableModel;
import javax.swing.table.TableCellRenderer;
import java.awt.*;
import java.io.File;
import java.io.FileOutputStream;
import java.util.ArrayList;
import java.util.List;
import java.util.stream.Collectors;
import static javax.swing.WindowConstants.EXIT_ON_CLOSE;

/**
 * for it work
 * must have jdk 26 and java 17 above
 * Babcock University - Course / Venue / Lecturer Time Table System.
 * Swing GUI + export to Excel (.xlsx) and PDF.
 */
public class TimetableSystem extends JFrame {

    // ---------- Template settings (edit to match your Babcock template) ----------
    static final String UNIVERSITY = "BABCOCK UNIVERSITY";
    static final String SUBTITLE = "Ilishan-Remo, Ogun State, Nigeria";
    static final String[] DAYS = {"Monday", "Tuesday", "Wednesday", "Thursday", "Friday"};
    static final int FIRST_HOUR = 7;      // first slot starts 7:00
    static final int SLOTS = 11;          // 7:00 - 18:00, one-hour slots
    // ---------- Model ----------
    record Lecturer(String name) { public String toString() { return name; } }
    record Venue(String name, int capacity) { public String toString() { return name; } }
    record Course(String code, String title, Lecturer lecturer) {
        public String toString() { return code + " - " + title; }
    }
    record Entry(Course course, Venue venue, int day, int start, int duration) {
        Lecturer lecturer() { return course.lecturer(); }
        boolean overlaps(Entry o) {
            return day == o.day && start < o.start + o.duration && o.start < start + duration;
        }
    }

    private final List<Lecturer> lecturers = new ArrayList<>();
    private final List<Venue> venues = new ArrayList<>();
    private final List<Course> courses = new ArrayList<>();
    private final List<Entry> entries = new ArrayList<>();

    // ---------- GUI ----------
    private final DefaultTableModel lecModel = new DefaultTableModel(new String[]{"Lecturer"}, 0);
    private final DefaultTableModel venModel = new DefaultTableModel(new String[]{"Venue", "Capacity"}, 0);
    private final DefaultTableModel couModel = new DefaultTableModel(new String[]{"Code", "Title", "Lecturer"}, 0);
    private final DefaultTableModel entModel = new DefaultTableModel(
            new String[]{"Course", "Lecturer", "Venue", "Day", "Time"}, 0);
    private final DefaultTableModel gridModel = new DefaultTableModel();

    private final JComboBox<Lecturer> couLecturerBox = new JComboBox<>();
    private final JComboBox<Course> schCourseBox = new JComboBox<>();
    private final JComboBox<Venue> schVenueBox = new JComboBox<>();
    private final JComboBox<String> schDayBox = new JComboBox<>(DAYS);
    private final JComboBox<String> schStartBox = new JComboBox<>();
    private final JSpinner schDuration = new JSpinner(new SpinnerNumberModel(1, 1, 4, 1));
    private final JTextField semesterField = new JTextField("First Semester 2026/2027", 22);
    private final JTextField deptField = new JTextField("Department of Computer Science", 22);

    private JTable lecTable, venTable, couTable, entTable, gridTable;

    public TimetableSystem() {
        super("Babcock University - Time Table System");
        setDefaultCloseOperation(EXIT_ON_CLOSE);
        setSize(1150, 700);
        setLocationRelativeTo(null);

        for (int i = 0; i < SLOTS; i++) schStartBox.addItem(slotLabel(i));

        JTabbedPane tabs = new JTabbedPane();
        tabs.addTab("1. Lecturers", lecturerPanel());
        tabs.addTab("2. Venues", venuePanel());
        tabs.addTab("3. Courses", coursePanel());
        tabs.addTab("4. Schedule", schedulePanel());
        tabs.addTab("5. Time Table", timetablePanel());
        add(tabs);
        refreshAll();
    }

    // =============== Panels ===============
    private JPanel lecturerPanel() {
        JTextField name = new JTextField(20);
        JButton add = new JButton("Add Lecturer");
        JButton del = new JButton("Delete Selected");
        add.addActionListener(e -> {
            String n = name.getText().trim();
            if (n.isEmpty()) { err("Enter the lecturer's name."); return; }
            lecturers.add(new Lecturer(n));
            name.setText("");
            refreshAll();
        });
        del.addActionListener(e -> {
            int r = lecTable.getSelectedRow();
            if (r < 0) return;
            Lecturer l = lecturers.get(r);
            if (courses.stream().anyMatch(c -> c.lecturer().equals(l))) {
                err("This lecturer is assigned to a course. Remove that course first.");
                return;
            }
            lecturers.remove(r);
            refreshAll();
        });
        lecTable = new JTable(lecModel);
        return formPanel(new Component[]{new JLabel("Name:"), name, add, del}, lecTable);
    }

    private JPanel venuePanel() {
        JTextField name = new JTextField(14);
        JSpinner cap = new JSpinner(new SpinnerNumberModel(100, 1, 2000, 10));
        JButton add = new JButton("Add Venue");
        JButton del = new JButton("Delete Selected");
        add.addActionListener(e -> {
            String n = name.getText().trim();
            if (n.isEmpty()) { err("Enter the venue name."); return; }
            venues.add(new Venue(n, (Integer) cap.getValue()));
            name.setText("");
            refreshAll();
        });
        del.addActionListener(e -> {
            int r = venTable.getSelectedRow();
            if (r < 0) return;
            Venue v = venues.get(r);
            if (entries.stream().anyMatch(x -> x.venue().equals(v))) {
                err("This venue is used in the schedule. Remove those entries first.");
                return;
            }
            venues.remove(r);
            refreshAll();
        });
        venTable = new JTable(venModel);
        return formPanel(new Component[]{new JLabel("Venue:"), name, new JLabel("Capacity:"), cap, add, del}, venTable);
    }

    private JPanel coursePanel() {
        JTextField code = new JTextField(8);
        JTextField title = new JTextField(20);
        JButton add = new JButton("Add Course");
        JButton del = new JButton("Delete Selected");
        add.addActionListener(e -> {
            String c = code.getText().trim().toUpperCase();
            String t = title.getText().trim();
            Lecturer l = (Lecturer) couLecturerBox.getSelectedItem();
            if (c.isEmpty() || t.isEmpty() || l == null) {
                err("Enter course code, title and select a lecturer (add lecturers first).");
                return;
            }
            if (courses.stream().anyMatch(x -> x.code().equals(c))) { err("Course code already exists."); return; }
            courses.add(new Course(c, t, l));
            code.setText(""); title.setText("");
            refreshAll();
        });
        del.addActionListener(e -> {
            int r = couTable.getSelectedRow();
            if (r < 0) return;
            Course c = courses.get(r);
            if (entries.stream().anyMatch(x -> x.course().equals(c))) {
                err("This course is in the schedule. Remove its entries first.");
                return;
            }
            courses.remove(r);
            refreshAll();
        });
        couTable = new JTable(couModel);
        return formPanel(new Component[]{new JLabel("Code:"), code, new JLabel("Title:"), title,
                new JLabel("Lecturer:"), couLecturerBox, add, del}, couTable);
    }

    private JPanel schedulePanel() {
        JButton add = new JButton("Add to Time Table");
        JButton del = new JButton("Remove Selected");
        add.addActionListener(e -> addEntry());
        del.addActionListener(e -> {
            int r = entTable.getSelectedRow();
            if (r < 0) return;
            entries.remove(r);
            refreshAll();
        });
        entTable = new JTable(entModel);
        return formPanel(new Component[]{new JLabel("Course:"), schCourseBox, new JLabel("Venue:"), schVenueBox,
                new JLabel("Day:"), schDayBox, new JLabel("Start:"), schStartBox,
                new JLabel("Hours:"), schDuration, add, del}, entTable);
    }

    private JPanel timetablePanel() {
        JPanel p = new JPanel(new BorderLayout(6, 6));
        JPanel top = new JPanel(new FlowLayout(FlowLayout.LEFT));
        JButton xl = new JButton("Export to Excel");
        JButton pdf = new JButton("Export to PDF");
        JButton sample = new JButton("Load Sample Data");
        xl.addActionListener(e -> exportExcel());
        pdf.addActionListener(e -> exportPdf());
        sample.addActionListener(e -> loadSample());
        top.add(new JLabel("Department:")); top.add(deptField);
        top.add(new JLabel("Semester:")); top.add(semesterField);
        top.add(xl); top.add(pdf); top.add(sample);

        gridTable = new JTable(gridModel);
        gridTable.setRowHeight(80);
        gridTable.setDefaultRenderer(Object.class, new MultiLineRenderer());
        p.add(top, BorderLayout.NORTH);
        p.add(new JScrollPane(gridTable), BorderLayout.CENTER);
        return p;
    }

    private JPanel formPanel(Component[] controls, JTable table) {
        JPanel p = new JPanel(new BorderLayout(6, 6));
        p.setBorder(BorderFactory.createEmptyBorder(8, 8, 8, 8));
        JPanel top = new JPanel(new FlowLayout(FlowLayout.LEFT));
        for (Component c : controls) top.add(c);
        p.add(top, BorderLayout.NORTH);
        p.add(new JScrollPane(table), BorderLayout.CENTER);
        return p;
    }

    // =============== Logic ===============
    private void addEntry() {
        Course c = (Course) schCourseBox.getSelectedItem();
        Venue v = (Venue) schVenueBox.getSelectedItem();
        if (c == null || v == null) { err("Add courses and venues first."); return; }
        int day = schDayBox.getSelectedIndex();
        int start = schStartBox.getSelectedIndex();
        int dur = (Integer) schDuration.getValue();
        if (start + dur > SLOTS) { err("Class runs past the end of the day (" + slotEnd(SLOTS - 1) + ")."); return; }

        Entry n = new Entry(c, v, day, start, dur);
        for (Entry x : entries) {
            if (!n.overlaps(x)) continue;
            if (x.venue().equals(n.venue()))
                { err("VENUE CLASH: " + v + " is already used by " + x.course().code() + " at that time."); return; }
            if (x.lecturer().equals(n.lecturer()))
                { err("LECTURER CLASH: " + n.lecturer() + " already teaches " + x.course().code() + " at that time."); return; }
            if (x.course().equals(n.course()))
                { err("COURSE CLASH: " + c.code() + " is already scheduled at that time."); return; }
        }
        entries.add(n);
        refreshAll();
    }

    /** Text for one grid cell: all classes occupying (day, slot). */
    private String cellText(int day, int slot) {
        return entries.stream()
                .filter(e -> e.day() == day && slot >= e.start() && slot < e.start() + e.duration())
                .map(e -> e.course().code() + "\n" + e.venue() + "\n" + e.lecturer())
                .collect(Collectors.joining("\n------\n"));
    }

    private static String slotLabel(int i) { return String.format("%02d:00 - %02d:00", FIRST_HOUR + i, FIRST_HOUR + i + 1); }
    private static String slotEnd(int i) { return String.format("%02d:00", FIRST_HOUR + i + 1); }

    private void refreshAll() {
        lecModel.setRowCount(0);
        lecturers.forEach(l -> lecModel.addRow(new Object[]{l.name()}));
        venModel.setRowCount(0);
        venues.forEach(v -> venModel.addRow(new Object[]{v.name(), v.capacity()}));
        couModel.setRowCount(0);
        courses.forEach(c -> couModel.addRow(new Object[]{c.code(), c.title(), c.lecturer()}));
        entModel.setRowCount(0);
        entries.forEach(e -> entModel.addRow(new Object[]{e.course(), e.lecturer(), e.venue(), DAYS[e.day()],
                slotLabel(e.start()).substring(0, 5) + " - " + slotEnd(e.start() + e.duration() - 1)}));

        couLecturerBox.setModel(new DefaultComboBoxModel<>(lecturers.toArray(new Lecturer[0])));
        schCourseBox.setModel(new DefaultComboBoxModel<>(courses.toArray(new Course[0])));
        schVenueBox.setModel(new DefaultComboBoxModel<>(venues.toArray(new Venue[0])));

        String[] cols = new String[SLOTS + 1];
        cols[0] = "DAY / TIME";
        for (int i = 0; i < SLOTS; i++) cols[i + 1] = slotLabel(i);
        Object[][] data = new Object[DAYS.length][SLOTS + 1];
        for (int d = 0; d < DAYS.length; d++) {
            data[d][0] = DAYS[d].toUpperCase();
            for (int s = 0; s < SLOTS; s++) data[d][s + 1] = cellText(d, s);
        }
        gridModel.setDataVector(data, cols);
    }

    private void loadSample() {
        lecturers.clear(); venues.clear(); courses.clear(); entries.clear();
        Lecturer a = new Lecturer("Dr. A. Adeyemi"), b = new Lecturer("Prof. B. Okafor"), c = new Lecturer("Mrs. C. Ibrahim");
        lecturers.addAll(List.of(a, b, c));
        Venue v1 = new Venue("LT 1", 300), v2 = new Venue("Room 204", 60), v3 = new Venue("Computer Lab", 40);
        venues.addAll(List.of(v1, v2, v3));
        Course c1 = new Course("COSC 301", "Data Structures", a);
        Course c2 = new Course("COSC 423", "Artificial Intelligence", b);
        Course c3 = new Course("INSY 204", "Systems Analysis", c);
        courses.addAll(List.of(c1, c2, c3));
        entries.add(new Entry(c1, v1, 0, 0, 2));
        entries.add(new Entry(c2, v2, 1, 2, 2));
        entries.add(new Entry(c3, v3, 2, 4, 3));
        refreshAll();
    }

    // =============== Export ===============
    private File choose(String ext, String desc) {
        JFileChooser fc = new JFileChooser();
        fc.setSelectedFile(new File("Babcock_TimeTable." + ext));
        fc.setFileFilter(new javax.swing.filechooser.FileNameExtensionFilter(desc, ext));
        if (fc.showSaveDialog(this) != JFileChooser.APPROVE_OPTION) return null;
        File f = fc.getSelectedFile();
        if (!f.getName().toLowerCase().endsWith("." + ext)) f = new File(f.getPath() + "." + ext);
        return f;
    }

    private void exportExcel() {
        File f = choose("xlsx", "Excel Workbook (*.xlsx)");
        if (f == null) return;
        try (Workbook wb = new XSSFWorkbook(); FileOutputStream out = new FileOutputStream(f)) {
            Sheet sh = wb.createSheet("Time Table");

            org.apache.poi.ss.usermodel.Font bold = wb.createFont();
            bold.setBold(true);
            CellStyle title = wb.createCellStyle();
            title.setFont(bold);
            title.setAlignment(HorizontalAlignment.CENTER);
            CellStyle head = wb.createCellStyle();
            head.setFont(bold);
            head.setAlignment(HorizontalAlignment.CENTER);
            head.setVerticalAlignment(VerticalAlignment.CENTER);
            head.setFillForegroundColor(IndexedColors.GREY_25_PERCENT.getIndex());
            head.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            setBorders(head);
            CellStyle body = wb.createCellStyle();
            body.setWrapText(true);
            body.setAlignment(HorizontalAlignment.CENTER);
            body.setVerticalAlignment(VerticalAlignment.CENTER);
            setBorders(body);

            String[] lines = {UNIVERSITY, SUBTITLE, deptField.getText() + " - COURSE / VENUE / LECTURER TIME TABLE",
                    semesterField.getText()};
            for (int i = 0; i < lines.length; i++) {
                Row r = sh.createRow(i);
                Cell c = r.createCell(0);
                c.setCellValue(lines[i]);
                c.setCellStyle(title);
                sh.addMergedRegion(new CellRangeAddress(i, i, 0, SLOTS));
            }

            int hr = lines.length + 1;
            Row header = sh.createRow(hr);
            header.setHeightInPoints(24);
            Cell h0 = header.createCell(0);
            h0.setCellValue("DAY / TIME");
            h0.setCellStyle(head);
            for (int s = 0; s < SLOTS; s++) {
                Cell c = header.createCell(s + 1);
                c.setCellValue(slotLabel(s));
                c.setCellStyle(head);
            }
            for (int d = 0; d < DAYS.length; d++) {
                Row r = sh.createRow(hr + 1 + d);
                r.setHeightInPoints(70);
                Cell dc = r.createCell(0);
                dc.setCellValue(DAYS[d].toUpperCase());
                dc.setCellStyle(head);
                for (int s = 0; s < SLOTS; s++) {
                    Cell c = r.createCell(s + 1);
                    c.setCellValue(cellText(d, s));
                    c.setCellStyle(body);
                }
            }
            sh.setColumnWidth(0, 14 * 256);
            for (int s = 1; s <= SLOTS; s++) sh.setColumnWidth(s, 20 * 256);
            wb.write(out);
            JOptionPane.showMessageDialog(this, "Excel file saved:\n" + f.getAbsolutePath());
        } catch (Exception ex) {
            err("Excel export failed: " + ex.getMessage());
        }
    }

    private static void setBorders(CellStyle s) {
        s.setBorderTop(BorderStyle.THIN); s.setBorderBottom(BorderStyle.THIN);
        s.setBorderLeft(BorderStyle.THIN); s.setBorderRight(BorderStyle.THIN);
    }

    private void exportPdf() {
        File f = choose("pdf", "PDF Document (*.pdf)");
        if (f == null) return;
        Document doc = new Document(PageSize.A4.rotate(), 20, 20, 20, 20);
        try (FileOutputStream out = new FileOutputStream(f)) {
            PdfWriter.getInstance(doc, out);
            doc.open();
            Font big = new Font(Font.HELVETICA, 16, Font.BOLD);
            Font mid = new Font(Font.HELVETICA, 10, Font.NORMAL);
            Font hd = new Font(Font.HELVETICA, 7, Font.BOLD);
            Font tx = new Font(Font.HELVETICA, 6, Font.NORMAL);

            String[] lines = {UNIVERSITY, SUBTITLE, deptField.getText() + " - COURSE / VENUE / LECTURER TIME TABLE",
                    semesterField.getText()};
            for (int i = 0; i < lines.length; i++) {
                Paragraph p = new Paragraph(lines[i], i == 0 ? big : mid);
                p.setAlignment(Element.ALIGN_CENTER);
                doc.add(p);
            }
            doc.add(new Paragraph(" "));

            PdfPTable t = new PdfPTable(SLOTS + 1);
            t.setWidthPercentage(100);
            float[] w = new float[SLOTS + 1];
            w[0] = 1.3f;
            for (int i = 1; i <= SLOTS; i++) w[i] = 1f;
            t.setWidths(w);

            t.addCell(pdfCell("DAY / TIME", hd, true));
            for (int s = 0; s < SLOTS; s++) t.addCell(pdfCell(slotLabel(s), hd, true));
            for (int d = 0; d < DAYS.length; d++) {
                t.addCell(pdfCell(DAYS[d].toUpperCase(), hd, true));
                for (int s = 0; s < SLOTS; s++) {
                    PdfPCell c = pdfCell(cellText(d, s), tx, false);
                    c.setMinimumHeight(60);
                    t.addCell(c);
                }
            }
            doc.add(t);
            doc.close();
            JOptionPane.showMessageDialog(this, "PDF file saved:\n" + f.getAbsolutePath());
        } catch (Exception ex) {
            err("PDF export failed: " + ex.getMessage());
        }
    }

    private static PdfPCell pdfCell(String text, Font font, boolean header) {
        PdfPCell c = new PdfPCell(new Phrase(text, font));
        c.setHorizontalAlignment(Element.ALIGN_CENTER);
        c.setVerticalAlignment(Element.ALIGN_MIDDLE);
        if (header) c.setBackgroundColor(new java.awt.Color(220, 220, 220));
        return c;
    }

    // =============== Helpers ===============
    private void err(String msg) {
        JOptionPane.showMessageDialog(this, msg, "Notice", JOptionPane.WARNING_MESSAGE);
    }

    static class MultiLineRenderer extends JTextArea implements TableCellRenderer {
        MultiLineRenderer() { setLineWrap(true); setWrapStyleWord(true); setFont(getFont().deriveFont(11f)); }
        @Override
        public Component getTableCellRendererComponent(JTable t, Object v, boolean sel, boolean foc, int r, int c) {
            setText(v == null ? "" : v.toString());
            boolean header = c == 0;
            setFont(getFont().deriveFont(header ? java.awt.Font.BOLD : java.awt.Font.PLAIN));
            setBackground(header ? new java.awt.Color(220, 220, 220)
                    : (getText().isEmpty() ? java.awt.Color.WHITE : new java.awt.Color(220, 235, 255)));
            return this;
        }
    }

    public static void main(String[] args) {
        SwingUtilities.invokeLater(() -> new TimetableSystem().setVisible(true));
    }
}