using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.IO;

class Program
{
    // ── Color palette ──────────────────────────────────────────────────────
    const string NAVY  = "1A2B5E";
    const string GOLD  = "C9A84C";
    const string LIGHT = "EAF0FB";
    const string WHITE = "FFFFFF";
    const string GRAY  = "5A6A8A";

    static void Main()
    {
        string outputPath = "CertificateOfGoodConduct.docx";
        CreateCertificate(outputPath);
        Console.WriteLine($"Certificate generated: {outputPath}");
    }

    static void CreateCertificate(string path)
    {
        using var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);

        var mainPart = doc.AddMainDocumentPart();
        mainPart.Document = new Document();
        var body = mainPart.Document.AppendChild(new Body());

        // Page size & margins (A4, narrow margins)
        var sectPr = new SectionProperties(
            new PageSize { Width = 11906, Height = 16838 },
            new PageMargin { Top = 720, Right = 1080, Bottom = 720, Left = 1080 }
        );

        // ── Sections ───────────────────────────────────────────────────────
        AddTopBanner(body);
        AddGoldRule(body);
        AddTitleBlock(body);
        AddPreamble(body);
        AddGoldRule(body);
        AddSectionHeading(body, "PERSONAL DETAILS");
        AddDetailsTable(body);
        AddFindings(body);
        AddGoldRule(body);
        AddSpacer(body, 280);
        AddSignatureBlock(body);
        AddSpacer(body, 360);
        AddGoldRule(body);
        AddSpacer(body, 40);
        AddBottomBanner(body);

        body.AppendChild(sectPr);
        mainPart.Document.Save();
    }

    // ── Helpers ────────────────────────────────────────────────────────────

    static RunProperties MakeRunProp(string font, int halfPts, string color,
        bool bold = false, bool italic = false)
    {
        var rpr = new RunProperties();
        rpr.AppendChild(new RunFonts { Ascii = font, HighAnsi = font });
        rpr.AppendChild(new FontSize { Val = halfPts.ToString() });
        rpr.AppendChild(new Color { Val = color });
        if (bold)   rpr.AppendChild(new Bold());
        if (italic) rpr.AppendChild(new Italic());
        return rpr;
    }

    static ParagraphProperties MakeParaProp(JustificationValues align,
        int spaceBefore = 0, int spaceAfter = 0,
        string? shadingFill = null,
        BorderValues? bottomBorder = null, string? borderColor = null, uint borderSize = 0)
    {
        var ppr = new ParagraphProperties();
        ppr.AppendChild(new Justification { Val = align });
        ppr.AppendChild(new SpacingBetweenLines
        {
            Before = spaceBefore.ToString(),
            After = spaceAfter.ToString(),
            Line = "240",
            LineRule = LineSpacingRuleValues.Auto
        });
        if (shadingFill != null)
            ppr.AppendChild(new Shading { Fill = shadingFill, Val = ShadingPatternValues.Clear });
        if (bottomBorder != null)
            ppr.AppendChild(new ParagraphBorders(
                new BottomBorder { Val = bottomBorder, Color = borderColor, Size = borderSize, Space = 1 }
            ));
        return ppr;
    }

    static TableCellProperties MakeCellProp(string? fill = null,
        bool noBorders = false, string? width = null,
        int marginTop = 80, int marginBottom = 80, int marginLeft = 120, int marginRight = 120,
        VerticalAlignmentValues valign = VerticalAlignmentValues.Center)
    {
        var tcp = new TableCellProperties();
        if (width != null)
            tcp.AppendChild(new TableCellWidth { Width = width, Type = TableWidthUnitValues.Dxa });

        if (fill != null)
            tcp.AppendChild(new Shading { Fill = fill, Val = ShadingPatternValues.Clear });

        if (noBorders)
        {
            var borders = new TableCellBorders(
                new TopBorder    { Val = BorderValues.None },
                new BottomBorder { Val = BorderValues.None },
                new LeftBorder   { Val = BorderValues.None },
                new RightBorder  { Val = BorderValues.None }
            );
            tcp.AppendChild(borders);
        }

        tcp.AppendChild(new TableCellMargin(
            new TopMargin    { Width = marginTop.ToString(),    Type = TableWidthUnitValues.Dxa },
            new BottomMargin { Width = marginBottom.ToString(), Type = TableWidthUnitValues.Dxa },
            new LeftMargin   { Width = marginLeft.ToString(),   Type = TableWidthUnitValues.Dxa },
            new RightMargin  { Width = marginRight.ToString(),  Type = TableWidthUnitValues.Dxa }
        ));
        tcp.AppendChild(new TableCellVerticalAlignment { Val = valign });
        return tcp;
    }

    static TableProperties MakeTableProp(string totalWidth)
    {
        return new TableProperties(
            new TableWidth { Width = totalWidth, Type = TableWidthUnitValues.Dxa },
            new TableBorders(
                new TopBorder    { Val = BorderValues.None },
                new BottomBorder { Val = BorderValues.None },
                new LeftBorder   { Val = BorderValues.None },
                new RightBorder  { Val = BorderValues.None },
                new InsideHorizontalBorder { Val = BorderValues.None },
                new InsideVerticalBorder   { Val = BorderValues.None }
            )
        );
    }

    // ── Top navy banner ────────────────────────────────────────────────────
    static void AddTopBanner(Body body)
    {
        var table = new Table();
        table.AppendChild(MakeTableProp("9360"));
        table.AppendChild(new TableGrid(new GridColumn { Width = "9360" }));

        var row = new TableRow();
        var cell = new TableCell();
        cell.AppendChild(MakeCellProp(fill: NAVY, noBorders: true, width: "9360",
            marginTop: 200, marginBottom: 200, marginLeft: 300, marginRight: 300));

        var p1 = new Paragraph();
        p1.AppendChild(MakeParaProp(JustificationValues.Center));
        var r1 = new Run();
        r1.AppendChild(MakeRunProp("Arial", 28, GOLD, bold: true));
        r1.AppendChild(new Text("REPUBLIC OF EXAMPLE"));
        p1.AppendChild(r1);

        var p2 = new Paragraph();
        p2.AppendChild(MakeParaProp(JustificationValues.Center, spaceAfter: 0));
        var r2 = new Run();
        r2.AppendChild(MakeRunProp("Arial", 20, WHITE));
        r2.AppendChild(new Text("MINISTRY OF JUSTICE & PUBLIC ORDER"));
        p2.AppendChild(r2);

        cell.AppendChild(p1);
        cell.AppendChild(p2);
        row.AppendChild(cell);
        table.AppendChild(row);
        body.AppendChild(table);
    }

    // ── Gold horizontal rule ───────────────────────────────────────────────
    static void AddGoldRule(Body body)
    {
        var p = new Paragraph();
        var ppr = new ParagraphProperties();
        ppr.AppendChild(new SpacingBetweenLines { Before = "0", After = "0" });
        ppr.AppendChild(new ParagraphBorders(
            new BottomBorder { Val = BorderValues.Single, Color = GOLD, Size = 18, Space = 1 }
        ));
        p.AppendChild(ppr);
        var r = new Run();
        r.AppendChild(MakeRunProp("Arial", 4, NAVY));
        r.AppendChild(new Text(" "));
        p.AppendChild(r);
        body.AppendChild(p);
    }

    // ── Certificate title ──────────────────────────────────────────────────
    static void AddTitleBlock(Body body)
    {
        var p1 = new Paragraph();
        p1.AppendChild(MakeParaProp(JustificationValues.Center, spaceBefore: 340, spaceAfter: 60));
        var r1 = new Run();
        r1.AppendChild(MakeRunProp("Arial", 48, NAVY, bold: true));
        r1.AppendChild(new Text("CERTIFICATE OF GOOD CONDUCT"));
        p1.AppendChild(r1);
        body.AppendChild(p1);

        var p2 = new Paragraph();
        p2.AppendChild(MakeParaProp(JustificationValues.Center, spaceBefore: 0, spaceAfter: 160));
        var r2 = new Run();
        r2.AppendChild(MakeRunProp("Arial", 22, GRAY, italic: true));
        r2.AppendChild(new Text("Certificat de bonne conduite  ·  شهادة حسن السيرة والسلوك"));
        p2.AppendChild(r2);
        body.AppendChild(p2);

        // Seal placeholder
        var pSeal = new Paragraph();
        pSeal.AppendChild(MakeParaProp(JustificationValues.Center, spaceBefore: 0, spaceAfter: 200));
        var rSeal = new Run();
        rSeal.AppendChild(MakeRunProp("Arial", 20, GOLD, bold: true));
        rSeal.AppendChild(new Text("[ OFFICIAL SEAL ]"));
        pSeal.AppendChild(rSeal);
        body.AppendChild(pSeal);
    }

    // ── Preamble ───────────────────────────────────────────────────────────
    static void AddPreamble(Body body)
    {
        void Line(string text)
        {
            var p = new Paragraph();
            p.AppendChild(MakeParaProp(JustificationValues.Center, spaceBefore: 80, spaceAfter: 80));
            var r = new Run();
            r.AppendChild(MakeRunProp("Arial", 22, GRAY));
            r.AppendChild(new Text(text));
            p.AppendChild(r);
            body.AppendChild(p);
        }
        Line("This is to certify that the person described hereunder has been found, upon thorough investigation,");
        Line("to be a person of good character and conduct during the period under review.");
    }

    // ── Section heading ────────────────────────────────────────────────────
    static void AddSectionHeading(Body body, string text)
    {
        var p = new Paragraph();
        p.AppendChild(MakeParaProp(JustificationValues.Left, spaceBefore: 240, spaceAfter: 160));
        var r = new Run();
        r.AppendChild(MakeRunProp("Arial", 22, NAVY, bold: true));
        r.AppendChild(new Text(text));
        p.AppendChild(r);
        body.AppendChild(p);
    }

    // ── Details table ──────────────────────────────────────────────────────
    static void AddDetailsTable(Body body)
    {
        var fields = new (string Label, string Value)[]
        {
            ("Full Name",           "John Michael Doe"),
            ("Date of Birth",       "15 March 1990"),
            ("Place of Birth",      "Springfield, State of Example"),
            ("National ID No.",     "EX-1990-00123456"),
            ("Passport No.",        "P987654321"),
            ("Residential Address", "45 Maple Avenue, Springfield 10001"),
            ("Period Covered",      "01 January 2020 – 31 December 2024"),
            ("Certificate No.",     "CGC/2025/04/78921"),
            ("Date of Issue",       "28 April 2025"),
            ("Valid Until",         "27 April 2026"),
        };

        var table = new Table();
        table.AppendChild(MakeTableProp("9360"));
        table.AppendChild(new TableGrid(
            new GridColumn { Width = "2880" },
            new GridColumn { Width = "6480" }
        ));

        foreach (var (label, value) in fields)
        {
            var row = new TableRow();

            // Label cell
            var labelCell = new TableCell();
            var lcp = MakeCellProp(fill: LIGHT, noBorders: false, width: "2880",
                marginTop: 100, marginBottom: 100, marginLeft: 160, marginRight: 120);
            lcp.AppendChild(new TableCellBorders(
                new TopBorder    { Val = BorderValues.None },
                new BottomBorder { Val = BorderValues.Single, Color = "D0D8EE", Size = 4 },
                new LeftBorder   { Val = BorderValues.None },
                new RightBorder  { Val = BorderValues.None }
            ));
            labelCell.AppendChild(lcp);
            var lp = new Paragraph();
            lp.AppendChild(MakeParaProp(JustificationValues.Left));
            var lr = new Run();
            lr.AppendChild(MakeRunProp("Arial", 20, NAVY, bold: true));
            lr.AppendChild(new Text(label));
            lp.AppendChild(lr);
            labelCell.AppendChild(lp);

            // Value cell
            var valueCell = new TableCell();
            var vcp = MakeCellProp(noBorders: false, width: "6480",
                marginTop: 100, marginBottom: 100, marginLeft: 160, marginRight: 0);
            vcp.AppendChild(new TableCellBorders(
                new TopBorder    { Val = BorderValues.None },
                new BottomBorder { Val = BorderValues.Single, Color = "D0D8EE", Size = 4 },
                new LeftBorder   { Val = BorderValues.None },
                new RightBorder  { Val = BorderValues.None }
            ));
            valueCell.AppendChild(vcp);
            var vp = new Paragraph();
            vp.AppendChild(MakeParaProp(JustificationValues.Left));
            var vr = new Run();
            vr.AppendChild(MakeRunProp("Arial", 20, NAVY));
            vr.AppendChild(new Text(value));
            vp.AppendChild(vr);
            valueCell.AppendChild(vp);

            row.AppendChild(labelCell);
            row.AppendChild(valueCell);
            table.AppendChild(row);
        }

        body.AppendChild(table);
    }

    // ── Findings ───────────────────────────────────────────────────────────
    static void AddFindings(Body body)
    {
        var p1 = new Paragraph();
        p1.AppendChild(MakeParaProp(JustificationValues.Both, spaceBefore: 340, spaceAfter: 100));
        var r1a = new Run();
        r1a.AppendChild(MakeRunProp("Arial", 22, NAVY, bold: true));
        r1a.AppendChild(new Text("Findings:  "));
        var r1b = new Run();
        r1b.AppendChild(MakeRunProp("Arial", 22, NAVY));
        r1b.AppendChild(new Text(
            "Based on records held by law enforcement agencies, courts, and relevant governmental databases, " +
            "no criminal convictions, pending charges, or adverse conduct findings have been recorded against " +
            "the above-named individual during the period specified. This certificate is issued solely for " +
            "civil and administrative purposes."));
        p1.AppendChild(r1a);
        p1.AppendChild(r1b);
        body.AppendChild(p1);

        var p2 = new Paragraph();
        p2.AppendChild(MakeParaProp(JustificationValues.Both, spaceBefore: 0, spaceAfter: 300));
        var r2a = new Run();
        r2a.AppendChild(MakeRunProp("Arial", 20, GOLD, bold: true));
        r2a.AppendChild(new Text("Important notice:  "));
        var r2b = new Run();
        r2b.AppendChild(MakeRunProp("Arial", 20, GRAY, italic: true));
        r2b.AppendChild(new Text(
            "This document is valid only when bearing an original signature and the official embossed seal " +
            "of the issuing authority. Alterations render this certificate null and void."));
        p2.AppendChild(r2a);
        p2.AppendChild(r2b);
        body.AppendChild(p2);
    }

    // ── Signature block ────────────────────────────────────────────────────
    static void AddSignatureBlock(Body body)
    {
        var table = new Table();
        table.AppendChild(MakeTableProp("9360"));
        table.AppendChild(new TableGrid(
            new GridColumn { Width = "4500" },
            new GridColumn { Width = "360"  },
            new GridColumn { Width = "4500" }
        ));

        var row = new TableRow();

        void AddSigCell(string line1, string line2, string line3)
        {
            var cell = new TableCell();
            cell.AppendChild(MakeCellProp(noBorders: true, width: "4500",
                marginTop: 0, marginBottom: 0, marginLeft: 0, marginRight: 0));

            // Spacer paragraph to push line up
            var spacer = new Paragraph();
            spacer.AppendChild(MakeParaProp(JustificationValues.Center, spaceBefore: 1200, spaceAfter: 0));
            // Top border acts as signature line
            spacer.ParagraphProperties!.AppendChild(new ParagraphBorders(
                new TopBorder { Val = BorderValues.Single, Color = NAVY, Size = 8, Space = 1 }
            ));
            var rs = new Run();
            rs.AppendChild(MakeRunProp("Arial", 18, GRAY));
            rs.AppendChild(new Text(line1));
            spacer.AppendChild(rs);
            cell.AppendChild(spacer);

            var p2 = new Paragraph();
            p2.AppendChild(MakeParaProp(JustificationValues.Center, spaceBefore: 40, spaceAfter: 0));
            var r2 = new Run();
            r2.AppendChild(MakeRunProp("Arial", 20, NAVY, bold: true));
            r2.AppendChild(new Text(line2));
            p2.AppendChild(r2);
            cell.AppendChild(p2);

            var p3 = new Paragraph();
            p3.AppendChild(MakeParaProp(JustificationValues.Center, spaceBefore: 0, spaceAfter: 0));
            var r3 = new Run();
            r3.AppendChild(MakeRunProp("Arial", 18, GRAY));
            r3.AppendChild(new Text(line3));
            p3.AppendChild(r3);
            cell.AppendChild(p3);

            row.AppendChild(cell);
        }

        void AddSpacerCell()
        {
            var cell = new TableCell();
            cell.AppendChild(MakeCellProp(noBorders: true, width: "360"));
            cell.AppendChild(new Paragraph());
            row.AppendChild(cell);
        }

        AddSigCell("Signature of Issuing Officer",
                   "Col. A. Richardson, Director-General",
                   "Criminal Records & Certification Bureau");
        AddSpacerCell();
        AddSigCell("Signature of Applicant",
                   "John Michael Doe",
                   "NID: EX-1990-00123456");

        table.AppendChild(row);
        body.AppendChild(table);
    }

    // ── Bottom navy banner ─────────────────────────────────────────────────
    static void AddBottomBanner(Body body)
    {
        var table = new Table();
        table.AppendChild(MakeTableProp("9360"));
        table.AppendChild(new TableGrid(new GridColumn { Width = "9360" }));

        var row = new TableRow();
        var cell = new TableCell();
        cell.AppendChild(MakeCellProp(fill: NAVY, noBorders: true, width: "9360",
            marginTop: 140, marginBottom: 140, marginLeft: 300, marginRight: 300));

        var p1 = new Paragraph();
        p1.AppendChild(MakeParaProp(JustificationValues.Center));
        var r1 = new Run();
        r1.AppendChild(MakeRunProp("Arial", 16, GOLD));
        r1.AppendChild(new Text(
            "Issued under the authority of the Ministry of Justice & Public Order  ·  Certificate No. CGC/2025/04/78921"));
        p1.AppendChild(r1);

        var p2 = new Paragraph();
        p2.AppendChild(MakeParaProp(JustificationValues.Center, spaceAfter: 0));
        var r2 = new Run();
        r2.AppendChild(MakeRunProp("Arial", 16, WHITE));
        r2.AppendChild(new Text(
            "Verify authenticity at: verify.justice.example.gov  |  Hotline: +00 (0) 800 123 4567"));
        p2.AppendChild(r2);

        cell.AppendChild(p1);
        cell.AppendChild(p2);
        row.AppendChild(cell);
        table.AppendChild(row);
        body.AppendChild(table);
    }

    // ── Spacer ─────────────────────────────────────────────────────────────
    static void AddSpacer(Body body, int before)
    {
        var p = new Paragraph();
        p.AppendChild(MakeParaProp(JustificationValues.Left, spaceBefore: before, spaceAfter: 0));
        body.AppendChild(p);
    }
}
