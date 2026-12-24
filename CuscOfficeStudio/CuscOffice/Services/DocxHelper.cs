using System;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Windows.Forms;
using System.Xml.Linq;

namespace CuscOffice.Services
{
    public static class DocxHelper
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        public static void LoadIntoRichTextBox(string filePath, RichTextBox rtb)
        {
            string ext = Path.GetExtension(filePath).ToLowerInvariant();
            if (ext == ".rtf")
            {
                rtb.LoadFile(filePath, RichTextBoxStreamType.RichText);
                return;
            }
            if (ext == ".txt")
            {
                rtb.Text = File.ReadAllText(filePath, Encoding.UTF8);
                return;
            }

            // Read OpenXML .docx directly
            using (var zip = ZipFile.OpenRead(filePath))
            {
                var entry = zip.GetEntry("word/document.xml");
                if (entry == null) throw new InvalidDataException("Invalid .docx: missing word/document.xml");
                using (var s = entry.Open())
                {
                    var doc = XDocument.Load(s);
                    var sb = new StringBuilder();
                    foreach (var p in doc.Descendants(W + "p"))
                    {
                        foreach (var t in p.Descendants(W + "t"))
                        {
                            sb.Append(t.Value);
                        }
                        sb.AppendLine();
                    }
                    rtb.Text = sb.ToString();
                }
            }
        }

        public static void SaveFromRichTextBox(string filePath, RichTextBox rtb)
        {
            string ext = Path.GetExtension(filePath).ToLowerInvariant();
            if (ext == ".rtf")
            {
                rtb.SaveFile(filePath, RichTextBoxStreamType.RichText);
                return;
            }
            if (ext == ".txt")
            {
                File.WriteAllText(filePath, rtb.Text, Encoding.UTF8);
                return;
            }

            // Write clean OpenXML .docx
            if (File.Exists(filePath)) File.Delete(filePath);
            using (var zip = ZipFile.Open(filePath, ZipArchiveMode.Create))
            {
                AddTextEntry(zip, "[Content_Types].xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                    "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
                    "</Types>");

                AddTextEntry(zip, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
                    "</Relationships>");

                var body = new XElement(W + "body");
                foreach (var line in rtb.Lines)
                {
                    body.Add(new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), line))));
                }
                var documentXml = new XDocument(
                    new XDeclaration("1.0", "UTF-8", "yes"),
                    new XElement(W + "document", new XAttribute(XNamespace.Xmlns + "w", W.NamespaceName), body)
                );
                AddTextEntry(zip, "word/document.xml", documentXml.ToString(SaveOptions.DisableFormatting));
            }
        }

        private static void AddTextEntry(ZipArchive zip, string entryName, string content)
        {
            var entry = zip.CreateEntry(entryName);
            using (var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false)))
            {
                writer.Write(content);
            }
        }
    }
}
