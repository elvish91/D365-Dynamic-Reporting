using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using Newtonsoft.Json.Linq;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Web.UI.WebControls;
using System.Xml.Linq;

namespace Elvis_PluginDownloadReport_PDF_DOCX
{
    public class GetReportPlugin : IPlugin
    {
        private readonly HashSet<string> skipFields = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
    {   "createdby",
        "modifiedby",
        "ownerid",
        "owninguser",
        "owningteam",
        "owningbusinessunit",
        "businessunitid",
        "createdonbehalfby",
        "modifiedonbehalfby"};

        bool IsGuid(string guidString)
        {
          
            Guid _guid;
            
            var isValid = Guid.TryParse(guidString, out _guid);

            return isValid;
        }
       
       
        string ReplaceWrongUnicode(string input)
        {

            if (string.IsNullOrWhiteSpace(input))
                return string.Empty;

            return input
                .Replace('\u00A0', ' ')
                .Replace('\u2007', ' ')
                .Replace('\u202F', ' ')
                .Replace('\u200B', ' ')
                .Replace('\uFEFF', ' ')
                .Trim();

        }

        public void Execute(IServiceProvider serviceProvider)
        {
            var context = (IPluginExecutionContext)serviceProvider.GetService(typeof(IPluginExecutionContext));
            var factory = (IOrganizationServiceFactory)serviceProvider.GetService(typeof(IOrganizationServiceFactory));
            var service = factory.CreateOrganizationService(context.UserId);
            var tracing = (ITracingService)serviceProvider.GetService(typeof(ITracingService));

            try
            {
                if (!context.InputParameters.Contains("requestJson"))
                    throw new InvalidPluginExecutionException("Missing requestJson");

                var request = JObject.Parse((string)context.InputParameters["requestJson"]);
                string action = request["action"]?.ToString();

                switch (action)
                {
                    case "init":
                        HandleInit(service, context, request, tracing);
                        break;
                    case "generate":
                        HandleGenerate(service, context, request, tracing);
                        break;
                    case "getRelatedReportParameters":
                        HandleGetRelatedParameters(service, context, request, tracing);
                        break;
                    default:
                        throw new InvalidPluginExecutionException($"Unknown action: {action}");
                }
            }
            catch (Exception ex)
            {
                tracing.Trace("Plugin Exception: {0}", ex.ToString());
                throw new InvalidPluginExecutionException($"Plugin Error: {ex.Message}");
            }
        }

       
        private void HandleInit(IOrganizationService service, IPluginExecutionContext context, JObject request, ITracingService tracing)
        {
            tracing.Trace("HandleInit started");
            string entityName = request["entityName"]?.ToString();
            tracing.Trace("EntityName: {0}", entityName);

            if (string.IsNullOrWhiteSpace(entityName))
                throw new InvalidPluginExecutionException("entityName is required for init");

            var reports = GetReports(service, entityName, tracing);
            tracing.Trace("Reports count: {0}", reports.Count);

            context.OutputParameters["resultJson"] = new JObject
            {
                ["reports"] = reports
            }.ToString();
        }

        private JArray GetReports(IOrganizationService service, string entityName, ITracingService tracing)
        {
            tracing.Trace("GetReports started for entity: {0}", entityName);
            var result = new JArray();

            var query = new QueryExpression("report")
            {
                ColumnSet = new ColumnSet("name", "reportid")
            };

            var link = query.AddLink("reportentity", "reportid", "reportid");
            link.LinkCriteria.AddCondition("objecttypecode", ConditionOperator.Equal, entityName);

            var reports = service.RetrieveMultiple(query).Entities;
            tracing.Trace("Reports retrieved: {0}", reports.Count);

            foreach (var r in reports)
            {
                var name = r.GetAttributeValue<string>("name");
                result.Add(new JObject
                {
                    ["reportId"] = r.Id,
                    ["reportName"] = name
                });
            }

            return result;
        }

        
        private void HandleGetRelatedParameters(IOrganizationService service, IPluginExecutionContext context, JObject request, ITracingService tracing)
        {
            tracing.Trace("HandleGetRelatedParameters started");
            Guid reportId = Guid.Parse(request["reportId"].ToString());
            var result = GetRelatedReportParameters(service, reportId, tracing);
            context.OutputParameters["resultJson"] = result.ToString();
        }

        private JObject GetRelatedReportParameters(IOrganizationService service, Guid reportId, ITracingService tracing)
        {
            tracing.Trace($"GetRelatedReportParameters started. Mode= 1, ReportId={reportId}");

            // Create the simulated result object
            var result = new JObject
            {
                ["required"] = new JArray(),
                ["optional"] = new JArray()
            };

            try
            {
                // Simulate "DateFrom" and "DateTo" as required parameters
                var requiredParams = new List<(string Name, string Type)>
                {
                    ("DateFrom", "DateTime"),
                    ("DateTo", "DateTime")
                };

                foreach (var p in requiredParams)
                {
                    tracing.Trace($"Adding Required Parameter: Name={p.Name}, Type={p.Type}");
                    var param = new JObject
                    {
                        ["name"] = p.Name,
                        ["type"] = p.Type,
                        ["required"] = true
                    };
                    ((JArray)result["required"]).Add(param);
                }

                // Simulate "IncludeInactive" as optional parameter
                var optionalParams = new List<(string Name, string Type)>
                {
                    ("IncludeInactive", "Boolean")
                };

                foreach (var p in optionalParams)
                {
                    tracing.Trace($"Adding Optional Parameter: Name={p.Name}, Type={p.Type}");
                    var param = new JObject
                    {
                        ["name"] = p.Name,
                        ["type"] = p.Type,
                        ["required"] = false
                    };
                    ((JArray)result["optional"]).Add(param);
                }

                tracing.Trace("GetRelatedReportParameters completed successfully.");
            }
            catch (Exception ex)
            {
                tracing.Trace("Error in GetRelatedReportParameters: " + ex.Message);
            }

            return result;
        }


        private void HandleGenerate(IOrganizationService service, IPluginExecutionContext context, JObject request, ITracingService tracing)
        {
            int mode = request["mode"].Value<int>();
            int fileType = request["fileType"].Value<int>();
            Guid recordId = Guid.Parse(request["recordId"].ToString());
            string entityName = request["entityName"].ToString();
            string requestParameters = request["parameters"]?.ToString();
          
            var entity = service.Retrieve(entityName, recordId, new ColumnSet(true));
            var data_mode1 = NormalizeForMode1(tracing, requestParameters);
            var data_mode2 = NormalizeMode2(entity, tracing);
            string title = mode == 1 ? $"Report_{DateTime.Now:yyyyMMdd_HHmm}" : $"Report Data for {entityName}_{DateTime.Now:yyyyMMdd_HHmm}";

            byte[] file = mode==1
                ? (fileType==1?GeneratePdfReportMode1(title, data_mode1, tracing):GenerateDocxReportMode1(title, data_mode1, tracing))
                : (fileType == 1 ? GeneratePdfReportMode2(title, data_mode2, tracing) : GenerateDocxReportMode2(title, data_mode2, tracing));

            context.OutputParameters["resultJson"] = new JObject
            {
                ["fileContent"] = Convert.ToBase64String(file),
                ["fileName"] = (mode == 1 ? $"Report_{DateTime.Now:yyyyMMdd_HHmm}" : $"Report_EntityData_{entityName}_{DateTime.Now:yyyyMMdd_HHmm}") + (fileType == 1 ? ".pdf" : ".docx")
            }.ToString();
        }

        private Dictionary<string, object> NormalizeForMode1( ITracingService tracing,string json_parameters = null)
        {
            tracing.Trace("NormalizeForMode1: Building fixed SSRS permission message");

            var data = new Dictionary<string, object>();

            data["Report Mode"] = "SSRS Report (Simulation)";
            data["Environment"] = "DEV Azure SSRS";

            data["Status"] = "Access not available";
            data["Description"] = "This report cannot be generated because access to SSRS is not configured.";

            data["Requirement 1"] = "User must have access to SSRS Report Server URL";
            data["Requirement 2"] = "Azure AD application must be configured";
            data["Requirement 3"] = "Client ID and Client Secret must be provided";
            data["Requirement 4"] = "Bearer token authentication must be implemented";

            data["Permission Needed"] = "Execute SSRS reports";

           

            if (!string.IsNullOrWhiteSpace(json_parameters))
            {
                JObject jObj = JObject.Parse(json_parameters);

                // Create dictionary
                Dictionary<string, object> parameters = new Dictionary<string, object>();

                foreach (var prop in jObj.Properties())
                {
                    JToken token = prop.Value;

                    object value;

                    switch (token.Type)
                    {
                        case JTokenType.Boolean:
                            value = token.ToObject<bool>();
                            break;
                        case JTokenType.Integer:
                            value = token.ToObject<int>();
                            break;
                        case JTokenType.Float:
                            value = token.ToObject<double>();
                            break;
                        case JTokenType.Date:
                            value = token.ToObject<DateTime>();
                            break;
                        default:
                            value = token.ToString();
                            break;
                    }

                    parameters[prop.Name] = value;
                }

                data["--- Selected Parameters ---"] = "";

                foreach (var p in parameters)
                {
                    var value = p.Value == null ? "" : p.Value.ToString();
                    data[p.Key] = value;
                }
            }

            data["Note"] = "Contact system administrator to enable SSRS integration.";

            return data;
        }
        private Dictionary<string, object> NormalizeMode2(Entity e, ITracingService tracing)
        {
            var dict = new Dictionary<string, object>();

            foreach (var a in e.Attributes)
            {
                if (skipFields.Contains(a.Key))
                    continue;

                var value = a.Value;
                if (value == null)
                    continue;

               

                // Lookup (EntityReference)
                if (value is EntityReference er)
                {
                    if (!string.IsNullOrWhiteSpace(er.Name))
                        dict[a.Key] = ReplaceWrongUnicode(er.Name);

                    continue;
                }

                // OptionSet
                if (value is OptionSetValue osv)
                {
                    dict[a.Key] = osv.Value;
                    continue;
                }

                // Money
                if (value is Money money)
                {
                    dict[a.Key] = money.Value;
                    continue;
                }

                // DateTime
                if (value is DateTime dt)
                {
                    dict[a.Key] = dt.ToString("yyyy-MM-dd HH:mm");
                    continue;
                }

                // Boolean
                if (value is bool b)
                {
                    dict[a.Key] = b ? "Yes" : "No";
                    continue;
                }

                if (value is Guid)
                    continue;

                if (value is string str && IsGuid(str))
                    continue;

                // Fallback
                dict[a.Key] = value.ToString();
            }

            return dict;
        }
        private byte[] GeneratePdfReportMode1(string title, Dictionary<string, object> data, ITracingService tracing)
        {
            var document = new PdfDocument();
            var page = document.AddPage();
            var gfx = XGraphics.FromPdfPage(page);
            var titleFont = new XFont("Verdana", 14, XFontStyle.Bold);
            var font = new XFont("Verdana", 10, XFontStyle.Regular);

            double y = 40;

            // Cleaned title
            gfx.DrawString(CleanString(title), titleFont, XBrushes.Black,
                new XRect(40, y, page.Width - 80, 20), XStringFormats.TopLeft);
            y += 30;

            foreach (var kvp in data)
            {
                string line = $"{CleanString(kvp.Key)}: {CleanString(FormatValue(kvp.Value))}";
                gfx.DrawString(line, font, XBrushes.Black,
                    new XRect(40, y, page.Width - 80, 20), XStringFormats.TopLeft);
                y += 20;

                if (y > page.Height - 40)
                {
                    page = document.AddPage();
                    gfx = XGraphics.FromPdfPage(page);
                    y = 40;
                }
            }

            using (var stream = new MemoryStream())
            {
                document.Save(stream, false);
                return stream.ToArray();
            }
        }

        private byte[] GenerateDocxReportMode1(string title, Dictionary<string, object> data, ITracingService tracing)
        {
            using (var mem = new MemoryStream())
            {
                using (var doc = WordprocessingDocument.Create(mem, WordprocessingDocumentType.Document, true))
                {
                    // Add main document part
                    var mainPart = doc.AddMainDocumentPart();
                    mainPart.Document = new Document();

                    // Add Body
                    var body = mainPart.Document.AppendChild(new Body());

                    // Add title as a paragraph
                    var paraTitle = new Paragraph(
                        new ParagraphProperties(
                            new Justification() { Val = JustificationValues.Left }
                        ),
                        new Run(
                            new RunProperties(
                                new Bold(),
                                new DocumentFormat.OpenXml.Wordprocessing.FontSize() { Val = "28" } // 14pt
                            ),
                            new Text(CleanString(title)) { Space = SpaceProcessingModeValues.Preserve }
                        )
                    );
                    body.AppendChild(paraTitle);

                    // Add spacing paragraph
                    body.AppendChild(new Paragraph(new Run(new Text(""))));

                    // Add key-value pairs
                    foreach (var kvp in data)
                    {
                        string keyStr = CleanString(kvp.Key);
                        string valueStr = CleanString(FormatValue(kvp.Value));

                        var para = new Paragraph(
                            new ParagraphProperties(
                                new Justification() { Val = JustificationValues.Left }
                            ),
                            new Run(
                                new Text($"{keyStr}: {valueStr}") { Space = SpaceProcessingModeValues.Preserve }
                            )
                        );

                        body.AppendChild(para);
                    }

                    // Save document
                    mainPart.Document.Save();
                }

                return mem.ToArray();
            }
        }

        private byte[] GeneratePdfReportMode2(string title, Dictionary<string, object> data, ITracingService tracing)
        {
            var document = new PdfDocument();
            var page = document.AddPage();
            var gfx = XGraphics.FromPdfPage(page);
            var titleFont = new XFont("Verdana", 14, XFontStyle.Bold);
            var font = new XFont("Verdana", 10, XFontStyle.Regular);

            double y = 40;

            // Cleaned title
            gfx.DrawString(CleanString(title), titleFont, XBrushes.Black,
                new XRect(40, y, page.Width - 80, 20), XStringFormats.TopLeft);
            y += 30;

            foreach (var kvp in data)
            {
                string line = $"{CleanString(kvp.Key)}: {CleanString(FormatValue(kvp.Value))}";
                gfx.DrawString(line, font, XBrushes.Black,
                    new XRect(40, y, page.Width - 80, 20), XStringFormats.TopLeft);
                y += 20;

                if (y > page.Height - 40)
                {
                    page = document.AddPage();
                    gfx = XGraphics.FromPdfPage(page);
                    y = 40;
                }
            }

            using (var stream = new MemoryStream())
            {
                document.Save(stream, false);
                return stream.ToArray();
            }
        }

        private byte[] GenerateDocxReportMode2(string title, Dictionary<string, object> data, ITracingService tracing)
        {
            using (var mem = new MemoryStream())
            {
                using (var doc = WordprocessingDocument.Create(mem, WordprocessingDocumentType.Document, true))
                {
                    // Add main document part
                    var mainPart = doc.AddMainDocumentPart();
                    mainPart.Document = new Document();

                    // Add Body
                    var body = mainPart.Document.AppendChild(new Body());

                    // Add title as a paragraph
                    var paraTitle = new Paragraph(
                        new ParagraphProperties(
                            new Justification() { Val = JustificationValues.Left }
                        ),
                        new Run(
                            new RunProperties(
                                new Bold(),
                                new DocumentFormat.OpenXml.Wordprocessing.FontSize() { Val = "28" } // 14pt
                            ),
                            new Text(CleanString(title)) { Space = SpaceProcessingModeValues.Preserve }
                        )
                    );
                    body.AppendChild(paraTitle);

                    // Add spacing paragraph
                    body.AppendChild(new Paragraph(new Run(new Text(""))));

                    // Add key-value pairs
                    foreach (var kvp in data)
                    {
                        string keyStr = CleanString(kvp.Key);
                        string valueStr = CleanString(FormatValue(kvp.Value));

                        var para = new Paragraph(
                            new ParagraphProperties(
                                new Justification() { Val = JustificationValues.Left }
                            ),
                            new Run(
                                new Text($"{keyStr}: {valueStr}") { Space = SpaceProcessingModeValues.Preserve }
                            )
                        );

                        body.AppendChild(para);
                    }

                    // Save document
                    mainPart.Document.Save();
                }

                return mem.ToArray();
            }
        }

        private string CleanString(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                return string.Empty;

            var sb = new StringBuilder();
            foreach (char c in input)
            {
                if (char.IsWhiteSpace(c) || IsSpecialSpace(c))
                    sb.Append(' ');
                else
                    sb.Append(c);
            }

            return sb.ToString().Trim();
        }

        private bool IsSpecialSpace(char c)
        {
            switch (c)
            {
                case '\u00A0': // non-breaking space
                case '\u2000':
                case '\u2001':
                case '\u2002':
                case '\u2003':
                case '\u2004':
                case '\u2005':
                case '\u2006':
                case '\u2007':
                case '\u2008':
                case '\u2009':
                case '\u200A':
                case '\u202F':
                case '\u205F':
                case '\u3000':
                case '\u200B':
                case '\uFEFF':
                    return true;
                default:
                    return false;
            }
        }

      

        private string FormatValue(object value)
        {
            if (value == null) return "-";
            if (value is EntityReference er) return er.Name ?? er.Id.ToString();
            if (value is OptionSetValue opt) return opt.Value.ToString();
            if (value is Money money) return money.Value.ToString("0.00");
            if (value is DateTime dt) return dt.ToString("yyyy-MM-dd HH:mm");
            if (value is bool b) return b ? "Yes" : "No";
            return value.ToString();
        }
    }
}