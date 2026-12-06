using System;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using QRCoder;

namespace Impulse.Controllers
{
    [ApiController]
    [Route("api/qr")]
    public class QrCodeController : ControllerBase
    {
        /// <summary>
        /// Generates a crisp PNG QR code for any payload (LotNo, EntryID, prefixed code, URL, etc.).
        /// Designed for Crystal Reports Graphic Location formulas:
        ///   "http://127.0.0.1:8080/api/qr?data=" + URLEncode({VendIssdDetail.LotNo})
        /// </summary>
        [HttpGet]
        [AllowAnonymous]
        public IActionResult GetQrCode(
            [FromQuery] string? data = null,
            [FromQuery] string? text = null,
            [FromQuery] int size = 10,
            [FromQuery] string ecc = "M")
        {
            var payload = !string.IsNullOrWhiteSpace(data) ? data.Trim() : text?.Trim();
            if (string.IsNullOrWhiteSpace(payload))
            {
                return BadRequest("Query parameter 'data' is required.");
            }

            if (payload.Length > 1000)
            {
                return BadRequest("QR payload exceeds maximum length of 1000 characters.");
            }

            var eccLevel = ecc?.Trim().ToUpperInvariant() switch
            {
                "L" => QRCodeGenerator.ECCLevel.L,
                "Q" => QRCodeGenerator.ECCLevel.Q,
                "H" => QRCodeGenerator.ECCLevel.H,
                _ => QRCodeGenerator.ECCLevel.M
            };

            int pixelsPerModule = Math.Clamp(size, 4, 25);

            using var generator = new QRCodeGenerator();
            using var qrData = generator.CreateQrCode(payload, eccLevel);
            using var qrCode = new PngByteQRCode(qrData);
            byte[] pngBytes = qrCode.GetGraphic(pixelsPerModule);

            Response.Headers["Cache-Control"] = "public, max-age=86400";
            return File(pngBytes, "image/png");
        }
    }
}
