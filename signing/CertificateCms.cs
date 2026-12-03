// PDFQuickSign Windows-native per-user certificate bridge (.NET Framework 4.7.2+).
// Build once with csc.exe on the developer's Windows machine. Never compile at runtime.
// Signing uses the non-exportable key via Microsoft Windows CNG/CAPI provider.
// Offline signing performs local chain verification WITHOUT an online revocation check.
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Security.Cryptography.Pkcs;
using System.Security.Cryptography.X509Certificates;
using System.Text;

internal static class CertificateCms
{
    private const string DocumentSigningOid = "1.3.6.1.4.1.311.10.3.12";
    private const string RsaOid = "1.2.840.113549.1.1.1";
    private const string Sha256Oid = "2.16.840.1.101.3.4.2.1";

    [DllImport("secur32.dll", CharSet = CharSet.Unicode, SetLastError = true, EntryPoint = "GetUserNameExW")]
    private static extern bool GetUserNameEx(int format, StringBuilder name, ref uint size);

    private static string WindowsUpn()
    {
        uint size = 1024;
        StringBuilder buf = new StringBuilder((int)size);
        return GetUserNameEx(8, buf, ref size) ? buf.ToString().Trim() : "";
    }

    private static bool IsDocumentSigningCertificate(X509Certificate2 cert, string windowsUpn, out string reason)
    {
        reason = "";
        string upn = cert.GetNameInfo(X509NameType.UpnName, false).Trim();
        if (String.IsNullOrWhiteSpace(windowsUpn)) { reason = "Windows AD UPN unavailable"; return false; }
        if (!String.Equals(upn, windowsUpn, StringComparison.OrdinalIgnoreCase))
        { reason = "Certificate UPN is not current Windows user"; return false; }
        DateTime now = DateTime.Now;
        if (now < cert.NotBefore || now > cert.NotAfter)
        { reason = "Certificate expired or not yet valid"; return false; }
        if (!cert.HasPrivateKey) { reason = "Private key missing"; return false; }
        if (cert.PublicKey.Oid == null || cert.PublicKey.Oid.Value != RsaOid)
        { reason = "Only RSA signing certificates are supported"; return false; }
        bool properUsage = false;
        bool foundKeyUsage = false;
        bool foundEku = false;
        foreach (X509Extension ext in cert.Extensions)
        {
            X509KeyUsageExtension ku = ext as X509KeyUsageExtension;
            if (ku != null)
            {
                foundKeyUsage = true;
                properUsage = (ku.KeyUsages & (X509KeyUsageFlags.DigitalSignature | X509KeyUsageFlags.NonRepudiation)) != 0;
            }
            X509EnhancedKeyUsageExtension eku = ext as X509EnhancedKeyUsageExtension;
            if (eku != null)
            {
                if (eku.EnhancedKeyUsages.Count == 0) foundEku = true;
                foreach (Oid oid in eku.EnhancedKeyUsages)
                    if (oid.Value == DocumentSigningOid || oid.Value == "1.3.6.1.5.5.7.3.4" || oid.Value == "1.3.6.1.5.5.7.3.2") foundEku = true;
            }
        }
        if (!foundKeyUsage || !properUsage) { reason = "KeyUsage must allow digital signature"; return false; }
        if (!foundEku) { reason = "Certificate EKU does not allow Document Signing or User Signing"; return false; }
        // Offline mode: Windows chain roots must be installed, but CRL/OCSP is not queried.
        using (X509Chain chain = new X509Chain())
        {
            chain.ChainPolicy.RevocationMode = X509RevocationMode.NoCheck;
            chain.ChainPolicy.VerificationFlags = X509VerificationFlags.NoFlag;
            chain.ChainPolicy.UrlRetrievalTimeout = TimeSpan.Zero;
            if (!chain.Build(cert))
            {
                reason = "Windows certificate chain is not trusted/cached: " +
                         String.Join(", ", chain.ChainStatus.Select(s => s.Status.ToString()));
                return false;
            }
        }
        return true;
    }

    private static List<X509Certificate2> Candidates()
    {
        string upn = WindowsUpn();
        List<X509Certificate2> accepted = new List<X509Certificate2>();
        using (X509Store store = new X509Store(StoreName.My, StoreLocation.CurrentUser))
        {
            store.Open(OpenFlags.ReadOnly | OpenFlags.OpenExistingOnly);
            foreach (X509Certificate2 cert in store.Certificates)
            {
                string reason;
                if (IsDocumentSigningCertificate(cert, upn, out reason))
                    accepted.Add(cert);
                else
                    cert.Dispose();
            }
        }
        return accepted.OrderByDescending(c => c.NotAfter).ThenBy(c => c.Thumbprint).ToList();
    }

    private static X509Certificate2 Choose(string thumbprint)
    {
        List<X509Certificate2> valid = Candidates();
        if (!String.IsNullOrWhiteSpace(thumbprint))
            valid = valid.Where(c => String.Equals(c.Thumbprint.Replace(" ", ""),
                thumbprint.Replace(" ", ""), StringComparison.OrdinalIgnoreCase)).ToList();
        if (valid.Count == 0) throw new NoCertificateException("No matching personal Document Signing certificate");
        return valid[0];
    }

    private static void PrintIdentity(X509Certificate2 cert, bool includeDer)
    {
        Console.WriteLine("CERT_READY");
        Console.WriteLine("CERT_UPN=" + cert.GetNameInfo(X509NameType.UpnName, false));
        Console.WriteLine("THUMBPRINT=" + cert.Thumbprint);
        Console.WriteLine("SUBJECT=" + cert.Subject);
        Console.WriteLine("ISSUER=" + cert.Issuer);
        Console.WriteLine("EXPIRES_UTC=" + cert.NotAfter.ToUniversalTime().ToString("o"));
        Console.WriteLine("KEY_ALGORITHM=RSA");
        Console.WriteLine("REVOCATION_STATUS=NOT_CHECKED_OFFLINE");
        if (!includeDer) return;
        Console.WriteLine("CERT_DER_BASE64=" + Convert.ToBase64String(cert.RawData));
        using (X509Chain chain = new X509Chain())
        {
            chain.ChainPolicy.RevocationMode = X509RevocationMode.NoCheck;
            chain.ChainPolicy.VerificationFlags = X509VerificationFlags.NoFlag;
            chain.ChainPolicy.UrlRetrievalTimeout = TimeSpan.Zero;
            if (!chain.Build(cert)) throw new CryptographicException("Windows chain verification failed");
            for (int i = 1; i < chain.ChainElements.Count; i++)
            {
                X509Certificate2 item = chain.ChainElements[i].Certificate;
                if (String.Equals(item.Subject, item.Issuer, StringComparison.OrdinalIgnoreCase)) continue;
                Console.WriteLine("CHAIN_DER_BASE64=" + Convert.ToBase64String(item.RawData));
            }
        }
    }

    private sealed class NoCertificateException : Exception
    {
        public NoCertificateException(string value) : base(value) { }
    }

    private static void EnsureInput(string path, long sizeLimit)
    {
        FileInfo input = new FileInfo(Path.GetFullPath(path));
        if (!input.Exists || input.Length <= 0 || input.Length > sizeLimit)
            throw new IOException("Invalid input file or size limit exceeded");
    }

    private static int Execute(string[] args)
    {
        string op = args[0].ToLowerInvariant();
        if (op == "/diagnose")
        {
            // Diagnostic only: include rejected CurrentUser certificates and the reason.
            // Never export or access private-key bytes; no CA enrollment happens here.
            string upn = WindowsUpn();
            using (X509Store store = new X509Store(StoreName.My, StoreLocation.CurrentUser))
            {
                store.Open(OpenFlags.ReadOnly | OpenFlags.OpenExistingOnly);
                foreach (X509Certificate2 cert in store.Certificates)
                {
                    string reason = "";
                    bool eligible = false;
                    try { eligible = IsDocumentSigningCertificate(cert, upn, out reason); }
                    catch (Exception exc) { reason = "Certificate inspection failed: " + exc.GetType().Name; }
                    Console.WriteLine("CERT_BEGIN");
                    Console.WriteLine("SUBJECT=" + cert.Subject.Replace("\r", " ").Replace("\n", " "));
                    Console.WriteLine("ISSUER=" + cert.Issuer.Replace("\r", " ").Replace("\n", " "));
                    Console.WriteLine("EXPIRES_UTC=" + cert.NotAfter.ToUniversalTime().ToString("o"));
                    Console.WriteLine("THUMBPRINT=" + cert.Thumbprint);
                    Console.WriteLine("HAS_PRIVATE_KEY=" + (cert.HasPrivateKey ? "True" : "False"));
                    Console.WriteLine("IDENTITY_MATCH=" +
                        (String.Equals(cert.GetNameInfo(X509NameType.UpnName, false).Trim(), upn,
                            StringComparison.OrdinalIgnoreCase) && !String.IsNullOrWhiteSpace(upn) ? "True" : "False"));
                    Console.WriteLine("STATUS=" + (eligible ? "ready" : "not_eligible"));
                    Console.WriteLine("REASON=" + (eligible ? "Eligible for document signing" :
                        reason.Replace("\r", " ").Replace("\n", " ")));
                    Console.WriteLine("CERT_END");
                }
            }
            return 0;
        }
        if (op == "/list")
        {
            foreach (X509Certificate2 cert in Candidates())
            {
                Console.WriteLine("CERT_BEGIN");
                PrintIdentity(cert, false);
                Console.WriteLine("CERT_END");
                cert.Dispose();
            }
            return 0;
        }
        if (op == "/find" || op == "/info")
        {
            using (X509Certificate2 cert = Choose(args.Length > 1 ? args[1] : ""))
                PrintIdentity(cert, op == "/info");
            return 0;
        }
        if (op == "/rawsign")
        {
            if (args.Length < 3 || args.Length > 4) return 2;
            EnsureInput(args[1], 1024 * 1024);
            using (X509Certificate2 cert = Choose(args.Length > 3 ? args[3] : ""))
            using (RSA rsa = cert.GetRSAPrivateKey())
            {
                if (rsa == null) throw new CryptographicException("Windows private key cannot be opened");
                byte[] input = File.ReadAllBytes(args[1]);
                byte[] signature = rsa.SignData(input, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
                if (!rsa.VerifyData(input, signature, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1))
                    throw new CryptographicException("Local RSA verification failed");
                // Exclusive creation: never overwrite an arbitrary existing path.
                using (FileStream stream = new FileStream(args[2], FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    stream.Write(signature, 0, signature.Length);
                Console.WriteLine("RAW_SIGNATURE_CREATED");
                Console.WriteLine("THUMBPRINT=" + cert.Thumbprint);
            }
            return 0;
        }
        if (op == "/sign")
        {
            if (args.Length < 3 || args.Length > 4) return 2;
            EnsureInput(args[1], 200 * 1024 * 1024);
            using (X509Certificate2 cert = Choose(args.Length > 3 ? args[3] : ""))
            {
                byte[] data = File.ReadAllBytes(args[1]);
                SignedCms cms = new SignedCms(new ContentInfo(data), true);
                CmsSigner signer = new CmsSigner(SubjectIdentifierType.IssuerAndSerialNumber, cert);
                signer.DigestAlgorithm = new Oid(Sha256Oid);
                signer.IncludeOption = X509IncludeOption.ExcludeRoot;
                cms.ComputeSignature(signer, false);
                byte[] encoded = cms.Encode();
                using (FileStream stream = new FileStream(args[2], FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    stream.Write(encoded, 0, encoded.Length);
                Console.WriteLine("CMS_SIGNED");
                PrintIdentity(cert, false);
            }
            return 0;
        }
        if (op == "/verify")
        {
            if (args.Length != 3) return 2;
            EnsureInput(args[1], 200 * 1024 * 1024);
            EnsureInput(args[2], 1024 * 1024);
            SignedCms cms = new SignedCms(new ContentInfo(File.ReadAllBytes(args[1])), true);
            cms.Decode(File.ReadAllBytes(args[2]));
            cms.CheckSignature(true); // Cryptographic integrity, NOT revocation/trust verification.
            if (cms.SignerInfos.Count != 1 || cms.SignerInfos[0].Certificate == null)
                throw new CryptographicException("Expected exactly one CMS signer with certificate");
            X509Certificate2 cert = cms.SignerInfos[0].Certificate;
            Console.WriteLine("CMS_VERIFIED");
            Console.WriteLine("THUMBPRINT=" + cert.Thumbprint);
            Console.WriteLine("CERT_UPN=" + cert.GetNameInfo(X509NameType.UpnName, false));
            Console.WriteLine("REVOCATION_STATUS=NOT_CHECKED_OFFLINE");
            return 0;
        }
        Console.Error.WriteLine("Unsupported command");
        return 2;
    }

    public static int Main(string[] args)
    {
        if (args == null || args.Length == 0) return 2;
        try { return Execute(args); }
        catch (NoCertificateException exc)
        {
            Console.WriteLine("NO_CERT");
            Console.WriteLine("DETAIL=" + exc.Message);
            return 20;
        }
        catch (Exception exc)
        {
            Console.Error.WriteLine("PDFQuickSign Windows certificate error: " + exc.Message);
            return 1;
        }
    }
}
