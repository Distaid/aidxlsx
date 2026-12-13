// Keep this file CodeMaid organised and cleaned
using Aid.Xlsx.Infrastructure.Utilities;
using Aid.Xlsx.Model.Protection;

namespace Aid.Xlsx.Model.Workbooks;

internal class XlsxFileSharing : IXlsxFileSharing
{
    public bool ReadOnlyRecommended { get; set; }

    public string? UserName { get; set; }

    public bool HasWriteReservationPassword => !string.IsNullOrEmpty(WriteReservationPasswordHash);

    internal string? WriteReservationPasswordHash { get; set; }

    public void SetWriteReservationPassword(string password)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(password);
        var hash = CryptographicAlgorithms.GetPasswordHash(XlsxProtectionAlgorithm.Algorithm.SimpleHash, password);
        WriteReservationPasswordHash = hash.PadLeft(4, '0');
    }

    public void ClearWriteReservationPassword()
    {
        WriteReservationPasswordHash = null;
    }
}
