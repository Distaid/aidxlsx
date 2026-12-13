// Keep this file CodeMaid organised and cleaned
namespace Aid.Xlsx.Model.Workbooks;

public interface IXlsxFileSharing
{
    /// <summary>
    /// Gets a value indicating whether the file has a write-reservation password.
    /// </summary>
    /// <remarks>The password itself is not stored in the workbook; only its legacy hash is.</remarks>
    bool HasWriteReservationPassword { get; }

    bool ReadOnlyRecommended { get; set; }

    string? UserName { get; set; }

    /// <summary>
    /// Sets a password that a spreadsheet application asks for before saving changes.
    /// </summary>
    /// <remarks>
    /// The workbook stores the legacy 16-bit hash of the password. This is not encryption and
    /// does not protect the file from being read or edited by other tools.
    /// </remarks>
    /// <exception cref="ArgumentException"><paramref name="password"/> is empty or whitespace.</exception>
    void SetWriteReservationPassword(string password);

    /// <summary>
    /// Removes the write-reservation password hash from the workbook.
    /// </summary>
    void ClearWriteReservationPassword();
}
