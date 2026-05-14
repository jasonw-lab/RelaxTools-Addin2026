using System;
using System.IO;
using System.Text;

namespace RelaxToolsNext.Features.CsvRead;

/// <summary>
/// F1-08 CSV 読込のテスト可能なロジック。
/// 文字エンコード判定とテキスト分解を担当。Parse は CsvPaste.CsvPasteCore に委譲。
/// </summary>
public static class CsvReadCore
{
    /// <summary>
    /// バイト列から文字エンコードを推定する。
    /// 優先順: UTF-8 BOM → UTF-16 LE BOM → UTF-16 BE BOM → UTF-8 妥当性チェック → Shift-JIS (CP932) フォールバック。
    /// </summary>
    public static Encoding DetectEncoding(byte[] bytes)
    {
        ArgumentNullException.ThrowIfNull(bytes);

        if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
            return new UTF8Encoding(true);
        if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
            return Encoding.Unicode; // UTF-16 LE
        if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
            return Encoding.BigEndianUnicode;

        // UTF-8 として妥当か検証
        if (IsValidUtf8(bytes)) return new UTF8Encoding(false);

        // フォールバック: Shift-JIS (Code Page 932)
        try { return Encoding.GetEncoding(932); }
        catch { return Encoding.UTF8; } // 932 が登録されていない環境は UTF-8 で続行
    }

    /// <summary>
    /// バイト列を指定エンコードでデコードし、文字列を返す。先頭の BOM は剥がす。
    /// </summary>
    public static string Decode(byte[] bytes, Encoding encoding)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        ArgumentNullException.ThrowIfNull(encoding);
        var text = encoding.GetString(bytes);
        if (text.Length > 0 && text[0] == '﻿') text = text.Substring(1);
        return text;
    }

    /// <summary>
    /// ファイルパスからエンコード自動判定でテキストを読み込む。
    /// </summary>
    public static string ReadFile(string path)
    {
        if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("パスが空です。", nameof(path));
        if (!File.Exists(path)) throw new FileNotFoundException("ファイルが見つかりません。", path);
        var bytes = File.ReadAllBytes(path);
        var encoding = DetectEncoding(bytes);
        return Decode(bytes, encoding);
    }

    private static bool IsValidUtf8(byte[] bytes)
    {
        // 簡易判定: UTF-8 BOM なしで decoder にかけて例外/置換が起きないか
        try
        {
            var decoder = new UTF8Encoding(false, true).GetDecoder();
            var chars = new char[bytes.Length];
            decoder.GetChars(bytes, 0, bytes.Length, chars, 0, flush: true);
            return true;
        }
        catch (DecoderFallbackException)
        {
            return false;
        }
    }
}
