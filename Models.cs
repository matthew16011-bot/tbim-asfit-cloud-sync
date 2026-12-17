namespace AsfitSummaryTool;

public sealed class TbimLinkEntry
{
    public int Row { get; init; }
    public string ScannedDate { get; init; } = "";
    public string RawDrawingNo { get; init; } = "";
    public string RawRoomNo { get; init; } = "";
    public List<string> Urls { get; init; } = [];
    public string Password { get; init; } = "";
    public string Editor { get; init; } = "";
    public string Remark { get; init; } = "";
    public HashSet<string> CoreDrawings { get; init; } = [];
    public HashSet<string> RoomCodes { get; init; } = [];
    public HashSet<string> SuspectedRoomCodes { get; init; } = [];
    public List<string> ExactMatches { get; } = [];
    public List<string> SuspectedMatches { get; } = [];
}

public sealed class LocalDrawingFile
{
    public string FullPath { get; init; } = "";
    public string RelativePath { get; init; } = "";
    public string FileName { get; init; } = "";
    public string Extension { get; init; } = "";
    public string CoreDrawing { get; init; } = "";
}

public sealed class PlantroomRecord
{
    public string Zone { get; init; } = "";
    public int AsfitRow { get; init; }
    public string Trade { get; init; } = "";
    public string Batch { get; init; } = "";
    public string DrawingNo { get; init; } = "";
    public string DrawingTitle { get; init; } = "";
    public string ExtractedRooms { get; init; } = "";
    public string Teams { get; init; } = "";
    public string HandMarkup { get; init; } = "";
    public string PointCloudDate { get; init; } = "";
    public string SentToBim { get; init; } = "";
    public string RecvFromBim { get; init; } = "";
    public string Submission { get; init; } = "";
    public string TbimRows { get; init; } = "";
    public string TbimEditor { get; init; } = "";
    public string PrimaryUrl { get; init; } = "";
    public string AllUrls { get; init; } = "";
    public string Password { get; init; } = "";

    // Local PDF/DWG presence
    public bool HasDrawingFile { get; init; }
    public string LocalDrawingFiles { get; init; } = "";

    // Point Cloud Link presence
    public bool HasExactLink { get; init; }
    public bool HasSuspectedLink { get; init; }
    public bool HasAsfitPcDateOnly { get; init; }

    // Classifications
    public string OverallStatus { get; init; } = "";     // Done (As-fit), Done (TBIM已交待更新As-fit), Ongoing, Not Started
    public bool IsDone { get; init; }
    public string ResourceStatus { get; init; } = "";    // 有圖有Link, 有圖無Link, 有Link無圖, 兩樣都無
    public string LinkStatus { get; init; } = "";        // 有圖有Link, 疑似有Link (需核實), 僅As-fit有掃描日期 (TBIM無Link), 無Link
    public string UndoneReason { get; init; } = "";      // 已完成, TBIM已交待更新, 進行中 (Ongoing), 有圖有Link (可即時做), 有圖無Link, 有Link無圖, 兩樣都無
    public string Note { get; init; } = "";
}

public sealed class ExtraLinkRecord
{
    public int TbimRow { get; init; }
    public string ScannedDate { get; init; } = "";
    public string RoomNo { get; init; } = "";
    public string DrawingNote { get; init; } = "";
    public string PrimaryUrl { get; init; } = "";
    public string AllUrls { get; init; } = "";
    public string Password { get; init; } = "";
    public string Editor { get; init; } = "";
    public string Category { get; init; } = "";
    public string Remark { get; init; } = "";
}
