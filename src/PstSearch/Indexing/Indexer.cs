using System;
using System.Collections.Generic;
using System.IO;
using PstSearchTool.Data;
using PstSearchTool.Models;
using PstSearchTool.Outlook;

namespace PstSearchTool.Indexing
{
    /// <summary>
    /// 協調 Outlook 讀取與 SQLite 寫入。
    /// 增量策略：資料夾郵件數與上次相同（且上次已完整讀完）→ 略過；
    /// 否則重新讀取該資料夾（含其子資料夾路徑由呼叫端展開）。
    /// 中斷續傳：資料夾讀完才標記「已完成」；取消/關閉時提交已讀郵件並標記「未完成」，
    /// 下次以 EntryID 略過已讀郵件續傳，完成後再移除期間被刪除的郵件索引。
    /// </summary>
    internal class Indexer
    {
        /// <summary>每讀這麼多封就提交並存一次「未完成」進度（防止當機/強制結束時整批白做）。</summary>
        private const int CheckpointEvery = 2000;

        private readonly IndexStore _db;

        public Indexer(IndexStore db) { _db = db; }

        public event Action<string, string> StatusChanged;        // (folderPath, message)
        public event Action<string, long, long> FolderProgress;   // (folderPath, done, totalInFolder)

        public long Run(StoreInfo store, List<FolderInfo> folders, bool forceRebuild, Func<bool> isCancelled)
        {
            long total = 0;
            foreach (var fi in folders)
            {
                if (isCancelled()) break;
                StatusChanged?.Invoke(fi.Path, "開始");
                FolderSnapshot snap = _db.GetSnapshot(store.StoreId, fi.Path);
                bool resume = !forceRebuild && snap != null && !snap.Complete;
                if (!forceRebuild && snap != null && snap.Complete)
                {
                    long currentCount = OutlookService.CountFolderItems(store.StoreId, fi.Path);
                    if (ShouldSkip(store, snap, currentCount))
                    {
                        StatusChanged?.Invoke(fi.Path, "未變更，略過");
                        continue;
                    }
                }

                HashSet<string> skipIds = null;
                if (resume)
                {
                    skipIds = _db.GetIndexedEntryIds(store.StoreId, fi.Path);
                    StatusChanged?.Invoke(fi.Path, "續傳（已有 " + skipIds.Count + " 封）");
                }
                else
                {
                    _db.DeleteFolder(store.StoreId, fi.Path);
                }

                _db.BeginTransaction();
                long folderTotal = 0;
                long enumerated = 0;
                bool cancelled = false;
                var seen = new HashSet<string>(StringComparer.Ordinal);
                try
                {
                    enumerated = OutlookService.ReadFolderItems(store.StoreId, fi.Path, fi.Kind,
                        doc =>
                        {
                            if (doc == null) return;
                            doc.StoreId = store.StoreId;
                            doc.StoreName = store.DisplayName;
                            doc.PstPath = store.FilePath;
                            doc.SearchText = BuildSearchText(doc);
                            _db.InsertMessage(doc);
                            folderTotal++;
                            total++;
                            if (folderTotal % CheckpointEvery == 0)
                            {
                                // 週期性存檔：提交這一批、標記資料夾「未完成」，下次可續傳
                                _db.Commit();
                                _db.SaveSnapshot(new FolderSnapshot
                                {
                                    StoreId = store.StoreId,
                                    FolderPath = fi.Path,
                                    ItemCount = 0,
                                    PstFileSize = FileSize(store.FilePath),
                                    PstFileMtime = FileMtime(store.FilePath),
                                    IndexedAt = DateTime.Now,
                                    Complete = false
                                });
                                StatusChanged?.Invoke(fi.Path, "已存檔進度 " + folderTotal + " 封");
                                _db.BeginTransaction();
                            }
                        },
                        () => isCancelled(),
                        (done, all) => FolderProgress?.Invoke(fi.Path, done, all),
                        skipIds, seen);
                    cancelled = isCancelled();
                    if (!cancelled)
                    {
                        _db.Commit();
                        if (resume) _db.DeleteMessagesNotIn(store.StoreId, fi.Path, seen);
                        _db.SaveSnapshot(new FolderSnapshot
                        {
                            StoreId = store.StoreId,
                            FolderPath = fi.Path,
                            // 以「資料夾實際列舉的郵件數」為準（與下次 CountFolderItems 的 Items.Count 一致），
                            // 不用實際寫入索引的封數（部分郵件抽取失敗時會較少，導致每次都被判定為有變化）。
                            ItemCount = enumerated,
                            PstFileSize = FileSize(store.FilePath),
                            PstFileMtime = FileMtime(store.FilePath),
                            IndexedAt = DateTime.Now,
                            Complete = true
                        });
                        StatusChanged?.Invoke(fi.Path, "完成：" + folderTotal + " 封" + (resume ? "（續傳）" : ""));
                    }
                    else
                    {
                        // 保留已讀進度：提交本批、快照標記「未完成」，下次以 EntryID 續傳
                        _db.Commit();
                        _db.SaveSnapshot(new FolderSnapshot
                        {
                            StoreId = store.StoreId,
                            FolderPath = fi.Path,
                            ItemCount = enumerated,
                            PstFileSize = FileSize(store.FilePath),
                            PstFileMtime = FileMtime(store.FilePath),
                            IndexedAt = DateTime.Now,
                            Complete = false
                        });
                        StatusChanged?.Invoke(fi.Path, "已中斷（已保留進度，下次續傳）");
                    }
                }
                catch
                {
                    try { _db.Rollback(); } catch { }
                    throw;
                }
            }
            return total;
        }

        private static bool ShouldSkip(StoreInfo store, FolderSnapshot snap, long currentCount)
        {
            if (snap == null) return false;
            if (!snap.Complete) return false;   // 未完成（續傳中）不可略過
            // 只用「該資料夾的郵件數」判斷是否變更。
            // 不再比對 PST 檔大小/修改時間：Outlook 每次開啟/關閉或收信都會改寫 PST 的
            // 修改時間，若納入判斷會讓所有資料夾都被視為「有變更」，每次啟動都全量重掃
            // （啟動時自動索引時尤其嚴重）。新增、刪除、搬移都會改變來源／目的資料夾的
            // 郵件數，因此以郵件數為準即可偵測。
            // 註：同數量但內容被就地修改（例如改主旨）偵測不到，需用「完整重建索引」。
            return snap.ItemCount == currentCount;
        }

        /// <summary>
        /// 移除「先前已索引、但本次不再勾選」的資料夾索引資料，
        /// 讓索引嚴格反映目前勾選的資料夾（含其子資料夾）。
        /// selectedPaths：本次要保留的資料夾（空集合 = 全部清空）。
        /// </summary>
        public void PurgeUnselected(StoreInfo store, HashSet<string> selectedPaths, Func<bool> isCancelled)
        {
            try
            {
                if (selectedPaths == null) selectedPaths = new HashSet<string>();
                foreach (string fp in _db.GetIndexedFolders(store.StoreId))
                {
                    if (isCancelled()) break;
                    bool keep = false;
                    foreach (string p in selectedPaths)
                    {
                        // 保留條件：p 為根目錄（空路徑，含全部子資料夾）、fp 等於 p、
                        // fp 是 p 的子資料夾、或 fp 是 p 的上層資料夾
                        if (p.Length == 0 || fp == p || fp.StartsWith(p + "/") || p.StartsWith(fp + "/"))
                        { keep = true; break; }
                    }
                    if (!keep)
                    {
                        _db.DeleteFolder(store.StoreId, fp);
                        StatusChanged?.Invoke(fp, "已從索引移除（取消勾選）");
                    }
                }
            }
            catch { }
        }

        private static string BuildSearchText(MailDoc doc)
        {
            return string.Join("\n",
                doc.Subject ?? "", doc.FromName ?? "", doc.FromEmail ?? "",
                doc.ToList ?? "", doc.CcList ?? "", doc.Body ?? "",
                doc.Attachments ?? "");
        }

        private static long FileSize(string path)
        {
            try { return string.IsNullOrEmpty(path) ? 0 : new FileInfo(path).Length; }
            catch { return 0; }
        }

        private static long FileMtime(string path)
        {
            try { return string.IsNullOrEmpty(path) ? 0 : new FileInfo(path).LastWriteTimeUtc.Ticks; }
            catch { return 0; }
        }
    }
}
