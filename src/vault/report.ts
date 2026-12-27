import type { App, TFile } from "obsidian";
import type { PluginSettings } from "../settings";
import type { JobReport, JobStatus } from "./converter";
import { Transaction, safeFolder, uniquePath } from "./files";

export const STATUS_LABELS: Record<JobStatus, string> = { success: "成功", skipped: "スキップ", failed: "失敗", cancelled: "中止" };

const pad = (n: number): string => String(n).padStart(2, "0");
export const formatTime = (d: Date): string => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;

export function countByStatus(reports: JobReport[]): Record<JobStatus, number> {
	const n: Record<JobStatus, number> = { success: 0, skipped: 0, failed: 0, cancelled: 0 };
	for (const r of reports) n[r.status]++;
	return n;
}

export const hasProblem = (r: JobReport): boolean => r.status === "failed" || r.issues.some((i) => i.level !== "info");

/** 通知に表示する1行の要約。 */
export function summaryLine(reports: JobReport[]): string {
	const n = countByStatus(reports);
	if (reports.length === 1) {
		const r = reports[0];
		if (r.status === "failed") return `変換に失敗しました: ${r.source}\n${r.error ?? ""}\n元のファイルは変更していません。`;
		if (r.status !== "success") return `変換を${STATUS_LABELS[r.status]}しました: ${r.source}`;
		const warns = r.issues.filter((i) => i.level !== "info").length;
		return `変換しました: ${r.outputs.join("、")}${warns ? `\n確認が必要な項目が ${warns} 件あります。` : ""}`;
	}
	return `一括変換が終わりました（成功 ${n.success} 件、失敗 ${n.failed} 件、スキップ ${n.skipped} 件${n.cancelled ? `、中止 ${n.cancelled} 件` : ""}）`;
}

const code = (s: string): string => {
	const t = s.replace(/\s*\n\s*/g, " ");
	const fence = "`".repeat(Math.max(0, ...(t.match(/`+/g) ?? []).map((x) => x.length)) + 1);
	return fence.length > 1 ? `${fence} ${t} ${fence}` : `\`${t}\``;
};
/** セルの内容などがリンクやタグとして働かないようにする。 */
const plain = (s: string): string => s.replace(/\s*\n\s*/g, " ").replace(/[\\`*_[\]<>#|~$]/g, "\\$&");

export function reportMarkdown(reports: JobReport[]): string {
	const n = countByStatus(reports);
	const out = ["# 変換レポート", "", `- 作成日時: ${formatTime(reports[0]?.time ?? new Date())}`, `- 結果: 成功 ${n.success} 件、失敗 ${n.failed} 件、スキップ ${n.skipped} 件、中止 ${n.cancelled} 件`];
	for (const r of reports) {
		out.push("", `## ${plain(r.source)}`, "", `- 結果: ${STATUS_LABELS[r.status]}`, `- 変換方向: ${r.direction === "excel-to-md" ? "ExcelからMarkdown" : "MarkdownからExcel"}`, `- 変換日時: ${formatTime(r.time)}`, `- 変換元: ${code(r.source)}`);
		if (r.error) out.push(`- エラー: ${plain(r.error)}`);
		for (const p of r.outputs) out.push(`- 変換先: ${code(p)}`);
		if (r.stats && r.status === "success") out.push(`- シート数: ${r.stats.sheets}`, `- 表の数: ${r.stats.tables}`, `- 行数（合計）: ${r.stats.rows}`, `- 列数（最大）: ${r.stats.cols}`, `- 画像数: ${r.stats.images}`, `- 数式数: ${r.stats.formulas}`);
		if (r.meta) out.push(`- 補助メタデータ: ${code(r.meta)}`);
		out.push(`- 更新したリンク: ${r.links ? `${r.links.updated} 件（${r.links.files} ファイル）、更新できなかったリンク ${r.links.unresolved} 件` : "更新していません"}`, `- 元ファイル: ${plain(r.original)}`);
		if (r.images.length) out.push("", "### 保存した画像", "", ...r.images.map((p) => `- ${code(p)}`));
		const problems = r.issues.filter((i) => i.level !== "info");
		if (problems.length) out.push("", "### 警告", "", ...problems.map((i) => `- ${i.level === "critical" ? "**重要** " : ""}${plain(i.message)}`));
		const infos = r.issues.filter((i) => i.level === "info");
		if (infos.length) out.push("", "### 補足", "", ...infos.map((i) => `- ${plain(i.message)}`));
		if (r.fidelity.length) {
			out.push("", "### 情報の保持状況", "", "変換結果を読み直し、変換元と比べた件数です。", "", "| 項目 | 保持 | 全体 | 一致しない例 |", "| --- | ---: | ---: | --- |");
			for (const f of r.fidelity) out.push(`| ${plain(f.label)} | ${f.kept} | ${f.total} | ${f.kept < f.total ? plain(f.samples.join("、")) : ""} |`);
		}
	}
	return out.join("\n") + "\n";
}

export async function saveReport(app: App, settings: PluginSettings, reports: JobReport[]): Promise<TFile> {
	const stamp = formatTime(reports[0].time).replace(" ", "_").replace(/:/g, "");
	return new Transaction(app).write(uniquePath(app, safeFolder(settings.reportFolder), `変換レポート_${stamp}`, "md"), reportMarkdown(reports));
}
