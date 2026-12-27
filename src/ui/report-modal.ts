import { type App, Modal, Setting } from "obsidian";
import type { PluginSettings } from "../settings";
import type { JobReport } from "../vault/converter";
import { STATUS_LABELS, countByStatus, saveReport } from "../vault/report";
import { issueList, notice } from "./common";

export class ReportModal extends Modal {
	constructor(app: App, private readonly reports: JobReport[], private readonly settings: PluginSettings) {
		super(app);
	}

	onOpen(): void {
		const el = this.contentEl;
		this.modalEl.addClass("excel-md-modal");
		this.setTitle("変換結果");
		const n = countByStatus(this.reports);
		el.createEl("p", { text: `成功 ${n.success} 件、失敗 ${n.failed} 件、スキップ ${n.skipped} 件、中止 ${n.cancelled} 件` });
		for (const r of this.reports) {
			const problems = r.issues.filter((i) => i.level !== "info");
			const d = el.createEl("details", { cls: "excel-md-report" });
			d.open = this.reports.length === 1 || r.status === "failed";
			d.createEl("summary", { text: `${STATUS_LABELS[r.status]}: ${r.source}${problems.length ? `（警告 ${problems.length} 件）` : ""}`, cls: r.status === "failed" ? "excel-md-critical" : "" });
			if (r.error) d.createEl("p", { text: r.error });
			for (const p of r.outputs) {
				d.createEl("a", { text: p, href: "#", cls: "excel-md-output" }).addEventListener("click", (e) => {
					e.preventDefault();
					this.close();
					void this.app.workspace.openLinkText(p, "", true);
				});
			}
			const lines: string[] = [];
			if (r.stats && r.status === "success") lines.push(`シート ${r.stats.sheets}、表 ${r.stats.tables}、行 ${r.stats.rows}、数式 ${r.stats.formulas}、画像 ${r.stats.images}`);
			if (r.links) lines.push(`更新したリンク ${r.links.updated} 件、更新できなかったリンク ${r.links.unresolved} 件`);
			lines.push(`元ファイル: ${r.original}`);
			for (const l of lines) d.createDiv({ text: l, cls: "setting-item-description" });
			if (r.issues.length) issueList(d, [...problems, ...r.issues.filter((i) => i.level === "info")]);
			if (r.fidelity.length) {
				const table = d.createEl("table", { cls: "excel-md-fidelity" });
				const head = table.createEl("thead").createEl("tr");
				for (const h of ["情報", "保持", "全体"]) head.createEl("th", { text: h });
				const body = table.createEl("tbody");
				for (const f of r.fidelity) {
					const tr = body.createEl("tr", { cls: f.kept < f.total ? "excel-md-warn" : "" });
					for (const v of [f.label, String(f.kept), String(f.total)]) tr.createEl("td", { text: v });
				}
			}
		}
		new Setting(el).setClass("excel-md-buttons")
			.addButton((b) => b.setButtonText("閉じる").setCta().onClick(() => this.close()))
			.addButton((b) => b.setButtonText("レポートを保存").onClick(async () => {
				try {
					notice(`レポートを保存しました: ${(await saveReport(this.app, this.settings, this.reports)).path}`);
					b.setDisabled(true);
				} catch (e) {
					notice(`レポートを保存できませんでした: ${e instanceof Error ? e.message : String(e)}`);
				}
			}));
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
