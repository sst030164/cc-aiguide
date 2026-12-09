/*
 * AI利用ガイドライン ビルダー
 * 回答（answers）から、docx ライブラリの Document を組み立てる。
 * ブラウザ（グローバル docx）と Node（require('docx')）の両方で使う。
 */
(function (root) {
  "use strict";

  const NAVY = "1F3864";
  const RED = "F8CBAD", YEL = "FFF2CC", GRN = "E2EFDA";
  const FONT = { ascii: "Yu Gothic", eastAsia: "Yu Gothic", hAnsi: "Yu Gothic", cs: "Yu Gothic" };

  const PLAN_LABEL = {
    free: "個人向け無料版",
    personal: "個人向け有料版",
    business: "法人向けプラン",
    enterprise: "法人向けEnterpriseプラン",
  };
  const LEVEL_LABEL = { 1: "① まず試す型", 2: "② 標準型", 3: "③ しっかり型" };

  /** 回答を正規化し、派生値を加える */
  function normalize(a) {
    const s = (v) => (typeof v === "string" ? v.trim() : "");
    const ph = (v, fallback) => (s(v) ? s(v) : fallback);
    const plan = PLAN_LABEL[a.plan] ? a.plan : "business";
    const level = plan === "enterprise" ? 3 : plan === "business" ? 2 : 1;
    const personal = level === 1 ? "mask" : a.personal === "mask" ? "mask" : "allow";
    const tools = s(a.tools)
      .split(/[\n,、，]/)
      .map((t) => t.trim())
      .filter(Boolean)
      .slice(0, 6);
    return {
      company: ph(a.company, "【会社名】"),
      dept: ph(a.dept, "【管理部署】"),
      contact: ph(a.contact, "【問い合わせ先：例 総務部 AI推進担当（内線XXX）】"),
      approver: ph(a.approver, "【承認者：例 代表取締役】"),
      date: ph(a.date, "【20XX年X月X日】"),
      reviewer: ph(a.reviewer, "【確認者：例 所属長】"),
      plan,
      level,
      tools,
      personal,
      sensitive: a.sensitive === "approval" ? "approval" : "prohibit",
      nda: a.nda === "contract" ? "contract" : "prohibit",
      contractors: a.contractors === "yes",
      byod: a.byod === "yes",
      training: a.training !== "no",
      cycle: ["3か月", "半年", "1年"].includes(a.cycle) ? a.cycle : "1年",
    };
  }

  /** 選んだ内容の要約（ツールの画面と、文書の設定一覧で共用） */
  function summarize(a) {
    const n = normalize(a);
    const personalText =
      n.personal === "mask"
        ? "伏せ字にすれば入力可（氏名などはそのまま入力しない）"
        : "業務に必要な範囲で入力可（条件を満たすツールに限る）";
    return [
      ["ガバナンスの段階", LEVEL_LABEL[n.level]],
      ["使うAIのプラン", PLAN_LABEL[n.plan]],
      ["個人情報の扱い", personalText],
      ...(n.personal === "allow"
        ? [["マイナンバー・健康情報など", n.sensitive === "approval" ? "管理部署の許可がある場合のみ可（マイナンバーは常に禁止）" : "入力禁止"]]
        : []),
      ["取引先から預かった秘密情報", n.nda === "contract" ? "契約で認められている場合のみ可" : "入力禁止"],
      ["社外に出す前の確認", n.reviewer],
      ["業務委託先への適用", n.contractors ? "含める" : "含めない"],
      ["私物の端末からの利用", n.byod ? "条件付きで可" : "不可（会社の端末のみ）"],
      ["利用前の研修", n.training ? "必須" : "必須にしない（ガイドラインの確認のみ）"],
      ["見直しの頻度", n.cycle + "ごと"],
    ];
  }

  function build(docx, answers) {
    const {
      Document, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType,
      AlignmentType, HeadingLevel, BorderStyle, LevelFormat, PageBreak, Footer, PageNumber,
    } = docx;
    const n = normalize(answers);

    // ---------- helpers ----------
    const runs = (text, opts = {}) =>
      String(text)
        .split(/(【[^】]*】)/)
        .filter(Boolean)
        .map((p) => new TextRun({ text: p, font: FONT, ...opts, ...(p.startsWith("【") ? { shading: { type: ShadingType.CLEAR, fill: "FFFF00", color: "auto" } } : {}) }));
    const P = (text, o = {}) => new Paragraph({ children: runs(text, o.run || {}), spacing: { after: 80, line: 340 }, ...(o.para || {}) });
    const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: t, font: FONT })] });
    const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: t, font: FONT })] });
    const ITEM = (t) => new Paragraph({ children: runs(t), indent: { left: 480, hanging: 480 }, spacing: { after: 60, line: 320 } });
    const SP = () => new Paragraph({ children: [], spacing: { after: 60 } });
    const BREAK = () => new Paragraph({ children: [new PageBreak()] });
    const border = { style: BorderStyle.SINGLE, size: 4, color: "A6A6A6" };
    const borders = { top: border, bottom: border, left: border, right: border };

    function table(widths, header, rows, fills = {}) {
      const total = widths.reduce((x, y) => x + y, 0);
      const cell = (text, w, isHdr, fill) =>
        new TableCell({
          width: { size: w, type: WidthType.DXA },
          borders,
          margins: { top: 60, bottom: 60, left: 100, right: 100 },
          shading: isHdr
            ? { type: ShadingType.CLEAR, fill: NAVY, color: "auto" }
            : fill
            ? { type: ShadingType.CLEAR, fill, color: "auto" }
            : undefined,
          children: String(text)
            .split("\n")
            .map(
              (line) =>
                new Paragraph({
                  children: runs(line, isHdr ? { bold: true, color: "FFFFFF", size: 19 } : { size: 19 }),
                  spacing: { after: 20, line: 300 },
                })
            ),
        });
      return new Table({
        width: { size: total, type: WidthType.DXA },
        columnWidths: widths,
        rows: [
          new TableRow({ tableHeader: true, cantSplit: true, children: header.map((h, i) => cell(h, widths[i], true)) }),
          ...rows.map((r, ri) => new TableRow({ cantSplit: true, children: r.map((c, i) => cell(c, widths[i], false, (fills[ri] || {})[i])) })),
        ],
      });
    }
    function box(title, lines, fill) {
      const w = 9026;
      return new Table({
        width: { size: w, type: WidthType.DXA },
        columnWidths: [w],
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: w, type: WidthType.DXA },
                borders,
                shading: { type: ShadingType.CLEAR, fill: fill || "FFF2CC", color: "auto" },
                margins: { top: 120, bottom: 120, left: 180, right: 180 },
                children: [
                  new Paragraph({ children: [new TextRun({ text: title, bold: true, font: FONT, size: 22 })], spacing: { after: 80 } }),
                  ...lines.map(
                    (l) => new Paragraph({ numbering: { reference: "bul", level: 0 }, children: runs(l, { size: 20 }), spacing: { after: 40, line: 300 } })
                  ),
                ],
              }),
            ],
          }),
        ],
      });
    }

    const L1 = n.level === 1;
    const ACCOUNT = L1 ? "届け出たアカウント" : "会社が発行したアカウント";
    const children = [];

    // ===== 確認ガイド（配布前に削除） =====
    children.push(new Paragraph({ children: [new TextRun({ text: "【このページは確認用です。社内で配布する前に削除してください】", bold: true, color: "C00000", font: FONT, size: 22 })], spacing: { after: 160 } }));
    children.push(new Paragraph({ children: [new TextRun({ text: "作成したガイドラインの確認ガイド", bold: true, font: FONT, size: 32, color: NAVY })], spacing: { after: 200 } }));
    children.push(P("このガイドラインは、作成ツールで選んだ次の設定をもとに作られています。経営層の承認を得るときの説明にも使えます。"));
    children.push(table([3400, 5626], ["項目", "選んだ設定"], summarize(answers)));
    children.push(SP());
    children.push(
      box("配布までにやること", [
        "黄色でマークした【 】の部分を、自社の内容に書き換えてください。書き換えたら、黄色のマーカーを外します（Word：ホーム →「蛍光ペンの色」→「色なし」）。",
        "就業規則や情報セキュリティ規程など、既存の社内ルールと矛盾がないか確認してください。",
        ...(L1
          ? ["個人向けのプランを使う場合は、社員一人ひとりが「入力内容を学習に使わない」設定にしているかが重要です。設定方法を、利用するサービスの公式情報で確認し、社員に案内してください。"]
          : ["利用するサービスの契約内容（利用規約など）で、入力内容がAIの学習に利用されないことを確認し、確認した日と内容を記録してください。"]),
        "経営層の承認を得てから公開し、社内説明会などで周知してください。",
      ], "DDEBF7")
    );
    children.push(SP());
    children.push(
      box("ご注意", [
        "本ガイドラインは一般的な内容をもとに作成したひな形であり、法的な正確性や、貴社への適合性を保証するものではありません。",
        "個人情報の扱いは、個人情報保護法や、個人情報保護委員会が公表している生成AIサービスの利用に関する注意喚起なども確認したうえで決めてください。判断に迷う場合は、弁護士などの専門家にご相談ください。",
        "AIサービスの仕様や利用規約は変わることがあります。最新の公式情報を確認してください。",
      ], "FCE4D6")
    );
    children.push(BREAK());

    // ===== 表紙 =====
    children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 1800, after: 300 }, children: [new TextRun({ text: "生成AI利用ガイドライン", bold: true, font: FONT, size: 48, color: NAVY })] }));
    children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 1600 }, children: runs(n.company, { size: 28 }) }));
    children.push(table([3000, 6026], ["項目", "内容"], [
      ["制定日", n.date],
      ["最終改定日", "【20XX年X月X日】"],
      ["管理部署", n.dept],
      ["承認者", n.approver],
      ["問い合わせ先", n.contact],
    ]));
    children.push(BREAK());

    // ===== 目次 =====
    const toc = ["第1条（目的）", "第2条（適用範囲）", "第3条（用語の定義）", "第4条（利用を認めるAIツール）", "第5条（利用の手続き）", "第6条（入力してはいけない情報）", "第7条（出力の取り扱い）", "第8条（禁止事項）", "第9条（著作権・知的財産）", "第10条（セキュリティ）", "第11条（問題が起きたときの対応）", "第12条（教育・研修）", "第13条（違反した場合の対応）", "第14条（見直し）", "附則", "別紙1　利用前チェックリスト", "別紙2　よくある質問（Q&A）"];
    children.push(new Paragraph({ children: [new TextRun({ text: "目次", bold: true, font: FONT, size: 28, color: NAVY })], spacing: { after: 120 } }));
    toc.forEach((t) => children.push(new Paragraph({ children: [new TextRun({ text: t, font: FONT })], spacing: { after: 60 }, indent: { left: 240 } })));
    children.push(BREAK());

    // ===== 本文 =====
    children.push(H1("第1条（目的）"));
    children.push(P(`本ガイドラインは、${n.company}（以下「当社」）の業務において生成AIを安全かつ効果的に活用するため、利用にあたっての基本的なルールを定めるものです。当社は、生成AIを業務の効率化と品質向上に役立つ道具と位置づけ、本ガイドラインのもとで積極的な活用を推奨します。`));

    children.push(H1("第2条（適用範囲）"));
    children.push(P(`本ガイドラインは、当社の業務に従事するすべての者（役員、正社員、契約社員、パート・アルバイト、派遣社員${n.contractors ? "、業務委託先" : ""}を含む。以下「社員」）に適用します。`));
    children.push(P("また、業務で生成AIを利用する場合は、どの端末から利用する場合にも適用します。"));

    children.push(H1("第3条（用語の定義）"));
    children.push(table([2600, 6426], ["用語", "意味"], [
      ["生成AI", "文章・画像・音声・プログラムなどを自動で作成するAIサービスのこと。例：ChatGPT、Microsoft Copilot、Gemini、Claude など"],
      ["入力", "生成AIに送る指示文（プロンプト）、貼り付ける文章、アップロードするファイルなどのすべて"],
      ["出力", "生成AIが作成した文章・画像・データなどの結果"],
      ["利用許可ツール", "第4条で当社が業務での利用を認めた生成AIサービス"],
    ]));

    children.push(H1("第4条（利用を認めるAIツール）"));
    children.push(P("1　業務で利用できる生成AIは、次の表に定める利用許可ツールに限ります。"));
    const toolNames = n.tools.length ? n.tools : ["【ツール名】", "【ツール名】"];
    const planCell = L1 ? `${PLAN_LABEL[n.plan]}（各自のアカウント）` : `${PLAN_LABEL[n.plan]}（会社契約）`;
    const note = L1 ? "入力内容を学習に使わない設定にしてから利用する" : "会社が発行したアカウントでログインして利用する";
    children.push(table([2400, 2500, 2100, 2026], ["ツール名", "契約形態", "利用できる範囲", "備考"], toolNames.map((t) => [t, planCell, "【例：全社員】", note])));
    children.push(P(`2　利用許可ツール以外の生成AI（ブラウザの拡張機能、スマートフォンアプリなどを含む）を業務で利用したい場合は、事前に${n.dept}へ申請し、承認を得てください。`));
    if (L1) {
      children.push(P(`3　${n.dept}は、利用許可ツールを利用する社員と、そのアカウントを把握します。社員は、入力した内容がAIの学習に使われない設定（オプトアウトなど）にしてから利用してください。設定方法は${n.dept}が案内します。`));
    } else {
      children.push(P(`3　${n.dept}は、ツールを許可するときに、契約内容（利用規約など）で入力した内容がAIの学習に利用されないことが定められているか、データの保存場所や保存期間などを確認し、記録します。`));
    }
    if (n.level === 3) {
      children.push(P(`4　${n.dept}は、シングルサインオン（SSO）による会社のアカウントでのログインの徹底や、利用ログの確認など、サービスの管理機能を使って利用状況を管理します。`));
    }

    children.push(H1("第5条（利用の手続き）"));
    if (L1) {
      children.push(P(`1　業務で利用するアカウントは、事前に${n.dept}へ届け出てください。届け出たアカウント以外で、業務の情報を扱うことは禁止します。`));
    } else {
      children.push(P("1　利用許可ツールは、会社が発行したアカウントで利用してください。個人のアカウントで業務の情報を扱うことは禁止します。"));
    }
    children.push(
      P(
        n.training
          ? "2　初めて利用する社員は、【例：社内のAI研修の受講】を完了してから利用を開始してください。"
          : "2　初めて利用する社員は、本ガイドラインと別紙1の利用前チェックリストを確認してから利用を開始してください。"
      )
    );
    children.push(
      P(
        L1
          ? `3　アカウントは本人のみが使用し、他人と共有してはいけません。退職・異動の際は、業務の情報を含む会話の履歴を削除したうえで、${n.dept}に報告してください。`
          : `3　アカウントは本人のみが使用し、他人と共有してはいけません。退職・異動の際は${n.dept}がアカウントを停止します。`
      )
    );
    children.push(
      P(
        n.byod
          ? `4　私物の端末（パソコン・スマートフォンなど）から利用する場合も、${ACCOUNT}でログインし、本ガイドラインに従ってください。端末を他人と共有している場合は、利用後にログアウトしてください。`
          : "4　業務での生成AIの利用は、会社が貸与した端末から行ってください。私物の端末から業務の情報を扱うことは禁止します。"
      )
    );

    // ----- 第6条 -----
    children.push(H1("第6条（入力してはいけない情報）"));
    if (n.personal === "mask") {
      children.push(P(`1　生成AIへの入力は、次の区分に従ってください。迷った場合は入力せず、${n.dept}に相談してください。`));
      children.push(
        table([2200, 4226, 2600], ["区分", "例", "入力の可否"], [
          ["個人情報", "お客様・社員・応募者の氏名、住所、電話番号、メールアドレス、マイナンバー、健康情報、評価内容など", "×　入力禁止\n（伏せ字にすれば可：例「A様」「社員X」）"],
          ["認証情報", "ID、パスワード、APIキー、暗証番号など", "×　入力禁止"],
          ["取引先から預かった秘密情報", "秘密保持契約（NDA）の対象の情報、取引先の未公開情報",
            n.nda === "contract" ? "△　契約で外部サービスへの入力が認められている場合のみ可\n（不明な場合は入力しない）" : "×　入力禁止"],
          ["当社の重要な機密情報", "未公開の決算・財務情報、M&A・人事異動などの未公表情報、【例：製品の設計情報、製造ノウハウ】", "×　入力禁止"],
          ["社内向けの一般的な情報", "社内の議事録、業務マニュアル、社内通知の下書きなど", "△　利用許可ツールに限り可\n（個人情報は伏せ字にする）"],
          ["公開されている情報", "当社のWebサイトの内容、公開済みのプレスリリース、一般的な知識", "○　入力可"],
        ], { 0: { 2: RED }, 1: { 2: RED }, 2: { 2: n.nda === "contract" ? YEL : RED }, 3: { 2: RED }, 4: { 2: YEL }, 5: { 2: GRN } })
      );
      children.push(P("2　ファイルをアップロードする場合も、前項と同じ区分に従います。ファイルの中に入力禁止の情報が含まれていないか、事前に確認してください。"));
    } else {
      children.push(P("1　次の条件をすべて満たすAIツールでは、次項の区分に従って情報を入力できます。"));
      children.push(ITEM("（1）第4条の利用許可ツールであること"));
      children.push(ITEM(`（2）当社が契約した${PLAN_LABEL[n.plan]}を、会社が発行したアカウントで利用していること`));
      children.push(ITEM(`（3）契約内容（利用規約など）で、入力した内容がAIの学習に利用されないことが定められていることを、${n.dept}が確認し、記録していること`));
      children.push(P(`2　前項の条件を満たすツールでの入力は、次の区分に従ってください。迷った場合は入力せず、${n.dept}に相談してください。`));
      const sensitiveCell = n.sensitive === "approval" ? `△　${n.dept}の許可がある場合のみ可` : "×　入力禁止";
      const ndaCell = n.nda === "contract" ? "△　契約で外部サービスへの入力が認められている場合のみ可\n（不明な場合は入力しない）" : "×　入力禁止";
      children.push(
        table([2200, 4026, 2800], ["区分", "例", "入力の可否"], [
          ["認証情報", "ID、パスワード、APIキー、暗証番号など", "×　入力禁止"],
          ["マイナンバー", "個人番号、個人番号が記載された書類", "×　入力禁止"],
          ["特に配慮が必要な個人情報", "健康状態・病歴、障害、犯罪歴、信条など（要配慮個人情報）", sensitiveCell],
          ["取引先から預かった秘密情報", "秘密保持契約（NDA）の対象の情報、取引先の未公開情報", ndaCell],
          ["当社の重要な機密情報", "未公開の決算・財務情報、M&A・人事異動などの未公表情報、【例：製品の設計情報】", `△　${n.dept}の許可がある場合のみ可`],
          ["上記以外の個人情報", "お客様・取引先担当者・社員の氏名、連絡先、取引の履歴など", "○　業務に必要な範囲で入力可\n（必要以上の情報は入れない）"],
          ["社内向けの一般的な情報", "社内の議事録、業務マニュアル、社内通知の下書きなど", "○　入力可"],
          ["公開されている情報", "当社のWebサイトの内容、公開済みのプレスリリース、一般的な知識", "○　入力可"],
        ], {
          0: { 2: RED }, 1: { 2: RED }, 2: { 2: n.sensitive === "approval" ? YEL : RED }, 3: { 2: n.nda === "contract" ? YEL : RED },
          4: { 2: YEL }, 5: { 2: GRN }, 6: { 2: GRN }, 7: { 2: GRN },
        })
      );
      children.push(P("3　個人情報を入力する場合は、当社がその個人情報を取得したときの利用目的の範囲内で使ってください。"));
      children.push(P("4　第1項の条件を満たさないツールでは、公開されている情報以外は入力しないでください。"));
      children.push(P("5　ファイルをアップロードする場合も、前各項と同じ区分に従います。ファイルの中に入力禁止の情報が含まれていないか、事前に確認してください。"));
    }

    children.push(H1("第7条（出力の取り扱い）"));
    children.push(P("1　生成AIの出力には、事実と異なる内容や、もっともらしい誤りが含まれることがあります。出力を業務で使う場合は、利用者本人が内容を確認し、その結果に責任を持ってください。"));
    children.push(P("2　特に次の内容は、必ず元の資料や信頼できる情報源で確認してください。"));
    children.push(ITEM("（1）数字、日付、金額、固有名詞"));
    children.push(ITEM("（2）法律、税務、労務、医療などの専門的な内容"));
    children.push(ITEM("（3）お客様や取引先に関する情報"));
    children.push(P(`3　出力を社外に公開・提出する場合（Webサイト、広告、提案書、お客様への回答など）は、${n.reviewer}の確認を受けてください。`));
    children.push(P("4　生成AIを使って作成したことを明示する必要があるかどうかは、取引先との契約や公開先のルールに従ってください。"));

    children.push(H1("第8条（禁止事項）"));
    children.push(P("社員は、生成AIの利用にあたり、次の行為をしてはいけません。"));
    [
      "（1）第6条で入力を禁止している情報を入力すること",
      "（2）利用許可ツール以外の生成AIを、承認なく業務で利用すること",
      "（3）他人の著作物、商標、肖像などの権利を侵害するおそれのある使い方をすること",
      "（4）出力を確認せずに、そのまま社外に提出・公開すること",
      "（5）採用の合否、人事評価、与信判断など、人に重大な影響を与える判断を生成AIの出力だけで行うこと",
      "（6）差別的・攻撃的な内容、虚偽の情報、他人になりすました文章などを作成すること",
      "（7）各AIサービスの利用規約に違反すること",
    ].forEach((t) => children.push(ITEM(t)));

    children.push(H1("第9条（著作権・知的財産）"));
    children.push(P("1　他人の文章、画像、ロゴなどを入力して、それに似たものを作らせる使い方は、著作権や商標権の侵害につながるおそれがあるため行わないでください。"));
    children.push(P("2　出力が既存の作品や他社の商標に似ていないか、社外に公開する前に確認してください。"));
    children.push(P(`3　判断に迷う場合は、${n.dept}に相談してください。必要に応じて専門家に確認します。`));

    children.push(H1("第10条（セキュリティ）"));
    children.push(P(`1　生成AIと連携するブラウザの拡張機能、外部アプリ、プラグインなどは、${n.dept}の承認を得たもの以外は使わないでください。`));
    children.push(P("2　生成AIが提示したプログラムやマクロを業務のシステムで実行する場合は、内容を理解したうえで、【例：情報システム担当】の確認を受けてください。"));
    children.push(P("3　生成AIの名前をかたったフィッシングサイトや、偽のアプリに注意してください。ログインは、会社が案内した正規のURLから行ってください。"));
    if (n.level === 3) {
      children.push(P(`4　利用ログは、問題が起きたときの調査や、利用状況の把握のために${n.dept}が確認することがあります。`));
    }

    children.push(H1("第11条（問題が起きたときの対応）"));
    children.push(P(`1　次のような問題が起きた、または起きたおそれがある場合は、ただちに${n.contact}に報告してください。`));
    children.push(ITEM("（1）入力禁止の情報を、誤って生成AIに入力してしまった"));
    children.push(ITEM("（2）生成AIの出力を使った資料などに、重大な誤りが見つかった"));
    children.push(ITEM("（3）アカウントの不正利用が疑われる"));
    children.push(P("2　報告した社員が、報告したことを理由に不利益な扱いを受けることはありません。早く報告するほど被害を小さくできるため、迷った場合も報告してください。"));
    children.push(P(`3　報告を受けた${n.dept}は、事実関係を確認し、必要に応じて入力履歴の削除、関係者への連絡、再発防止策の策定を行います。`));

    children.push(H1("第12条（教育・研修）"));
    children.push(P(`当社は、社員が生成AIを安全かつ効果的に活用できるよう、${n.training ? "【例：年1回以上】研修を実施します。" : "必要に応じて研修や勉強会を実施します。"}また、業務で役立つ活用事例やプロンプトを社内で共有します。`));

    children.push(H1("第13条（違反した場合の対応）"));
    children.push(P("本ガイドラインに違反した場合は、生成AIの利用を停止することがあります。また、違反の内容によっては、就業規則に基づいて対応します。"));

    children.push(H1("第14条（見直し）"));
    children.push(P(`1　生成AIの技術やサービス、関係する法令は変化が速いため、${n.dept}は本ガイドラインを${n.cycle}ごとに見直し、必要に応じて改定します。改定した場合は、社員に周知します。`));
    if (!L1) children.push(P("2　見直しの際は、利用しているAIサービスの契約内容や利用規約に変更がないかも確認します。"));
    children.push(P(`${L1 ? "2" : "3"}　本ガイドラインに定めのない使い方で判断に迷う場合は、${n.dept}が判断します。よくある判断は、別紙2（Q&A）に追加して共有します。`));

    children.push(H1("附則"));
    children.push(P(`本ガイドラインは、${n.date}から施行します。`));

    // ===== 別紙1 =====
    children.push(BREAK());
    children.push(H1("別紙1　利用前チェックリスト"));
    children.push(P("生成AIを使う前と、出力を使う前に、次の項目を確認してください。印刷してPCの横に置いておくと便利です。"));
    children.push(H2("入力する前に"));
    const toolList = n.tools.length ? n.tools.join("、") : "【ツール名】";
    children.push(
      table([700, 8326], ["✓", "確認項目"], [
        ["□", `会社が許可したツール（${toolList}）を、${ACCOUNT}で使っている`],
        ...(L1 ? [["□", "入力内容を学習に使わない設定になっている"]] : []),
        ["□", "パスワード、マイナンバーなど、第6条で入力禁止とされている情報が含まれていない"],
        ["□", n.personal === "mask" ? "個人情報（氏名・連絡先など）は伏せ字にした" : "個人情報は、業務に必要な範囲に絞った"],
        ["□", "取引先から預かった秘密情報や、未公開の重要情報の扱いを、第6条で確認した"],
      ])
    );
    children.push(H2("出力を使う前に"));
    children.push(
      table([700, 8326], ["✓", "確認項目"], [
        ["□", "数字・日付・金額・固有名詞を、元の資料で確認した"],
        ["□", "法律・税務などの専門的な内容は、担当部署や専門家に確認した"],
        ["□", "他人の文章や画像に似すぎていないか確認した"],
        ["□", `社外に出す場合は、${n.reviewer}の確認を受けた`],
      ])
    );
    children.push(SP());
    children.push(P(`困ったとき・迷ったときの相談先：${n.contact}`, { run: { bold: true } }));

    // ===== 別紙2 =====
    children.push(BREAK());
    children.push(H1("別紙2　よくある質問（Q&A）"));
    const qa = [
      [
        "Q1. 無料版のAIサービスを、業務で使ってもいいですか？",
        L1
          ? `第4条の利用許可ツールとして届け出たアカウントで、入力内容を学習に使わない設定にしている場合に限り使えます。届け出ていないアカウントでは使わないでください。`
          : `第4条の利用許可ツールに入っていないサービスは、承認なく使うことはできません。無料版のサービスは、入力した内容がAIの学習に使われる設定になっている場合があるためです。使いたいツールがあれば、${n.dept}に申請してください。`,
      ],
      [
        "Q2. お客様からのメールを貼り付けて、返信文を作ってもいいですか？",
        n.personal === "mask"
          ? "利用許可ツールであれば可能です。ただし、お客様の氏名・会社名・連絡先などは「A様」「B社」のように伏せ字にしてから貼り付けてください。"
          : "第6条第1項の条件を満たすツールであれば、業務に必要な範囲でそのまま貼り付けてかまいません。ただし、マイナンバーなど第6条で入力禁止の情報が含まれていないか確認してください。",
      ],
      ["Q3. 会議の議事録をAIに作ってもらってもいいですか？", "利用許可ツールであれば可能です。ただし、未公開の重要情報（未発表の人事、決算情報など）を含む会議は、第6条に従ってください。作成した議事録は、決定事項や担当者を必ず人が確認してください。"],
      ["Q4. AIが作った文章を、そのまま提案書に使ってもいいですか？", `内容を確認・修正したうえで使ってください（第7条）。社外に出す資料は${n.reviewer}の確認を受けてください。`],
      ["Q5. 間違えて入力禁止の情報を入力してしまいました。どうすればいいですか？", `すぐに${n.contact}に報告してください（第11条）。報告したことで不利益な扱いを受けることはありません。`],
      [
        "Q6. 自宅のPCやスマートフォンから使ってもいいですか？",
        n.byod
          ? `${ACCOUNT}でログインすれば利用できます（第5条）。家族などと共有している端末では、利用後に必ずログアウトしてください。`
          : "業務での利用は、会社が貸与した端末からに限ります（第5条）。私物の端末から業務の情報を扱わないでください。",
      ],
    ];
    qa.forEach(([q, a]) => {
      children.push(new Paragraph({ children: runs(q, { bold: true, color: NAVY }), spacing: { before: 160, after: 60 } }));
      children.push(P(a, { para: { indent: { left: 360 } } }));
    });

    return new Document({
      creator: "",
      title: "生成AI利用ガイドライン",
      styles: {
        default: { document: { run: { font: FONT, size: 21 } } },
        paragraphStyles: [
          { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
            run: { font: FONT, size: 26, bold: true, color: NAVY },
            paragraph: { spacing: { before: 320, after: 120 }, keepNext: true, outlineLevel: 0,
              border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: NAVY, space: 2 } } } },
          { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
            run: { font: FONT, size: 23, bold: true, color: NAVY },
            paragraph: { spacing: { before: 200, after: 100 }, keepNext: true, outlineLevel: 1 } },
        ],
      },
      numbering: {
        config: [{
          reference: "bul",
          levels: [{ level: 0, format: LevelFormat.BULLET, text: "・", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 240 } } } }],
        }],
      },
      sections: [{
        properties: { page: { margin: { top: 1300, bottom: 1300, left: 1440, right: 1440 } } },
        footers: {
          default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 18, color: "7F7F7F" })] })] }),
        },
        children,
      }],
    });
  }

  const api = { build, normalize, summarize, PLAN_LABEL, LEVEL_LABEL };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.GuidelineBuilder = api;
})(typeof window !== "undefined" ? window : globalThis);
