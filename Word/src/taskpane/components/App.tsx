import * as React from "react";
import {
  Badge,
  Body1,
  Body1Strong,
  Button,
  Card,
  Caption1,
  makeStyles,
  mergeClasses,
  Text,
  tokens,
} from "@fluentui/react-components";
import {
  CheckmarkCircle24Regular,
  DismissCircle24Regular,
  Info24Regular,
  Settings24Regular,
  DocumentText24Regular,
} from "@fluentui/react-icons";

interface AppProps {
  title: string;
}

type FormatStatus = "ready" | "processing" | "success" | "partial" | "error";
type ParagraphStyle = {
  fontNames: string[];
  fontSize: number;
  bold: boolean;
  lineSpacing: number;
  alignment?: Word.Alignment;
  asciiFontName?: string;
};

const CM_TO_PT = 28.346;

const useStyles = makeStyles({
  root: {
    minHeight: "100vh",
    backgroundColor: tokens.colorNeutralBackground2,
    padding: "16px",
    boxSizing: "border-box",
  },
  container: {
    display: "flex",
    flexDirection: "column",
    gap: "12px",
    maxWidth: "560px",
    margin: "0 auto",
  },
  title: {
    display: "flex",
    alignItems: "center",
    gap: "8px",
    color: tokens.colorPaletteRedForeground1,
  },
  subtitle: {
    color: tokens.colorNeutralForeground3,
  },
  sectionTitle: {
    display: "flex",
    alignItems: "center",
    gap: "6px",
  },
  statusRow: {
    display: "flex",
    alignItems: "center",
    gap: "8px",
    marginTop: "8px",
  },
  successText: {
    color: tokens.colorPaletteGreenForeground1,
  },
  errorText: {
    color: tokens.colorPaletteRedForeground1,
  },
  warningText: {
    color: tokens.colorStatusWarningForeground1,
  },
  logPanel: {
    marginTop: "10px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: tokens.colorNeutralBackground1,
    padding: "8px",
  },
  logLine: {
    fontFamily: "Consolas, 'Courier New', monospace",
    color: tokens.colorNeutralForeground3,
  },
  tipsCard: {
    backgroundColor: tokens.colorBrandBackground2,
    border: `1px solid ${tokens.colorBrandStroke2}`,
  },
  tipsTitle: {
    display: "flex",
    alignItems: "center",
    gap: "6px",
    color: tokens.colorBrandForeground1,
  },
  tipsList: {
    margin: "8px 0 0 18px",
    padding: 0,
    color: tokens.colorBrandForeground1,
  },
  footer: {
    textAlign: "center",
    marginTop: "8px",
    color: tokens.colorNeutralForeground3,
  },
});

const App: React.FC<AppProps> = (props: AppProps) => {
  const styles = useStyles();

  const [status, setStatus] = React.useState<FormatStatus>("ready");
  const [logs, setLogs] = React.useState<string[]>([]);

  const addLog = React.useCallback((message: string) => {
    setLogs((prev) => [message, ...prev].slice(0, 6));
  }, []);

  React.useEffect(() => {
    Office.onReady((info) => {
      if (info.host === Office.HostType.Word) {
        addLog("Word 環境已就緒");
      } else {
        addLog("目前不是 Word 環境，請在 Word 中啟用外掛");
      }
    });
  }, [addLog]);

  const normalizeErrorMessage = (error: unknown): string => {
    if (error && typeof error === "object" && "message" in error) {
      const officeError = error as OfficeExtension.Error;
      if (officeError.debugInfo && officeError.debugInfo.errorLocation) {
        return `${officeError.message} @ ${officeError.debugInfo.errorLocation}`;
      }
      return officeError.message;
    }
    return String(error);
  };

  const detectParagraphStyle = (index: number, text: string): ParagraphStyle => {
    if (index === 0) {
      return {
        fontNames: ["方正小标宋简体", "方正小標宋簡體"],
        fontSize: 22,
        bold: false,
        lineSpacing: 35,
        alignment: Word.Alignment.centered,
        asciiFontName: "Times New Roman",
      };
    }

    if (/^[一二三四五六七八九十]+、/.test(text)) {
      return {
        fontNames: ["黑体", "黑體"],
        fontSize: 16,
        bold: false,
        lineSpacing: 28,
        asciiFontName: "Times New Roman",
      };
    }

    if (/^（[一二三四五六七八九十]+）/.test(text)) {
      return {
        fontNames: ["楷体_GB2312", "楷體_GB2312", "楷体"],
        fontSize: 16,
        bold: true,
        lineSpacing: 28,
        asciiFontName: "Times New Roman",
      };
    }

    if (/^[0-9]+\./.test(text)) {
      return {
        fontNames: ["仿宋_GB2312", "仿宋"],
        fontSize: 16,
        bold: false,
        lineSpacing: 28,
        asciiFontName: "Times New Roman",
      };
    }

    if (/^[（(][0-9]+[）)]/.test(text)) {
      return {
        fontNames: ["仿宋_GB2312", "仿宋"],
        fontSize: 16,
        bold: false,
        lineSpacing: 28,
        asciiFontName: "Times New Roman",
      };
    }

    return {
      fontNames: ["仿宋_GB2312", "仿宋"],
      fontSize: 16,
      bold: false,
      lineSpacing: 28,
      asciiFontName: "Times New Roman",
    };
  };

  const trySetProperty = async (
    context: Word.RequestContext,
    applyChange: () => void,
    failureLabel: string
  ): Promise<string | null> => {
    try {
      applyChange();
      await context.sync();
      return null;
    } catch (error) {
      return `${failureLabel}: ${normalizeErrorMessage(error)}`;
    }
  };

  const trySetFontName = async (
    context: Word.RequestContext,
    paragraph: Word.Paragraph,
    fontNames: string[]
  ): Promise<string | null> => {
    let lastError: string | null = null;

    for (const fontName of fontNames) {
      const error = await trySetProperty(context, () => {
        paragraph.font.name = fontName;
      }, `字型 ${fontName}`);

      if (!error) {
        return null;
      }

      lastError = error;
    }

    return lastError;
  };

  const trySetAsciiFont = async (
    context: Word.RequestContext,
    paragraph: Word.Paragraph,
    fontName: string
  ): Promise<string | null> => {
    const asciiError = await trySetProperty(
      context,
      () => {
        paragraph.font.nameAscii = fontName;
      },
      `西文字型 ${fontName}`
    );

    const otherError = await trySetProperty(
      context,
      () => {
        paragraph.font.nameOther = fontName;
      },
      `數字字型 ${fontName}`
    );

    return [asciiError, otherError].filter(Boolean).join(" | ") || null;
  };

  const formatDocument = React.useCallback(async () => {
    setStatus("processing");
    setLogs(["開始執行格式化..."]);

    try {
      let pageSetupFailed = false;
      let paragraphFailureCount = 0;
      const issueSamples: string[] = [];

      await Word.run(async (context) => {
        const sections = context.document.sections;
        sections.load("items");

        const paragraphs = context.document.body.paragraphs;
        paragraphs.load("items/text");

        await context.sync();

        const firstSection = sections.items[0];
        if (firstSection) {
          addLog("正在設定頁面邊距...");
          const pageSetup = firstSection.pageSetup;
          const marginError = await trySetProperty(
            context,
            () => {
              pageSetup.topMargin = 3.7 * CM_TO_PT;
              pageSetup.bottomMargin = 3.5 * CM_TO_PT;
              pageSetup.leftMargin = 2.8 * CM_TO_PT;
              pageSetup.rightMargin = 2.6 * CM_TO_PT;
            },
            "頁邊距"
          );

          if (marginError) {
            pageSetupFailed = true;
            issueSamples.push(marginError);
            addLog(`頁邊距設定失敗，略過: ${marginError}`);
          }

          const pageGridError = await trySetProperty(
            context,
            () => {
              pageSetup.linesPage = 22;
              pageSetup.charsLine = 28;
            },
            "版心 22x28"
          );

          if (pageGridError) {
            pageSetupFailed = true;
            if (issueSamples.length < 3) {
              issueSamples.push(pageGridError);
            }
            addLog(`版心設定失敗，略過: ${pageGridError}`);
          }
        }

        addLog("正在識別標題層級並套用字體...");

        for (let i = 0; i < paragraphs.items.length; i++) {
          const para = paragraphs.items[i];
          const text = para.text.trim();
          const style = detectParagraphStyle(i, text);
          const paragraphIssues: string[] = [];

          const fontError = await trySetFontName(context, para, style.fontNames);
          if (fontError) {
            paragraphIssues.push(fontError);
          }

          if (style.asciiFontName) {
            const asciiFontError = await trySetAsciiFont(context, para, style.asciiFontName);
            if (asciiFontError) {
              paragraphIssues.push(asciiFontError);
            }
          }

          const fontSizeError = await trySetProperty(
            context,
            () => {
              para.font.size = style.fontSize;
            },
            "字級"
          );
          if (fontSizeError) {
            paragraphIssues.push(fontSizeError);
          }

          const boldError = await trySetProperty(
            context,
            () => {
              para.font.bold = style.bold;
            },
            "粗體"
          );
          if (boldError) {
            paragraphIssues.push(boldError);
          }

          const lineSpacingError = await trySetProperty(
            context,
            () => {
              para.lineSpacing = style.lineSpacing;
            },
            "行距"
          );
          if (lineSpacingError) {
            paragraphIssues.push(lineSpacingError);
          }

          if (style.alignment) {
            const alignmentError = await trySetProperty(
              context,
              () => {
                para.alignment = style.alignment;
              },
              "對齊"
            );
            if (alignmentError) {
              paragraphIssues.push(alignmentError);
            }
          }

          if (paragraphIssues.length > 0) {
            paragraphFailureCount += 1;
            if (issueSamples.length < 3) {
              issueSamples.push(`第 ${i + 1} 段: ${paragraphIssues.join(" | ")}`);
            }
          }
        }
      });

      if (pageSetupFailed || paragraphFailureCount > 0) {
        setStatus("partial");
        if (paragraphFailureCount > 0) {
          addLog(`共有 ${paragraphFailureCount} 段未完整套用格式`);
        }
        issueSamples.slice(0, 3).forEach((issue) => addLog(issue));
        addLog("格式化已完成，但有部分設定未套用");
      } else {
        setStatus("success");
        addLog("格式化完成");
      }
    } catch (error) {
      const message = normalizeErrorMessage(error);
      setStatus("error");
      addLog(`執行失敗: ${message}`);
    }
  }, [addLog]);

  return (
    <div className={styles.root}>
      <div className={styles.container}>
        <div>
          <div className={styles.title}>
            <DocumentText24Regular />
            <Text weight="semibold" size={500}>
              {props.title}
            </Text>
          </div>
          <Caption1 className={styles.subtitle}>符合 GB/T 9704 的 Word 公文排版輔助</Caption1>
        </div>

        <Card>
          <Body1Strong className={styles.sectionTitle}>
            <Settings24Regular />
            快捷操作
          </Body1Strong>
          <Button
            appearance="primary"
            size="large"
            onClick={formatDocument}
            disabled={status === "processing"}
            style={{ marginTop: "10px" }}
          >
            {status === "processing" ? "正在排版..." : "一鍵標準格式化"}
          </Button>
        </Card>

        <Card>
          <Body1Strong>執行狀態</Body1Strong>
          {status === "success" && (
            <div className={styles.statusRow}>
              <CheckmarkCircle24Regular className={styles.successText} />
              <Body1 className={styles.successText}>排版成功，頁碼如需套用圖片規範仍需手動複核。</Body1>
            </div>
          )}
          {status === "error" && (
            <div className={styles.statusRow}>
              <DismissCircle24Regular className={styles.errorText} />
              <Body1 className={styles.errorText}>執行失敗，請依日誌檢查 Word API 或文件狀態。</Body1>
            </div>
          )}
          {status === "partial" && (
            <div className={styles.statusRow}>
              <Info24Regular className={styles.warningText} />
              <Body1 className={styles.warningText}>格式化已完成，但仍有部分規則未完整套用。</Body1>
            </div>
          )}
          {status === "ready" && <Badge appearance="outline">待命中</Badge>}

          <div className={styles.logPanel}>
            {logs.length === 0 && <Caption1 className={styles.logLine}>尚無執行紀錄</Caption1>}
            {logs.map((line, index) => (
              <Caption1 className={mergeClasses(styles.logLine)} key={`${line}-${index}`}>
                {`> ${line}`}
              </Caption1>
            ))}
          </div>
        </Card>

        <Card className={styles.tipsCard}>
          <Body1Strong className={styles.tipsTitle}>
            <Info24Regular />
            技術要點
          </Body1Strong>
          <ul className={styles.tipsList}>
            <li>
              <Caption1>頁邊距與版心：上 3.7cm / 下 3.5cm / 左 2.8cm / 右 2.6cm，22 行 x 28 字。</Caption1>
            </li>
            <li>
              <Caption1>題目二號方正小標宋，標題行距 35 磅；正文與 1-4 級標題均按圖片規則套用。</Caption1>
            </li>
            <li>
              <Caption1>中文使用方正小標宋、仿宋、黑體、楷體；英文與數字使用 Times New Roman。</Caption1>
            </li>
            <li>
              <Caption1>頁碼「-1-」奇偶頁左右位置規則目前未自動化，需手動檢查。</Caption1>
            </li>
          </ul>
        </Card>

        <Caption1 className={styles.footer}>符合 GB/T 9704-2012 國家標準</Caption1>
      </div>
    </div>
  );
};

export default App;
