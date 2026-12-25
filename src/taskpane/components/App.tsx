import * as React from "react";
import {
  Badge,
  Button,
  Card,
  CardHeader,
  Divider,
  makeStyles,
  Text,
  tokens,
} from "@fluentui/react-components";
import { commands, commandGroups, getCommand } from "../commands/command-registry";
import { readDocumentModel, readDocumentText } from "../services/document-reader";
import { checkDocumentSpelling } from "../services/spelling-orchestrator";
import type {
  DocumentSpellingIssue,
  DocumentSpellingResult,
} from "../services/spelling-orchestrator";
import type { DocumentReadResult } from "../models/document-model";
import { applySpellingSuggestion } from "../services/spelling-applier";
import { navigateToSpellingIssue } from "../services/spelling-navigator";
import { checkDocumentFormat } from "../services/format-checker";
import type { FormatCheckResult } from "../models/format-check-model";
import { classifyDocumentComponents } from "../services/document-component-classifier";
import type { DocumentClassificationResult } from "../models/document-component-model";
interface AppProps {
  title: string;
  commandId?: string | null;
}

const useStyles = makeStyles({
  root: {
    padding: "16px",
    color: tokens.colorNeutralForeground1,
  },
  header: {
    marginBottom: "24px",
    paddingBottom: "16px",
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  title: {
    display: "block",
    fontSize: "22px",
    fontWeight: 700,
    lineHeight: "30px",
  },
  subtitle: {
    display: "block",
    marginTop: "8px",
    color: tokens.colorNeutralForeground2,
    fontSize: "13px",
    lineHeight: "20px",
  },
  section: {
    marginTop: "18px",
  },
  sectionTitle: {
    fontSize: "16px",
    fontWeight: 600,
    marginBottom: "10px",
  },
  command: {
    padding: "12px",
    marginBottom: "8px",
  },
  commandHeader: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    gap: "8px",
  },
  commandDescription: {
    display: "block",
    marginTop: "6px",
    color: tokens.colorNeutralForeground2,
  },
  selected: {
    borderLeft: `4px solid ${tokens.colorBrandStroke1}`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  notice: {
    marginTop: "16px",
    padding: "12px",
    backgroundColor: tokens.colorNeutralBackground2,
    borderRadius: tokens.borderRadiusMedium,
  },
  result: {
    marginTop: "16px",
  },
  resultCard: {
    padding: "12px",
    marginTop: "10px",
  },
  resultTitle: {
    display: "block",
    fontWeight: 600,
    marginBottom: "8px",
  },
  resultLine: {
    display: "block",
    marginTop: "5px",
    fontSize: "13px",
  },
  paragraph: {
    padding: "8px",
    marginTop: "8px",
    backgroundColor: tokens.colorNeutralBackground2,
    borderRadius: tokens.borderRadiusSmall,
  },
  paragraphText: {
    display: "block",
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
    fontSize: "12px",
  },
});

function formatPt(value: number | null): string {
  if (value === null) return "Không xác định";

  return `${value.toFixed(2)} pt`;
}

function formatMm(value: number): string {
  return `${((value * 25.4) / 72).toFixed(1)} mm`;
}

const App: React.FC<AppProps> = ({ title, commandId }) => {
  const styles = useStyles();
  const selectedCommand = getCommand(commandId ?? null);

  const [isReading, setIsReading] = React.useState(false);
  const [readResult, setReadResult] = React.useState<DocumentReadResult | null>(null);
  const [readError, setReadError] = React.useState<string | null>(null);
  const [isCheckingFormat, setIsCheckingFormat] = React.useState(false);
  const [formatResult, setFormatResult] = React.useState<FormatCheckResult | null>(null);
  const [formatError, setFormatError] = React.useState<string | null>(null);  
  const [classificationResult, setClassificationResult] = React.useState<DocumentClassificationResult | null>(null);
  const [formatDebugText, setFormatDebugText] = React.useState<string | null>(null);
  const [isCheckingSpelling, setIsCheckingSpelling] = React.useState(false);
  const [spellingResult, setSpellingResult] = React.useState<DocumentSpellingResult | null>(null);
  const [spellingError, setSpellingError] = React.useState<string | null>(null);
  const [applyingIssueId, setApplyingIssueId] = React.useState<string | null>(null);
  const [spellingActionMessage, setSpellingActionMessage] = React.useState<string | null>(null);
  const [navigatingIssueId, setNavigatingIssueId] = React.useState<string | null>(null);  
  
  const visibleGroups = commandGroups.map((group) => ({
    group,
    items: commands.filter((item) => item.group === group),
  }));

  const handleReadDocument = async () => {
    setIsReading(true);
    setReadResult(null);
    setReadError(null);

    try {
      const result = await readDocumentModel();
      setReadResult(result);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);

      setReadError(message);
    } finally {
      setIsReading(false);
    }
  };


const handleCheckFormat = async () => {
  setIsCheckingFormat(true);
  setFormatResult(null);
  setFormatError(null);
  setClassificationResult(null);
  setFormatDebugText(null);

  try {
    // 1. Đọc dữ liệu định dạng và nội dung từ tài liệu Word.
    const result = await readDocumentModel();

    if (result.supported === false) {
      setFormatError(result.reason);
      return;
    }

    // 2. Lưu dữ liệu đã đọc.
    setReadResult(result);
    setReadError(null);

    // 3. Nhận diện thành phần của từng đoạn văn.
    const classification = classifyDocumentComponents(
      result.model.paragraphs
    );

    const debugParagraphNumbers = new Set([1, 2, 107]);

    const debugData = {
      lineSnapshots: (result.model.lineSnapshots ?? [])
        .filter((line) =>
          debugParagraphNumbers.has(line.paragraphNumber)
        )
        .map((line) => ({
          paragraphNumber: line.paragraphNumber,
          lineIndex: line.lineIndex,
          text: line.text,
          fontSizePt: line.fontSizePt,
          bold: line.bold,
          italic: line.italic,
        })),

      classifiedLines: classification.paragraphs
        .filter((line) =>
          debugParagraphNumbers.has(line.paragraphNumber)
        )
        .map((line) => ({
          paragraphNumber: line.paragraphNumber,
          lineIndex: line.lineIndex,
          text: line.text,
          component: line.component,
          confidence: line.confidence,
        })),
    };

    setFormatDebugText(JSON.stringify(debugData, null, 2));

    console.log("[KT04 DEBUG]", {
      lineSnapshots: (result.model.lineSnapshots ?? [])
        .filter((line) => debugParagraphNumbers.has(line.paragraphNumber))
        .map((line) => ({
          paragraphNumber: line.paragraphNumber,
          lineIndex: line.lineIndex,
          text: line.text,
          fontSizePt: line.fontSizePt,
          bold: line.bold,
          italic: line.italic,
        })),

      classifiedLines: classification.paragraphs
        .filter((line) => debugParagraphNumbers.has(line.paragraphNumber))
        .map((line) => ({
          paragraphNumber: line.paragraphNumber,
          lineIndex: line.lineIndex,
          text: line.text,
          component: line.component,
          confidence: line.confidence,
        })),
    });

    setClassificationResult(classification);

    // 4. Chạy bộ quy tắc kiểm tra thể thức hiện có.
    const checked = checkDocumentFormat(
      result.model,
      classification,
    );

    setFormatResult(checked);
  } catch (error) {
    setFormatError(
      error instanceof Error ? error.message : String(error)
    );
  } finally {
    setIsCheckingFormat(false);
  }
};

  const handleCheckSpelling = async () => {
    setIsCheckingSpelling(true);
    setSpellingResult(null);
    setSpellingError(null);
    setSpellingActionMessage(null);

    try {
      // 1. Đọc nội dung tài liệu Word.
      const paragraphs = await readDocumentText();

      // 2. Gửi nội dung đến AI.
      const result = await checkDocumentSpelling(paragraphs);

      // 3. Hiển thị danh sách đề xuất.
      setSpellingResult(result);

      
    } catch (error) {
      setSpellingError(
        error instanceof Error ? error.message : String(error)
      );
    } finally {
      setIsCheckingSpelling(false);
    }
  };

  const handleNavigateSpelling = async (
    issue: DocumentSpellingIssue
  ) => {
    setNavigatingIssueId(issue.id);
    setSpellingActionMessage(null);

    try {
      const result = await navigateToSpellingIssue(issue);
      setSpellingActionMessage(result.message);
    } catch (error) {
      setSpellingActionMessage(
        error instanceof Error ? error.message : String(error)
      );
    } finally {
      setNavigatingIssueId(null);
    }
  };

  const handleAcceptSpelling = async (
    issue: DocumentSpellingIssue
  ) => {
    setApplyingIssueId(issue.id);
    setSpellingActionMessage(null);

    try {
      const result = await applySpellingSuggestion(issue);

      if (result.success) {
        if (result.updatedParagraphText !== undefined) {
          const delta =
            issue.replacement.length - issue.originalWord.length;

          const acceptedStart = issue.start;
          const acceptedEnd = issue.start + issue.length;

          setSpellingResult((current) =>
            current
              ? {
                  ...current,
                  issues: current.issues
                    .filter((item) => item.id !== issue.id)
                    .filter((item) => {
                      // Chỉ xử lý các đề xuất thuộc cùng đoạn văn.
                      if (item.paragraphNumber !== issue.paragraphNumber) {
                        return true;
                      }

                      // Loại bỏ đề xuất bị chồng lấn với phần vừa sửa.
                      const itemEnd = item.start + item.length;
                      const overlaps =
                        item.start < acceptedEnd &&
                        itemEnd > acceptedStart;

                      return !overlaps;
                    })
                    .map((item) => {
                      if (item.paragraphNumber !== issue.paragraphNumber) {
                        return item;
                      }

                      return {
                        ...item,
                        start:
                          item.start > acceptedStart
                            ? item.start + delta
                            : item.start,
                        paragraphText: result.updatedParagraphText!,
                      };
                    }),
                }
              : current
          );
        }

        setSpellingActionMessage(
          `${result.message} Các đề xuất còn lại đã được cập nhật vị trí.`
        );
      } else {
        setSpellingActionMessage(result.message);
      }
    } catch (error) {
      setSpellingActionMessage(
        error instanceof Error ? error.message : String(error)
      );
    } finally {
      setApplyingIssueId(null);
    }
  };

  const handleIgnoreSpelling = (issueId: string) => {
    setSpellingResult((current) =>
      current
        ? {
            ...current,
            issues: current.issues.filter((issue) => issue.id !== issueId),
          }
        : current
    );

    setSpellingActionMessage("Đã bỏ qua đề xuất. Văn bản Word không thay đổi.");
  };

const renderFormatResult = (result: FormatCheckResult) => {
  const getStatusLabel = (status: string) => {
    switch (status) {
      case "pass":
        return "Đạt";
      case "fail":
        return "Không đạt";
      default:
        return "Chưa xác định";
    }
  };

  const getStatusColor = (
    status: string
  ): "success" | "danger" | "warning" => {
    switch (status) {
      case "pass":
        return "success";
      case "fail":
        return "danger";
      default:
        return "warning";
    }
  };

  return (
    <div className={styles.result}>
      <Text weight="semibold" className={styles.resultTitle}>
        Kết quả kiểm tra thể thức
      </Text>

      <Text className={styles.resultLine}>
        Căn cứ: {result.legalBasis}
      </Text>

      <Text className={styles.resultLine}>
        Thời điểm kiểm tra:{" "}
        {new Date(result.checkedAt).toLocaleString("vi-VN")}
      </Text>

      <div style={{ display: "flex", gap: "8px", flexWrap: "wrap", marginTop: "12px" }}>
        <Badge color="success">
          Đạt: {result.passedRules}
        </Badge>

        <Badge color="danger">
          Không đạt: {result.failedRules}
        </Badge>

        <Badge color="warning">
          Chưa xác định: {result.unknownRules}
        </Badge>
      </div>

      <Text className={styles.resultLine}>
        Tổng lượt kiểm tra: {result.totalRules}
      </Text>

      {result.categories.map((category) => (
        <details
          key={category.categoryId}
          style={{
            marginTop: "10px",
            padding: "10px 12px",
            border: "1px solid #E1E1E1",
            borderRadius: "6px",
          }}
          open={category.failed > 0 || category.unknown > 0}
        >
          <summary
            style={{
              cursor: "pointer",
              display: "flex",
              alignItems: "center",
              flexWrap: "wrap",
              gap: "8px",
              fontWeight: 600,
            }}
          >
            <span>{category.categoryName}</span>
            <Badge color={category.failed > 0 ? "danger" : "success"}>
              {category.failed > 0
                ? `${category.failed} không đạt`
                : "Không có lỗi"}
            </Badge>
            {category.unknown > 0 && (
              <Badge color="warning">
                {category.unknown} chưa xác định
              </Badge>
            )}
          </summary>

          <Text className={styles.resultLine}>
            Tổng {category.total} lượt kiểm tra · Đạt {category.passed}
          </Text>

          {category.issues
          .filter((issue) => issue.status !== "pass")
          .map((issue) => (
            <details
              key={issue.id}
              style={{
                marginTop: "8px",
                padding: "8px",
                background: "#F7F7F7",
                borderRadius: "4px",
              }}
            >
              <summary
                style={{
                  cursor: "pointer",
                  display: "flex",
                  alignItems: "center",
                  flexWrap: "wrap",
                  gap: "8px",
                }}
              >
                <span style={{ fontWeight: 600 }}>{issue.title}</span>
                <Badge color={getStatusColor(issue.status)}>
                  {getStatusLabel(issue.status)}
                </Badge>
                <span style={{ fontSize: "12px", color: "#666" }}>
                  {issue.sectionNumber
                  ? `Section ${issue.sectionNumber}`
                  : issue.paragraphNumber
                    ? `Đoạn ${issue.paragraphNumber}${
                        issue.lineIndex !== undefined
                          ? ` · Dòng ${issue.lineIndex + 1}`
                          : ""
                      }`
                    : "Toàn tài liệu"}
                </span>
              </summary>

              <Text className={styles.resultLine}>
                Thực tế: {issue.actualValue ?? "Không xác định"}
              </Text>
              <Text className={styles.resultLine}>
                Yêu cầu: {issue.expectedValue ?? "Không xác định"}
              </Text>
              <Text className={styles.resultLine}>
                {issue.message}
              </Text>
              <Text className={styles.resultLine}>
                Khuyến nghị: {issue.recommendation}
              </Text>
              <Text className={styles.resultLine}>
                Căn cứ: {issue.legalReference}
              </Text>
            </details>
          ))}

          {category.passed > 0 && (
          <details style={{ marginTop: "8px" }}>
            <summary style={{ cursor: "pointer", color: "#666" }}>
              Xem {category.passed} tiêu chí đã đạt
            </summary>
            {category.issues
              .filter((issue) => issue.status === "pass")
              .map((issue) => (
                <Text key={issue.id} className={styles.resultLine}>
                  {issue.title}
                  {issue.paragraphNumber
                  ? `Đoạn ${issue.paragraphNumber}${
                      issue.lineIndex !== undefined
                        ? ` · Dòng ${issue.lineIndex + 1}`
                        : ""
                    }`
                  : ""}
                </Text>
              ))}
          </details>
        )}
        </details>
      ))}

      <div className={styles.notice}>
        Kết quả chỉ phản ánh các thuộc tính mà hệ thống đọc được từ Word.
        Những tiêu chí chưa đủ dữ liệu sẽ được đánh dấu "Chưa xác định".
        Hệ thống không tự động thay đổi định dạng tài liệu.
      </div>
    </div>
  );
};

const renderClassificationResult = (
  result: DocumentClassificationResult
) => {
  const getConfidenceLabel = (confidence: string) => {
    switch (confidence) {
      case "high":
        return "Tin cậy cao";
      case "medium":
        return "Tin cậy trung bình";
      default:
        return "Tin cậy thấp";
    }
  };

  const getConfidenceColor = (
    confidence: string
  ): "success" | "warning" | "danger" => {
    switch (confidence) {
      case "high":
        return "success";
      case "medium":
        return "warning";
      default:
        return "danger";
    }
  };

  const componentLabels: Record<string, string> = {
    "national-header": "Quốc hiệu",
    "national-motto": "Tiêu ngữ",
    "agency-name": "Tên cơ quan, tổ chức",
    "document-number": "Số, ký hiệu văn bản",
    "place-date": "Địa danh và ngày tháng năm",
    "document-type": "Tên loại văn bản",
    "document-summary": "Trích yếu nội dung",
    "legal-basis": "Căn cứ ban hành",
    "chapter-heading": "Tiêu đề chương",
    "section-heading": "Tiêu đề mục",
    "article-heading": "Tiêu đề điều",
    "clause-heading": "Khoản hoặc điểm",
    "body": "Nội dung văn bản",
    "signing-authority": "Chức vụ, quyền hạn người ký",
    "signer-name": "Họ tên người ký",
    "recipient-heading": "Tiêu đề Nơi nhận",
    "recipient-list": "Danh sách nơi nhận",
    "unknown": "Chưa nhận diện",
  };

  return (
    <div className={styles.result}>
      <Text weight="semibold" className={styles.resultTitle}>
        Kết quả nhận diện thành phần văn bản
      </Text>

      <div
        style={{
          display: "flex",
          gap: "8px",
          flexWrap: "wrap",
          marginTop: "12px",
        }}
      >
        <Badge color="success">
          Đã nhận diện: {result.recognizedParagraphs}
        </Badge>

        <Badge color="warning">
          Chưa nhận diện: {result.unrecognizedParagraphs}
        </Badge>
      </div>

      <Text className={styles.resultLine}>
        Tổng số dòng được phân tích: {result.totalParagraphs}
      </Text>

      {result.paragraphs.map((paragraph) => (
      <details
        key={`${paragraph.paragraphNumber}-${paragraph.lineIndex}`}
        style={{
          marginTop: "6px",
          padding: "8px 10px",
          border: "1px solid #E1E1E1",
          borderRadius: "5px",
        }}
      >
        <summary
          style={{
            cursor: "pointer",
            display: "flex",
            alignItems: "center",
            flexWrap: "wrap",
            gap: "8px",
          }}
        >
          <span style={{ fontSize: "12px", color: "#666" }}>
            Dòng {paragraph.lineIndex + 1}
          </span>

          <Badge
            color={
              paragraph.component === "unknown"
                ? "warning"
                : "informative"
            }
          >
            {componentLabels[paragraph.component] ??
              paragraph.component}
          </Badge>

          <Badge color={getConfidenceColor(paragraph.confidence)}>
            {getConfidenceLabel(paragraph.confidence)}
          </Badge>
        </summary>

        <Text className={styles.paragraphText}>
          {paragraph.text || "(Đoạn trống)"}
        </Text>

        <Text className={styles.resultLine}>
          Lý do: {paragraph.reason}
        </Text>
      </details>
    ))}

      <div className={styles.notice}>
        Bộ nhận diện hiện sử dụng các quy tắc và mẫu cấu trúc văn bản.
        Mức độ tin cậy chỉ phản ánh khả năng nhận diện thành phần,
        không phải kết luận về tính hợp lệ của văn bản.
        Những đoạn chưa nhận diện sẽ được giữ nguyên để tránh
        áp dụng nhầm quy tắc định dạng.
      </div>
    </div>
  );
};

  const renderDocumentResult = (result: DocumentReadResult) => {
    if (result.supported === false) {
      return (
        <div className={styles.notice}>
          <Badge color="warning">Không hỗ trợ</Badge>
          <Text className={styles.resultLine}>{result.reason}</Text>
        </div>
      );
    }

    const { model } = result;

    return (
      <div className={styles.result}>
        <Badge color="success">Đọc tài liệu thành công</Badge>

        <Card className={styles.resultCard}>
          <Text className={styles.resultTitle}>Tổng quan tài liệu</Text>
          <Text className={styles.resultLine}>Số section: {model.sectionCount}</Text>
          <Text className={styles.resultLine}>Số đoạn văn đọc được: {model.paragraphCount}</Text>
        </Card>

        <Text className={styles.resultTitle}>Cấu hình trang</Text>

        {model.sections.map((section) => (
          <Card key={section.sectionNumber} className={styles.resultCard}>
            <Text weight="semibold">Section {section.sectionNumber}</Text>

            <Text className={styles.resultLine}>Khổ giấy: {section.pageSetup.paperSize}</Text>
            <Text className={styles.resultLine}>Hướng giấy: {section.pageSetup.orientation}</Text>
            <Text className={styles.resultLine}>
              Kích thước: {formatMm(section.pageSetup.pageWidthPt)} ×{" "}
              {formatMm(section.pageSetup.pageHeightPt)}
            </Text>
            <Text className={styles.resultLine}>
              Lề trên: {formatPt(section.pageSetup.topMarginPt)} (
              {formatMm(section.pageSetup.topMarginPt)})
            </Text>
            <Text className={styles.resultLine}>
              Lề dưới: {formatPt(section.pageSetup.bottomMarginPt)} (
              {formatMm(section.pageSetup.bottomMarginPt)})
            </Text>
            <Text className={styles.resultLine}>
              Lề trái: {formatPt(section.pageSetup.leftMarginPt)} (
              {formatMm(section.pageSetup.leftMarginPt)})
            </Text>
            <Text className={styles.resultLine}>
              Lề phải: {formatPt(section.pageSetup.rightMarginPt)} (
              {formatMm(section.pageSetup.rightMarginPt)})
            </Text>
          </Card>
        ))}

        <Text className={styles.resultTitle}>Định dạng đoạn văn (10 đoạn đầu)</Text>

        {model.paragraphs.slice(0, 10).map((paragraph) => (
          <Card key={paragraph.paragraphNumber} className={styles.paragraph}>
            <Text weight="semibold">Đoạn {paragraph.paragraphNumber}</Text>

            <Text className={styles.paragraphText}>{paragraph.text || "(Đoạn trống)"}</Text>

            <Text className={styles.resultLine}>
              Font: {paragraph.fontName ?? "Không xác định"}
              {" · "}
              Cỡ chữ: {formatPt(paragraph.fontSizePt)}
            </Text>

            <Text className={styles.resultLine}>
              Màu chữ: {paragraph.fontColor ?? "Không xác định"}
              {" · "}
              Căn lề: {paragraph.alignment ?? "Không xác định"}
            </Text>

            <Text className={styles.resultLine}>
              Thụt đầu dòng: {formatPt(paragraph.firstLineIndentPt)}
            </Text>

            <Text className={styles.resultLine}>
              Giãn trước: {formatPt(paragraph.spaceBeforePt)}
              {" · "}
              Giãn sau: {formatPt(paragraph.spaceAfterPt)}
            </Text>

            <Text className={styles.resultLine}>
              Giãn dòng: {formatPt(paragraph.lineSpacingPt)}
            </Text>

            <Text className={styles.resultLine}>
              Đậm: {paragraph.bold === null ? "Không xác định" : paragraph.bold ? "Có" : "Không"}
              {" · "}
              Nghiêng:{" "}
              {paragraph.italic === null ? "Không xác định" : paragraph.italic ? "Có" : "Không"}
            </Text>
          </Card>
        ))}

        {model.paragraphCount > 10 && (
          <Text className={styles.resultLine}>
            Còn {model.paragraphCount - 10} đoạn văn chưa hiển thị.
          </Text>
        )}

        <div className={styles.notice}>
          Dữ liệu trên là kết quả đọc từ Word. Chưa thực hiện đối chiếu quy chuẩn và chưa có nội
          dung nào bị thay đổi.
        </div>
      </div>
    );
  };

  return (
    <main className={styles.root}>
      <header className={styles.header}>
        <Text className={styles.title}>{title}</Text>
        <Text className={styles.subtitle}>
          Trợ lý kiểm tra và chuẩn hóa văn bản trong Microsoft Word
        </Text>
      </header>

      {selectedCommand ? (
        <Card className={styles.selected}>
          <CardHeader
            header={<Text weight="semibold">{selectedCommand.label}</Text>}
            description={`Mã lệnh: ${selectedCommand.id} · Nhóm: ${selectedCommand.group}`}
            action={
              <Badge
                color={
                  selectedCommand.implemented
                    ? "success"
                    : selectedCommand.id === "KT04"
                      ? "informative"
                      : "warning"
                }
              >
                {selectedCommand.implemented
                  ? "Đã triển khai"
                  : selectedCommand.id === "KT04"
                    ? "Đang thử nghiệm"
                    : "Chưa triển khai"}
              </Badge>
            }
          />

          <Text>{selectedCommand.description}</Text>

          {selectedCommand.id === "KT04" ? (
            <div className={styles.notice}>
              <Text weight="semibold">Đọc thông tin tài liệu</Text>

              <Text className={styles.resultLine}>
                Đọc cấu hình trang và định dạng đoạn văn từ tài liệu Word đang mở. Chức năng hiện
                chỉ đọc, không sửa tài liệu.
              </Text>


            <div style={{ marginTop: "12px", display: "flex", gap: "8px", flexWrap: "wrap" }}>
              <Button
                appearance="secondary"
                onClick={handleReadDocument}
                disabled={isReading || isCheckingFormat}
              >
                {isReading ? "Đang đọc tài liệu..." : "Đọc tài liệu Word"}
              </Button>

              <Button
                appearance="primary"
                onClick={handleCheckFormat}
                disabled={isReading || isCheckingFormat}
              >
                {isCheckingFormat ? "Đang kiểm tra..." : "Kiểm tra thể thức"}
              </Button>
            </div>

              {readError && (
                <div className={styles.notice}>
                  <Badge color="danger">Đọc thất bại</Badge>
                  <Text className={styles.resultLine}>{readError}</Text>
                </div>
              )}

              {formatError && (
                <div className={styles.notice}>
                  <Badge color="danger">Kiểm tra thất bại</Badge>
                  <Text className={styles.resultLine}>{formatError}</Text>
                </div>
              )}

              {formatResult && renderFormatResult(formatResult)}

              {formatDebugText && (
              <details
                open
                style={{
                  marginTop: "12px",
                  padding: "10px",
                  border: "1px solid #D0D0D0",
                  borderRadius: "6px",
                }}
              >
                <summary style={{ cursor: "pointer", fontWeight: 600 }}>
                  Dữ liệu kỹ thuật KT04 (đoạn 1, 2, 107)
                </summary>

                <pre
                  style={{
                    marginTop: "10px",
                    padding: "10px",
                    background: "#F5F5F5",
                    fontSize: "11px",
                    whiteSpace: "pre-wrap",
                    overflowWrap: "anywhere",
                    maxHeight: "420px",
                    overflowY: "auto",
                  }}
                >
                  {formatDebugText}
                </pre>

                <Button
                  appearance="secondary"
                  size="small"
                  onClick={() => {
                    if (formatDebugText) {
                      void navigator.clipboard.writeText(formatDebugText);
                    }
                  }}
                >
                  Sao chép dữ liệu
                </Button>
              </details>
            )}

              {classificationResult &&
                renderClassificationResult(classificationResult)}

              {readResult && renderDocumentResult(readResult)}
            </div>
          ) : selectedCommand.id === "KT09" ? (
            <div className={styles.notice}>
              <Text weight="semibold">Kiểm tra chính tả văn bản</Text>

              <Text className={styles.resultLine}>
                Đọc nội dung văn bản Word và sử dụng mô hình AI cục bộ
                để phát hiện lỗi chính tả, đề xuất cách viết đúng.
              </Text>

              <div style={{ marginTop: "12px" }}>
                <Button
                  appearance="primary"
                  onClick={handleCheckSpelling}
                  disabled={isCheckingSpelling}
                >
                  {isCheckingSpelling ? "Đang kiểm tra..." : "Kiểm tra chính tả"}
                </Button>
              </div>

              {spellingError && (
                <div className={styles.notice}>
                  <Badge color="danger">Kiểm tra thất bại</Badge>
                  <Text className={styles.resultLine}>{spellingError}</Text>
                </div>
              )}

              {spellingResult && (
                <div className={styles.result}>
                  <Badge color="success">Đã hoàn tất kiểm tra chính tả AI</Badge>

                  <Text className={styles.resultLine}>
                    Số đoạn văn: {spellingResult.paragraphCount}
                  </Text>

                  <Text className={styles.resultTitle}>
                    Đề xuất sửa chính tả: {spellingResult.issues.length}
                  </Text>

                  {spellingResult.issues.length === 0 ? (
                  <Text className={styles.resultLine}>
                    Không có đề xuất sửa chính tả nào được xác minh trong lần kiểm tra này.
                  </Text>
                  ) : (
                    spellingResult.issues.map((issue) => (
                      <Card key={issue.id} className={styles.resultCard}>
                        <Badge color="warning">Đề xuất từ AI</Badge>

                        <Text className={styles.resultLine}>
                          Đoạn văn: {issue.paragraphNumber}
                        </Text>

                        <Text weight="semibold" className={styles.resultLine}>
                          {issue.originalWord} → {issue.replacement}
                        </Text>

                        <Text className={styles.resultLine}>{issue.message}</Text>

                        <div style={{ display: "flex", gap: "8px", marginTop: "12px", flexWrap: "wrap" }}>
                          <Button
                            appearance="secondary"
                            disabled={applyingIssueId !== null || navigatingIssueId !== null}
                            onClick={() => handleNavigateSpelling(issue)}
                          >
                            {navigatingIssueId === issue.id
                              ? "Đang tìm..."
                              : "Tìm trong văn bản"}
                          </Button>

                          <Button
                            appearance="primary"
                            disabled={applyingIssueId !== null || navigatingIssueId !== null}
                            onClick={() => handleAcceptSpelling(issue)}
                          >
                            {applyingIssueId === issue.id ? "Đang sửa..." : "Chấp nhận"}
                          </Button>

                          <Button
                            appearance="secondary"
                            disabled={applyingIssueId !== null || navigatingIssueId !== null}
                            onClick={() => handleIgnoreSpelling(issue.id)}
                          >
                            Bỏ qua
                          </Button>
                        </div>
                      </Card>
                    ))
                  )}

                  {spellingActionMessage && (
                    <div className={styles.notice}>
                      <Text className={styles.resultLine}>{spellingActionMessage}</Text>
                    </div>
                  )}
                  <div className={styles.notice}>
                    Các đề xuất được tạo bởi mô hình AI cục bộ. Người dùng cần xem xét trước khi quyết định sửa. Chỉ những nội dung được người dùng chấp nhận mới được thay đổi.
                  </div>
                </div>
              )}
            </div>
          ) : null}
        </Card>
      ) : (
        <Card>
          <CardHeader
            header={<Text weight="semibold">Tổng quan</Text>}
            description="Chọn một lệnh trên Ribbon để mở chức năng tương ứng."
          />
          <Text>
            Hệ thống hiện có {commands.length} lệnh thuộc {commandGroups.length} nhóm.
          </Text>
        </Card>
      )}

      {visibleGroups.map(({ group, items }) => (
        <section className={styles.section} key={group}>
          <Text className={styles.sectionTitle}>{group}</Text>
          <Divider />

          {items.map((item) => (
            <Card
              key={item.id}
              className={`${styles.command} ${item.id === commandId ? styles.selected : ""}`}
            >
              <div className={styles.commandHeader}>
                <Text weight="semibold">
                  {item.id} · {item.label}
                </Text>
                <Badge
                  color={
                    item.implemented ? "success" : item.id === "KT04" ? "informative" : "warning"
                  }
                >
                  {item.implemented
                    ? "Đã triển khai"
                    : item.id === "KT04"
                      ? "Đang thử nghiệm"
                      : "Chưa triển khai"}
                </Badge>
              </div>

              <Text className={styles.commandDescription}>{item.description}</Text>
            </Card>
          ))}
        </section>
      ))}

      <div className={styles.notice}>
        <Text weight="semibold">Nguyên tắc hiệu chỉnh</Text>
        <Text>
          Mọi thay đổi đối với tài liệu chỉ được thực hiện sau khi người dùng xem và xác nhận đề
          xuất.
        </Text>
      </div>
    </main>
  );
};

export default App;
