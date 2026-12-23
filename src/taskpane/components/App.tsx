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

import { readDocumentModel } from "../services/document-reader";

import type { DocumentReadResult } from "../models/document-model";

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

              <div style={{ marginTop: "12px" }}>
                <Button appearance="primary" onClick={handleReadDocument} disabled={isReading}>
                  {isReading ? "Đang đọc tài liệu..." : "Đọc tài liệu Word"}
                </Button>
              </div>

              {readError && (
                <div className={styles.notice}>
                  <Badge color="danger">Đọc thất bại</Badge>
                  <Text className={styles.resultLine}>{readError}</Text>
                </div>
              )}

              {readResult && renderDocumentResult(readResult)}
            </div>
          ) : selectedCommand.id === "KT09" ? (
            <div className={styles.notice}>
              <Text weight="semibold">Trợ lý kiểm tra chính tả bằng AI</Text>

              <Text className={styles.resultLine}>
                Phát hiện lỗi chính tả trong nội dung văn bản và đề xuất cách viết đúng.
              </Text>

              <Divider />

              <Text weight="semibold" className={styles.resultLine}>
                Phạm vi chức năng
              </Text>

              <Text className={styles.resultLine}>- Phát hiện từ có khả năng viết sai.</Text>

              <Text className={styles.resultLine}>
                - Đề xuất cách viết đúng bằng mô hình AI chạy cục bộ.
              </Text>

              <Text className={styles.resultLine}>
                - Hiển thị nội dung gốc và nội dung đề xuất.
              </Text>

              <Text className={styles.resultLine}>
                - Người dùng xem xét và chấp nhận từng đề xuất.
              </Text>

              <Divider />

              <Badge color="warning">Chưa kết nối mô hình AI</Badge>

              <Text className={styles.resultLine}>
                Chức năng hiện đang trong giai đoạn xây dựng. Chưa có nội dung nào được gửi ra bên
                ngoài hoặc tự động sửa trong tài liệu Word.
              </Text>
            </div>
          ) : (
            !selectedCommand.implemented && (
              <div className={styles.notice}>
                Chức năng này hiện chưa được triển khai. Chưa có thao tác nào được thực hiện trên
                tài liệu Word.
              </div>
            )
          )}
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
