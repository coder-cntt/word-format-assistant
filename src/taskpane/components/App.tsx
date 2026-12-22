
import * as React from "react";
import {
  Badge,
  Card,
  CardHeader,
  Divider,
  makeStyles,
  Text,
  tokens,
} from "@fluentui/react-components";
import {
  commands,
  commandGroups,
  getCommand,
} from "../commands/command-registry";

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
});

const App: React.FC<AppProps> = ({ title, commandId }) => {
  const styles = useStyles();
  const selectedCommand = getCommand(commandId ?? null);

  const visibleGroups = commandGroups.map((group) => ({
    group,
    items: commands.filter((item) => item.group === group),
  }));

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
                color={selectedCommand.implemented ? "success" : "warning"}
              >
                {selectedCommand.implemented
                  ? "Đã triển khai"
                  : "Chưa triển khai"}
              </Badge>
            }
          />
          <Text>{selectedCommand.description}</Text>
          {!selectedCommand.implemented && (
            <div className={styles.notice}>
              Chức năng này hiện chưa được triển khai. Chưa có thao tác nào
              được thực hiện trên tài liệu Word.
            </div>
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
              className={`${styles.command} ${
                item.id === commandId ? styles.selected : ""
              }`}
            >
              <div className={styles.commandHeader}>
                <Text weight="semibold">
                  {item.id} · {item.label}
                </Text>
                <Badge color={item.implemented ? "success" : "warning"}>
                  {item.implemented ? "Đã triển khai" : "Chưa triển khai"}
                </Badge>
              </div>
              <Text className={styles.commandDescription}>
                {item.description}
              </Text>
            </Card>
          ))}
        </section>
      ))}

      <div className={styles.notice}>
        <Text weight="semibold">Nguyên tắc hiệu chỉnh</Text>
        <Text>
          Mọi thay đổi đối với tài liệu chỉ được thực hiện sau khi người dùng
          xem và xác nhận đề xuất.
        </Text>
      </div>
    </main>
  );
};

export default App;
