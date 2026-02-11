const { useState } = React;

function EMLporterMockup() {
  const [currentTab, setCurrentTab] = useState("setup");
  const [emlFolder, setEmlFolder] = useState("");
  const [pstPath, setPstPath] = useState("");
  const [includeSubfolders, setIncludeSubfolders] = useState(true);
  const [dateFilter, setDateFilter] = useState(false);
  const [skipDuplicates, setSkipDuplicates] = useState(true);
  const [showPreview, setShowPreview] = useState(false);
  const [batchSize, setBatchSize] = useState(200);
  const [isPaused, setIsPaused] = useState(false);

  const tabs = [
    { id: "setup", label: "⚙️ 설정" },
    { id: "progress", label: "📈 진행" },
    { id: "result", label: "✅ 결과" },
  ];

  const S = {
    page: { minHeight: "100vh", display: "flex", justifyContent: "center", padding: 24 },
    shell: {
      width: 440,
      background: "white",
      borderRadius: 18,
      boxShadow: "0 12px 40px rgba(0,0,0,0.08)",
      border: "1px solid #eef0f3",
      overflow: "hidden",
      fontFamily: "system-ui, -apple-system, Segoe UI, Roboto, sans-serif",
    },
    header: { padding: "18px 18px 10px 18px", background: "linear-gradient(180deg,#ffffff 0%,#fbfcff 100%)" },
    titleRow: { display: "flex", alignItems: "baseline", justifyContent: "space-between", gap: 12 },
    h1: { margin: 0, fontSize: 20, letterSpacing: 0.2 },
    sub: { marginTop: 6, color: "#5f6368", fontSize: 12.5, lineHeight: 1.4 },
    badge: { fontSize: 11.5, color: "#1a73e8", background: "#e8f0fe", padding: "4px 10px", borderRadius: 999, fontWeight: 700 },
    tabBar: { display: "flex", gap: 8, padding: 12, background: "#f6f8fb", borderTop: "1px solid #eef0f3", borderBottom: "1px solid #eef0f3" },
    tabBtn: (active) => ({
      flex: 1,
      padding: "9px 0",
      border: "1px solid " + (active ? "#d2e3fc" : "transparent"),
      borderRadius: 10,
      background: active ? "white" : "transparent",
      color: active ? "#1a73e8" : "#5f6368",
      fontWeight: active ? 800 : 600,
      fontSize: 13,
      cursor: "pointer",
      boxShadow: active ? "0 2px 8px rgba(0,0,0,0.08)" : "none",
    }),
    body: { padding: 16 },
    card: { background: "white", border: "1px solid #eef0f3", borderRadius: 14, padding: 14, marginBottom: 12 },
    cardHead: { display: "flex", gap: 10, alignItems: "center", marginBottom: 10 },
    stepPill: { fontSize: 11, fontWeight: 800, color: "#1a73e8", background: "#e8f0fe", padding: "4px 10px", borderRadius: 999 },
    cardTitle: { fontSize: 13.5, fontWeight: 800, margin: 0 },
    row: { display: "flex", gap: 10, alignItems: "center" },
    input: { flex: 1, border: "1px solid #dadce0", borderRadius: 12, padding: "10px 12px", fontSize: 12.5, outline: "none" },
    small: { fontSize: 12, color: "#5f6368", marginTop: 8, lineHeight: 1.45 },
    btn: (primary, disabled) => ({
      padding: "10px 12px",
      borderRadius: 12,
      border: primary ? "none" : "1px solid #dadce0",
      background: disabled ? "#e0e0e0" : primary ? "linear-gradient(135deg,#1a73e8 0%,#4285f4 100%)" : "white",
      color: disabled ? "#777" : primary ? "white" : "#202124",
      cursor: disabled ? "not-allowed" : "pointer",
      fontWeight: 800,
      fontSize: 12.5,
      whiteSpace: "nowrap",
    }),
    option: { display: "flex", gap: 12, alignItems: "flex-start", padding: "10px 0", borderTop: "1px dashed #eef0f3" },
    checkbox: { marginTop: 2, width: 16, height: 16, accentColor: "#1a73e8" },
    optText: { flex: 1 },
    optLabelRow: { display: "flex", alignItems: "center", gap: 8 },
    optLabel: { fontSize: 12.8, fontWeight: 800, margin: 0 },
    optDesc: { marginTop: 4, fontSize: 12, color: "#5f6368", lineHeight: 1.4 },
    tag: (bg) => ({ fontSize: 11, fontWeight: 800, padding: "3px 8px", borderRadius: 999, color: "white", background: bg }),
    hr: { height: 1, background: "#eef0f3", margin: "12px 0" },
    previewItem: { display: "flex", justifyContent: "space-between", gap: 10, padding: "8px 10px", borderRadius: 10, background: "#f6f8fb", fontSize: 12.2 },
    mono: { fontFamily: "ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace" },
    progressBar: { width: "100%", height: 10, borderRadius: 999, background: "#e9eef6", overflow: "hidden" },
    progressFill: (pct) => ({ width: pct + "%", height: "100%", background: "linear-gradient(90deg,#1a73e8,#6aa7ff)" }),
    log: { background: "#0b1020", color: "#e6edf3", borderRadius: 12, padding: 12, fontSize: 12, lineHeight: 1.55, ...{ fontFamily: "ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace" } },
  };

  const Card = ({ step, title, children }) => (
    <div style={S.card}>
      <div style={S.cardHead}>
        {step ? <span style={S.stepPill}>STEP {step}</span> : null}
        {title ? <h3 style={S.cardTitle}>{title}</h3> : null}
      </div>
      {children}
    </div>
  );

  const OptionRow = ({ checked, onChange, label, desc, tag, tagColor }) => (
    <div style={S.option}>
      <input type="checkbox" checked={checked} onChange={onChange} style={S.checkbox} />
      <div style={S.optText}>
        <div style={S.optLabelRow}>
          <p style={S.optLabel}>{label}</p>
          {tag ? <span style={S.tag(tagColor || "#5f6368")}>{tag}</span> : null}
        </div>
        <div style={S.optDesc}>{desc}</div>
      </div>
    </div>
  );

  return (
    <div style={S.page}>
      <div style={S.shell}>
        <div style={S.header}>
          <div style={S.titleRow}>
            <h1 style={S.h1}>EMLporter</h1>
            <span style={S.badge}>v2.0</span>
          </div>
          <div style={S.sub}>EML → Outlook PST 마이그레이션 (UI 목업)</div>
        </div>

        <div style={S.tabBar}>
          {tabs.map((t) => (
            <button key={t.id} onClick={() => setCurrentTab(t.id)} style={S.tabBtn(currentTab === t.id)}>
              {t.label}
            </button>
          ))}
        </div>

        <div style={S.body}>
          {currentTab === "setup" && (
            <>
              <Card step="1" title="EML 폴더 선택">
                <div style={S.row}>
                  <input style={S.input} value={emlFolder} placeholder="예: D:\웹메일_백업\전체메일" readOnly />
                  <button style={S.btn(false, false)} onClick={() => setEmlFolder("D:\\웹메일_백업\\전체메일")}>
                    폴더 선택
                  </button>
                </div>

                {emlFolder ? (
                  <div style={{ marginTop: 10, fontSize: 12.3 }}>
                    ✅ 발견: 2,847개 파일 (하위 폴더 12개 포함) · 총 1.03 GB · 예상 PST: ~1.18 GB
                  </div>
                ) : null}

                <div style={{ marginTop: 10 }}>
                  <label style={{ display: "flex", alignItems: "center", gap: 10, fontSize: 12.5, color: "#202124" }}>
                    <input
                      type="checkbox"
                      checked={includeSubfolders}
                      onChange={() => setIncludeSubfolders(!includeSubfolders)}
                      style={S.checkbox}
                    />
                    하위 폴더 포함 (PST에 동일한 폴더 구조 생성)
                  </label>
                </div>
              </Card>

              <Card step="2" title="PST 저장 위치">
                <div style={S.row}>
                  <input style={S.input} value={pstPath} placeholder="예: D:\Outlook_데이터\메일백업_20260212.pst" readOnly />
                  <button style={S.btn(false, false)} onClick={() => setPstPath("D:\\Outlook_데이터\\메일백업_20260212.pst")}>
                    경로 지정
                  </button>
                </div>
                <div style={S.small}>새 PST 파일이 생성되며 Outlook에 자동으로 연결됩니다.</div>
              </Card>

              <Card step="3" title="추가 옵션">
                <OptionRow
                  checked={skipDuplicates}
                  onChange={() => setSkipDuplicates(!skipDuplicates)}
                  label="중복 메일 자동 건너뛰기"
                  desc="동일 제목 + 발송일 + Message-ID 기준으로 판별"
                  tag="추천"
                  tagColor="#2e7d32"
                />
                <OptionRow
                  checked={dateFilter}
                  onChange={() => setDateFilter(!dateFilter)}
                  label="날짜 범위 필터"
                  desc="특정 기간의 메일만 선택적으로 임포트"
                  tag="선택"
                  tagColor="#e65100"
                />

                {dateFilter ? (
                  <div style={{ display: "flex", gap: 10, marginTop: 10 }}>
                    <input style={S.input} placeholder="시작: YYYY-MM-DD" />
                    <input style={S.input} placeholder="종료: YYYY-MM-DD" />
                  </div>
                ) : null}

                <div style={S.hr} />

                <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                  <div style={{ fontSize: 12.5, fontWeight: 800 }}>배치 크기</div>
                  <input
                    type="range"
                    min="50"
                    max="500"
                    value={batchSize}
                    onChange={(e) => setBatchSize(Number(e.target.value))}
                    style={{ flex: 1, accentColor: "#1a73e8" }}
                  />
                  <div style={{ fontSize: 12.5, width: 56, textAlign: "right" }}>{batchSize}건</div>
                </div>

                {emlFolder ? (
                  <>
                    <div style={{ marginTop: 12 }}>
                      <button style={S.btn(false, false)} onClick={() => setShowPreview(!showPreview)}>
                        {showPreview ? "미리보기 닫기" : "임포트 대상 미리보기 (최근 10건)"}
                      </button>
                    </div>

                    {showPreview ? (
                      <div style={{ marginTop: 10, display: "grid", gap: 8 }}>
                        {[
                          { date: "2026-02-10", from: "김부장", subject: "Q1 실적 보고서 검토 요청" },
                          { date: "2026-02-08", from: "이대리", subject: "회의록_20260208_마케팅팀" },
                          { date: "2026-02-07", from: "박과장", subject: "Re: 서버 이전 일정 확인" },
                          { date: "2026-02-05", from: "외부발신", subject: "[견적서] 2026년 유지보수 계약" },
                          { date: "2026-02-03", from: "시스템", subject: "비밀번호 변경 안내" },
                        ].map((m, i) => (
                          <div key={i} style={S.previewItem}>
                            <span style={{ color: "#5f6368" }}>{m.date}</span>
                            <span style={{ fontWeight: 800 }}>{m.from}</span>
                            <span style={{ flex: 1, textAlign: "right" }}>{m.subject}</span>
                          </div>
                        ))}
                      </div>
                    ) : null}
                  </>
                ) : null}
              </Card>

              <button
                onClick={() => setCurrentTab("progress")}
                disabled={!emlFolder || !pstPath}
                style={{ ...S.btn(true, !emlFolder || !pstPath), width: "100%", padding: 14, fontSize: 15 }}
              >
                ▶ 마이그레이션 시작
              </button>
            </>
          )}

          {currentTab === "progress" && (
            <>
              <Card title="진행 상태">
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline" }}>
                  <div style={{ fontSize: 18, fontWeight: 900 }}>65.2%</div>
                  <div style={{ fontSize: 12.5, color: "#5f6368" }}>1,857 / 2,847건 · ⚡ 8.3건/초 · ⏱ ~2분</div>
                </div>
                <div style={{ marginTop: 10, ...S.progressBar }}>
                  <div style={S.progressFill(65.2)} />
                </div>
              </Card>

              <Card title="로그">
                <div style={S.log}>
                  <div>[18:23:45] ▶ 임포트 시작...</div>
                  <div>[18:24:12] [100/2847] 8.1건/초 · 남은: 5분 38초</div>
                  <div>[18:24:25] ⏭ 중복: Re_회의록_0208.eml</div>
                  <div>[18:24:40] [200/2847] 8.0건/초 · 남은: 5분 30초</div>
                  <div>[18:24:41] 메모리 정리 (배치 1)</div>
                  <div>[18:25:55] ❌ 견적서_2025.eml: EUC-KR 인코딩 파싱 오류</div>
                  <div>[18:27:10] [800/2847] 8.2건/초 · 남은: 4분 10초</div>
                  <div>[18:30:22] [1800/2847] 8.3건/초 · 남은: 2분 6초</div>
                </div>
              </Card>

              <div style={{ display: "flex", gap: 10 }}>
                <button
                  style={{
                    ...S.btn(false, false),
                    flex: 1,
                    borderColor: "#e65100",
                    color: "#e65100",
                    fontWeight: 900,
                  }}
                  onClick={() => setIsPaused(!isPaused)}
                >
                  {isPaused ? "▶ 재개" : "⏸ 일시정지"}
                </button>
                <button style={{ ...S.btn(false, false), flex: 1 }} onClick={() => setCurrentTab("result")}>
                  ■ 중지(목업)
                </button>
              </div>
            </>
          )}

          {currentTab === "result" && (
            <>
              <Card title="마이그레이션 완료!">
                <div style={{ fontSize: 13.5, fontWeight: 800 }}>
                  총 2,847건 중 2,832건 성공 · 3건 실패 · 12건 건너뜀
                </div>
                <div style={{ marginTop: 6, fontSize: 12.5, color: "#5f6368" }}>
                  소요 시간: 5분 42초 · PST 크기: 1.18 GB
                </div>
              </Card>

              <Card title="실패 목록">
                {[
                  { file: "견적서_2025.eml", reason: "EUC-KR 인코딩 파싱 오류" },
                  { file: "첨부_대용량.eml", reason: "첨부파일 50MB 초과" },
                  { file: "corrupt_mail.eml", reason: "손상된 EML 파일" },
                ].map((x, i) => (
                  <div key={i} style={{ ...S.previewItem, marginBottom: 8 }}>
                    <span style={{ fontWeight: 900 }}>{x.file}</span>
                    <span style={{ color: "#5f6368", textAlign: "right" }}>{x.reason}</span>
                  </div>
                ))}
                <button style={{ ...S.btn(true, false), width: "100%", marginTop: 8 }} onClick={() => alert("목업: 재시도")}>
                  실패 건만 재시도 (3건)
                </button>
              </Card>

              <button style={{ ...S.btn(false, false), width: "100%" }} onClick={() => setCurrentTab("setup")}>
                ↩︎ 처음으로
              </button>
            </>
          )}
        </div>
      </div>
    </div>
  );
}

ReactDOM.createRoot(document.getElementById("root")).render(<EMLporterMockup />);
