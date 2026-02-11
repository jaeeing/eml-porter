import { useState } from "react";

const EMLporterMockup = () => {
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
    { id: "progress", label: "📊 진행" },
    { id: "result", label: "📋 결과" },
  ];

  return (
    <div style={{
      fontFamily: "'Segoe UI', 'Malgun Gothic', sans-serif",
      maxWidth: 720, margin: "0 auto", background: "#fafbfc",
      minHeight: "100vh", padding: 0
    }}>
      {/* ===== Header ===== */}
      <div style={{
        background: "linear-gradient(135deg, #1a73e8 0%, #4285f4 100%)",
        color: "white", padding: "20px 28px",
        boxShadow: "0 4px 20px rgba(26,115,232,0.3)"
      }}>
        <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
          <div style={{
            width: 44, height: 44, borderRadius: 12,
            background: "rgba(255,255,255,0.2)",
            display: "flex", alignItems: "center", justifyContent: "center",
            fontSize: 22
          }}>📧</div>
          <div style={{ flex: 1 }}>
            <h1 style={{ margin: 0, fontSize: 21, fontWeight: 700, letterSpacing: -0.5 }}>EMLporter</h1>
            <p style={{ margin: "2px 0 0", fontSize: 12.5, opacity: 0.8 }}>EML → Outlook PST 마이그레이션</p>
          </div>
          <span style={{ fontSize: 11, opacity: 0.7 }}>v2.0</span>
        </div>
      </div>

      {/* ===== Tab Bar ===== */}
      <div style={{
        display: "flex", gap: 0, margin: "16px 20px 0",
        background: "#e8edf2", borderRadius: 10, padding: 4
      }}>
        {tabs.map(tab => (
          <button key={tab.id} onClick={() => setCurrentTab(tab.id)}
            style={{
              flex: 1, padding: "9px 0", border: "none", borderRadius: 8,
              background: currentTab === tab.id ? "white" : "transparent",
              color: currentTab === tab.id ? "#1a73e8" : "#5f6368",
              fontWeight: currentTab === tab.id ? 700 : 500,
              fontSize: 13, cursor: "pointer", transition: "all 0.2s",
              boxShadow: currentTab === tab.id ? "0 2px 8px rgba(0,0,0,0.08)" : "none",
              fontFamily: "inherit"
            }}
          >{tab.label}</button>
        ))}
      </div>

      <div style={{ padding: "14px 20px 24px" }}>

        {/* ============================================ */}
        {/*  SETUP TAB                                  */}
        {/* ============================================ */}
        {currentTab === "setup" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>

            {/* STEP 1: EML 폴더 */}
            <Card step="1" title="📂 EML 폴더">
              <InputRow
                value={emlFolder}
                placeholder="EML 파일이 있는 폴더를 선택하세요"
                buttonText="찾기"
                onClick={() => setEmlFolder("D:\\웹메일_백업\\전체메일")}
              />
              {emlFolder && (
                <div style={{
                  marginTop: 10, padding: "10px 14px",
                  background: "#e8f5e9", borderRadius: 8,
                  fontSize: 12.5, color: "#2e7d32",
                  display: "flex", alignItems: "center", gap: 6
                }}>
                  ✅ 발견: <strong>2,847개</strong> 파일 (하위 폴더 12개 포함) · 총 1.03 GB · 예상 PST: ~1.18 GB
                </div>
              )}
              <label style={{
                display: "flex", alignItems: "center", gap: 8,
                marginTop: 10, fontSize: 12.5, color: "#444", cursor: "pointer"
              }}>
                <input type="checkbox" checked={includeSubfolders}
                  onChange={() => setIncludeSubfolders(!includeSubfolders)}
                  style={{ accentColor: "#1a73e8", width: 16, height: 16 }} />
                하위 폴더 포함 (PST에 동일한 폴더 구조 생성)
              </label>
            </Card>

            {/* STEP 2: PST 저장 위치 */}
            <Card step="2" title="💾 PST 저장 위치">
              <InputRow
                value={pstPath}
                placeholder="PST 파일 저장 위치를 지정하세요"
                buttonText="지정"
                onClick={() => setPstPath("D:\\Outlook_데이터\\메일백업_20260212.pst")}
              />
              <div style={{
                marginTop: 8, fontSize: 12, color: "#888",
                display: "flex", alignItems: "center", gap: 4
              }}>
                💡 새 PST 파일이 생성되며 Outlook에 자동으로 연결됩니다.
              </div>
            </Card>

            {/* STEP 3: 추가 옵션 */}
            <Card step="3" title="🔧 추가 옵션">
              <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>

                <OptionRow
                  checked={skipDuplicates}
                  onChange={() => setSkipDuplicates(!skipDuplicates)}
                  label="중복 메일 자동 건너뛰기"
                  desc="동일 제목 + 발송일 + Message-ID 기준으로 판별"
                  tag="추천" tagColor="#2e7d32"
                />

                <OptionRow
                  checked={dateFilter}
                  onChange={() => setDateFilter(!dateFilter)}
                  label="날짜 범위 필터"
                  desc="특정 기간의 메일만 선택적으로 임포트"
                  tag="선택" tagColor="#e65100"
                />

                {dateFilter && (
                  <div style={{ marginLeft: 28, display: "flex", gap: 10, alignItems: "center" }}>
                    <span style={{ fontSize: 12, color: "#555" }}>시작:</span>
                    <input type="date" defaultValue="2024-01-01" style={{
                      padding: "5px 10px", borderRadius: 6, border: "1px solid #ddd",
                      fontSize: 12.5, fontFamily: "inherit"
                    }} />
                    <span style={{ fontSize: 12, color: "#555" }}>종료:</span>
                    <input type="date" defaultValue="2026-02-12" style={{
                      padding: "5px 10px", borderRadius: 6, border: "1px solid #ddd",
                      fontSize: 12.5, fontFamily: "inherit"
                    }} />
                  </div>
                )}

                <div style={{ display: "flex", alignItems: "center", gap: 10, marginTop: 6 }}>
                  <span style={{ fontSize: 12.5, color: "#555" }}>배치 크기:</span>
                  <input type="range" min="50" max="500" step="50" value={batchSize}
                    onChange={(e) => setBatchSize(Number(e.target.value))}
                    style={{ flex: 1, accentColor: "#1a73e8" }} />
                  <span style={{
                    fontSize: 12, fontWeight: 700, color: "#1a73e8",
                    background: "#e8f0fe", padding: "3px 10px", borderRadius: 6,
                    minWidth: 50, textAlign: "center"
                  }}>{batchSize}건</span>
                </div>
              </div>
            </Card>

            {/* 미리보기 */}
            {emlFolder && (
              <button onClick={() => setShowPreview(!showPreview)}
                style={{
                  padding: "10px 16px", border: "1px solid #dadce0",
                  borderRadius: 14, background: "white", cursor: "pointer",
                  fontSize: 12.5, color: "#444", fontFamily: "inherit",
                  display: "flex", alignItems: "center", gap: 8
                }}>
                🔍 {showPreview ? "미리보기 닫기" : "임포트 대상 미리보기 (최근 10건)"}
              </button>
            )}

            {showPreview && (
              <Card step="" title="🔍 미리보기 (최근 10건)">
                <div style={{ fontSize: 12 }}>
                  {[
                    { date: "2026-02-10", from: "김부장", subject: "Q1 실적 보고서 검토 요청" },
                    { date: "2026-02-08", from: "이대리", subject: "회의록_20260208_마케팅팀" },
                    { date: "2026-02-07", from: "박과장", subject: "Re: 서버 이전 일정 확인" },
                    { date: "2026-02-05", from: "외부발신", subject: "[견적서] 2026년 유지보수 계약" },
                    { date: "2026-02-03", from: "시스템", subject: "비밀번호 변경 안내" },
                  ].map((mail, i) => (
                    <div key={i} style={{
                      padding: "7px 0", borderBottom: i < 4 ? "1px solid #f0f0f0" : "none",
                      display: "flex", gap: 10, alignItems: "center"
                    }}>
                      <span style={{ color: "#888", minWidth: 76, fontSize: 11.5 }}>{mail.date}</span>
                      <span style={{
                        background: "#f0f4f8", padding: "2px 8px", borderRadius: 4,
                        minWidth: 56, textAlign: "center", color: "#555", fontSize: 11.5
                      }}>{mail.from}</span>
                      <span style={{ color: "#333", fontSize: 12 }}>{mail.subject}</span>
                    </div>
                  ))}
                </div>
              </Card>
            )}

            {/* 시작 버튼 */}
            <button
              onClick={() => setCurrentTab("progress")}
              disabled={!emlFolder || !pstPath}
              style={{
                width: "100%", padding: "15px",
                background: (!emlFolder || !pstPath)
                  ? "#dadce0"
                  : "linear-gradient(135deg, #1a73e8 0%, #4285f4 100%)",
                color: (!emlFolder || !pstPath) ? "#888" : "white",
                border: "none", borderRadius: 12,
                fontSize: 16, fontWeight: 700,
                cursor: (!emlFolder || !pstPath) ? "not-allowed" : "pointer",
                boxShadow: (!emlFolder || !pstPath) ? "none" : "0 4px 16px rgba(26,115,232,0.3)",
                fontFamily: "inherit", letterSpacing: 0.3
              }}
            >▶  마이그레이션 시작</button>
          </div>
        )}

        {/* ============================================ */}
        {/*  PROGRESS TAB                               */}
        {/* ============================================ */}
        {currentTab === "progress" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>

            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8 }}>
              <StatCard icon="✅" label="성공" value="1,842" color="#2e7d32" bg="#e8f5e9" />
              <StatCard icon="❌" label="실패" value="3" color="#c62828" bg="#ffebee" />
              <StatCard icon="⏭" label="건너뜀" value="12" color="#e65100" bg="#fff3e0" />
            </div>

            <Card step="" title="">
              <div style={{ display: "flex", justifyContent: "flex-end", marginBottom: 6 }}>
                <span style={{ fontSize: 22, fontWeight: 700, color: "#1a73e8" }}>65.2%</span>
              </div>
              <div style={{ height: 14, background: "#e8edf2", borderRadius: 7, overflow: "hidden" }}>
                <div style={{
                  width: "65.2%", height: "100%",
                  background: "linear-gradient(90deg, #1a73e8, #4285f4)",
                  borderRadius: 7, transition: "width 0.5s"
                }} />
              </div>
              <div style={{
                display: "flex", justifyContent: "space-between",
                marginTop: 10, fontSize: 12, color: "#888"
              }}>
                <span>1,857 / 2,847건</span>
                <span>⚡ 8.3건/초</span>
                <span>⏱ 남은: ~2분 0초</span>
              </div>
            </Card>

            <Card step="" title="📝 처리 로그">
              <div style={{
                background: "#1e1e1e", borderRadius: 8, padding: 14,
                fontFamily: "'Consolas', 'D2Coding', monospace",
                fontSize: 11.5, lineHeight: 1.9, color: "#ccc",
                maxHeight: 190, overflowY: "auto"
              }}>
                <div>[18:23:45] ▶ 임포트 시작...</div>
                <div>[18:24:12]   [100/2847] 8.1건/초 · 남은: 5분 38초</div>
                <div>[18:24:25]   ⏭ 중복: Re_회의록_0208.eml</div>
                <div>[18:24:40]   [200/2847] 8.0건/초 · 남은: 5분 30초</div>
                <div>[18:24:41]   🔄 메모리 정리 (배치 1)</div>
                <div>[18:25:55]   ❌ 견적서_2025.eml: EUC-KR 인코딩 파싱 오류</div>
                <div>[18:27:10]   [800/2847] 8.2건/초 · 남은: 4분 10초</div>
                <div>[18:27:11]   🔄 메모리 정리 (배치 4)</div>
                <div>[18:30:22]   [1800/2847] 8.3건/초 · 남은: 2분 6초</div>
                <div>[18:30:23]   🔄 메모리 정리 (배치 9)</div>
              </div>
            </Card>

            <div style={{ display: "flex", gap: 8 }}>
              <button onClick={() => setIsPaused(!isPaused)} style={{
                flex: 1, padding: "11px", borderRadius: 10, cursor: "pointer",
                border: "1px solid #e65100", background: "transparent",
                fontSize: 13.5, fontWeight: 600, color: "#e65100",
                fontFamily: "inherit"
              }}>{isPaused ? "▶ 재개" : "⏸ 일시정지"}</button>
              <button style={{
                flex: 1, padding: "11px", borderRadius: 10, cursor: "pointer",
                border: "1px solid #ffcdd2", background: "#fff5f5",
                fontSize: 13.5, fontWeight: 600, color: "#c62828",
                fontFamily: "inherit"
              }}>■ 중지</button>
            </div>
          </div>
        )}

        {/* ============================================ */}
        {/*  RESULT TAB                                 */}
        {/* ============================================ */}
        {currentTab === "result" && (
          <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>

            <div style={{
              background: "linear-gradient(135deg, #e8f5e9 0%, #c8e6c9 100%)",
              borderRadius: 14, padding: "22px", textAlign: "center"
            }}>
              <div style={{ fontSize: 36, marginBottom: 6 }}>🎉</div>
              <div style={{ fontSize: 18, fontWeight: 700, color: "#2e7d32" }}>마이그레이션 완료!</div>
              <div style={{ fontSize: 12.5, color: "#555", marginTop: 6 }}>
                총 2,847건 중  2,832건 성공 · 3건 실패 · 12건 건너뜀
              </div>
              <div style={{ fontSize: 11.5, color: "#888", marginTop: 3 }}>
                소요 시간: 5분 42초 · PST 크기: 1.18 GB
              </div>
            </div>

            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
              <StatCard icon="📈" label="성공률" value="99.9%" color="#2e7d32" bg="#e8f5e9" />
              <StatCard icon="⚡" label="처리 속도" value="8.3건/초" color="#1a73e8" bg="#e3f2fd" />
              <StatCard icon="💾" label="PST 크기" value="1.18 GB" color="#7b1fa2" bg="#f3e5f5" />
              <StatCard icon="📁" label="폴더 생성" value="12개" color="#e65100" bg="#fff3e0" />
            </div>

            <Card step="" title="❌ 실패 목록 (3건)">
              <div style={{ fontSize: 12 }}>
                {[
                  { file: "견적서_2025.eml", reason: "EUC-KR 인코딩 파싱 오류" },
                  { file: "첨부_대용량.eml", reason: "첨부파일 50MB 초과" },
                  { file: "corrupt_mail.eml", reason: "손상된 EML 파일" },
                ].map((item, i) => (
                  <div key={i} style={{
                    padding: "9px 0",
                    borderBottom: i < 2 ? "1px solid #f0f0f0" : "none",
                  }}>
                    <div style={{ fontWeight: 600, color: "#333", fontSize: 12 }}>{item.file}</div>
                    <div style={{ color: "#c62828", marginTop: 2, fontSize: 11 }}>{item.reason}</div>
                  </div>
                ))}
              </div>
            </Card>

            <div style={{ display: "flex", gap: 8 }}>
              <ActionButton text="📋 실패 목록 CSV 저장" />
              <ActionButton text="📄 HTML 리포트 저장" />
            </div>

            <button style={{
              width: "100%", padding: "11px",
              border: "1px solid #c62828", borderRadius: 10,
              background: "transparent", cursor: "pointer",
              fontSize: 13, fontWeight: 600, color: "#c62828",
              fontFamily: "inherit"
            }}>🔄 실패 건만 재시도 (3건)</button>
          </div>
        )}
      </div>
    </div>
  );
};

/* ===== Components ===== */

const Card = ({ step, title, children }) => (
  <div style={{
    background: "white", borderRadius: 14,
    padding: "16px 18px",
    boxShadow: "0 1px 4px rgba(0,0,0,0.05)",
    border: "1px solid #eef0f2"
  }}>
    {(step || title) && (
      <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 12 }}>
        {step && (
          <span style={{
            background: "#e8f0fe", color: "#1a73e8",
            fontSize: 10, fontWeight: 700,
            padding: "2px 8px", borderRadius: 5
          }}>STEP {step}</span>
        )}
        {title && <span style={{ fontSize: 14, fontWeight: 600, color: "#333" }}>{title}</span>}
      </div>
    )}
    {children}
  </div>
);

const InputRow = ({ value, placeholder, buttonText, onClick }) => (
  <div style={{ display: "flex", gap: 8 }}>
    <div style={{
      flex: 1, padding: "9px 14px",
      background: "#f8f9fa", borderRadius: 8,
      border: "1px solid #e8edf2",
      fontSize: 12.5, color: value ? "#333" : "#aaa",
      overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap",
      lineHeight: "20px"
    }}>
      {value || placeholder}
    </div>
    <button onClick={onClick} style={{
      padding: "9px 18px", background: "#1a73e8",
      color: "white", border: "none", borderRadius: 8,
      fontSize: 12.5, fontWeight: 600, cursor: "pointer",
      fontFamily: "inherit"
    }}>{buttonText}</button>
  </div>
);

const OptionRow = ({ checked, onChange, label, desc, tag, tagColor }) => (
  <label style={{ display: "flex", alignItems: "flex-start", gap: 10, cursor: "pointer" }}>
    <input type="checkbox" checked={checked} onChange={onChange}
      style={{ accentColor: "#1a73e8", width: 16, height: 16, marginTop: 2 }} />
    <div>
      <div style={{ fontSize: 12.5, color: "#333", display: "flex", alignItems: "center", gap: 6 }}>
        {label}
        <span style={{
          fontSize: 10, padding: "1px 7px", borderRadius: 4,
          background: tagColor + "18", color: tagColor, fontWeight: 700
        }}>{tag}</span>
      </div>
      <div style={{ fontSize: 11, color: "#888", marginTop: 2 }}>{desc}</div>
    </div>
  </label>
);

const StatCard = ({ icon, label, value, color, bg }) => (
  <div style={{
    background: bg, borderRadius: 12, padding: "13px 14px", textAlign: "center"
  }}>
    <div style={{ fontSize: 17, marginBottom: 3 }}>{icon}</div>
    <div style={{ fontSize: 17, fontWeight: 700, color }}>{value}</div>
    <div style={{ fontSize: 11, color: "#777", marginTop: 2 }}>{label}</div>
  </div>
);

const ActionButton = ({ text }) => (
  <button style={{
    flex: 1, padding: "11px", border: "1px solid #dadce0",
    borderRadius: 10, background: "white", cursor: "pointer",
    fontSize: 12, fontWeight: 600, color: "#1a73e8",
    fontFamily: "inherit"
  }}>{text}</button>
);

export default EMLporterMockup;
