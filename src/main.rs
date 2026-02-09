//! 与 Go 版本功能一致：Excel 导入、按考试统计、排名波动、某学生某科成绩波动

use axum::{
    extract::{multipart::MultipartError, Multipart},
    http::StatusCode,
    response::{Html, IntoResponse},
    routing::{get, post},
    Json, Router,
};
use calamine::{open_workbook_auto, Data, DataType, Reader};
use serde::Serialize;
use std::collections::HashMap;
use std::path::Path;
use thiserror::Error;
use tower_http::cors::{Any, CorsLayer};

// ============ 错误与响应 ============

#[derive(Debug, Error)]
enum AppError {
    #[error("解析上传内容失败")]
    Multipart(#[from] MultipartError),
    #[error("未找到上传文件")]
    NoFile,
    #[error("解析失败: {0}")]
    Parse(String),
    #[error("内部错误")]
    Internal,
}

impl IntoResponse for AppError {
    fn into_response(self) -> axum::response::Response {
        let status = match &self {
            AppError::Multipart(_) | AppError::NoFile => StatusCode::BAD_REQUEST,
            AppError::Parse(_) => StatusCode::BAD_REQUEST,
            AppError::Internal => StatusCode::INTERNAL_SERVER_ERROR,
        };
        (status, self.to_string()).into_response()
    }
}

// ============ 与 Go 一致的数据结构 ============

#[derive(Debug, Serialize)]
struct StudentRecord {
    name: String,
    #[serde(rename = "totalScore")]
    total_score: f64,
    #[serde(rename = "schoolRank")]
    school_rank: i32,
    #[serde(rename = "classRank")]
    class_rank: i32,
    #[serde(rename = "examName")]
    exam_name: String,
    #[serde(rename = "subjectScores", skip_serializing_if = "Option::is_none")]
    subject_scores: Option<HashMap<String, f64>>,
}

#[derive(Debug, Serialize)]
struct RankFluctuation {
    #[serde(rename = "studentName")]
    student_name: String,
    exams: Vec<String>,
    #[serde(rename = "schoolRanks")]
    school_ranks: Vec<i32>,
    #[serde(rename = "classRanks")]
    class_ranks: Vec<i32>,
}

#[derive(Debug, Serialize)]
struct SubjectStat {
    avg: f64,
    max: f64,
    min: f64,
}

#[derive(Debug, Serialize)]
struct ExamStat {
    #[serde(rename = "examName")]
    exam_name: String,
    #[serde(rename = "studentCount")]
    student_count: usize,
    #[serde(rename = "totalScoreAvg")]
    total_score_avg: f64,
    #[serde(rename = "subjectStats")]
    subject_stats: HashMap<String, SubjectStat>,
}

#[derive(Debug, Serialize)]
struct SubjectFluctuation {
    #[serde(rename = "studentName")]
    student_name: String,
    #[serde(rename = "subjectName")]
    subject_name: String,
    exams: Vec<String>,
    scores: Vec<f64>,
}

#[derive(Debug, Serialize)]
struct ChartData {
    students: Vec<RankFluctuation>,
    summary: String,
    exams: Vec<String>,
    subjects: Vec<String>,
    #[serde(rename = "examStats")]
    exam_stats: Vec<ExamStat>,
    #[serde(rename = "subjectFluctuations")]
    subject_fluctuations: Vec<SubjectFluctuation>,
}

// ============ 常量 ============

const SUBJECT_KEYWORDS: &[&str] = &[
    "语文", "数学", "英语", "物理", "化学", "历史", "道法", "地理", "生物", "政治",
];

// ============ 入口与路由 ============

#[tokio::main]
async fn main() -> anyhow::Result<()> {
    let app = Router::new()
        .route("/", get(index))
        .route("/api/upload", post(upload_excel))
        .layer(
            CorsLayer::new()
                .allow_origin(Any)
                .allow_methods(Any)
                .allow_headers(Any),
        );

    let addr = std::net::SocketAddr::from(([127, 0, 0, 1], 3000));
    println!("Server running at http://{}", addr);

    let listener = tokio::net::TcpListener::bind(addr).await?;
    axum::serve(listener, app).await?;

    Ok(())
}

async fn index() -> impl IntoResponse {
    // 与 Go 版本共用同一前端：优先读磁盘便于开发，否则用编译期嵌入
    let path = Path::new(env!("CARGO_MANIFEST_DIR")).join("templates/index.html");
    let html = tokio::fs::read_to_string(&path)
        .await
        .unwrap_or_else(|_| include_str!("../templates/index.html").to_string());
    Html(html)
}

async fn upload_excel(mut multipart: Multipart) -> Result<Json<ChartData>, AppError> {
    while let Some(field) = multipart.next_field().await.map_err(AppError::Multipart)? {
        if field.name().unwrap_or("") != "file" {
            continue;
        }
        let filename = field
            .file_name()
            .map(|s| s.to_string())
            .unwrap_or_else(|| "upload.xlsx".to_string());
        let data = field.bytes().await.map_err(|_| AppError::Internal)?;

        let records = parse_excel(&data[..], &filename).map_err(AppError::Parse)?;
        let chart_data = analyze_rank_fluctuation(&records);
        return Ok(Json(chart_data));
    }
    Err(AppError::NoFile)
}

// ============ Excel 解析 ============

fn parse_excel(bytes: &[u8], filename: &str) -> Result<Vec<StudentRecord>, String> {
    let ext = Path::new(filename)
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("xlsx");
    let mut tmp = tempfile::Builder::new()
        .suffix(ext)
        .tempfile()
        .map_err(|e| format!("创建临时文件失败: {}", e))?;
    std::io::Write::write_all(&mut tmp, bytes).map_err(|e| format!("写入临时文件失败: {}", e))?;
    let path = tmp.path();
    let mut workbook = open_workbook_auto(path).map_err(|e| format!("打开 Excel 失败: {}", e))?;

    let sheet_names = workbook.sheet_names().to_vec();
    let base_exam_name = Path::new(filename)
        .file_stem()
        .and_then(|s| s.to_str())
        .unwrap_or("")
        .to_string();

    let mut all_records = Vec::new();

    for sheet_name in &sheet_names {
        let range = match workbook.worksheet_range(sheet_name) {
            Ok(r) => r,
            Err(_) => continue,
        };

        let rows: Vec<Vec<Data>> = range.rows().map(|r| r.to_vec()).collect();
        if rows.len() < 2 {
            continue;
        }

        let exam_name = if sheet_names.len() == 1 {
            base_exam_name.clone()
        } else {
            sheet_name.clone()
        };

        let mut header_row = rows[0].iter().map(cell_string).collect::<Vec<_>>();
        let mut data_start = 1usize;
        if find_column_index(&header_row, &["姓名", "Name", "名字"]).is_none() && rows.len() > 1 {
            header_row = rows[1].iter().map(cell_string).collect();
            data_start = 2;
        }

        let name_col = match find_column_index(&header_row, &["姓名", "Name", "名字"]) {
            Some(c) => c,
            None => continue,
        };

        let total_score_col = find_column_index(&header_row, &["总分", "Total Score"]);
        let school_rank_col = find_column_index(&header_row, &["校排名", "School Rank", "学校排名"]);
        let class_rank_col = find_column_index(&header_row, &["班排名", "Class Rank", "班级排名"]);
        let subject_cols = find_subject_columns(&header_row);

        for row in rows.iter().skip(data_start) {
            let row_str: Vec<String> = row.iter().map(cell_string).collect();
            if name_col >= row_str.len() || row_str[name_col].trim().is_empty() {
                continue;
            }

            let mut subject_scores = HashMap::new();
            for (sub_name, &col_idx) in &subject_cols {
                if col_idx < row_str.len() {
                    let s = row_str[col_idx].trim();
                    if !s.is_empty() {
                        if let Ok(f) = s.replace(',', ".").parse::<f64>() {
                            subject_scores.insert(sub_name.clone(), f);
                        }
                    }
                }
            }

            let total_score = total_score_col
                .and_then(|c| row.get(c))
                .and_then(cell_f64)
                .unwrap_or(0.0);

            let school_rank = school_rank_col
                .and_then(|c| row.get(c))
                .and_then(cell_i32)
                .unwrap_or(0);

            let class_rank = class_rank_col
                .and_then(|c| row.get(c))
                .and_then(cell_i32)
                .unwrap_or(0);

            all_records.push(StudentRecord {
                name: row_str[name_col].trim().to_string(),
                total_score,
                school_rank,
                class_rank,
                exam_name: exam_name.clone(),
                subject_scores: if subject_scores.is_empty() {
                    None
                } else {
                    Some(subject_scores)
                },
            });
        }
    }

    if all_records.is_empty() {
        return Err("未能从 Excel 文件中读取到任何有效数据".to_string());
    }
    Ok(all_records)
}

fn cell_string(d: &Data) -> String {
    d.as_string()
        .unwrap_or_else(|| {
            if let Some(f) = d.get_float() {
                return format!("{}", f);
            }
            if let Some(i) = d.get_int() {
                return format!("{}", i);
            }
            String::new()
        })
}

fn cell_f64(d: &Data) -> Option<f64> {
    d.get_float()
        .or_else(|| d.get_int().map(|i| i as f64))
        .or_else(|| d.get_string().and_then(|s| s.trim().replace(',', ".").parse().ok()))
}

fn cell_i32(d: &Data) -> Option<i32> {
    d.get_int()
        .map(|i| i as i32)
        .or_else(|| d.get_float().map(|f| f as i32))
        .or_else(|| d.get_string().and_then(|s| s.trim().parse().ok()))
}

fn find_column_index(header_row: &[String], keywords: &[&str]) -> Option<usize> {
    for (i, cell) in header_row.iter().enumerate() {
        let cell_trim = cell.trim();
        for &kw in keywords {
            if cell_trim.contains(kw) {
                return Some(i);
            }
        }
    }
    None
}

fn find_subject_columns(header_row: &[String]) -> HashMap<String, usize> {
    let mut out = HashMap::new();
    for (i, cell) in header_row.iter().enumerate() {
        let cell_trim = cell.trim();
        if cell_trim.is_empty() {
            continue;
        }
        for &kw in SUBJECT_KEYWORDS {
            if cell_trim == kw || cell_trim.contains(kw) {
                out.insert(cell_trim.to_string(), i);
                break;
            }
        }
    }
    out
}

// ============ 分析与汇总 ============

fn analyze_rank_fluctuation(records: &[StudentRecord]) -> ChartData {
    let mut student_map: HashMap<String, Vec<&StudentRecord>> = HashMap::new();
    for r in records {
        student_map.entry(r.name.clone()).or_default().push(r);
    }

    let mut exam_set: std::collections::HashSet<String> = std::collections::HashSet::new();
    let mut subject_set: std::collections::HashSet<String> = std::collections::HashSet::new();
    for r in records {
        exam_set.insert(r.exam_name.clone());
        if let Some(ref m) = r.subject_scores {
            for s in m.keys() {
                subject_set.insert(s.clone());
            }
        }
    }

    let mut exam_list: Vec<String> = exam_set.into_iter().collect();
    exam_list.sort();
    let mut subject_list: Vec<String> = subject_set.into_iter().collect();
    subject_list.sort();

    let exam_stats = build_exam_stats(records, &exam_list, &subject_list);
    let fluctuations = build_rank_fluctuations(&student_map, &exam_list);
    let subject_fluctuations = build_subject_fluctuations(&student_map, &exam_list, &subject_list);
    let summary = generate_summary(&fluctuations);

    ChartData {
        students: fluctuations,
        summary,
        exams: exam_list.clone(),
        subjects: subject_list,
        exam_stats,
        subject_fluctuations,
    }
}

fn build_exam_stats(
    records: &[StudentRecord],
    exam_list: &[String],
    subject_list: &[String],
) -> Vec<ExamStat> {
    let mut by_exam: HashMap<String, Vec<&StudentRecord>> = HashMap::new();
    for r in records {
        by_exam.entry(r.exam_name.clone()).or_default().push(r);
    }

    let mut stats = Vec::new();
    for exam_name in exam_list {
        let list = by_exam.get(exam_name).map(|v| v.as_slice()).unwrap_or(&[]);
        let total_sum: f64 = list.iter().map(|r| r.total_score).sum();
        let total_score_avg = if list.is_empty() {
            0.0
        } else {
            total_sum / list.len() as f64
        };

        let mut subject_stats = HashMap::new();
        for sub_name in subject_list {
            let vals: Vec<f64> = list
                .iter()
                .filter_map(|r| {
                    r.subject_scores
                        .as_ref()
                        .and_then(|m| m.get(sub_name))
                        .filter(|&&v| v > 0.0)
                        .copied()
                })
                .collect();
            if vals.is_empty() {
                continue;
            }
            let sum: f64 = vals.iter().sum();
            let avg = sum / vals.len() as f64;
            let min = vals.iter().cloned().fold(f64::INFINITY, f64::min);
            let max = vals.iter().cloned().fold(f64::NEG_INFINITY, f64::max);
            subject_stats.insert(
                sub_name.clone(),
                SubjectStat { avg, max, min },
            );
        }

        stats.push(ExamStat {
            exam_name: exam_name.clone(),
            student_count: list.len(),
            total_score_avg,
            subject_stats,
        });
    }
    stats
}

fn build_rank_fluctuations(
    student_map: &HashMap<String, Vec<&StudentRecord>>,
    exam_list: &[String],
) -> Vec<RankFluctuation> {
    let exam_idx: HashMap<&String, usize> = exam_list
        .iter()
        .enumerate()
        .map(|(i, e)| (e, i))
        .collect();

    let mut fluctuations = Vec::new();
    for (name, list) in student_map {
        let mut mut_list = list.clone();
        mut_list.sort_by(|a, b| a.exam_name.cmp(&b.exam_name));

        let mut school_ranks = vec![0i32; exam_list.len()];
        let mut class_ranks = vec![0i32; exam_list.len()];

        for r in &mut_list {
            if let Some(&idx) = exam_idx.get(&r.exam_name) {
                if r.school_rank > 0 {
                    school_ranks[idx] = r.school_rank;
                }
                if r.class_rank > 0 {
                    class_ranks[idx] = r.class_rank;
                }
            }
        }

        let mut last_school = 0i32;
        let mut last_class = 0i32;
        for i in 0..exam_list.len() {
            if school_ranks[i] == 0 && last_school > 0 {
                school_ranks[i] = last_school;
            } else if school_ranks[i] > 0 {
                last_school = school_ranks[i];
            }
            if class_ranks[i] == 0 && last_class > 0 {
                class_ranks[i] = last_class;
            } else if class_ranks[i] > 0 {
                last_class = class_ranks[i];
            }
        }

        fluctuations.push(RankFluctuation {
            student_name: name.clone(),
            exams: exam_list.to_vec(),
            school_ranks,
            class_ranks,
        });
    }
    fluctuations.sort_by(|a, b| a.student_name.cmp(&b.student_name));
    fluctuations
}

fn build_subject_fluctuations(
    student_map: &HashMap<String, Vec<&StudentRecord>>,
    exam_list: &[String],
    subject_list: &[String],
) -> Vec<SubjectFluctuation> {
    let exam_idx: HashMap<&String, usize> = exam_list
        .iter()
        .enumerate()
        .map(|(i, e)| (e, i))
        .collect();

    let mut out = Vec::new();
    for (name, list) in student_map {
        for sub_name in subject_list {
            let mut scores = vec![0.0; exam_list.len()];
            for r in list {
                if let Some(idx) = exam_idx.get(&r.exam_name) {
                    if let Some(ref m) = r.subject_scores {
                        if let Some(&v) = m.get(sub_name) {
                            scores[*idx] = v;
                        }
                    }
                }
            }
            if scores.iter().any(|&v| v > 0.0) {
                out.push(SubjectFluctuation {
                    student_name: name.clone(),
                    subject_name: sub_name.clone(),
                    exams: exam_list.to_vec(),
                    scores,
                });
            }
        }
    }
    out
}

fn generate_summary(fluctuations: &[RankFluctuation]) -> String {
    if fluctuations.is_empty() {
        return "暂无数据".to_string();
    }
    let mut improvements = Vec::new();
    let mut declines = Vec::new();
    for f in fluctuations {
        if f.school_ranks.len() < 2 {
            continue;
        }
        let first = f.school_ranks[0];
        let last = f.school_ranks[f.school_ranks.len() - 1];
        if first > 0 && last > 0 {
            if last < first {
                improvements.push(format!(
                    "{}（校排名从 {} 提升到 {}）",
                    f.student_name, first, last
                ));
            } else if last > first {
                declines.push(format!(
                    "{}（校排名从 {} 下降到 {}）",
                    f.student_name, first, last
                ));
            }
        }
    }
    let mut parts = Vec::new();
    if !improvements.is_empty() {
        parts.push(format!("排名提升的学生：{}", improvements.join("；")));
    }
    if !declines.is_empty() {
        parts.push(format!("排名下降的学生：{}", declines.join("；")));
    }
    if parts.is_empty() {
        parts.push("排名变化不明显".to_string());
    }
    parts.join("。")
}
