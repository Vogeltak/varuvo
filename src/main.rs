mod spreadsheet;

use axum::body::Bytes;
use axum::http::{header, StatusCode};
use std::io::Cursor;

use axum::extract::Multipart;
use axum::response::{Html, IntoResponse};
use axum::routing::{get, post};
use axum::{Json, Router};
use chrono::prelude::*;
use serde::Deserialize;

use spreadsheet::Line;

fn log(msg: String) {
    println!("{} - {}", Utc::now(), msg);
}

type Error = (StatusCode, &'static str);

const XLSX: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

async fn upload_page() -> Html<&'static str> {
    Html(include_str!("../templates/upload.html"))
}

/// Extract the uploaded XLSX file (hopefully) and parse its order lines.
async fn read_upload(mut multipart: Multipart) -> Result<(String, Vec<Line>), Error> {
    let Ok(Some(field)) = multipart.next_field().await else {
        log("└─ no file found".to_string());
        return Err((StatusCode::BAD_REQUEST, "No file upload found"));
    };

    let name = field.file_name().unwrap_or_default().to_string();
    let data = field.bytes().await.unwrap_or_default();
    log(format!("└─ processing {name}"));

    match spreadsheet::parse_export(Cursor::new(data)) {
        Ok(lines) => Ok((name, lines)),
        Err(e) => {
            log(format!("└─ failed during spreadsheet parsing: {e}"));
            Err((
                StatusCode::UNPROCESSABLE_ENTITY,
                "Dit lijkt geen geldig Varuvo bestellingenoverzicht te zijn",
            ))
        }
    }
}

fn xlsx_response(lines: &[Line], filename: &str) -> Result<impl IntoResponse, Error> {
    let bytes = spreadsheet::build_workbook(lines).map_err(|e| {
        log(format!("└─ failed during spreadsheet writing: {e}"));
        (
            StatusCode::INTERNAL_SERVER_ERROR,
            "Er ging iets mis tijdens het bewerken van het Excel bestand",
        )
    })?;

    // Keep the header value safe: no quotes or control characters.
    let filename: String = filename
        .chars()
        .filter(|c| !c.is_control() && *c != '"' && *c != '\\')
        .collect();
    let headers = [
        (header::CONTENT_TYPE, XLSX.to_owned()),
        (
            header::CONTENT_DISPOSITION,
            format!("attachment; filename=\"{filename}\""),
        ),
    ];

    Ok((headers, Bytes::from(bytes)))
}

/// Enrich the complete export in one go.
async fn process(multipart: Multipart) -> Result<impl IntoResponse, Error> {
    log("received processing request".to_string());
    let (name, lines) = read_upload(multipart).await?;
    xlsx_response(&lines, &format!("BEREKEND-{name}"))
}

/// Return the order lines of the export, so the page can show them.
async fn parse(multipart: Multipart) -> Result<Json<Vec<Line>>, Error> {
    log("received parse request".to_string());
    let (_, lines) = read_upload(multipart).await?;
    log(format!("└─ found {} lines", lines.len()));
    Ok(Json(lines))
}

#[derive(Deserialize)]
struct ExportRequest {
    filename: String,
    lines: Vec<Line>,
}

/// Enrich the (adjusted) order lines as sent by the page.
async fn export(Json(req): Json<ExportRequest>) -> Result<impl IntoResponse, Error> {
    log(format!("received export request for {} lines", req.lines.len()));
    xlsx_response(&req.lines, &req.filename)
}

#[tokio::main]
async fn main() {
    let app = Router::new()
        .route("/", get(upload_page))
        .route("/process", post(process))
        .route("/parse", post(parse))
        .route("/export", post(export));

    let listener = tokio::net::TcpListener::bind("0.0.0.0:3000").await.unwrap();
    axum::serve(listener, app).await.unwrap();
}
