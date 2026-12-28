use super::*;
use axum::{
    http::{HeaderMap, Method},
    response::IntoResponse,
    routing::any,
    Router,
};
use std::sync::{
    atomic::{AtomicUsize, Ordering},
    Arc,
};
#[test]
fn tenant_boundaries_and_candidates() {
    let raw = "https://tenant.sharepoint.com/:x:/r/sites/test/Shared%20Documents/a.xlsx?web=1";
    let links = build_download_candidates(raw).unwrap();
    assert_eq!(
        extract_sp_site_url(raw).unwrap().as_str(),
        "https://tenant.sharepoint.com/sites/test"
    );
    assert!(links[0]
        .as_str()
        .contains("GetFileByServerRelativeUrl('/sites/test/Shared%20Documents/a.xlsx')"));
    assert!(links[1].as_str().contains("SourceUrl="));
    assert!(links[2].as_str().ends_with("download=1"));
    let guid="https://tenant.sharepoint.com/sites/test/_layouts/15/Doc.aspx?sourcedoc=%7B12ab-3456%7D&file=a.xlsx";
    let links = build_download_candidates(guid).unwrap();
    assert!(links[0].as_str().contains("GetFileById('12ab-3456')"));
    assert!(links[1].as_str().contains("UniqueId=12ab-3456"));
    for bad in [
        "https://sharepoint.com.fake.test/file",
        "http://tenant.sharepoint.com/sites/test",
        "https://fake.test@tenant.sharepoint.com/a",
    ] {
        assert!(valid_link(bad).is_err())
    }
}
#[test]
fn session_json() {
    let d = tempfile::tempdir().unwrap();
    let mut s = Session {
        host: "test.sharepoint.com".into(),
        cookies: BTreeMap::new(),
    };
    assert!(s.store(d.path()).is_err());
    s.cookies.insert("FedAuth".into(), "one".into());
    s.cookies.insert("rtFa".into(), "two".into());
    s.store(d.path()).unwrap();
    assert_eq!(Session::load(d.path()).unwrap().host, s.host);
}
async fn run_mock(partial: bool, rest: bool) {
    let len = 1_500_101usize;
    let mut bytes: Vec<_> = (0..len).map(|n| (n % 251) as u8).collect();
    bytes[..2].copy_from_slice(b"PK");
    let expected = bytes.clone();
    let parts = Arc::new(AtomicUsize::new(0));
    let streams = Arc::new(AtomicUsize::new(0));
    let (p, s) = (parts.clone(), streams.clone());
    let app=Router::new().route("/item",any(move||async move{
 if rest{axum::Json(serde_json::json!({"Length":len.to_string(),"ETag":"tag","TimeLastModified":"now"})).into_response()}else{StatusCode::NOT_FOUND.into_response()}
 })).fallback(move|method:Method,h:HeaderMap|{
 let (p,s,data)=(p.clone(),s.clone(),bytes.clone());
 async move{
 if method==Method::HEAD{return ([(header::ETAG,"tag".to_string()),(header::CONTENT_LENGTH,len.to_string())],data).into_response()}
 if let Some(v)=h.get(header::RANGE){
 p.fetch_add(1,Ordering::SeqCst);
 if partial{
 let (a,b)=v.to_str().unwrap().trim_start_matches("bytes=").split_once('-').unwrap();
 let (a,b)=(a.parse::<usize>().unwrap(),b.parse::<usize>().unwrap());
 return (StatusCode::PARTIAL_CONTENT,[(header::CONTENT_RANGE,format!("bytes {a}-{b}/{len}"))],data[a..=b].to_vec()).into_response()
 }
 }else{s.fetch_add(1,Ordering::SeqCst);}
 data.into_response()
 }});
    let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
    let root = format!("http://{}", listener.local_addr().unwrap());
    let urls = [
        Url::parse(&format!("{root}/item/$value")).unwrap(),
        Url::parse(&format!("{root}/download.aspx")).unwrap(),
    ];
    let server = tokio::spawn(async move { axum::serve(listener, app).await.unwrap() });
    let d = tempfile::tempdir().unwrap();
    let dest = d.path().join("cache.xlsx");
    let http = Client::builder().no_proxy().build().unwrap();
    let meta = download(&http, &urls, &dest, None, "test", false)
        .await
        .unwrap()
        .unwrap();
    assert_eq!(meta.etag, "tag");
    assert!(fs::read(&dest).unwrap() == expected);
    if partial {
        assert_eq!(parts.load(Ordering::SeqCst), 6);
        assert_eq!(streams.load(Ordering::SeqCst), 0)
    } else {
        assert!(parts.load(Ordering::SeqCst) > 0);
        assert_eq!(streams.load(Ordering::SeqCst), 1)
    }
    assert!(download(&http, &urls, &dest, Some(&meta), "test", false)
        .await
        .unwrap()
        .is_none());
    assert!(download(&http, &urls, &dest, Some(&meta), "test", true)
        .await
        .unwrap()
        .is_some());
    fs::write(&dest, vec![0; len]).unwrap();
    assert!(download(&http, &urls, &dest, Some(&meta), "test", false)
        .await
        .unwrap()
        .is_some());
    server.abort()
}
#[tokio::test]
async fn six_parts_and_rest() {
    run_mock(true, true).await
}
#[tokio::test]
async fn head_and_range_fallback() {
    run_mock(false, false).await
}
#[tokio::test]
async fn never_replace_with_login_html() {
    let app = Router::new().fallback(|| async { "<html>login</html>" });
    let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
    let u = Url::parse(&format!("http://{}", listener.local_addr().unwrap())).unwrap();
    let server = tokio::spawn(async move { axum::serve(listener, app).await.unwrap() });
    let d = tempfile::tempdir().unwrap();
    let path = d.path().join("cache.xlsx");
    fs::write(&path, b"PKold").unwrap();
    assert!(download(
        &Client::builder().no_proxy().build().unwrap(),
        &[u],
        &path,
        None,
        "test",
        false
    )
    .await
    .is_err());
    assert_eq!(fs::read(path).unwrap(), b"PKold");
    server.abort()
}
