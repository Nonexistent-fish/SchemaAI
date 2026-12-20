//! 进程内事件总线：把配置变更、加载项状态等推送到桌面端界面的 SSE 连接。

use std::sync::mpsc::{channel, Receiver, Sender};
use std::sync::{Mutex, OnceLock};

use serde_json::Value;

struct Hub {
    subscribers: Mutex<Vec<Sender<String>>>,
}

static HUB: OnceLock<Hub> = OnceLock::new();

fn hub() -> &'static Hub {
    HUB.get_or_init(|| Hub {
        subscribers: Mutex::new(Vec::new()),
    })
}

pub fn subscribe() -> Receiver<String> {
    let (tx, rx) = channel();
    if let Ok(mut subs) = hub().subscribers.lock() {
        subs.push(tx);
    }
    rx
}

pub fn publish(value: Value) {
    let payload = value.to_string();
    if let Ok(mut subs) = hub().subscribers.lock() {
        subs.retain(|tx| tx.send(payload.clone()).is_ok());
    }
}

pub fn publish_config(rev: u64) {
    publish(serde_json::json!({ "type": "config", "rev": rev }));
}
