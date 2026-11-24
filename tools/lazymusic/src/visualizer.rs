//! 频谱可视化：WASAPI 环回采集"系统正在播放的声音" → FFT → 若干频段柱值。
//!
//! Windows 上没有 sixel/kitty 图形协议，画不了封面；但频谱不需要图形协议，
//! 用块字符就能画。cava 在 Windows 上也是靠 WASAPI 环回，这里直接内置，不依赖外部程序。

use rustfft::num_complex::Complex;
use rustfft::FftPlanner;
use std::collections::VecDeque;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex};
use std::thread;
use std::time::{Duration, Instant};
use wasapi::*;

/// 柱状频段数
pub const BANDS: usize = 64;
/// 每次 FFT 的窗口大小（44.1k 下约 46ms）
const FFT_N: usize = 4096;
const AUDCLNT_E_DEVICE_INVALIDATED: u32 = 0x8889_0004;
const RETRY_BASE_MS: u64 = 250;
const RETRY_MAX_ATTEMPT: u32 = 5;

pub struct Visualizer {
    bands: Arc<Mutex<Vec<f32>>>,
    stop: Arc<AtomicBool>,
}

impl Visualizer {
    /// 启动环回采集。失败（没输出设备/被独占等）时返回错误，由调用方提示，不影响播放。
    pub fn start() -> Result<Visualizer, String> {
        let bands = Arc::new(Mutex::new(vec![0.0f32; BANDS]));
        let stop = Arc::new(AtomicBool::new(false));
        let b = bands.clone();
        let s = stop.clone();
        thread::Builder::new()
            .name("viz".into())
            .spawn(move || {
                if let Err(e) = capture_loop(b, s) {
                    eprintln!("[viz] 频谱不可用: {e}");
                }
            })
            .map_err(|e| format!("起频谱线程失败: {e}"))?;
        Ok(Visualizer { bands, stop })
    }

    /// 取一帧柱值（0.0~1.0）
    pub fn snapshot(&self) -> Vec<f32> {
        self.bands
            .lock()
            .map(|b| b.clone())
            .unwrap_or_else(|_| vec![0.0; BANDS])
    }
}

impl Drop for Visualizer {
    fn drop(&mut self) {
        self.stop.store(true, Ordering::Relaxed);
    }
}

fn capture_loop(bands: Arc<Mutex<Vec<f32>>>, stop: Arc<AtomicBool>) -> Result<(), String> {
    run_capture_loop(
        &stop,
        || capture_once(&bands, &stop),
        wait_before_retry,
        |message, delay| {
            if let Ok(mut current) = bands.lock() {
                current.fill(0.0);
            }
            eprintln!(
                "[viz] {message}; {}ms 后重新连接默认输出设备",
                delay.as_millis()
            );
        },
    )
    .map_err(|error| match error {
        CaptureError::Recoverable(message) | CaptureError::Fatal(message) => message,
    })
}

#[derive(Debug, PartialEq, Eq)]
enum CaptureError {
    Recoverable(String),
    Fatal(String),
}

fn is_device_invalidated_hresult(code: u32) -> bool {
    code == AUDCLNT_E_DEVICE_INVALIDATED
}

fn classify_wasapi_error(context: &str, error: WasapiError) -> CaptureError {
    let recoverable = match &error {
        WasapiError::DeviceNotFound(_) => true,
        WasapiError::Windows(error) => is_device_invalidated_hresult(error.code().0 as u32),
        _ => false,
    };
    let message = format!("{context}: {error}");
    if recoverable {
        CaptureError::Recoverable(message)
    } else {
        CaptureError::Fatal(message)
    }
}

fn retry_delay(attempt: u32) -> Duration {
    let multiplier = 1u64 << attempt.min(RETRY_MAX_ATTEMPT);
    Duration::from_millis(RETRY_BASE_MS * multiplier)
}

fn wait_before_retry(delay: Duration, stop: &AtomicBool) -> bool {
    let deadline = Instant::now() + delay;
    loop {
        if stop.load(Ordering::Relaxed) {
            return false;
        }
        let remaining = deadline.saturating_duration_since(Instant::now());
        if remaining.is_zero() {
            return true;
        }
        thread::sleep(remaining.min(Duration::from_millis(100)));
    }
}

fn run_capture_loop<C, W, L>(
    stop: &AtomicBool,
    mut capture: C,
    mut wait: W,
    mut log_recoverable: L,
) -> Result<(), CaptureError>
where
    C: FnMut() -> Result<(), CaptureError>,
    W: FnMut(Duration, &AtomicBool) -> bool,
    L: FnMut(&str, Duration),
{
    let mut attempt = 0;
    loop {
        if stop.load(Ordering::Relaxed) {
            return Ok(());
        }
        match capture() {
            Ok(()) => return Ok(()),
            Err(CaptureError::Fatal(message)) => return Err(CaptureError::Fatal(message)),
            Err(CaptureError::Recoverable(message)) => {
                let delay = retry_delay(attempt);
                log_recoverable(&message, delay);
                attempt = attempt.saturating_add(1);
                if !wait(delay, stop) {
                    return Ok(());
                }
            }
        }
    }
}

fn capture_once(bands: &Arc<Mutex<Vec<f32>>>, stop: &AtomicBool) -> Result<(), CaptureError> {
    let _ = initialize_mta();
    let en = DeviceEnumerator::new().map_err(|e| classify_wasapi_error("枚举设备失败", e))?;
    let dev = en
        .get_default_device(&Direction::Render)
        .map_err(|e| classify_wasapi_error("没有默认输出设备", e))?;
    let mut client = dev
        .get_iaudioclient()
        .map_err(|e| classify_wasapi_error("拿不到音频客户端", e))?;
    let fmt = client
        .get_mixformat()
        .map_err(|e| classify_wasapi_error("拿不到混音格式", e))?;
    let rate = fmt.get_samplespersec() as f32;
    let channels = fmt.get_nchannels() as usize;
    let bytes_per_sample = (fmt.get_bitspersample() as usize / 8).max(1);
    let is_float = matches!(fmt.get_subformat(), Ok(SampleType::Float));

    let (_, min_hns) = client
        .get_device_period()
        .map_err(|e| classify_wasapi_error("拿不到设备周期", e))?;
    // 在"渲染设备"上开 Capture 流 = 环回（采到正在播放的声音）
    client
        .initialize_client(
            &fmt,
            &Direction::Capture,
            &StreamMode::EventsShared {
                autoconvert: true,
                buffer_duration_hns: min_hns,
            },
        )
        .map_err(|e| classify_wasapi_error("初始化环回失败", e))?;
    let ev = client
        .set_get_eventhandle()
        .map_err(|e| classify_wasapi_error("创建音频事件失败", e))?;
    let cap = client
        .get_audiocaptureclient()
        .map_err(|e| classify_wasapi_error("拿不到采集客户端", e))?;
    let mut deque: VecDeque<u8> = VecDeque::with_capacity(1 << 16);
    client
        .start_stream()
        .map_err(|e| classify_wasapi_error("开始采集失败", e))?;

    let mut planner = FftPlanner::<f32>::new();
    let fft = planner.plan_fft_forward(FFT_N);
    let mut mono: Vec<f32> = Vec::with_capacity(FFT_N * 2);
    let mut smoothed = vec![0.0f32; BANDS];

    while !stop.load(Ordering::Relaxed) {
        cap.read_from_device_to_deque(&mut deque)
            .map_err(|e| classify_wasapi_error("读音频失败", e))?;
        // 字节 → f32，多声道取平均变单声道
        while deque.len() >= bytes_per_sample * channels {
            let mut sum = 0.0f32;
            for _ in 0..channels {
                let v = read_one(&mut deque, bytes_per_sample, is_float);
                sum += v;
            }
            mono.push(sum / channels as f32);
        }
        if mono.len() >= FFT_N {
            let mut buf: Vec<Complex<f32>> = (0..FFT_N)
                .map(|i| {
                    // Hann 窗，减少频谱泄漏
                    let w =
                        0.5 - 0.5 * (2.0 * std::f32::consts::PI * i as f32 / FFT_N as f32).cos();
                    Complex::new(mono[i] * w, 0.0)
                })
                .collect();
            fft.process(&mut buf);
            let mags: Vec<f32> = buf[..FFT_N / 2].iter().map(|c| c.norm()).collect();
            let target = bands_from_magnitudes(&mags, rate, BANDS);
            // 平滑：起音快、落音慢（约 46ms 一帧 → 系数比之前小，动作更丝滑）
            for i in 0..BANDS {
                let a = if target[i] > smoothed[i] { 0.72 } else { 0.35 };
                smoothed[i] = smoothed[i] * (1.0 - a) + target[i] * a;
            }
            if let Ok(mut b) = bands.lock() {
                *b = smoothed.clone();
            }
            // 只丢掉 hop（保留 3/4 重叠），出帧率提高到约 43fps
            mono.drain(..FFT_N / 4);
        }
        // 事件驱动节奏；超时也继续转，避免设备卡住就再也不动
        let _ = ev.wait_for_event(20_000);
        thread::sleep(Duration::from_millis(15));
    }
    let _ = client.stop_stream();
    Ok(())
}

fn read_one(q: &mut VecDeque<u8>, bytes: usize, is_float: bool) -> f32 {
    let mut raw = [0u8; 4];
    for slot in raw.iter_mut().take(bytes.min(4)) {
        *slot = q.pop_front().unwrap_or(0);
    }
    match bytes {
        4 if is_float => f32::from_le_bytes(raw),
        4 => i32::from_le_bytes(raw) as f32 / i32::MAX as f32,
        2 => i16::from_le_bytes([raw[0], raw[1]]) as f32 / i16::MAX as f32,
        _ => 0.0,
    }
}

/// 把 FFT 幅度映射到 n 个对数频段（约 40Hz~16kHz），返回 0.0~1.0
pub fn bands_from_magnitudes(mags: &[f32], sample_rate: f32, n: usize) -> Vec<f32> {
    let mut out = vec![0.0f32; n];
    if mags.is_empty() || n == 0 || sample_rate <= 0.0 {
        return out;
    }
    let bin_hz = sample_rate / 2.0 / mags.len() as f32;
    let (lo, hi) = (40.0f32, 16_000.0f32);
    for (i, slot) in out.iter_mut().enumerate() {
        // 对数分频：低频密、高频疏，符合听感
        let f0 = lo * (hi / lo).powf(i as f32 / n as f32);
        let f1 = lo * (hi / lo).powf((i + 1) as f32 / n as f32);
        let b0 = (f0 / bin_hz).floor() as usize;
        let b1 = ((f1 / bin_hz).ceil() as usize).max(b0 + 1).min(mags.len());
        if b0 >= mags.len() {
            continue;
        }
        let slice = &mags[b0..b1];
        // 取该段峰值再转 dB，比平均更"跳"
        let peak = slice.iter().cloned().fold(0.0f32, f32::max) / 64.0;
        let db = 20.0 * (peak.max(1e-6)).log10(); // 约 -120..0
        *slot = ((db + 60.0) / 60.0).clamp(0.0, 1.0);
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn silent_spectrum_is_zero() {
        let mags = vec![0.0f32; 1024];
        let b = bands_from_magnitudes(&mags, 44100.0, BANDS);
        assert_eq!(b.len(), BANDS);
        assert!(b.iter().all(|v| *v == 0.0), "全静音应是全零");
    }

    #[test]
    fn peak_lands_in_expected_band() {
        // 1kHz 附近给一个大峰，应该落在对数频段里 1k 对应的位置附近
        let n = 1024;
        let rate = 44100.0f32;
        let mut mags = vec![0.0f32; n];
        let bin = (1000.0 / (rate / 2.0 / n as f32)) as usize;
        mags[bin] = 5000.0 * 64.0;
        let b = bands_from_magnitudes(&mags, rate, BANDS);
        let loudest = b
            .iter()
            .enumerate()
            .max_by(|a, c| a.1.partial_cmp(c.1).unwrap())
            .unwrap()
            .0;
        // 40Hz..16kHz 的对数刻度、64 段：1kHz 约在 34 段附近
        assert!(
            (30..=38).contains(&loudest),
            "1kHz 应落在中段，实际 {loudest}"
        );
        assert!(b[loudest] > 0.5, "峰值段应当明显");
    }

    #[test]
    fn loudness_is_monotonic_in_db() {
        let rate = 44100.0f32;
        let quiet = bands_from_magnitudes(&vec![10.0f32; 512], rate, 8);
        let loud = bands_from_magnitudes(&vec![10_000.0f32; 512], rate, 8);
        assert!(
            loud.iter().sum::<f32>() > quiet.iter().sum::<f32>(),
            "响的频谱总能量必须更大"
        );
    }

    #[test]
    fn detects_wasapi_device_invalidation_hresult() {
        assert!(is_device_invalidated_hresult(0x8889_0004));
        assert!(!is_device_invalidated_hresult(0x8889_0005));
    }

    #[test]
    fn capture_retries_after_endpoint_invalidation() {
        let stop = AtomicBool::new(false);
        let mut attempts = 0;
        let mut delays = Vec::new();

        let result = run_capture_loop(
            &stop,
            || {
                attempts += 1;
                if attempts == 1 {
                    Err(CaptureError::Recoverable("endpoint invalidated".into()))
                } else {
                    Ok(())
                }
            },
            |delay, _| {
                delays.push(delay);
                true
            },
            |_, _| {},
        );

        assert!(result.is_ok());
        assert_eq!(attempts, 2);
        assert_eq!(delays, [Duration::from_millis(250)]);
    }

    #[test]
    fn capture_does_not_retry_fatal_errors() {
        let stop = AtomicBool::new(false);
        let mut attempts = 0;

        let result = run_capture_loop(
            &stop,
            || {
                attempts += 1;
                Err(CaptureError::Fatal("unsupported format".into()))
            },
            |_, _| true,
            |_, _| {},
        );

        assert!(matches!(result, Err(CaptureError::Fatal(_))));
        assert_eq!(attempts, 1);
    }
}
