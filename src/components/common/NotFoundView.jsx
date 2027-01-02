import {ArrowLeft, Compass, Home} from 'lucide-react';

export function NotFoundView({onBackHome, onGoBack}) {
  const currentPath =
    typeof window !== 'undefined'
      ? window.location.pathname || '/'
      : '/unknown';

  const handleGoBack = () => {
    if (onGoBack) {
      onGoBack();
      return;
    }
    if (typeof window !== 'undefined' && window.history.length > 1) {
      window.history.back();
      return;
    }
    onBackHome?.();
  };

  return (
    <section className="nf-wrap" aria-label="404 Không tìm thấy trang">
      <div className="nf-glow nf-glow-a" aria-hidden="true" />
      <div className="nf-glow nf-glow-b" aria-hidden="true" />

      <div className="nf-card">
        <div className="nf-badge-icon" aria-hidden="true">
          <Compass size={26} strokeWidth={1.9} />
        </div>

        <div className="nf-code" aria-hidden="true">
          404
        </div>

        <h2 className="nf-title">Không tìm thấy trang</h2>

        <p className="nf-desc">
          Đường dẫn bạn truy cập không tồn tại, đã bị di chuyển hoặc bạn không
          có quyền mở liên kết này.
        </p>

        <div className="nf-path-chip" aria-label="Đường dẫn hiện tại">
          <span className="nf-dot" aria-hidden="true" />
          <code>{currentPath}</code>
        </div>

        <div className="nf-actions">
          <button
            type="button"
            className="btn"
            onClick={handleGoBack}
          >
            <ArrowLeft size={15} />
            Quay lại
          </button>
          <button
            type="button"
            className="btn btn-primary"
            onClick={onBackHome}
          >
            <Home size={15} />
            Về Dashboard
          </button>
        </div>
      </div>
    </section>
  );
}
