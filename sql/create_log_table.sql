-- 更新ログ表
-- 本番: ADMIN_OBJECTS.PUBLIC.HONSYA_AUDIT / staging: STG_NSDWH.PUBLIC_20261213_TEST.HONSYA_AUDIT
-- (config.py の ENVIRONMENTS[...]["LOG_TABLE"] と合わせること。下は本番用)
CREATE TABLE IF NOT EXISTS ADMIN_OBJECTS.PUBLIC.HONSYA_AUDIT (
    LOG_ID          NUMBER AUTOINCREMENT START 1 INCREMENT 1,
    TARGET_TABLE    VARCHAR        NOT NULL COMMENT '更新対象テーブル',
    FILE_NAME       VARCHAR                 COMMENT 'アップロードしたファイル名',
    ROW_COUNT       NUMBER                  COMMENT '登録件数',
    SF_LOGIN_USER   VARCHAR        NOT NULL COMMENT 'Snowflakeログインユーザ',
    EMP_USER_ID     VARCHAR                 COMMENT '社員表のユーザID',
    EMP_NAME        VARCHAR                 COMMENT '社員表の氏名',
    EMP_DEPARTMENT  VARCHAR                 COMMENT '社員表の部署',
    SQL_STATEMENT   VARCHAR                 COMMENT '更新に使用したSQL',
    REGISTERED_AT   TIMESTAMP_LTZ  NOT NULL DEFAULT CURRENT_TIMESTAMP() COMMENT '登録日',
    USER_COMMENT    VARCHAR                 COMMENT 'コメント（任意）'
)
COMMENT = '【本社リスト検索】マスタメンテナンスツール 更新ログ';
