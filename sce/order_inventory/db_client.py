"""
数据库连接模块 — MySQL 连接与查询封装
"""
import logging
from contextlib import contextmanager
from typing import List, Dict, Any, Optional

import pymysql
from pymysql.cursors import DictCursor

logger = logging.getLogger(__name__)


class DBClient:
    """MySQL/OceanBase 数据库客户端"""

    def __init__(self, config: dict):
        self._config = config
        self.host = config.get("host", "localhost")
        self.port = int(config.get("port", 3306))
        self.user = config.get("user", "")
        self.password = config.get("password", "")
        self.database = config.get("database", "")
        self.charset = config.get("charset", "utf8mb4")
        self.query_timeout = int(config.get("query_timeout", 60000))
        self.pool_size = int(config.get("pool_size", 2))
        self.db_type = config.get("type", "mysql")  # mysql | oceanbase
        # 时区：等价 JDBC 连接串 serverTimezone=Asia/Muscat
        #   server_timezone   仅用于日志标识
        #   session_time_zone 由 sce.engine.make_connection 在建连时通过
        #                      init_command 统一下发 SET time_zone，影响 CURDATE()/NOW()；
        #                      DBClient 不再重复 SET，只做只读校验 (见 _log_session_timezone)
        self.server_timezone = config.get("server_timezone", "Asia/Muscat")
        self.session_time_zone = config.get("session_time_zone", "+04:00")
        self._connection = None

    def _prepare_user(self) -> str:
        """
        处理 OceanBase 用户名格式。
        OceanBase 租户格式: 用户名@租户名#集群名
        测试证实 wms@roc#rocob 可被服务端正确识别，无需拆分。
        """
        return self.user

    def _log_session_timezone(self, conn: pymysql.Connection) -> None:
        """只读校验会话时区并记日志，不再重复下发 SET time_zone。

        sce.engine.make_connection 已通过 init_command 下发
        ``SET time_zone='<database.session_time_zone>'``（见 config.yml），
        这里再 SET 一次纯属冗余；保留 SELECT 只为让日志可核对实际生效值。
        查询失败只告警，不阻断取数。
        """
        try:
            with conn.cursor() as cursor:
                cursor.execute("SELECT @@session.time_zone AS tz")
                row = cursor.fetchone()
            tz = row.get("tz") if isinstance(row, dict) else (row[0] if row else None)
            logger.info(
                f"DB timezone: serverTimezone={self.server_timezone}, "
                f"session time_zone={tz}"
            )
        except Exception as e:
            logger.warning(f"Failed to read DB session time_zone: {e}")

    def connect(self) -> pymysql.Connection:
        """建立数据库连接 (复用 sce.engine.make_connection 统一工厂)"""
        user = self._prepare_user()
        try:
            # 报表侧不传 max_execution_time: 仅软超时 (read/write timeout),
            # 行为与原 DBClient 一致, 避免长报表查询被 MAX_EXECUTION_TIME 硬性中断。
            from sce.engine import make_connection
            conn = make_connection(self._config, cursor_class=DictCursor)
            logger.info(f"DB connected: {self.host}:{self.port}/{self.database} (user={user})")
            self._log_session_timezone(conn)
            self._connection = conn
            return conn
        except Exception as e:
            logger.error(f"DB connection failed: {e}")
            raise

    def close(self):
        """关闭连接"""
        if self._connection:
            try:
                self._connection.close()
                logger.info("DB connection closed")
            except Exception as e:
                logger.warning(f"DB close error: {e}")
            finally:
                self._connection = None

    def execute(self, sql: str, params: Optional[tuple] = None) -> List[Dict[str, Any]]:
        """执行查询并返回结果列表"""
        conn = self._connection
        if not conn:
            conn = self.connect()

        try:
            with conn.cursor() as cursor:
                logger.debug(f"Executing SQL: {sql[:200]}...")
                # 当 params 为空时直接执行 SQL，避免 % 被误解析为参数占位符
                if params:
                    cursor.execute(sql, params)
                else:
                    cursor.execute(sql)
                results = cursor.fetchall()
                logger.debug(f"Query returned {len(results)} rows")
                return results
        except Exception as e:
            logger.error(f"Query execution failed: {e}")
            raise

    def execute_many(self, sql: str, params_list: List[tuple]) -> List[Dict[str, Any]]:
        """批量执行查询"""
        conn = self._connection
        if not conn:
            conn = self.connect()

        try:
            with conn.cursor() as cursor:
                cursor.executemany(sql, params_list)
                results = cursor.fetchall()
                return results
        except Exception as e:
            logger.error(f"Batch query failed: {e}")
            raise

    @contextmanager
    def transaction(self):
        """事务上下文管理器"""
        conn = self._connection
        if not conn:
            conn = self.connect()
        try:
            yield conn
            conn.commit()
        except Exception:
            conn.rollback()
            raise

    def health_check(self) -> bool:
        """健康检查"""
        try:
            result = self.execute("SELECT 1 AS health")
            return result and result[0].get("health") == 1
        except Exception as e:
            logger.error(f"Health check failed: {e}")
            return False
