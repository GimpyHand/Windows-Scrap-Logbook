"""
Database configuration module for the Aerospace Scrap Logbook application.
This module provides database connection utilities and configuration settings.
"""

import os
import sqlalchemy
from sqlalchemy import create_engine, MetaData, Table, Column, Integer, String, text
from sqlalchemy.ext.declarative import declarative_base
from sqlalchemy.orm import sessionmaker, scoped_session
from pathlib import Path
import threading

# Base class for SQLAlchemy ORM models
Base = declarative_base()

# Thread-local session management
session_factory = None
Session = None

# Lock for operations that need to be thread-safe
db_lock = threading.Lock()

# Database configuration
class DatabaseConfig:
    """Configuration for database connections."""
    
    # Default to SQLite for backwards compatibility
    DB_TYPE = os.environ.get('SCRAP_DB_TYPE', 'sqlite')
    
    # MySQL configuration
    MYSQL_HOST = os.environ.get('SCRAP_MYSQL_HOST', 'localhost')
    MYSQL_PORT = os.environ.get('SCRAP_MYSQL_PORT', '3306')
    MYSQL_USER = os.environ.get('SCRAP_MYSQL_USER', 'scrap_user')
    MYSQL_PASSWORD = os.environ.get('SCRAP_MYSQL_PASSWORD', 'scrap_password')
    MYSQL_DATABASE = os.environ.get('SCRAP_MYSQL_DATABASE', 'scrap_logbook')
    
    # SQLite configuration
    SQLITE_PATH = os.environ.get('SCRAP_SQLITE_PATH', '')
    
    @classmethod
    def get_connection_string(cls):
        """
        Get the database connection string based on the configured database type.
        
        Returns:
            str: A SQLAlchemy connection string
        """
        if cls.DB_TYPE.lower() == 'mysql':
            return f"mysql+pymysql://{cls.MYSQL_USER}:{cls.MYSQL_PASSWORD}@{cls.MYSQL_HOST}:{cls.MYSQL_PORT}/{cls.MYSQL_DATABASE}"
        else:
            # Default to SQLite
            if cls.SQLITE_PATH:
                sqlite_path = cls.SQLITE_PATH
            else:
                # Use the network path from the original application
                AEROSPACE_BASE = Path(r'X:\AEROSPACE')
                sqlite_path = str(AEROSPACE_BASE / 'Aerospace YWG Scrap Parts Logbook' / 'scrap_logbook.db')
            
            return f"sqlite:///{sqlite_path}"


# Define the ScrapLogbook model
class ScrapLogbook(Base):
    """SQLAlchemy model for the scrap_logbook table."""
    
    __tablename__ = 'scrap_logbook'
    
    id = Column(Integer, primary_key=True, autoincrement=True)
    date = Column(String)
    wo = Column(String)
    part_number = Column(String)
    part_description = Column(String)
    serial_number = Column(String)
    remarks = Column(String)
    initials = Column(String)
    source = Column(String)


def init_db():
    """
    Initialize the database connection and create tables if they don't exist.
    
    Returns:
        sqlalchemy.engine.Engine: The database engine
    """
    global session_factory, Session
    
    # Create the database engine
    connection_string = DatabaseConfig.get_connection_string()
    engine = create_engine(connection_string, echo=False)
    
    # Create all tables if they don't exist
    Base.metadata.create_all(engine)
    
    # Create a session factory
    session_factory = sessionmaker(bind=engine)
    
    # Create a scoped session to ensure thread safety
    Session = scoped_session(session_factory)
    
    return engine


def get_session():
    """
    Get a database session.
    
    Returns:
        sqlalchemy.orm.Session: A database session
    """
    if Session is None:
        init_db()
    return Session()


def close_session(session):
    """
    Close a database session.
    
    Args:
        session: The session to close
    """
    if session:
        session.close()


def migrate_sqlite_to_mysql(sqlite_path, mysql_connection_string):
    """
    Migrate data from SQLite to MySQL.
    
    Args:
        sqlite_path (str): Path to the SQLite database file
        mysql_connection_string (str): Connection string for the MySQL database
    """
    # Create engines for both databases
    sqlite_engine = create_engine(f"sqlite:///{sqlite_path}")
    mysql_engine = create_engine(mysql_connection_string)
    
    # Create tables in MySQL
    Base.metadata.create_all(mysql_engine)
    
    # Create a connection to SQLite
    sqlite_conn = sqlite_engine.connect()
    
    # Create a connection to MySQL
    mysql_conn = mysql_engine.connect()
    
    # Get all data from SQLite
    result = sqlite_conn.execute(text("SELECT date, wo, part_number, part_description, serial_number, remarks, initials, source FROM scrap_logbook"))
    
    # Insert data into MySQL
    for row in result:
        mysql_conn.execute(
            text("INSERT INTO scrap_logbook (date, wo, part_number, part_description, serial_number, remarks, initials, source) VALUES (:date, :wo, :part_number, :part_description, :serial_number, :remarks, :initials, :source)"),
            {
                "date": row[0],
                "wo": row[1],
                "part_number": row[2],
                "part_description": row[3],
                "serial_number": row[4],
                "remarks": row[5],
                "initials": row[6],
                "source": row[7]
            }
        )
    
    # Commit the changes
    mysql_conn.commit()
    
    # Close connections
    sqlite_conn.close()
    mysql_conn.close()