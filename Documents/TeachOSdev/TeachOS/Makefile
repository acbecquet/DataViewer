.PHONY: help setup start stop clean test lint

help:
	@echo "Available commands:"
	@echo "  setup    - Initial project setup"
	@echo "  start    - Start development environment"
	@echo "  stop     - Stop development environment"
	@echo "  clean    - Clean up containers and volumes"
	@echo "  test     - Run all tests"
	@echo "  lint     - Run linting"

setup:
	@echo "Setting up TeachOS development environment..."
	cp .env.example .env
	docker-compose build
	docker-compose up -d db redis
	sleep 5
	docker-compose exec backend alembic upgrade head
	@echo "Setup complete! Run 'make start' to begin development."

start:
	docker-compose up

stop:
	docker-compose down

clean:
	docker-compose down -v
	docker system prune -f

test:
	docker-compose exec backend pytest
	docker-compose exec frontend npm test -- --coverage --watchAll=false

lint:
	docker-compose exec backend flake8 app/
	docker-compose exec frontend npm run lint